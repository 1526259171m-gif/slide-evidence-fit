"""Compare editable content regions to actual exported PDF in normalized coordinates."""
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
from PIL import Image, ImageStat, ImageOps, ImageChops
from pptx import Presentation
from sources import norm

def picture_delta(expected, rendered):
    """Compare coarse appearance and local peaks. Ignore transparent edge pixels."""
    size=(32,32)
    with Image.open(expected) as original:
        a=ImageOps.exif_transpose(original).convert('RGBA').resize(size,Image.Resampling.BOX)
    mask=a.getchannel('A').point(lambda v:255 if v>=250 else 0)
    if mask.histogram()[255]<200:
        return {'status':'mostly transparent; inspect manually'}
    b=rendered.convert('RGB').resize(size,Image.Resampling.BOX)
    delta=ImageChops.difference(a.convert('RGB'),b)
    mean=sum(ImageStat.Stat(delta,mask).mean)/3
    # Area above a large per-channel difference. Permit mild export resampling.
    changed=delta.convert('L').point(lambda v:255 if v>=40 else 0)
    fraction=ImageChops.multiply(changed,mask).histogram()[255]/mask.histogram()[255]
    return dict(mean_abs_rgb=round(mean,2),fraction_over_40=round(fraction,4),
                status='inspect difference' if mean>12 or fraction>.065 else 'similar at 32x32')

def fonts_in_region(region,spans,rect,item,row,name):
    if not spans:
        return
    a,b,c,d=rect
    runs=[(face,round(size,1)) for x,y,face,size in spans if a<=x<=c and b<=y<=d]
    if not runs:
        return
    families=sorted({f.split('+')[-1] for f,_ in runs})
    region['pdf_fonts']=families
    region['pdf_pt_range']=[min(s for _,s in runs),max(s for _,s in runs)]
    def canon(f):
        return re.sub(r'[^a-z0-9\u3400-\u9fff]','',f.casefold())
    requested=[v for v in (item.get('font'),item.get('ea')) if v and not v.startswith('+')]
    if requested and not any(canon(v) and canon(v) in canon(f) for v in requested for f in families):
        row['flags'].append(f'check font substitution {name}: {requested} vs {families}')
    floor=item.get('min_pt',item.get('pt'))
    if floor and region['pdf_pt_range'][0]<floor*.94:
        row['flags'].append(f'check small glyphs in {name}: PDF min {region["pdf_pt_range"][0]} pt vs {floor}')

def ink_contrast(preview,words):
    # Only for text regions. Use individual rendered word boxes so neighboring graphics
    # and most unprinted area stay outside the measurement.
    def luminance(rgb):
        x=[v/255 for v in rgb]
        return .05+sum(k*(u/12.92 if u<=.04045 else ((u+.055)/1.055)**2.4)
                       for k,u in zip((.2126,.7152,.0722),x))
    values=[]
    for l,t,r,b,word in sorted(words,key=lambda z:-len(z[4]))[:12]:
        box=[round(k*x) for k,x in zip(preview.size*2,(l,t,r,b))]
        if min(box)<0 or box[2]>preview.width or box[3]>preview.height or box[2]-box[0]<7 or box[3]-box[1]<7:
            continue
        pixels=preview.crop(box).convert('RGB').getcolors(100000)
        if not pixels:
            continue
        pairs=sorted((luminance(c),n) for n,c in pixels)
        def percentile(frac):
            remaining=sum(n for _,n in pairs)*frac
            for value,n in pairs:
                remaining-=n
                if remaining<=0:
                    return value
            return pairs[-1][0]
        values.append(percentile(.97)/percentile(.03))
    if values:
        return dict(words=len(values),median_ratio=round(sorted(values)[len(values)//2],2))


def extract(path):
    try:
        import fitz
        with fitz.open(str(path)) as pdf:
            result=[]
            for page in pdf:
                W,H=page.rect.width,page.rect.height
                words=[(x/W,y/H,a/W,b/H,t) for x,y,a,b,t,*_ in page.get_text('words')]
                images=[tuple(v/d for v,d in zip(i['bbox'],(W,H,W,H))) for i in page.get_image_info()]
                spans=[]
                for block in page.get_text('dict',flags=0)['blocks']:
                    for line in block.get('lines',[]):
                        for r in line['spans']:
                            if r['text'].strip():
                                x,y,a,b=r['bbox']
                                spans.append(((x+a)/(2*W),(y+b)/(2*H),r['font'],r['size']))
                result.append((W,H,words,images,spans))
            return 'PyMuPDF',result
    except Exception:
        pass
    try:
        import pdfplumber
        with pdfplumber.open(str(path)) as pdf:
            result=[]
            for page in pdf.pages:
                W,H=page.width,page.height
                def box(w):
                    return (w['x0']/W,w['top']/H,w['x1']/W,w['bottom']/H)
                words=[(*box(w),w['text']) for w in page.extract_words()]
                # PDFMiner's height for quarter-turn text is glyph advance, not point size.
                def glyph_size(ch):
                    a,b,c,d,*_=ch.get('matrix',(1,0,0,1))
                    return ch['width'] if abs(a)+abs(d)<.001 and abs(b*c)>.01 else ch['size']
                spans=[((ch['x0']+ch['x1'])/(2*W),(ch['top']+ch['bottom'])/(2*H),ch['fontname'],glyph_size(ch))
                       for ch in page.chars if ch['text'].strip()]
                result.append((W,H,words,[box(i) for i in page.images],spans))
                page.close()
            return 'pdfplumber',result
    except Exception:
        pass
    if shutil.which('pdftotext'):
        xml=subprocess.check_output(['pdftotext','-bbox','-enc','UTF-8',str(path),'-'],timeout=60)
        result=[]
        for page in ET.fromstring(xml).iter():
            if not page.tag.endswith('}page') and page.tag!='page':
                continue
            W,H=float(page.get('width')),float(page.get('height'))
            words=[]
            for node in page.iter():
                if node.tag.endswith('word'):
                    x,y,a,b=[float(node.get(k)) for k in ('xMin','yMin','xMax','yMax')]
                    words.append((x/W,y/H,a/W,b/H,node.text or ''))
            result.append((W,H,words,None,[]))
        return 'Poppler',result
    return 'unavailable',[]

def table_cells(item, obj, words, sw, sh):
    """Check each cell at its actual PPTX row/column boundary, allowing line wraps."""
    x0,y,_,_=obj['box']
    missing=[]
    for i,height in enumerate(obj['rows']):
        x=x0
        for j,width in enumerate(obj['columns']):
            expected=norm(str(item['table'][i][j]))
            tokens=[t for left,top,right,bottom,t in words
                    if x <= (left+right)*sw/2 < x+width and y <= (top+bottom)*sh/2 < y+height]
            found=norm(''.join(tokens))
            if expected != found:
                missing.append(dict(row=i+1,column=j+1,expected=expected,read=found))
            x+=width
        y+=height
    return missing


def compare(root,plan,report):
    if report.get('failure') or not report.get('pdf_sha256'):
        return 'no current PDF'
    deck=Presentation(root/'talk.pptx')
    sw,sh=deck.slide_width/914400,deck.slide_height/914400
    engine,physical=extract(root/'talk.pdf')
    for i,(pg,row) in enumerate(zip(plan['pages'],report['slides'])):
        row['region_checks']=[]
        if i>=len(physical):
            row['flags'].append('PDF geometry unavailable; inspect preview')
            continue
        W,H,words,imgs,spans=physical[i]
        row['pdf_points']=[W,H]
        if abs(W/H/(sw/sh)-1)>.01:
            row['flags'].append('export aspect ratio changed')
        if not words:
            row['flags'].append('no extractable PDF words')
        with Image.open(root/'previews'/f'{i+1:03}.png') as preview:
            for obj in row['objects']:
                item=pg['items'][obj['item_index']]
                x,y,w,h=obj['box']
                a,b,c,d=x/sw,y/sh,(x+w)/sw,(y+h)/sh
                name=obj['name']
                region={'id':obj['id']}
                row['region_checks'].append(region)
                if 'image' not in item:
                    fonts_in_region(region,spans,(a,b,c,d),item,row,name)
                if 'table' in item:
                    misses=table_cells(item,obj,words,sw,sh)
                    region['cells_checked']=len(obj['rows'])*len(obj['columns'])
                    region['cell_mismatches']=misses
                    if misses:
                        row['flags'].append(f'check PDF table cells: {name}, {len(misses)} mismatches')
                    continue
                if 'image' in item:
                    if imgs is not None:
                        overlap=max([max(0,min(c,u)-max(a,l))*max(0,min(d,v)-max(b,t))
                                    for l,t,u,v in imgs]+[0])
                        region['image_coverage']=round(overlap/max(1e-9,(c-a)*(d-b)),3)
                        if region['image_coverage']<.85:
                            row['flags'].append('PDF image bounding box missing or changed: '+name)
                    pix=[round(z*k) for z,k in zip((a,b,c,d),preview.size*2)]
                    if pix[2]>pix[0] and pix[3]>pix[1] and min(pix)>=0 and pix[2]<=preview.width and pix[3]<=preview.height:
                        crop=preview.crop(pix).convert('RGB')
                        sigma=max(ImageStat.Stat(crop).stddev)
                        delta=region['appearance']=picture_delta(item['image'],crop)
                        if not delta['status'].startswith('similar'):
                            row['flags'].append('check image against source: '+name+' / '+delta['status'])
                        region['pixel_stddev']=round(sigma,2)
                        if sigma<1.0:
                            row['flags'].append('nearly uniform image region: '+name)
                    continue
                if 'chart' in item:
                    spec=item['chart']
                    inside=[z for z in words if a<=(z[0]+z[2])/2<=c and b<=(z[1]+z[3])/2<=d]
                    tokens=[z[4] for z in inside]
                    required=list(map(str,spec['categories']))
                    if len(spec['series'])>1:
                        required+=list(spec['series'])
                    shown=norm(''.join(tokens))
                    region['chart_label_candidates']=[v for v in required if norm(v) not in shown]
                    unit=norm(spec.get('unit',''))
                    if unit and unit not in shown:
                        # A rotated axis title may be extracted one glyph at a time, bottom to top.
                        vertical={}
                        for l,t,r,v,word in inside:
                            if len(word)==1:
                                vertical.setdefault(round((l+r)*W/2),[]).append((t,word))
                        cols=[norm(''.join(z[1] for z in sorted(col))) for col in vertical.values()]
                        if unit[::-1] in shown or any(unit in col or unit[::-1] in col for col in cols):
                            region['rotated_unit_candidate']=unit
                        else:
                            region['chart_label_candidates'].append(unit)
                    if region['chart_label_candidates']:
                        row['flags'].append('check chart labels or units in region: '+name)
                    continue
                if 'text' not in item:
                    continue
                hits=[z for z in words if a-.002<=(z[0]+z[2])/2<=c+.002 and b-.004<=(z[1]+z[3])/2<=d+.004]
                actual=norm(''.join(z[4] for z in hits))
                missing=[t for t in item['text'].splitlines() if norm(t) and norm(t) not in actual]
                if missing:
                    region['missing_lines']=missing
                    row['flags'].append('text not recovered inside its own PDF region: '+name)
                if hits:
                    contrast=ink_contrast(preview,hits)
                    if contrast:
                        region['ink_sample']=contrast
                        if contrast['median_ratio']<3:
                            row['flags'].append('low rendered contrast candidate: '+name)
                    excess=[max(0,(a-min(z[0] for z in hits))*W),max(0,(b-min(z[1] for z in hits))*H),
                            max(0,(max(z[2] for z in hits)-c)*W),max(0,(max(z[3] for z in hits)-d)*H)]
                    region['overshoot_pt']=[round(v,1) for v in excess]
                    if max(excess)>3:
                        row['flags'].append('inspect PDF region overflow: '+name)
    return engine
