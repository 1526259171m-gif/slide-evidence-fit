"""Compare editable content regions to actual exported PDF in normalized coordinates."""
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
from PIL import Image, ImageStat
from pptx import Presentation
from sources import norm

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
                        for span in line['spans']:
                            x,y,a,b=span['bbox']
                            if span['text'].strip():
                                spans.append(((x+a)/(2*W),(y+b)/(2*H),span['font'],span['size'],span['color']))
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
                spans=[((c['x0']+c['x1'])/(2*W),(c['top']+c['bottom'])/(2*H),c['fontname'],
                        c['size'],c.get('non_stroking_color')) for c in page.chars if c['text'].strip()]
                result.append((W,H,words,[box(i) for i in page.images],spans))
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
                if spans and 'image' not in item:
                    hits=[s for s in spans if a<=s[0]<=c and b<=s[1]<=d]
                    fonts=sorted({s[2].split('+')[-1] for s in hits})
                    sizes=sorted({round(float(s[3]),1) for s in hits})
                    region.update(fonts=fonts,sizes_pt=sizes,colors=sorted({str(s[4]) for s in hits}))
                    if sizes and item.get('min_pt') and sizes[0]+.5<item['min_pt']:
                        row['flags'].append('inspect small PDF glyphs: '+name)
                    requested=[item[key] for key in ('font','ea') if item.get(key)]
                    if requested and fonts and not any(norm(f) in norm(g) for f in requested for g in fonts):
                        row['flags'].append('check PDF font substitution: '+name)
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
                        sigma=max(ImageStat.Stat(preview.crop(pix).convert('RGB')).stddev)
                        region['pixel_stddev']=round(sigma,2)
                        if sigma<1.0:
                            row['flags'].append('nearly uniform image region: '+name)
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
                    excess=[max(0,(a-min(z[0] for z in hits))*W),max(0,(b-min(z[1] for z in hits))*H),
                            max(0,(max(z[2] for z in hits)-c)*W),max(0,(max(z[3] for z in hits)-d)*H)]
                    region['overshoot_pt']=[round(v,1) for v in excess]
                    if max(excess)>3:
                        row['flags'].append('inspect PDF region overflow: '+name)
    return engine
