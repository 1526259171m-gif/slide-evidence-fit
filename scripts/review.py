"""Read back saved objects, render via Office, compare physical PDF pages to slide text."""
import collections.abc
import sys
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from sources import geometry, in_inches, layouts, norm, pdf_text, read, save, sha
from PIL import Image, ImageDraw
from sample_marks import signature

def export(deck, pdf, engine):
    exe = shutil.which('soffice') or shutil.which('libreoffice')
    if engine=='auto':
        engine = 'lo' if exe else 'powerpoint' if os.name=='nt' else 'lo'
    with tempfile.TemporaryDirectory(dir=pdf.parent.resolve()) as d:
        root = Path(d)
        dest = root/(deck.stem+'.pdf')
        if engine=='powerpoint':
            import win32com.client
            app = win32com.client.Dispatch('PowerPoint.Application')
            version = 'PowerPoint '+str(app.Version)
            doc = app.Presentations.Open(str(deck.resolve()), -1, 0, 0)
            try:
                doc.SaveAs(str(dest), 32)
            finally:
                doc.Close()
        else:
            if not exe:
                raise RuntimeError('Office renderer unavailable')
            version = subprocess.check_output([exe,'--version'],text=True).strip()
            args = [exe,'-env:UserInstallation='+(root/'profile').as_uri(),'--headless',
                    '--convert-to','pdf','--outdir',str(root),str(deck.resolve())]
            run = subprocess.run(args,check=True,capture_output=True,text=True, timeout=120)
            version += '\n'+run.stdout+run.stderr
        if not dest.exists() or not dest.stat().st_size:
            raise ValueError('No fresh export')
        shutil.copyfile(dest,pdf)
        return version

def raster(pdf,root):
    files = []
    try:
        import fitz
        doc = fitz.open(str(pdf))
    except (ImportError,AttributeError):
        doc = None
    if doc is not None:
        with doc:
            for i,page in enumerate(doc,1):
                output = root/f'{i:03}.png'
                page.get_pixmap(matrix=fitz.Matrix(1.6,1.6)).save(str(output))
                files.append(output)
    elif shutil.which('pdftoppm'):
        subprocess.run(['pdftoppm','-png','-r','115',str(pdf),str(root/'preview')],check=True,timeout=120)
        for i,f in enumerate(sorted(root.glob('preview-*.png'),key=lambda p:int(p.stem.split('-')[-1])),1):
            dest = root/f'{i:03}.png'
            f.replace(dest)
            files.append(dest)
    else:
        import pypdfium2 as pdfium
        with pdfium.PdfDocument(str(pdf)) as doc:
            for i,page in enumerate(doc,1):
                output = root/f'{i:03}.png'
                page.render(scale=1.6).to_pil().save(output)
                files.append(output)
    if not files:
        raise ValueError('no rendered pages')
    sheet = Image.new('RGB',(900,275*((len(files)+2)//3)), '#e7e9ed')
    draw = ImageDraw.Draw(sheet)
    for i,f in enumerate(files):
        with Image.open(f) as img:
            img.thumbnail((286,245))
            x,y = (i%3)*300+7,(i//3)*275+7
            sheet.paste(img, (x,y))
            draw.text((x,y+245),str(i+1),fill='black')
    sheet.save(root/'contact.png')
    return files

def font_list(pdf):
    try:
        import fitz
        with fitz.open(str(pdf)) as doc:
            return [sorted({f[3] for f in p.get_fonts()}) for p in doc]
    except (ImportError,AttributeError):
        try:
            from pypdf import PdfReader
            ret = []
            for page in PdfReader(str(pdf)).pages:
                fonts = page['/Resources'].get('/Font',{})
                if hasattr(fonts,'get_object'):
                    fonts = fonts.get_object()
                ret.append(sorted({str(f.get_object().get('/BaseFont','?')) for f in fonts.values()}))
            return ret
        except Exception:
            return []

def theme(master):
    from hashlib import sha256
    return sha256(master.part.part_related_by(RT.THEME).blob).hexdigest()

def inspect(root, report):
    ppt = root/'talk.pptx'
    with zipfile.ZipFile(ppt) as z:
        if z.testzip():
            raise ValueError('PPTX CRC error')
    plan = read(root/'plan.json')
    ledger = read(root/'mapping.json')
    deck = Presentation(ppt)
    original = Presentation(plan['template'])
    layouts0 = layouts(original)
    if ledger['deck_sha256']!=sha(ppt):
        report['flags'].append('deck changed after compose; refresh mapping')
    if len(deck.slides)!=len(plan['pages']):
        report['flags'].append('slide count changed')
    if (deck.slide_width,deck.slide_height)!=(original.slide_width,original.slide_height):
        report['flags'].append('template size changed')
    for file,h in ledger['sha256'].items():
        if not Path(file).is_file() or sha(file)!=h:
            report['flags'].append('missing or changed source: '+file)
    title_grid = {}
    for i,s in enumerate(deck.slides):
        issues = []
        l = s.slide_layout
        rec = dict(number=i+1,master=str(l.slide_master.part.partname),layout=str(l.part.partname),
                   theme_sha256=theme(l.slide_master),flags=issues,objects=[],expected_text=[],pictures=0)
        report['slides'].append(rec)
        if i>=len(plan['pages']):
            issues.append('extra slide')
            continue
        pg = plan['pages'][i]
        ref = layouts0[pg['layout']]
        if str(ref.part.partname)!=rec['layout'] or ref.name!=l.name or str(ref.slide_master.part.partname)!=rec['master'] or theme(ref.slide_master)!=rec['theme_sha256']:
            issues.append('design mismatch')
        notes = s.notes_slide.notes_text_frame if s.has_notes_slide else None
        if notes is None or norm(pg['notes']) not in norm(notes.text) or norm(pg['claim']) not in norm(notes.text):
            issues.append('missing or displaced notes')
        by_id = {s1.shape_id:s1 for s1 in s.shapes}
        rec['sample_marks'] = []
        for mark in ledger['pages'][i].get('sample_marks', []):
            kept = by_id.get(mark['id'])
            intact = kept is not None and signature(kept,s) == mark['signature']
            rec['sample_marks'].append(dict(**mark, intact=intact))
            if not intact:
                issues.append('template sample mark missing or changed: '+mark['name'])
            elif kept.has_text_frame:
                rec['expected_text'] += kept.text.splitlines()
        if plan.get('native_edit'):
            for sid in pg.get('untouched_ids',[]):
                retained=by_id.get(sid)
                if retained is None:
                    issues.append('missing retained shape '+str(sid))
                elif retained.has_text_frame and retained.text:
                    rec['expected_text']+=retained.text.splitlines()
        seen = []
        for index,(entry,item) in enumerate(zip(ledger['pages'][i]['shapes'],pg['items'])):
            obj = by_id.get(entry['id'])
            if obj is None:
                issues.append('lost object '+entry['name'])
                continue
            box = geometry(obj)
            if None in box:
                issues.append('unknown geometry '+obj.name)
                continue
            x,y,w,h = box
            model=entry.get('model_frame')
            if model and entry['kind']!='image':
                actual=in_inches(box)
                if any(abs(v-t)>.005 for v,t in zip(actual,model['inches'])):
                    issues.append('sample frame drift '+obj.name)
            rec['objects'].append(dict(id=obj.shape_id,box=in_inches(box),name=obj.name,
                                       item_index=index))
            if min(x,y)<-1270 or x+w>deck.slide_width+1270 or y+h>deck.slide_height+1270:
                issues.append('outside '+obj.name)
            if obj.is_placeholder:
                idx = obj.placeholder_format.idx
                if idx!=entry['slot'] or l.placeholders.get(idx) is None:
                    issues.append('slot mismatch '+obj.name)
                if sum(ph.placeholder_format.idx==idx for ph in s.placeholders)!=1:
                    issues.append('duplicate placeholder '+str(idx))
            elif entry['native_slot']:
                issues.append('lost placeholder binding '+obj.name)
            for oid,a,b,c,d in seen:
                area=max(0,min(x+w,a+c)-max(x,a))*max(0,min(y+h,b+d)-max(y,b))
                if area>0.02*min(w*h,c*d):
                    issues.append(f'overlap shapes {oid} and {obj.shape_id}')
            seen.append((obj.shape_id,x,y,w,h))
            if 'text' in item:
                if not obj.has_text_frame or norm(obj.text)!=norm(item['text']):
                    issues.append('editable text mismatch '+obj.name)
                rec['expected_text']+=item['text'].splitlines()
                if s.shapes.title is not None and obj.shape_id==s.shapes.title.shape_id:
                    key = rec['layout']
                    if title_grid.setdefault(key,box)!=box:
                        issues.append('title alignment drift')
            elif 'image' in item:
                rec['pictures']+=1
                iw,ih=obj.image.size
                if abs((w/h)/(iw/ih)-1)>.01 or any(abs(v)>.001 for v in [obj.crop_left,obj.crop_top,obj.crop_right,obj.crop_bottom]):
                    issues.append('distortion or crop '+obj.name)
            elif 'table' in item:
                actual=[[c.text for c in row.cells] for row in obj.table.rows]
                rec['objects'][-1]['columns'] = in_inches([c.width for c in obj.table.columns])
                rec['objects'][-1]['rows'] = in_inches([r.height for r in obj.table.rows])
                if actual!=[[str(v) for v in row] for row in item['table']]:
                    issues.append('table mismatch '+obj.name)
                rec['expected_text'] += [v for row in actual for v in row]
            elif 'chart' in item:
                data = item['chart']
                if [str(c.label) for c in obj.chart.plots[0].categories]!=list(map(str,data['categories'])) or {ser.name:list(ser.values) for ser in obj.chart.series}!=data['series']:
                    issues.append('chart mismatch '+obj.name)
                rec['expected_text'] += list(map(str,data['categories']))
    return report

def run(root, engine='auto'):
    start=time.monotonic()
    root=Path(root)
    ppt,pdf=root/'talk.pptx',root/'talk.pdf'
    report=dict(deck_sha256=sha(ppt),slides=[],flags=[],render='pending')
    out=root/'audit.json'
    try:
        inspect(root,report)
        save(out,report)
        if engine=='check':
            report['render']='not requested'
            return report
        report['engine']=export(ppt,pdf,engine)
        report['pdf_sha256']=sha(pdf)
        preview=root/'previews'
        preview.mkdir(exist_ok=True)
        with tempfile.TemporaryDirectory(dir=root) as d:
            files=raster(pdf,Path(d))
            for f in preview.glob('*.png'):
                if f.stem.isdigit() or f.stem=='contact':
                    f.unlink()
            for f in files+[Path(d)/'contact.png']:
                f.replace(preview/f.name)
        report['render']='exported; visual inspection needed'
        report['contact_sha256']=sha(preview/'contact.png')
        report['pdf_count']=len(files)
        if len(files)!=len(report['slides']):
            report['flags'].append('PDF page count mismatch')
        pages=pdf_text(pdf)
        fonts=font_list(pdf)
        for i,row in enumerate(report['slides']):
            row['fonts']=fonts[i] if i<len(fonts) else []
            if i<len(files):
                row['preview_sha256']=sha(preview/files[i].name)
            if i<len(pages):
                text=norm(pages[i])
                row['missing_candidates']=[s for s in row['expected_text'] if norm(s) and norm(s) not in text]
                if row['missing_candidates']:
                    row['flags'].append('check PDF extraction, clipping and font substitution')
            else:
                row['flags'].append('no PDF text page')
        return report
    except Exception as e:
        report['failure']=repr(e)
        report['render']='incomplete; do not rely on stale files'
        raise
    finally:
        report['review_seconds']=round(time.monotonic()-start,3)
        save(out,report)
        print(report['render'],report['flags'],[(p['number'],p['flags']) for p in report['slides'] if p['flags']])

if __name__=='__main__':
    run(*sys.argv[1:])
