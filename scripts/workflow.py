"""Workflow entry point. Paths in plans are relative to the invoking working directory."""
import collections.abc
import json
import re
import sys
import shutil
import time
import subprocess
from pathlib import Path
from sources import read,save,sha,inventory,texts
from compose import compile_plan
from review import run,export,raster
from layouts_auto import expand
from physical import compare
from science import resolve,check_page
from finish import required

def scan(folder,cache):
    folder,cache=Path(folder),Path(cache)
    cache.mkdir(exist_ok=True,parents=True)
    catalog=[]
    for i,f in enumerate(sorted(x for x in folder.rglob('*') if x.is_file() and cache.resolve() not in x.resolve().parents),1):
        ext=f.suffix.lower()
        record={'file':str(f),'id':i,'bytes':f.stat().st_size,'sha256':sha(f)}
        catalog.append(record)
        dest=cache/f'{i:02}'
        try:
            if f.name=='case.json':
                case=read(f)
                contract=case.get('output_contract',{})
                record['case_id']=case.get('case_id')
                record['fields']=list(dict.fromkeys(required(contract)))
                save(cache/'contract.json',dict(case_id=case.get('case_id'),output_contract=contract))
            if ext=='.pptx':
                data=inventory(f,dest/'media')
                save(dest/'inventory.json',data)
                record['slides']=len(data['slides'])
                record['size_in']=data['size']
                record['layouts']={l['layout']:l['name'] for l in data['layouts']}
                record['titles']=[next((s['text'][:100] for s in pg['shapes'] if 'TITLE' in s.get('kind','')), '') for pg in data['slides']]
                record['sample_layouts']=[pg['layout'] for pg in data['slides']]
            elif ext in {'.pdf','.txt','.md','.tex','.csv','.tsv','.json'}:
                pages=texts(f)
                dest.mkdir(exist_ok=True,parents=True)
                for j,t in enumerate(pages,1):
                    (dest/f'p{j:04}.txt').write_text(t,encoding='utf8')
                record['pages']=len(pages)
                record['sparse']=[j for j,t in enumerate(pages,1) if len(t.strip())<40]
            elif ext=='.docx':
                import zipfile,xml.etree.ElementTree as ET
                with zipfile.ZipFile(f) as z:
                    tree=ET.fromstring(z.read('word/document.xml'))
                paras=[''.join(t.text or '' for t in p.iter() if t.tag.endswith('}t')) for p in tree.iter() if p.tag.endswith('}p')]
                dest.mkdir(exist_ok=True,parents=True)
                (dest/'paragraphs.txt').write_text('\n'.join(f'{j}: {s}' for j,s in enumerate(paras,1)),encoding='utf8')
                record['paragraphs']=len(paras)
            else:
                record['action']='inspect original'
        except Exception as e:
            record['error']=str(e)
        print(i,f, {k:v for k,v in record.items() if k not in ('file','sha256','titles','bytes','id')})
    save(cache/'catalog.json',catalog)

def preview(path,dest):
    f,d=Path(path),Path(dest)
    d.mkdir(exist_ok=True,parents=True)
    pdf=f
    if f.suffix.lower()=='.pptx':
        pdf=d/(f.stem+'.pdf')
        print(export(f,pdf,'auto'))
    print(len(raster(pdf,d)),d/'contact.png')

def clip(pdf,page,coords,output):
    from PIL import Image
    from tempfile import TemporaryDirectory
    page=int(page)
    x,y,a,b=map(float,coords.split(','))
    if not (0<=x<a<=1 and 0<=y<b<=1 and page>=1):
        raise ValueError('use normalized left,top,right,bottom in [0,1] and physical page >=1')
    target=Path(output)
    target.parent.mkdir(exist_ok=True,parents=True)
    try:
        import fitz
        with fitz.open(str(pdf)) as doc:
            p=doc[page-1]
            pix=p.get_pixmap(matrix=fitz.Matrix(3.5,3.5),alpha=False)
            image=Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
    except (ImportError,AttributeError):
        if shutil.which('pdftoppm'):
            with TemporaryDirectory(dir=target.parent) as tmp:
                subprocess.run(['pdftoppm','-png','-r','252','-f',str(page),'-l',str(page),
                                '-singlefile',pdf,str(Path(tmp)/'page')],check=True,timeout=60)
                with Image.open(Path(tmp)/'page.png') as im:
                    image=im.copy()
        else:
            import pypdfium2 as pdfium
            with pdfium.PdfDocument(pdf) as doc:
                image=doc[page-1].render(scale=3.5).to_pil().copy()
    rect=[round(v*k) for v,k in zip((x,y,a,b),image.size*2)]
    image.crop(rect).save(target,format='PNG')
    save(str(target)+'.json',dict(file=pdf,sha256=sha(pdf),page=page,rect=rect,page_pixels=image.size,
                                  normalized_ltrb=[x,y,a,b],dpi=252,image_sha256=sha(target)))

def summarize(plan,out,ledger,audit,old=None):
    pages=[]
    seen=set()
    crops=[]
    used={}
    template=inventory(plan['template'])
    original=inventory(plan['start'])['slides'] if plan.get('start') else []
    for n,(pg,r) in enumerate(zip(plan['pages'],ledger['pages']),1):
        row=next((s for s in audit['slides'] if s['number']==n),{})
        info=check_page(pg,plan['sources'])
        flags=list(dict.fromkeys(r['issues']+info['flags']+row.get('flags',[])))
        if not row.get('preview_sha256'):
            flags.append('preview unavailable')
        for ref in pg['refs']:
            used.setdefault(ref['src'],set()).add(n)
        for item in pg['items']:
            if 'image' in item:
                image_source=Path(plan['sources'][pg['refs'][item['ref']-1]['src']])
                if image_source.suffix.lower() in {'.png','.jpg','.jpeg','.tiff','.tif','.bmp','.webp'} and sha(image_source)!=sha(item['image']):
                    flags.append('image differs from linked original; verify any transformation: '+item['label'])
            if 'image' in item and Path(item['image']+'.json').is_file():
                meta=read(item['image']+'.json')
                if 'image_sha256' in meta:
                    crops.append(dict(page=n,label=item['label'],crop=meta))
                    ref=pg['refs'][item['ref']-1]
                    if meta['image_sha256']!=sha(item['image']) or meta['sha256']!=sha(plan['sources'][ref['src']]) or meta['page']!=ref.get('page'):
                        flags.append('crop provenance mismatch: '+item['label'])
        for k,item in enumerate(pg['items']):
            if 'label' in item and not any(item['label'] in v.get('text','') for v in pg['items'] if v.get('role')!='footer'):
                flags.append('verify visible caption or cross-reference for '+item['label'])
        if not pg.get('uncertainty','').strip():
            flags.append('missing uncertainty')
        if not pg.get('changes'):
            flags.append('missing change reason')
        if pg['seconds']<=0:
            flags.append('invalid speaking time')
        note=pg['notes']
        cjk=len(re.findall(r'[\u3400-\u9fff]',note))
        words=len(re.findall(r'[A-Za-z0-9]+(?:[.\-][A-Za-z0-9]+)*',note))
        estimated_s=round(60*(cjk/220+words/130),1)
        if estimated_s>pg['seconds']*1.15:
            flags.append(f'notes may exceed speaking time: {estimated_s}s vs {pg["seconds"]}s')
        source_titles=[]
        for j in pg.get('from',[]):
            if j<=len(original):
                titles=[x['text'] for x in original[j-1]['shapes'] if 'TITLE' in x.get('kind','')]
                source_titles.append(dict(page=j,title=titles[:1]))
        if pg.get('selection',{}).get('split'):
            flags.append('review fallback region against template')
        if any(it.get('role')=='footer' for it in pg['items']):
            seen.add(n)
        pages.append(dict(page=n,role=pg.get('role','unspecified'),claim=pg['claim'],old=source_titles,
                          changes=pg['changes'],uncertainty=pg['uncertainty'],seconds=pg['seconds'],
                          estimated_note_seconds=estimated_s,decision=pg.get('decision'),selection=pg.get('selection'),numerics=info,
                          flags=flags,visual_review=pg.get('visual_review','pending')))
    global_flags=list(ledger['issues'])+audit['flags']
    if audit.get('failure'):
        global_flags.append(audit['failure'])
    if plan.get('timed_talk') and sum(v['estimated_note_seconds'] for v in pages)<.65*plan['budget']:
        global_flags.append('brief notes for timed talk; rehearse and account for demonstration or discussion time')
    if seen:
        absent=[i for i,p in enumerate(plan['pages'],1) if p.get('footer',True) and i not in seen]
        if absent:
            global_flags.append('missing footer: '+str(absent))
    unused=sorted(set(plan['sources'])-set(used))
    for key in unused:
        if not plan.get('excluded',{}).get(key):
            global_flags.append('no evidence link or reason for exclusion: '+key)
    stats=dict(slides=len(pages),seconds=ledger['seconds'],refs=sum(len(p['refs']) for p in plan['pages']),
        estimated_note_seconds=round(sum(p['estimated_note_seconds'] for p in pages),1),
        marks=sum(len(p.get('sample_marks',[])) for p in ledger['pages']),
        located=sum(r.get('check')=='located' for p in plan['pages'] for r in p['refs']),
        native_slots=sum(s['native_slot'] for p in ledger['pages'] for s in p['shapes']),
        objects=sum(len(p['shapes']) for p in ledger['pages']),
        unanchored=sum(len(p['numerics']['unanchored']) for p in pages),
        pdf_pages=audit.get('pdf_count',0),build_s=ledger['build_seconds'],review_s=audit.get('review_seconds'),
        flagged_pages=[p['page'] for p in pages if p['flags']])
    cells=[c for p in pages for b in p['numerics']['bindings'] for c in b['cells']]
    stats['source_cells']={s:sum(c['status']==s for c in cells) for s in ('matched','mismatch','unresolved')}
    report=dict(case_id=plan['case_id'],stats=stats,flags=global_flags,pages=pages,
                sources={k:sorted(v) for k,v in used.items()},unused=unused,excluded=plan.get('excluded',{}),
                crops=crops,template_masters=template['masters'],physical_engine=audit.get('physical_engine'),
                pptx_sha256=ledger['deck_sha256'],pdf_sha256=audit.get('pdf_sha256'))
    if old and old.get('case_id')==plan['case_id']:
        report['previous']=dict(stats=old['stats'],pptx_sha256=old['pptx_sha256'],
            page_flags={str(p['page']):p['flags'] for p in old['pages'] if p['flags']})
    save(out/'review.json',report)
    from handoff import dossier
    dossier(plan,out,ledger,audit,report)
    lines=['# '+str(plan['case_id']),'',f"{plan['audience']} · {ledger['seconds']}/{plan['budget']} s",'',
           *global_flags,'']
    for p,r in zip(pages,ledger['pages']):
        lines.extend([f"## {p['page']} · {p['claim']}",'',f"{r['layout_name']} / {r['layout_part']} · {p['seconds']} s",
                      f"旧页 {r['original']} → {p['changes']}",p['uncertainty'],''])
        lines.extend('- '+v for v in p['flags'])
        lines.extend(['',str(p['visual_review']),''])
    (out/'review.md').write_text('\n'.join(lines),encoding='utf8')
    print(json.dumps(stats,ensure_ascii=False))
    for p in pages:
        if p['flags']:
            print(p['page'],' | '.join(p['flags'])[:500])
    for issue in global_flags:
        print('GLOBAL',issue)
    return report

def build(path,folder,engine='auto'):
    out=Path(folder)
    out.mkdir(parents=True,exist_ok=True)
    old=read(out/'review.json') if (out/'review.json').exists() else None
    plan=read(path)
    if plan.get('native_edit') and any('items' not in p for p in plan['pages']):
        raise ValueError('native_edit requires explicit items and layout on every page')
    answers=plan.pop('answers',None)
    if answers is not None and not isinstance(answers,dict):
        raise ValueError('answers must be a result object')
    if old and old.get('case_id')!=plan['case_id']:
        raise ValueError('Use a separate output directory for each case')
    inputs=[path,plan['template'],*plan['sources'].values()]
    if plan.get('start'):
        inputs.append(plan['start'])
    inputs.extend(it['image'] for pg in plan['pages'] for it in pg.get('items',pg.get('blocks',[]))
                  if isinstance(it,dict) and 'image' in it)
    if any(out.resolve() in Path(f).resolve().parents for f in inputs):
        raise ValueError('Keep input files and original plan outside the output directory')
    resolve(plan)
    expand(plan)
    from tempfile import TemporaryDirectory
    with TemporaryDirectory(dir=out) as d:
        resolved=Path(d)/'resolved.json'
        save(resolved,plan)
        ledger=compile_plan(resolved,out)
    plan=read(out/'plan.json')
    if answers is not None:
        answers['case_id']=plan['case_id']
        save(out/'result.json',answers)
    elif not (out/'result.json').exists():
        save(out/'result.json',{'case_id':plan['case_id'],'status':'partial','limitations':['Draft only. Complete the original output_contract.']})
    else:
        print('Existing result.json kept; check all fields against the latest build.')
    # A retry can lose its renderer. Retire only previously generated, hash-matched exports.
    if (out/'audit.json').is_file():
        previous=read(out/'audit.json')
        paths=[(out/'talk.pdf',previous.get('pdf_sha256'))]
        paths.extend((out/'previews'/f"{row['number']:03}.png",row.get('preview_sha256'))
                     for row in previous.get('slides',[]))
        paths.append((out/'previews'/'contact.png',previous.get('contact_sha256')))
        for file,digest in paths:
            if digest and file.is_file() and sha(file)==digest:
                file.unlink()
    try:
        audit=run(out,engine)
    except Exception as e:
        print('Incomplete export. Keep deck and inspect error:',repr(e))
        audit=read(out/'audit.json')
    try:
        audit['physical_engine']=compare(out,plan,audit)
    except Exception as e:
        audit['flags'].append('PDF region analysis unavailable: '+repr(e))
    save(out/'audit.json',audit)
    report=summarize(plan,out,ledger,audit,old)
    if audit.get('failure'):
        raise RuntimeError('Export incomplete. Review audit.json; remove stale outputs before delivery.')
    return report

if __name__=='__main__':
    actions={'scan':scan,'preview':preview,'clip':clip,'build':build}
    if len(sys.argv)<2 or sys.argv[1] not in actions:
        sys.exit('scan DIR INDEX | preview FILE DIR | clip PDF PAGE L,T,R,B PNG | build PLAN OUT [auto|lo|powerpoint|check]')
    actions[sys.argv[1]](*sys.argv[2:])
