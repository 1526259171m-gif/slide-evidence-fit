"""Guided migration: index input once, author short evidence-linked pages, render and sign."""
import collections.abc
import sys
import json
import re
from pathlib import Path
from copy import deepcopy
from sources import read, save, sha, texts, norm
from workflow import scan, build, clip
from finish import required
from handoff import prepare, commit
from comparison import compare


def index(folder):
    root=Path(folder).resolve()
    scan(root,'index')
    records=read('index/catalog.json')
    case=read(root/'case.json')
    guide=['# '+str(case['case_id']),'Read case.json and the task itself before editing.',
           'Output keys: '+', '.join(required(case.get('output_contract')))]
    for rec in records:
        dest=Path('index')/f"{rec['id']:02}"
        guide+=['',f"## {dest}  {rec['file']}"]
        if rec.get('error'):
            guide.append('ERROR '+rec['error'])
            continue
        if 'layouts' in rec:
            inv=read(dest/'inventory.json')
            guide.append('Page inches '+str(inv['size'])+' / '+str(len(inv['masters']))+' master(s)')
            for layout in inv['layouts']:
                slots=' '.join(f"{s['idx']}:{s['kind'].split()[0]}{s['inches']}" for s in layout['slots']
                               if s['kind'].split()[0] not in ('DATE','FOOTER','SLIDE_NUMBER'))
                guide.append(f"layout {layout['layout']} {layout['name']} / {slots}")
            for pg in inv['slides']:
                guide.append(f"page {pg['slide']} layout {pg['layout']} / "+
                    ' | '.join(f"{s['id']}:{s['text'][:65] or s['name']}" for s in pg['shapes']))
        if 'pages' in rec and Path(rec['file']).name!='case.json':
            numbered=[]
            for j in range(1,rec['pages']+1):
                t=(dest/f'p{j:04}.txt').read_text('utf8')
                lines=t.splitlines()
                numbered.extend(f'{j}:{n} {s}' for n,s in enumerate(lines,1))
                key=[s.strip()[:88] for s in lines if re.match(
                    r'^\s*(fig(?:ure)?\.?\s*\d|table\s*\d|[图表]\s*\d|abstract|methods|results|limitations|discussion)',s,re.I)]
                guide.append(f"{j} ({len(lines)} lines) "+('SPARSE ' if j in rec['sparse'] else '')+
                             ' '.join(key[:3] or [t.strip().replace('\n',' ')[:78]]))
            (dest/'lines.txt').write_text('\n'.join(numbered),encoding='utf8')
    Path('index/brief.md').write_text('\n'.join(guide),encoding='utf8')
    print('Read index/brief.md, then index/NN/lines.txt, inventory.json and originals.')


def expand_book(book,work):
    plan=deepcopy(book)
    library=plan.pop('evidence',{})
    cache={}
    used={}
    def evidence(key):
        if isinstance(key,dict):
            return deepcopy(key)
        if key in used:
            return deepcopy(used[key])
        if key not in library:
            raise ValueError('unknown evidence key '+str(key))
        spec=library[key]
        if isinstance(spec,dict):
            row=dict(spec)
        else:
            src,anchor,loc=spec
            if src not in cache:
                cache[src]=texts(plan['sources'][src])
            pages=cache[src]
            m=re.fullmatch(r'(\d+):(\d+)(?:-(\d+))?',str(anchor))
            if m:
                page,first,last=int(m[1]),int(m[2]),int(m[3] or m[2])
                if not 1<=page<=len(pages):
                    raise ValueError(f'{key}: physical page out of bounds')
                lines=pages[page-1].splitlines()
                if not 1<=first<=last<=len(lines):
                    raise ValueError(f'{key}: invalid lines, inspect index/NN/lines.txt')
                quote='\n'.join(lines[first-1:last]).strip()
            else:
                quote=str(anchor)
                matches=[i for i,x in enumerate(pages,1) if norm(quote) in norm(x)]
                if len(matches)!=1:
                    raise ValueError(f'{key}: matches pages {matches[:8]}. Use page:first-last instead.')
                page=matches[0]
            if not quote:
                raise ValueError(f'{key}: empty line range, inspect the actual source')
            row=dict(src=src,page=page,loc=loc,quote=quote,anchor=anchor)
        row['key']=key
        used[key]=row
        return deepcopy(row)
    for i,pg in enumerate(plan['pages'],1):
        names=pg.pop('cite',None)
        if names is not None:
            if isinstance(names,str):
                names=names.split()
            if not names or 'refs' in pg:
                raise ValueError(f'{i}: choose cite or refs')
            pg['refs']=[evidence(k) for k in names]
        refs=pg.get('refs',[])
        if not refs:
            raise ValueError(f'{i}: cite at least one source')
        if isinstance(pg.get('from'),int):
            pg['from']=[pg['from']]
        if not pg.get('short_source'):
            pg['short_source']=' · '.join(dict.fromkeys(
                f"{r['src']} p.{r.get('page','?')}" for r in refs))
        if 'body' in pg:
            if 'blocks' in pg or 'items' in pg:
                raise ValueError(f'{i}: choose body, blocks or items')
            pg['blocks']=[pg.pop('body')]
        def ref_number(x):
            if isinstance(x,str) and names and x in names:
                return names.index(x)+1
            if type(x) is not int or not 1<=x<=len(refs):
                raise ValueError(f'{i}: add {x} to cite or set a valid local ref number')
            return x
        for j,b in enumerate(pg.get('blocks',pg.get('items',[])),1):
            if not isinstance(b,dict):
                continue
            if 'ref' in b:
                b['ref']=ref_number(b['ref'])
            if 'row_refs' in b:
                b['row_refs']=[ref_number(r) for r in b['row_refs']]
            if 'panel' in b:
                r=refs[b['ref']-1]
                if not r.get('page'):
                    raise ValueError(f'{i}: panel needs a physical PDF page')
                output=work/f'figure-{i}-{j}.png'
                clip(plan['sources'][r['src']],r['page'],','.join(map(str,b.pop('panel'))),str(output))
                b['image']=str(output)
        for c in pg.get('calc',[]):
            c['refs']=[ref_number(x) for x in c['refs']]
        for field in ('claim','notes','uncertainty','changes','seconds'):
            if not pg.get(field):
                raise ValueError(f'page {i} missing {field}')
    if set(library)-set(used):
        print('Evidence not used:',sorted(set(library)-set(used)))
    return plan


def make(bookfile,folder,engine='auto'):
    out=Path(folder).resolve()
    data=read(bookfile)
    casefile=Path(data.pop('case','/input/case.json'))
    case=read(casefile)
    if data.get('case_id',case['case_id'])!=case['case_id']:
        raise ValueError('case_id mismatch')
    data['case_id']=case['case_id']
    for k in ('audience','count','budget','template','sources','pages'):
        if not data.get(k):
            raise ValueError('book needs '+k)
    if len(data['pages'])!=data['count']:
        raise ValueError('respect requested slide count; check whether cover is included')
    total=sum(p.get('seconds',0) for p in data['pages'])
    if total>data['budget']:
        print('REDUCE timing by',total-data['budget'],'seconds before delivery')
    work=Path(bookfile).resolve().parent/(Path(bookfile).stem+'-work')
    if work==out or out in work.parents or out in Path(bookfile).resolve().parents:
        raise ValueError('work outside output')
    work.mkdir(exist_ok=True)
    template=Path(data['template']).resolve()
    if not template.is_file():
        raise FileNotFoundError(template)
    plan=expand_book(data,work)
    save(work/'input-plan.json',plan)
    try:
        build(work/'input-plan.json',out,engine)
    except RuntimeError:
        if (out/'dossier.json').exists() and read(out/'dossier.json').get('case_id')==case['case_id']:
            print('Inspect current files before reporting a partial result.')
        raise
    d=read(out/'dossier.json')
    comparison=compare(plan,out)
    d['artifact_sha256'].update({n:sha(out/n) for n in ['comparison.json','speaker.md']})
    save(out/'dossier.json',d)
    num=1
    while (work/f'check{num}').exists():
        num+=1
    draft=work/f'check{num}'
    prepare(casefile,out,draft)
    save(draft/'context.json',dict(case=str(casefile.resolve()),out=str(out),
        book=str(Path(bookfile).resolve()),book_sha256=sha(bookfile),
        dossier_sha256=sha(out/'dossier.json'),case_sha256=sha(casefile)))
    print('Comparison:',comparison['summary'])
    print('Fill',draft/'inspection.json','and',draft/'result.json')
    print('Then run: python',Path(__file__).resolve(),'close',draft)


def close(directory):
    draft=Path(directory)
    ctx=read(draft/'context.json')
    out=Path(ctx['out'])
    if any(sha(p)!=ctx[k] for p,k in [(ctx['book'],'book_sha256'),(ctx['case'],'case_sha256'),
                                     (out/'dossier.json','dossier_sha256')]):
        raise ValueError('case, book or dossier changed; repeat make and inspect')
    d=read(out/'dossier.json')
    a=read(out/'audit.json')
    rep=read(out/'comparison.json')
    sign=read(draft/'inspection.json')
    options={'@pages':d['pages'],'@sources':d['sources'],'@comparison':rep,
        '@changes':rep['migration'],'@inspection':sign['pages'],
        '@notes':[dict(page=p['page'],seconds=p['seconds'],notes=p['notes']) for p in d['pages']],
        '@artifacts':[dict(path=str(f.relative_to(out).as_posix()),sha256=sha(f))
            for f in sorted(out.rglob('*')) if f.is_file() and f.name not in ('result.json','inspection.json')],
        '@render':dict(engine=d['renderer'],count=a.get('pdf_count'),pdf_sha256=d['pdf_sha256'],
                        pptx_sha256=d['pptx_sha256'],flags=a['flags'])}
    def fill(x):
        if isinstance(x,str):
            if x in options:
                return options[x]
            if x.startswith('@') and len(x.split())==1:
                raise ValueError('unknown result shortcut '+x)
        if isinstance(x,list):
            return [fill(y) for y in x]
        if isinstance(x,dict):
            return {k:fill(v) for k,v in x.items()}
        return x
    answer=fill(read(draft/'result.json'))
    from tempfile import TemporaryDirectory
    with TemporaryDirectory(dir=draft) as tmp:
        save(Path(tmp)/'result.json',answer)
        save(Path(tmp)/'inspection.json',sign)
        commit(ctx['case'],out,tmp)


if __name__=='__main__':
    actions={'index':index,'make':make,'close':close}
    if len(sys.argv)<3 or sys.argv[1] not in actions:
        sys.exit('index INPUT | make BOOK OUTPUT [auto|lo|powerpoint|check] | close CHECK_DIR')
    actions[sys.argv[1]](*sys.argv[2:])
