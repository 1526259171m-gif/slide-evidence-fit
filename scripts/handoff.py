"""Build the compact, source-indexed handoff and collect actual human/agent observations."""
import sys
from pathlib import Path
from sources import read,save,sha
from finish import required,validate


def spans(ids):
    out=[]
    for i in sorted(set(ids)):
        if out and out[-1][1]==i-1:
            out[-1][1]=i
        else:
            out.append([i,i])
    return [str(a) if a==b else f'{a}-{b}' for a,b in out]


def dossier(plan,out,ledger,audit,review):
    catalog={}
    index=Path(plan.get('catalog','index/catalog.json'))
    if index.is_file():
        for f in read(index):
            catalog[f['sha256']]=f
    coverage={}
    for key,path in plan['sources'].items():
        digest=ledger['sha256'][path]
        f=catalog.get(digest,{})
        count=f.get('pages',f.get('slides'))
        coverage[key]=dict(path=path,sha256=digest,units=count,sparse=f.get('sparse',[]),
                           cited_on={},excluded=plan.get('excluded',{}).get(key))
    head=dict(case_id=plan['case_id'],pptx_sha256=review['pptx_sha256'],pdf_sha256=review['pdf_sha256'])
    report=dict(**head,template=plan['template'],audience=plan['audience'],
                budget_s=plan['budget'],planned_s=ledger['seconds'],renderer=audit.get('engine'),
                sources=coverage,retired=ledger.get('retired',{}),flags=review['flags'],pages=[])
    for n,(pg,meta,res) in enumerate(zip(plan['pages'],ledger['pages'],review['pages']),1):
        row=next((r for r in audit['slides'] if r['number']==n),{})
        links=[]
        for j,ref in enumerate(pg['refs'],1):
            p=ref.get('page')
            record=coverage[ref['src']]['cited_on'].setdefault(str(p or '?'),[])
            if n not in record:
                record.append(n)
            links.append(dict(id=j,source=ref['src'],page=p,loc=ref['loc'],check=ref['check'],quote=ref['quote']))
        objects=[]
        for it,obj in zip(pg['items'],meta['shapes']):
            if it.get('role')=='footer':
                continue
            refs=[it['ref']] if 'ref' in it else list(range(1,len(links)+1))
            refs+=it.get('row_refs',[])
            objects.append(dict(shape_id=obj['id'],kind=obj['kind'],label=it.get('label'),
                                refs=sorted(set(refs)),binding='explicit' if 'ref' in it else 'page scope',
                                slot=obj.get('slot'),rect_in=obj['inches']))
        report['pages'].append(dict(page=n,role=res['role'],start=meta['original'],claim=pg['claim'],
            notes=pg['notes'],seconds=pg['seconds'],sources=links,objects=objects,
            uncertainty=pg['uncertainty'],decision=pg.get('decision'),change=pg['changes'],
            template_layout=meta['layout_name'],preview=f'previews/{n:03}.png' if row.get('preview_sha256') else None,
            preview_sha256=row.get('preview_sha256'),flags=res['flags']))
    for entry in coverage.values():
        if entry['units'] is not None:
            entry['uncited_ranges']=spans(i for i in range(1,entry['units']+1) if str(i) not in entry['cited_on'])
    report['input_files_outside_map']=[f['file'] for h,f in catalog.items()
        if h not in ledger['sha256'].values() and Path(f['file']).name not in ('task.md','case.json')]
    report['catalog_status']='matched by file hash' if catalog else 'not indexed'
    report['coverage_note']='Citation map only. Uncited does not imply unread. Check original units and exclusions.'
    report['artifact_sha256']={f:sha(out/f) for f in ('plan.json','mapping.json','evidence.md','review.json','audit.json') if (out/f).exists()}
    save(out/'dossier.json',report)


def prepare(case_path,out,work):
    case,root,work=read(case_path),Path(out),Path(work)
    d=read(root/'dossier.json')
    if case['case_id']!=d['case_id']:
        raise ValueError('wrong case')
    if root.resolve()==work.resolve() or root.resolve() in work.resolve().parents:
        raise ValueError('keep drafts outside output')
    if any((work/name).exists() for name in ('inspection.json','result.json')):
        raise FileExistsError('choose a new work folder to avoid overwriting an assessment')
    draft={k:d[k] for k in ('case_id','pptx_sha256','pdf_sha256')}
    draft['pages']=[dict(page=p['page'],claim=p['claim'],preview=p['preview'],flags=p['flags'],
                         science='',render='',action='') for p in d['pages']]
    save(work/'inspection.json',draft)
    keys=list(dict.fromkeys(required(case.get('output_contract',{}))))
    current=read(root/'result.json')
    if keys:
        result={k:current.get(k) for k in keys}
    else:
        result=current
    result['case_id']=case['case_id']
    save(work/'result.json',result)
    print('Fill in',work,'using the original output_contract. Verify types, allowed fields and actual previews.')
    print('Result fields',keys,'| page count',len(d['pages']),'| uncited ranges',
          {k:f.get('uncited_ranges','not indexed') for k,f in d['sources'].items()})


def commit(case_path,out,work):
    case,root,work=read(case_path),Path(out),Path(work)
    d,sign=read(root/'dossier.json'),read(work/'inspection.json')
    result=read(work/'result.json')
    if result.get('case_id')!=case['case_id'] or d['case_id']!=case['case_id']:
        raise ValueError('wrong case')
    for k in ('case_id','pptx_sha256','pdf_sha256'):
        if sign.get(k)!=d[k]:
            raise ValueError('stale inspection, repeat review for current draft')
    if [p['page'] for p in sign['pages']]!=[p['page'] for p in d['pages']]:
        raise ValueError('page order or count changed')
    for p in sign['pages']:
        for k in ('science','render','action'):
            if not isinstance(p.get(k),str) or not p[k].strip():
                raise ValueError(f"Describe {k} on page {p['page']} or identify why it is unknown")
    errors=validate(case_path,root,proposed=(result,sign))
    if errors:
        raise ValueError('resolve structural errors before replacing results; keep partial if blocked')
    save(root/'inspection.json',sign)
    save(root/'result.json',result)
    print('Saved reviewed files. Recheck case-specific file names and substantive requirements.')


if __name__=='__main__':
    if len(sys.argv)!=5 or sys.argv[1] not in ('prepare','commit'):
        sys.exit('prepare|commit CASE_JSON OUTPUT REVIEW_WORK_DIR')
    {'prepare':prepare,'commit':commit}[sys.argv[1]](*sys.argv[2:])
