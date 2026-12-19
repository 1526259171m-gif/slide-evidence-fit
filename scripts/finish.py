"""Check actual deliverables against the case; never invent result fields or science."""
import sys
from pathlib import Path
from sources import read,sha

def required(contract):
    if isinstance(contract,list):
        for v in contract:
            if isinstance(v,str):
                yield v
            elif isinstance(v,dict) and isinstance(v.get('name'),str):
                yield v['name']
    elif isinstance(contract,dict):
        if 'properties' in contract:
            yield from contract['properties']
        elif any(k in contract for k in ('fields','required_fields','required')):
            for k in ('fields','required_fields','required'):
                value=contract.get(k)
                if isinstance(value,dict):
                    yield from value
                elif isinstance(value,list):
                    yield from required(value)
        else:
            yield from contract

def validate(case_path,root):
    case=read(case_path)
    root=Path(root)
    result=read(root/'result.json')
    missing=[]
    warnings=[]
    if not isinstance(result,dict):
        raise TypeError('result.json must be an object')
    keys=set(required(case.get('output_contract')))
    if not keys:
        warnings.append('read original output_contract manually; could not infer its field names')
    for key in keys|{'case_id'}:
        if key not in result or result[key] is None or result[key]=='':
            missing.append('unfilled field: '+str(key))
    if 'case_id' not in case or result.get('case_id')!=case['case_id']:
        missing.append('case_id mismatch')
    for name in ['talk.pptx','talk.pdf','mapping.json','audit.json','plan.json','evidence.md']:
        if not (root/name).is_file():
            missing.append('absent: '+name)
    if (root/'mapping.json').is_file() and (root/'audit.json').is_file():
        m=read(root/'mapping.json')
        a=read(root/'audit.json')
        if m['case_id']!=case.get('case_id'):
            missing.append('mapping case mismatch')
        for f,key in [('talk.pptx','deck_sha256'),('talk.pdf','pdf_sha256')]:
            if (root/f).is_file() and sha(root/f)!=a.get(key):
                missing.append('stale export or audit: '+f)
        if m['deck_sha256']!=a['deck_sha256']:
            missing.append('stale page map')
        if a.get('failure') or len(m['pages'])!=a.get('pdf_count') or len(m['pages'])!=len(a['slides']):
            missing.append('incomplete render or slide count mismatch')
        warnings.extend(m['issues']+a['flags'])
        for r,s in zip(m['pages'],a['slides']):
            n=s['number']
            file=root/'previews'/f'{n:03}.png'
            if not file.is_file() or sha(file)!=s.get('preview_sha256'):
                missing.append(f'preview {n} missing or stale')
            warnings.extend(f'page {n}: {v}' for v in r['issues']+s['flags'])
    print('Detected fields:',sorted(keys))
    for x in warnings:
        print('REVIEW',x)
    for x in missing:
        print('CHECK',x)
    print('Structural issues:',len(missing),'Review items:',len(warnings),
          'Verify science, visual quality, file names and field semantics separately.')
    return missing

if __name__=='__main__':
    sys.exit(int(bool(validate(*sys.argv[1:]))))
