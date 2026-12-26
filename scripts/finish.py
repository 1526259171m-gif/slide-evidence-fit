"""Check actual deliverables against the case; never invent result fields or science."""
import sys
from pathlib import Path
from sources import read,sha,save

def check_schema(value,schema,path,errors):
    if not isinstance(schema,dict):
        return
    typ=schema.get('type')
    types={'string':str,'object':dict,'array':list,'boolean':bool,'integer':int,'number':(int,float)}
    if isinstance(typ,str) and typ in types:
        if not isinstance(value,types[typ]) or typ in ('number','integer') and isinstance(value,bool):
            errors.append(path+' expected '+typ)
            return
    if isinstance(schema.get('enum'),list) and value not in schema['enum']:
        errors.append(path+' not in allowed values')
    if isinstance(value,dict):
        required_keys=schema.get('required')
        for key in required_keys if isinstance(required_keys,list) else []:
            if isinstance(key,str) and key not in value:
                errors.append(path+'.'+key+' required')
        properties=schema.get('properties',{})
        for k,sub in properties.items() if isinstance(properties,dict) else []:
            if k in value:
                check_schema(value[k],sub,path+'.'+k,errors)
    if isinstance(value,list):
        if len(value)<schema.get('minItems',0) or len(value)>schema.get('maxItems',float('inf')):
            errors.append(path+' array length')
        for i,v in enumerate(value):
            check_schema(v,schema.get('items'),f'{path}[{i}]',errors)

def required(contract):
    if isinstance(contract,list):
        for v in contract:
            if isinstance(v,str):
                yield v
            elif isinstance(v,dict) and isinstance(v.get('name'),str):
                yield v['name']
            elif isinstance(v,dict) and isinstance(v.get('key'),str):
                yield v['key']
            elif isinstance(v,dict) and isinstance(v.get('field'),str):
                yield v['field']
    elif isinstance(contract,dict):
        if isinstance(contract.get('properties'),dict):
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

def validate(case_path,root,proposed=None):
    case=read(case_path)
    root=Path(root)
    result=proposed[0] if proposed else read(root/'result.json')
    missing=[]
    warnings=[]
    if not isinstance(result,dict):
        raise TypeError('result.json must be an object')
    keys=set(required(case.get('output_contract')))
    check_schema(result,case.get('output_contract'),'result',missing)
    if not keys:
        warnings.append('read original output_contract manually; could not infer its field names')
    for key in keys|{'case_id'}:
        if key not in result or result[key] is None or result[key]=='':
            missing.append('unfilled field: '+str(key))
    if 'case_id' not in case or result.get('case_id')!=case['case_id']:
        missing.append('case_id mismatch')
    if result.get('limitations')==['Draft only. Complete the original output_contract.']:
        missing.append('unchanged result stub')
    if (root/'dossier.json').is_file():
        d=read(root/'dossier.json')
        if d.get('case_id')!=case.get('case_id'):
            missing.append('dossier case mismatch')
        if (root/'mapping.json').is_file():
            mapping=read(root/'mapping.json')
            for name,h in mapping['sha256'].items():
                if not Path(name).is_file() or sha(name)!=h:
                    missing.append('source missing or changed since build: '+name)
            for file,key in [('talk.pptx','pptx_sha256'),('talk.pdf','pdf_sha256')]:
                if (root/file).is_file() and d.get(key)!=sha(root/file):
                    missing.append('dossier does not describe '+file)
        for name,h in d.get('artifact_sha256',{}).items():
            file=root/name
            if not file.is_file() or sha(file)!=h:
                missing.append('dossier outdated: '+name)
        for src in d['sources'].values():
            path=Path(src['path'])
            if not path.is_file() or sha(path)!=src['sha256']:
                missing.append('source missing or changed since build: '+str(path))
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
        if a.get('contact_sha256'):
            thumb=root/'previews'/'contact.png'
            if not thumb.is_file() or sha(thumb)!=a['contact_sha256']:
                missing.append('stale or absent contact sheet')
        if a.get('failure') or len(m['pages'])!=a.get('pdf_count') or len(m['pages'])!=len(a['slides']):
            missing.append('incomplete render or slide count mismatch')
        warnings.extend(m['issues']+a['flags'])
        for r,s in zip(m['pages'],a['slides']):
            n=s['number']
            file=root/'previews'/f'{n:03}.png'
            if not file.is_file() or sha(file)!=s.get('preview_sha256'):
                missing.append(f'preview {n} missing or stale')
            warnings.extend(f'page {n}: {v}' for v in r['issues']+s['flags'])
    if (root/'review.json').is_file():
        review=read(root/'review.json')
        if (root/'talk.pptx').exists() and review['pptx_sha256']!=sha(root/'talk.pptx'):
            missing.append('outdated review')
        if (root/'talk.pdf').exists() and review.get('pdf_sha256')!=sha(root/'talk.pdf'):
            missing.append('outdated PDF review')
        warnings+=review['flags']
        for p in review['pages']:
            warnings.extend(f"page {p['page']}: {v}" for v in p['flags'])
        if proposed is None and not (root/'inspection.json').exists():
            warnings.append('record actual page-by-page inspection in inspection.json')
        else:
            sign=proposed[1] if proposed else read(root/'inspection.json')
            if sign.get('pdf_sha256')!=review.get('pdf_sha256') or sign.get('pptx_sha256')!=review.get('pptx_sha256'):
                missing.append('inspection hashes do not match current files')
            pages=sign.get('pages',[])
            if [v.get('page') for v in pages]!=list(range(1,len(review['pages'])+1)):
                missing.append('inspection does not cover all pages in order')
            for v in pages:
                if not all(v.get(k) for k in ('science','render','action')):
                    warnings.append('incomplete inspection on page '+str(v.get('page')))
    warnings=list(dict.fromkeys(warnings))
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
