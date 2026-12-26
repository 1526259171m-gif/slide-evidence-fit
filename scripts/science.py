"""Record precise page anchors and auditable numeric operations without executing formulas."""
import csv
from copy import deepcopy
import re
import unicodedata
from decimal import Decimal
from sources import norm, texts

NUMBER=re.compile(r'(?<![A-Za-z_0-9])([+\-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[Ee][+\-]?\d+)?)(%?)')
def values(text):
    s=unicodedata.normalize('NFKC',str(text)).replace('−','-')
    s=re.sub(r'(?<=\d),(?=\d{3}(?:[^\d]|$))','',s)
    s=re.sub(r'(\d)\s+%',r'\1%',s)
    return {(Decimal(m[1]),m[2]) for m in NUMBER.finditer(s)}

def render_value(v):
    return str(v[0])+v[1]

def resolve(plan):
    cache={}
    bank=plan.get('evidence',{})
    for n,pg in enumerate(plan['pages'],1):
        for i,entry in enumerate(pg['refs']):
            if isinstance(entry,str):
                if entry not in bank:
                    raise ValueError(f'slide {n}: unknown evidence key {entry}')
                pg['refs'][i]=deepcopy(bank[entry])
        for r in pg['refs']:
            if r.get('visual') or r.get('page') is not None:
                continue
            key=r['src']
            if key not in cache:
                try:
                    cache[key]=texts(plan['sources'][key])
                except Exception:
                    cache[key]=[]
            matches=[n for n,p in enumerate(cache[key],1) if norm(r['quote']) in norm(p)]
            if len(matches)==1:
                r['page']=matches[0]
                r['location_method']='unique text match'
            else:
                r['candidates']=matches[:20]
                r['location_method']='manual review required'

def compute(c,refs):
    op=c['op']
    a,b=map(lambda x:Decimal(str(x)),c['inputs'])
    expected=Decimal(str(c['result']))
    tol=Decimal(str(c.get('tolerance',0)))
    if tol<0:
        raise ValueError('negative tolerance')
    allowed=set()
    for i in c['refs']:
        if not 1<=i<=len(refs):
            raise ValueError('invalid reference number')
        ref=refs[i-1]
        if ref.get('check')=='located':
            allowed|={x[0] for x in values(ref['quote'])}
    actual={'difference':lambda:a-b,'ratio':lambda:a/b,'percent':lambda:a/b*100,
            'relative_percent':lambda:(a-b)/b*100,'sum':lambda:a+b,
            'product':lambda:a*b}[op]()
    ok=abs(actual-expected)<=tol and {a,b}<=allowed
    return dict(**c,computed=str(actual),operands_located={a,b}<=allowed,verified=ok)

def cell_evidence(item,refs,issues):
    """Match explicit row and column labels in a located rectangular excerpt."""
    ref=refs[item['ref']-1]
    if ref.get('check')!='located':
        return []
    lines=[line.strip() for line in ref['quote'].splitlines() if line.strip()]
    if len(lines)<2:
        return []
    sep=next((s for s in ('\t','|',',',';') if s in lines[0]),None)
    if not sep:
        return []
    rows=list(csv.reader([s.strip('|') if sep=='|' else s for s in lines],delimiter=sep))
    header=list(map(norm,rows[0]))
    if len(set(header))!=len(header) or any(len(row)!=len(header) for row in rows):
        return []
    keys=[norm(row[0]) for row in rows[1:]]
    if len(keys)!=len(set(keys)):
        return []
    if 'table' in item:
        names=item['table'][0][1:]
        body=item['table'][1:]
    else:
        chart=item['chart']
        names=list(chart['series'])
        body=[[cat]+[chart['series'][name][i] for name in names]
              for i,cat in enumerate(chart['categories'])]
    cells=[]
    for row in body:
        key=norm(str(row[0]))
        if not key or key not in keys:
            continue
        source_index=keys.index(key)+1
        for label,shown in zip(names,row[1:]):
            name=norm(str(label))
            if name not in header[1:]:
                continue
            col=header.index(name)
            actual=rows[source_index][col]
            expected=values(actual)
            if '%' in item.get('chart',{}).get('format',''):
                expected={(x/100,'') if unit=='%' else (x,unit) for x,unit in expected}
            displayed=values(shown)
            if not expected and not displayed:
                continue
            same=expected==displayed
            cells.append(dict(row=row[0],column=label,source_row=source_index+1,source_column=col+1,
                              expected=actual,displayed=shown,matched=same))
            if not same:
                issues.append(f"{item['label']} / {row[0]} / {label}: source {actual}, shown {shown}")
    return cells


def row_check(item, refs, issues):
    """Anchor the first table column or chart category to its own source excerpt."""
    if 'table' in item:
        rows = [(str(row[0]), row[1:]) for row in item['table'][1:]]
    else:
        chart = item['chart']
        rows = [(str(label), [series[k] for series in chart['series'].values()])
                for k, label in enumerate(chart['categories'])]
    ids = item.get('row_refs')
    if ids is not None and (len(ids)!=len(rows) or not all(
            type(i) is int and 1<=i<=len(refs) for i in ids)):
        raise ValueError(item['label']+' needs one valid 1-based row_refs index per category or data row')
    labels = [norm(label) for label,_ in rows]
    results = []
    for i,(label, data) in enumerate(rows):
        rid = ids[i] if ids is not None else item['ref']
        ref = refs[rid-1]
        numbers = [v for value in data if value is not None for v in values(value)]
        if not numbers:
            continue
        record = dict(label=label, ref=rid, row=i+1, status='unresolved')
        results.append(record)
        if ref.get('check')!='located' or not labels[i] or labels.count(labels[i])>1:
            continue
        # Compare only unambiguous rows. Never align prose or unlabeled sequences by order.
        lines = [ref['quote']] if ids is not None else re.split(r'[\n;；。]|(?<=\.)\s+',ref['quote'])
        candidates=[]
        for line in lines:
            left = line.lstrip(' \t|')
            if not norm(left).startswith(labels[i]):
                continue
            if label.isascii() and re.match(re.escape(label)+r'[a-zA-Z0-9_]',left,re.I):
                continue
            candidates.append(line)
        if len(candidates)!=1:
            continue
        line=candidates[0]
        # Omit the category itself, which can contain a year or group number.
        tail=line.lstrip(' \t|')
        if norm(tail[:len(label)])!=labels[i]:
            continue
        support=values(tail[len(label):])
        if 'chart' in item and '%' in item['chart'].get('format',''):
            support|={(a/100,'') for a,u in support if u=='%'}
        if not support:
            continue
        missing=set(numbers)-support
        record.update(source_row=line,status='mismatch' if missing else 'matched',
                      absent=sorted(map(render_value,missing)))
        if missing:
            issues.append(f"{item['label']} / {label}: wrong row or units for "+', '.join(record['absent']))
    if ids is not None and any(r['status']=='unresolved' for r in results):
        issues.append(item['label']+': row evidence unresolved; check the original labels and units')
    return results


def check_page(pg):
    issues=[]
    refs=pg['refs']
    anchors=set()
    for i,r in enumerate(refs,1):
        if r.get('location_method')=='manual review required':
            issues.append(f'ref {i} ambiguous or missing; select actual page')
        if r.get('check')=='located':
            anchors|=values(r['quote'])
    calculations=[]
    for c in pg.get('calc',[]):
        try:
            row=compute(c,refs)
        except (KeyError,ValueError,ArithmeticError,TypeError) as e:
            row=dict(spec=c,verified=False,error=str(e))
        calculations.append(row)
        if not row['verified']:
            issues.append('check calculation: '+str(c.get('name',c.get('op'))))
        else:
            anchors.add((Decimal(str(c['result'])),c.get('suffix','')))
    shown=values(pg['claim'])
    bindings=[]
    for item in pg['items']:
        if item.get('role')=='footer':
            continue
        if 'text' in item:
            shown|=values(item['text'])
        if 'chart' in item or 'table' in item:
            series=item['chart']['series'].values() if 'chart' in item else item['table'][1:]
            observed=set()
            for row in series:
                for val in row:
                    if val is not None:
                        observed|=values(val)
            shown|=observed
            rows=row_check(item,refs,issues)
            cells=cell_evidence(item,refs,issues)
            bindings.append(dict(label=item['label'],rows=rows,cells=cells))
            supported=set()
            for rid in [item['ref'],*item.get('row_refs',[])]:
                ref=refs[rid-1]
                if ref.get('check')=='located':
                    supported |= values(ref['quote'])
            if 'chart' in item and '%' in item['chart'].get('format',''):
                supported|={(a/100,'') for a,u in supported if u=='%'}
                anchors|=supported
            gap=observed-supported
            if gap:
                issues.append(item['label']+' data absent from linked quote: '+', '.join(sorted(map(render_value,gap))))
    difference=sorted(map(render_value,shown-anchors))
    if difference:
        issues.append('numbers needing explanation: '+', '.join(difference))
    note_gaps=sorted(map(render_value,values(pg.get('notes',''))-anchors))
    if note_gaps:
        issues.append('speaker notes numbers needing evidence: '+', '.join(note_gaps))
    return dict(calculations=calculations,bindings=bindings,note_gaps=note_gaps,
                visible_numbers=sorted(map(render_value,shown)),
                unanchored=difference,flags=issues)
