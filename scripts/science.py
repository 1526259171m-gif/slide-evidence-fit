"""Record precise page anchors and auditable numeric operations without executing formulas."""
import re
import unicodedata
from decimal import Decimal, InvalidOperation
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
    for pg in plan['pages']:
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
            ref=refs[item['ref']-1]
            supported=values(ref['quote']) if ref.get('check')=='located' else set()
            if 'chart' in item and '%' in item['chart'].get('format',''):
                supported|={(a/100,'') for a,u in supported if u=='%'}
                anchors|=supported
            gap=observed-supported
            if gap:
                issues.append(item['label']+' data absent from linked quote: '+', '.join(sorted(map(render_value,gap))))
    difference=sorted(map(render_value,shown-anchors))
    if difference:
        issues.append('numbers needing explanation: '+', '.join(difference))
    return dict(calculations=calculations,visible_numbers=sorted(map(render_value,shown)),
                unanchored=difference,flags=issues)
