"""Choose real template slots by function and geometry. No assumed indices or aspect ratio."""
from itertools import permutations
from pathlib import Path
from pptx import Presentation
from sources import geometry, in_inches, layouts

TITLE={'TITLE','CENTER_TITLE'}
BODY={'OBJECT','BODY','SUBTITLE','PICTURE','TABLE','CHART'}
def role(ph):
    return str(ph.placeholder_format.type).split(' ')[0]
def slot(ph):
    return ph.placeholder_format.idx
def usable(ph):
    b=geometry(ph)
    return None not in b and min(b[2:])>0
def name(it):
    return next(k for k in ('image','chart','table','text','old') if k in it)
def match(kind,typ):
    wanted={'text':'BODY','image':'PICTURE','chart':'CHART','table':'TABLE','old':'BODY'}[kind]
    if typ==wanted:
        return 8
    if typ=='OBJECT':
        return 6
    if typ=='SUBTITLE' and kind=='text':
        return 5
    return -100
def intersect(a,b):
    x,y,w,h=a
    i,j,k,l=b
    return max(0,min(x+w,i+k)-max(x,i))*max(0,min(y+h,j+l)-max(y,j))
def positions(boxes):
    return [in_inches(geometry(ph)) for ph in boxes]

def choose(p,pg,items):
    ls=layouts(p)
    cover=pg.get('role')=='cover'
    divider=pg.get('role') in ('section','divider')
    kinds=list(map(name,items))
    aspects={}
    for k,kind in enumerate(kinds):
        if kind=='image':
            from PIL import Image
            with Image.open(items[k]['image']) as src:
                aspects[k]=src.height/src.width if src.getexif().get(274) in (5,6,7,8) else src.width/src.height
    options=[]
    for i,l in enumerate(ls):
        if 'layout' in pg and i!=pg['layout']:
            continue
        if pg.get('master') and pg['master']!=str(l.slide_master.part.partname):
            continue
        slots=[ph for ph in l.placeholders if usable(ph)]
        titles=[ph for ph in slots if role(ph) in TITLE]
        t=titles[0] if titles else None
        bodies=[ph for ph in slots if role(ph) in BODY][:10]
        # Fallback for a mandated one-slot layout with several visual blocks.
        if 0<len(bodies)<len(items):
            # Preserve any mandated multi-slot layout. Prefer a single large area over small ones.
            flexible=[s for s in bodies if role(s) in {'OBJECT','BODY'}]
            if flexible:
                big=max(flexible,key=lambda s:s.width*s.height)
                options.append((-12+(6 if t is not None else 0)+big.width*big.height/(p.slide_width*p.slide_height),
                                i,t,[big],True))
        if not bodies and items:
            options.append((-50+(6 if t is not None else 0),i,t,[],True))
        for selected in permutations(bodies,len(items)):
            score=15 if t is not None else -15
            is_section=l._element.get('type')=='secHead'
            if is_section:
                score+=24 if divider else -24
            if not pg.get('vertical') and any(
                    ph._element.xpath('.//p:ph[@orient="vert"]|.//a:bodyPr[@vert and @vert!="horz"]')
                    for ph in list(selected)+titles):
                score-=36
            if t is not None:
                score+=12 if (role(t)=='CENTER_TITLE')==cover else -12
                if t.width < .66*p.slide_width and not cover:
                    score-=8
                if not cover and not divider and t.top>.28*p.slide_height:
                    score-=15
                if not cover and not divider and any(s.top+s.height/2<t.top+t.height/2 for s in selected):
                    score-=16
            if cover and any(role(ph)=='SUBTITLE' for ph in selected):
                score+=12
            if not cover and any(role(ph)=='SUBTITLE' for ph in selected):
                score-=18
            score-=3*(len(bodies)-len(items))
            rects=positions(selected)
            for k,(kind,ph) in enumerate(zip(kinds,selected)):
                score+=match(kind,role(ph))
                x,y,w,h=rects[k]
                score+=min(5,w*h/6)
                # Prefer a wide figure slot when a tall one would waste most of the area.
                if kind=='image' and items[k].get('image'):
                    aspect=aspects[k]
                    score+=7*min(aspect*h/w,w/(aspect*h))
                if kind=='table':
                    nr,nc=len(items[k]['table']),len(items[k]['table'][0])
                    floor=items[k].get('min_pt',items[k].get('pt',16))
                    score-=8*max(0,nr*1.25*floor/(72*h)-1)
                    score-=4*max(0,nc*3*floor/(72*w)-1)
                if kind=='text' and not (cover or divider):
                    import math
                    point=items[k].get('min_pt',items[k].get('pt',20))
                    rows=sum(max(1,math.ceil(sum(1 if ord(ch)>255 else .55 for ch in line)*point/(72*w)))
                             for line in items[k]['text'].splitlines())
                    score-=10*max(0,(rows*(point*1.22+items[k].get('space_after',0)))/(72*h)-1)
                if x<0 or y<0 or (x+w)>p.slide_width/914400+.01 or (y+h)>p.slide_height/914400+.01:
                    score-=50
                if k and x+.03<rects[k-1][0]:
                    score-=4
                if t is not None and intersect(rects[k],positions([t])[0])>.01:
                    score-=12
                for earlier in rects[:k]:
                    if intersect(earlier,rects[k])>.01:
                        score-=30
            options.append((score,i,t,list(selected),False))
    if not options:
        raise ValueError('No usable template layout. Provide an explicit layout and items with rect/reason.')
    options.sort(key=lambda v:-v[0])
    score,i,t,selected,split=options[0]
    if score<-55:
        raise ValueError('Incompatible slot for content. Choose a different layout or explicit items.')
    pg['layout']=i
    pg['selection']={'reason':'cover' if cover else 'content','kinds':kinds,
        'used_layout':ls[i].name,'alternatives':list(dict.fromkeys(x[1] for x in options if x[1]!=i))[:2],
        'split':split,'native_title':t is not None}
    return t,selected,split

def expand(plan):
    p=Presentation(plan['template'])
    samples=list(p.slides)
    W,H=in_inches([p.slide_width,p.slide_height])
    style=plan.get('style',{})
    for n,pg in enumerate(plan['pages'],1):
        if pg.get('sample'):
            sample_page=pg['sample']['page']
            if not 1<=sample_page<=len(samples):
                raise ValueError(f'slide {n}: template sample page out of range')
            pg.setdefault('layout',layouts(p).index(samples[sample_page-1].slide_layout))
        if 'items' in pg:
            if not pg.get('footer',True) or not plan.get('auto_footer') or plan.get('footer') or any(
                    x.get('role')=='footer' for x in pg['items']):
                continue
            r=pg['refs'][0]
            pg.setdefault('short_source',f"{r['src']} · {r['loc']}")
            add_footer(plan,pg,n,p,W,H,style)
            continue
        items=[]
        for block in pg.get('blocks',[]):
            item={'text':block} if isinstance(block,str) else dict(block)
            if name(item) in ('text','old'):
                item={**style.get('body',{}),**item}
            if 'table' in item:
                item={**style.get('table',{}),**item}
            if 'chart' in item:
                item={**style.get('chart',{}),**item}
            items.append(item)
        if len(items)>3:
            raise ValueError(f'slide {n}: use explicit items for more than three blocks')
        t,selected,split=choose(p,pg,items)
        title={**style.get('title',{}),**pg.get('title_style',{}),'text':pg.get('title',pg['claim'])}
        if t is not None:
            title['idx']=slot(t)
        else:
            title.update(rect=[.05*W,.035*H,.90*W,.14*H],reason='layout lacks title slot')
            title.setdefault('pt',30)
        if split:
            y0=.20*H if t is None else max(.20*H,(t.top+t.height)/914400+.1)
            x,y,w,h=positions(selected)[0] if selected else [.05*W,y0,.90*W,.91*H-y0]
            gap=.02*w
            widths=pg.get('weights',[1]*len(items))
            if len(widths)!=len(items) or min(widths)<=0:
                raise ValueError('positive weight for each block')
            for item,weight in zip(items,widths):
                width=(w-gap*(len(items)-1))*weight/sum(widths)
                item.update(rect=[x,y,width,h],reason='split template region; no matching multi-slot layout')
                if name(item) in ('text','old'):
                    item.setdefault('pt',20)
                x+=width+gap
        else:
            for ph,item in zip(selected,items):
                item['idx']=slot(ph)
        pg['items']=[title]+items
        pg.pop('blocks',None)
        if not pg.get('short_source') and pg.get('refs'):
            r=pg['refs'][0]
            pg['short_source']=f"{r['src']} · {r['loc']}"
        if not pg.get('footer',True) or not plan.get('auto_footer') or plan.get('footer'):
            continue
        add_footer(plan,pg,n,p,W,H,style)
    return plan

def add_footer(plan,pg,n,p,W,H,style):
        # Preserve the layout's baseline when its footer and number slots exist.
        l=layouts(p)[pg['layout']]
        slots=[s for s in l.placeholders if usable(s) and role(s) in {'FOOTER','SLIDE_NUMBER','DATE'}]
        slots=[s for s in slots if s.top/914400>.80*H]
        if slots:
            x=min(s.left for s in slots)/914400
            end=max(s.left+s.width for s in slots)/914400
            y=min(s.top for s in slots)/914400
            h=min(H-y,max(s.height for s in slots)/914400)
        else:
            x,end,y,h=.05*W,.95*W,.926*H,.064*H
        foot={'text':pg['short_source']+f"     {n}/{len(plan['pages'])}",'rect':[x,y,end-x,h],
              'reason':'source and folio at template baseline','pt':14,'role':'footer',**style.get('footer',{})}
        pg['items'].append(foot)
