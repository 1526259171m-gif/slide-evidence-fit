"""Measure old and new decks with the same template, geometry and note checks."""
import collections.abc
from hashlib import sha256
from pathlib import Path
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from sources import layouts,geometry,in_inches,read,save,sha,content
from review import theme


def art(part):
    return sorted(sha256(r.target_part.blob).hexdigest() for r in part.rels.values()
                  if r.reltype==RT.IMAGE and not r.is_external)


def design(layout):
    master=layout.slide_master
    return dict(theme=theme(master),master_xml=sha256(master.part.blob).hexdigest(),
                layout_xml=sha256(layout.part.blob).hexdigest(),layout_images=art(layout.part),
                master_images=art(master.part))


def examine(path,target):
    p=Presentation(path)
    wh=(p.slide_width,p.slide_height)
    same=wh==target['size']
    designs={}
    pages=[]
    for number,slide in enumerate(p.slides,1):
        lay=slide.slide_layout
        name=str(lay.part.partname)
        if name not in designs:
            designs[name]=design(lay)
        matched=[i for i,v in enumerate(target['layouts']) if v==designs[name]]
        native=[]
        outside=[]
        exhibits=[]
        title=slide.shapes.title
        for s in slide.shapes:
            if s.is_placeholder and lay.placeholders.get(s.placeholder_format.idx) is not None:
                if s.has_chart or s.has_table or content(s).strip() or s._element.tag.endswith('}pic'):
                    native.append(dict(id=s.shape_id,slot=s.placeholder_format.idx))
            if s.has_chart or s.has_table:
                exhibits.append(dict(id=s.shape_id,kind='chart' if s.has_chart else 'table'))
            box=geometry(s)
            if None not in box:
                x,y,w,h=box
                if min(x,y)<-1270 or x+w>wh[0]+1270 or y+h>wh[1]+1270:
                    outside.append(s.shape_id)
        notes=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        pages.append(dict(page=number,title=title.text if title is not None else None,layout=lay.name,
            layout_part=name,master=str(lay.slide_master.part.partname),same_design=same and bool(matched),
            matching_layouts=matched,bound_content=native,editable_exhibits=exhibits,outside=outside,
            note_chars=len(notes.text.strip()) if notes is not None else 0))
    return dict(file=str(path),sha256=sha(path),size_in=in_inches(wh),designs=designs,pages=pages,
        metrics=dict(pages=len(pages),target_design=sum(r['same_design'] for r in pages),
            with_notes=sum(r['note_chars']>0 for r in pages),bound_objects=sum(len(r['bound_content']) for r in pages),
            native_charts_tables=sum(len(r['editable_exhibits']) for r in pages),
            off_canvas_pages=sum(bool(r['outside']) for r in pages)))


def compare(plan,out):
    tpl=Presentation(plan['template'])
    target=dict(size=(tpl.slide_width,tpl.slide_height),layouts=list(map(design,layouts(tpl))))
    before=examine(plan['start'],target) if plan.get('start') else None
    after=examine(out/'talk.pptx',target)
    audit=read(out/'audit.json')
    d=read(out/'dossier.json')
    summary=dict(before=before['metrics'] if before else None,after=after['metrics'])
    migration=[]
    for p in (before or {}).get('pages',[]):
        mapped=[v for v in d['pages'] if p['page'] in v['start']]
        migration.append(dict(original_page=p['page'],original_title=p['title'],old_layout=p['layout'],
            targets=[dict(page=v['page'],claim=v['claim'],changes=v['change'],
                          evidence=[(r['source'],r['page'],r['loc']) for r in v['sources']]) for v in mapped],
            omitted_reason=d['retired'].get(str(p['page']))))
    report=dict(case_id=d['case_id'],summary=summary,before=before,after=after,migration=migration,
        design_test='Page dimensions plus identical layout/master XML, theme and direct image digests. Strict equality, not visual similarity.',
        template_sha256=sha(plan['template']),source_review=plan.get('source_review',{}),
        limitations='Object/notes counts describe structure only. Translated or reserialized designs can differ. Original deck is not a baseline agent.')
    save(out/'comparison.json',report)
    lines=['# '+str(d['case_id']),'',f"{d['audience']} · {d['planned_s']} / {d['budget_s']} s",'']
    if before:
        lines+=['## 旧稿去向','']
        for r in migration:
            dest=', '.join(str(v['page']) for v in r['targets']) or str(r['omitted_reason'])
            lines.append(f"- {r['original_page']} {r['original_title'] or ''} → {dest}")
    clock=0
    def mm(s):
        return f'{int(s)//60:02}:{int(s)%60:02}'
    for pg,slide in zip(d['pages'],after['pages']):
        stop=clock+pg['seconds']
        lines+=['',f"## {pg['page']} · {mm(clock)}–{mm(stop)} · {pg['claim']}",'',pg['notes'],'',
                '证据边界　'+pg['uncertainty'],'','本页改动　'+str(pg['change']),'']
        if pg.get('decision'):
            lines+=['取舍依据　'+str(pg['decision']),'']
        for r in pg['sources']:
            lines.append(f"- [{r['id']}] {r['source']} p.{r['page']} {r['loc']} · {r['check']} · {r['quote']}")
        lines+=['',f"{slide['layout']} · {slide['layout_part']} · {slide['master']}"]
        if not slide['same_design']:
            lines+=['模板结构有差异，需核查。']
        if pg['preview'] and (out/pg['preview']).is_file():
            lines+=['',f"[预览第 {pg['page']} 页]({pg['preview']})"]
        lines+=[f"- 待核　{x}" for x in pg['flags']]
        clock=stop
    (out/'speaker.md').write_text('\n'.join(lines)+'\n',encoding='utf8')
    return report
