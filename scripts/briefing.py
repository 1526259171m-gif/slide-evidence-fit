"""Create reusable, version-bound slide records from the saved presentation and its audits."""
from pptx import Presentation
from sources import content, in_inches, geometry, save, read


def build_briefing(out, plan, ledger, audit, review):
    slides=[]
    old_map={}
    deck=Presentation(out/'talk.pptx')
    for number,(slide,page,record,check) in enumerate(zip(
            deck.slides,plan['pages'],ledger['pages'],review['pages']),1):
        for prior in record['original']:
            old_map.setdefault(str(prior),[]).append(number)
        rendered=next((row for row in audit['slides'] if row['number']==number),{})
        objects={obj.shape_id:obj for obj in slide.shapes}
        evidence=[dict(ref,source_file=plan['sources'][ref['src']]) for ref in page['refs']]
        figures=[]
        for entry,item in zip(record['shapes'],page['items']):
            if 'ref' not in entry or entry['kind']=='text':
                continue
            figures.append(dict(shape_id=entry['id'],label=item['label'],kind=entry['kind'],
                                source=evidence[entry['ref']-1],row_refs=entry.get('row_refs',[])))
        notes=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        template=dict(master=record['master'],layout=record['layout_part'],name=record['layout_name'],
                      theme_sha256=rendered.get('theme_sha256'),
                      sample=page.get('sample',plan.get('samples',{}).get(str(page['layout']))),
                      slots=[s.get('slot') for s in record['shapes'] if s['native_slot']])
        written=[dict(shape_id=obj.shape_id,text=content(obj),bounds_in=in_inches(geometry(obj)))
                 for obj in objects.values() if obj.has_chart or obj.has_table or obj.has_text_frame and obj.text]
        title=slide.shapes.title
        slides.append(dict(page=number,role=page.get('role'),title=title.text if title is not None else page.get('title'),
                           claim=page['claim'],evidence=evidence,figures=figures,content=written,
                           notes=notes.text if notes is not None else None,speaker_script=page['notes'],
                           seconds=page['seconds'],uncertainty=page['uncertainty'],
                           old_pages=check['old'],changes=page['changes'],decision=page.get('decision'),
                           template=template,preview=f'previews/{number:03}.png' if rendered.get('preview_sha256') else None,
                           checks=check['flags'],calculations=check['numerics']['calculations']))
    result=dict(case_id=plan['case_id'],audience=plan['audience'],duration_seconds=ledger['seconds'],
                sources=plan['sources'],used_on=review['sources'],excluded=review['excluded'],
                slides=slides,old_to_new=old_map,retired=ledger.get('retired',{}),
                issues=review['flags'],pptx_sha256=review['pptx_sha256'],pdf_sha256=review['pdf_sha256'],
                artifacts=dict(pptx='talk.pptx',pdf='talk.pdf' if review['pdf_sha256'] else None,
                               sources='evidence.md',mapping='mapping.json',render='audit.json'))
    save(out/'briefing.json',result)
    return result


def write_answers(out,plan,answers,briefing):
    """Use only explicitly selected fields. No inference of an unseen output contract."""
    destination=out/'result.json'
    fields=plan.get('bind',{})
    if answers is None and not fields and destination.exists():
        previous=read(destination)
        if previous.get('draft_source')!='briefing.json':
            print('Existing result.json preserved. Reconcile its contents with briefing.json.')
            return
    if answers is None:
        answers=dict(status='partial',draft_source='briefing.json',
                     limitations=['Draft pending review of sources, rendering and the original output contract.'])
        if not fields:
            fields={name:name for name in ('slides','artifacts','sources','old_to_new')}
    for key,field in fields.items():
        if field not in briefing or key in answers or key=='case_id':
            raise ValueError(f'Invalid or conflicting result binding: {key} -> {field}')
        answers[key]=briefing[field]
    answers['case_id']=plan['case_id']
    save(destination,answers)
