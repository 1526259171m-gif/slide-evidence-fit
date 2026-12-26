"""Compile a reviewed plan into an editable PPTX and evidence ledger."""
import collections.abc
from copy import deepcopy
import math
import platform
import sys
import time
import unicodedata
from io import BytesIO
from pathlib import Path

from PIL import Image, ImageOps
import pptx
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE,XL_LEGEND_POSITION
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Inches, Pt
from pptx.oxml.ns import qn
from sources import geometry, in_inches, inventory, layouts, read, save, sha, verify
from sample_marks import apply_sample

def fit(text, size, floor, w, h, frame):
    width = max(1, (w-frame.margin_left-frame.margin_right)/12700)
    height = (h-frame.margin_top-frame.margin_bottom)/12700
    def units(ch):
        if unicodedata.east_asian_width(ch) in ('W','F'):
            return 1.02
        if ch in 'ilftj .,|':
            return .32
        return .71 if ch.isupper() else .56
    trial = size
    while True:
        rows = sum(max(1, math.ceil(sum(map(units,line))*trial/width)) for line in text.split('\n'))
        if rows*trial*1.22 <= height or trial <= floor:
            return trial, rows*trial*1.22 > height
        trial = max(trial-1, floor)

def write(frame, text, item, box, issues):
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    size = item.get('pt')
    if size:
        size, risk = fit(text, size, min(size,item.get('min_pt',size)), *box[2:], frame)
        if risk:
            issues.append('check overflow at floor: '+text[:48])
    for i,line in enumerate(text.split('\n')):
        p = frame.add_paragraph() if i else frame.paragraphs[0]
        p.text = line
        p.level = item.get('level',0)
        if size:
            p.font.size = Pt(size)
        if 'font' in item:
            p.font.name = item['font']
            pr = p._p.get_or_add_pPr().get_or_add_defRPr()
            from pptx.oxml.xmlchemy import OxmlElement
            ea = OxmlElement('a:ea')
            ea.set('typeface',item.get('ea',item['font']))
            pr.append(ea)
        if 'bold' in item:
            p.font.bold = item['bold']
        if 'color' in item:
            p.font.color.theme_color=getattr(MSO_THEME_COLOR,item['color'])
        if 'align' in item:
            p.alignment=getattr(PP_ALIGN,item['align'])
        if 'space_after' in item:
            p.space_after = Pt(item['space_after'])
    return size

def add_image(slide, ph, box, item, issues):
    x,y,w,h = box
    with Image.open(item['image']) as original:
        img = ImageOps.exif_transpose(original)
        if img.mode not in ('RGB','RGBA','L'):
            img = img.convert('RGBA')
        a,b = img.size
        data = BytesIO()
        img.save(data,format='PNG')
        data.seek(0)
    k = min(w/a,h/b)
    width,height = round(a*k),round(b*k)
    if 914400/k < 120:
        issues.append('low resolution: '+item['label'])
    if ph is not None and hasattr(ph,'insert_picture'):
        pic = ph.insert_picture(data)
        pic.crop_left = pic.crop_right = pic.crop_top = pic.crop_bottom = 0.0
    else:
        pic = slide.shapes.add_picture(data, x,y,width,height)
    pic.width, pic.height = width,height
    pic.left, pic.top = x+(w-width)//2, y+(h-height)//2
    pic._element.nvPicPr.cNvPr.set('descr', item['label'])
    return pic

def bind_content_slot(ph, obj):
    """Attach the original generic content slot to its populated picture or graphic frame."""
    if ph is None or obj.is_placeholder or ph.placeholder_format.type != PP_PLACEHOLDER.OBJECT:
        return
    original=ph._element
    marker=original.xpath('./p:nvSpPr/p:nvPr/p:ph')[0]
    node=obj._element
    node.xpath('./*/p:nvPr')[0].insert(0,deepcopy(marker))
    node.xpath('./*/p:cNvPr')[0].set('id',str(ph.shape_id))
    original.getparent().replace(original,node)


def place(slide, item, issues):
    if 'target' in item:
        obj=next((s for s in slide.shapes if s.shape_id==item['target']),None)
        if obj is None:
            raise ValueError(f"missing target shape {item['target']}")
        if 'before' in item and (not obj.has_text_frame or obj.text!=item['before']):
            raise ValueError('original text guard failed: '+obj.name)
        box=geometry(obj)
        if 'rect' in item:
            obj.left,obj.top,obj.width,obj.height=map(Inches,item['rect'])
            box=geometry(obj)
        size=None
        if 'text' in item and obj.has_text_frame:
            kind='text'
            if item.get('keep_runs'):
                pars=obj.text_frame.paragraphs
                lines=item['text'].split('\n')
                if len(pars)!=len(lines) or any(len(p.runs)!=1 for p in pars):
                    raise ValueError('keep_runs needs one run per paragraph and same paragraph count')
                for p,v in zip(pars,lines):
                    p.runs[0].text=v
            else:
                size=write(obj.text_frame,item['text'],item,box,issues)
        elif 'table' in item and obj.has_table:
            kind='table'
            if len(item['table'])!=len(obj.table.rows) or any(len(r)!=len(obj.table.columns) for r in item['table']):
                raise ValueError('native table size mismatch')
            for i,row in enumerate(item['table']):
                for j,v in enumerate(row):
                    cell=obj.table.cell(i,j)
                    if cell.text!=str(v):
                        cell.text=str(v)
        elif 'chart' in item and obj.has_chart:
            kind='chart'
            spec=item['chart']
            data=CategoryChartData()
            data.categories=spec['categories']
            for k,values in spec['series'].items():
                if len(values)!=len(spec['categories']):
                    raise ValueError('series length mismatch')
                data.add_series(k,values,spec.get('format','General'))
            obj.chart.replace_data(data)
        else:
            raise ValueError('target must match an existing text, table or category chart')
        return dict(id=obj.shape_id,kind=kind,name=obj.name,native_slot=obj.is_placeholder,
                    slot=obj.placeholder_format.idx if obj.is_placeholder else None,
                    inches=in_inches(box),pt=size,container=in_inches(box),edited_in_place=True)
    ph = None
    if 'idx' in item:
        try:
            ph = slide.placeholders[item['idx']]
        except KeyError:
            issues.append('missing placeholder '+str(item['idx']))
    if ph is not None and None not in geometry(ph):
        box = geometry(ph)
    else:
        if not item.get('reason') or 'rect' not in item:
            raise ValueError(f'Need fallback rect in inches and reason for {item}')
        box = list(map(Inches,item['rect']))
        ph = None
    x,y,w,h = box
    if min(w,h)<=0:
        raise ValueError('nonpositive area')
    size = None
    types = [k for k in ('text','image','table','chart') if k in item]
    if len(types)!=1:
        raise ValueError('one content type per item')
    kind = types[0]
    if kind == 'text':
        if ph is not None and ph.has_text_frame and not hasattr(ph, 'insert_picture'):
            obj = ph
        else:
            obj = slide.shapes.add_textbox(*box)
            if ph is not None:
                issues.append('text overlay on incompatible slot')
        size = write(obj.text_frame, item['text'], item, box, issues)
    elif kind == 'image':
        obj = add_image(slide, ph, box, item, issues)
    elif kind == 'table':
        rows = item['table']
        nr,nc = len(rows),len(rows[0])
        if not all(len(row)==nc for row in rows):
            raise ValueError('unequal table row lengths')
        if ph is not None and hasattr(ph,'insert_table'):
            obj = ph.insert_table(nr,nc)
        else:
            obj = slide.shapes.add_table(nr,nc,*box)
        if item.get('widths'):
            widths=item['widths']
            if len(widths)!=nc or min(widths)<=0:
                raise ValueError('one positive width weight per column')
            for col,weight in zip(obj.table.columns,widths):
                col.width=round(w*weight/sum(widths))
        for i,row in enumerate(rows):
            obj.table.rows[i].height = int(h/nr)
            for j,val in enumerate(row):
                cell = obj.table.cell(i,j)
                cell.vertical_anchor=MSO_ANCHOR.MIDDLE
                write(cell.text_frame,str(val),item,[0,0,obj.table.columns[j].width,int(h/nr)],issues)
    else:
        spec = item['chart']
        data = CategoryChartData()
        data.categories = spec['categories']
        for key,values in spec['series'].items():
            if len(values)!=len(spec['categories']):
                raise ValueError('series length mismatch')
            data.add_series(key, values, spec.get('format','General'))
        typ = getattr(XL_CHART_TYPE,spec.get('type','COLUMN_CLUSTERED'))
        if ph is not None and hasattr(ph,'insert_chart'):
            obj = ph.insert_chart(typ,data)
        else:
            obj = slide.shapes.add_chart(typ,*box,data)
        chart = obj.chart
        chart.has_legend = len(spec['series'])>1
        if chart.has_legend:
            chart.legend.position=getattr(XL_LEGEND_POSITION,spec.get('legend','BOTTOM'))
            chart.legend.include_in_layout=False
        axis=bool(chart.plots[0]._element.findall(qn('c:axId')))
        if not axis and (spec.get('unit') or 'minimum' in spec):
            issues.append('no value axis; state chart unit in visible caption: '+item['label'])
        if spec.get('unit') and axis:
            chart.value_axis.has_title = True
            chart.value_axis.axis_title.text_frame.text = spec['unit']
        if 'minimum' in spec and axis:
            chart.value_axis.minimum_scale = spec['minimum']
        if 'pt' in item:
            size=item['pt']
            chart.font.size=Pt(size)
            if chart.has_legend:
                chart.legend.font.size=Pt(size)
            if axis:
                for ax in (chart.value_axis,chart.category_axis):
                    ax.tick_labels.font.size=Pt(size)
                if spec.get('unit'):
                    chart.value_axis.axis_title.text_frame.paragraphs[0].font.size=Pt(size)
        if 'show_title' in spec:
            chart.has_title=bool(spec['show_title'])
            if chart.has_title:
                chart.chart_title.text_frame.text=spec.get('title',item['label'])
    if kind!='text':
        bind_content_slot(ph, obj)
        obj.name = item['label']
    return dict(id=obj.shape_id,kind=kind,name=obj.name,slot=item.get('idx'),native_slot=obj.is_placeholder,
                inches=in_inches(geometry(obj)),pt=size,container=in_inches(box))

def compile_plan(path, out):
    started = time.monotonic()
    plan = read(path)
    out = Path(out)
    out.mkdir(exist_ok=True,parents=True)
    native=plan.get('native_edit',False)
    p = Presentation(plan['start'] if native else plan['template'])
    ls = layouts(p)
    pages = plan['pages']
    if not pages or len(pages)!=plan.get('count',len(pages)):
        raise ValueError('check slide count')
    sources = plan['sources']
    files = set(sources.values()) | {plan['template']}
    report = dict(case_id=plan['case_id'],audience=plan['audience'],seconds=sum(x['seconds'] for x in pages),
                  version='4.0',python=platform.python_version(),pptx=pptx.__version__,
                  issues=[],pages=[],status='draft; review required')
    if report['seconds']>plan['budget']:
        report['issues'].append('over time budget')
    prior = []
    if plan.get('start'):
        files.add(plan['start'])
        prior = inventory(plan['start'])['slides']
        mapped = {i for pg in pages for i in pg.get('from',[])}
        retired = {int(i) for i in plan.get('retired',{})}
        expected = set(range(1,len(prior)+1))
        if (mapped|retired)!=expected or mapped & retired or any(not str(reason).strip() for reason in plan.get('retired',{}).values()):
            raise ValueError('account for every old slide via from or retired, without conflict')
        report['retired'] = plan.get('retired',{})
    if native:
        from review import theme
        base=Presentation(plan['template'])
        def fingerprint(deck):
            return (deck.slide_width,deck.slide_height,
                    [(l.name,l.part.blob,l.slide_master.part.blob,theme(l.slide_master)) for l in layouts(deck)])
        if fingerprint(p)!=fingerprint(base):
            raise ValueError('start and target have different designs; switch to template migration')
        if len(p.slides)!=len(pages):
            raise ValueError('native_edit requires fixed page count')
    samples = list(p.slides) if not native else []
    # Drop sample slide relationships only in migration mode.
    refs = p.slides._sldIdLst
    for r in ([] if native else list(refs)):
        p.part.drop_rel(r.rId)
        refs.remove(r)
    for node in ([] if native else list(p._element)):
        if node.tag == qn('p:custShowLst'):
            p._element.remove(node)
        elif node.tag == qn('p:extLst'):
            for ext in list(node):
                if any(e.tag.endswith('}sectionLst') for e in ext.iter()):
                    node.remove(ext)
    cache = {}
    footer = plan.pop('footer',None)
    for n,pg in enumerate(pages,1):
        if not (pg['claim'].strip() and pg['notes'].strip() and pg['refs'] and pg['items']):
            raise ValueError(f'slide {n}: need a claim, notes, content and evidence')
        if not 0 <= pg['layout'] < len(ls):
            raise ValueError(f'slide {n}: use zero-based flattened layout index')
        l = ls[pg['layout']]
        s = p.slides[n-1] if native else p.slides.add_slide(l)
        rule = pg.get('sample',plan.get('samples',{}).get(str(pg['layout'])))
        if native and rule:
            raise ValueError('native_edit already retains existing artwork; remove sample rules')
        marks = apply_sample(s, samples, rule)
        if native and (pg.get('from')!=[n] or s.slide_layout!=l):
            raise ValueError(f'page {n}: native_edit preserves original order and layout')
        if not native and any('target' in it for it in pg['items']):
            raise ValueError('target IDs require native_edit')
        issues = []
        anchors = []
        for ref in pg['refs']:
            check = verify(ref,sources,cache)
            ref['check'] = check
            if check!='located':
                issues.append(ref['loc']+' / '+check)
            anchors.append(f"{ref['src']} p.{ref.get('page','?')} {ref['loc']}")
        if footer and pg.get('footer',True):
            foot = dict(footer)
            foot['role']='footer'
            foot['text'] = (foot['text'].replace('{n}',str(n)).replace('{total}',str(len(pages)))
                            .replace('{source}',pg.get('short_source',anchors[0])))
            pg['items'].append(foot)
        shapes,used = [],set()
        edited=set()
        for item in pg['items']:
            if 'target' in item:
                if item['target'] in edited:
                    raise ValueError('target edited twice')
                edited.add(item['target'])
            if 'old' in item:
                oi,sid = item['old']
                if oi not in pg.get('from',[]):
                    raise ValueError('old shape must come from a mapped slide')
                old = next(x for x in prior[oi-1]['shapes'] if x['id']==sid)
                if not old['text'].strip():
                    raise ValueError('empty source shape')
                item.setdefault('text',old['text'])
            if 'image' in item:
                files.add(item['image'])
            if 'idx' in item:
                if item['idx'] in used:
                    raise ValueError(f'slide {n}: duplicate slot')
                used.add(item['idx'])
            if ('text' not in item or 'ref' in item) and not 1<=item.get('ref',0)<=len(anchors):
                raise ValueError(f'slide {n}: link each figure to a 1-based ref')
            placed = place(s,item,issues)
            if 'ref' in item:
                placed['ref'] = item['ref']
            if item.get('row_refs'):
                placed['row_refs'] = item['row_refs']
            shapes.append(placed)
        if native:
            untouched=[x.shape_id for x in s.shapes if x.shape_id not in {v['id'] for v in shapes}]
            pg['untouched_ids']=untouched
            if set(untouched)!=set(pg.get('keep_ids',[])):
                issues.append('inspect retained shape IDs: '+str(untouched))
        note = '\n'.join([pg['notes'],f"{pg['seconds']} s | "+pg['claim'],*anchors,pg['uncertainty']])
        if s.notes_slide.notes_text_frame is None:
            issues.append('no notes body slot; see plan')
        else:
            if pg.get('preserve_notes'):
                if not prior or not pg.get('from'):
                    raise ValueError('preserve_notes needs old slide numbers in from')
                old_notes = [prior[j-1]['notes'] for j in pg['from'] if prior[j-1]['notes'].strip()]
                if old_notes:
                    note += '\n\n' + '\n\n'.join(old_notes)
            s.notes_slide.notes_text_frame.text = note
        report['pages'].append(dict(number=n, layout_name=l.name,layout_part=str(l.part.partname),
            master=str(l.slide_master.part.partname),claim=pg['claim'],evidence=pg['refs'],
            uncertainty=pg['uncertainty'],changes=pg['changes'],original=pg.get('from',[]),
            shapes=shapes,sample_marks=marks,issues=issues))
    target = out/'talk.pptx'
    if target.resolve() in [Path(f).resolve() for f in files]:
        raise ValueError('refusing to overwrite an input')
    report['sha256'] = {f:sha(f) for f in sorted(files)}
    tmp = out/'talk.tmp.pptx'
    p.save(tmp)
    back = Presentation(tmp)
    if len(back.slides)!=len(pages):
        raise ValueError('save count drift')
    for slide,r in zip(back.slides,report['pages']):
        if str(slide.slide_layout.part.partname)!=r['layout_part']:
            raise ValueError('layout relationship drift')
        if not slide.has_notes_slide or slide.notes_slide.notes_text_frame is None or r['claim'] not in slide.notes_slide.notes_text_frame.text:
            r['issues'].append('check notes after save')
    tmp.replace(target)
    report['deck_sha256'] = sha(target)
    report['build_seconds'] = round(time.monotonic()-started,3)
    save(out/'plan.json', plan)
    save(out/'mapping.json',report)
    lines = ['# '+str(plan['case_id']), '']
    for pg,r in zip(pages, report['pages']):
        lines.extend([f"## {r['number']}. {pg['claim']} ({pg['seconds']} s)",'',
                      f"{r['master']} → {r['layout_part']} / {r['layout_name']}",'',
                      pg['notes'],'',pg['uncertainty'],'',str(pg['changes']),''])
        for j,ref in enumerate(pg['refs'],1):
            lines.append(f"- [{j}] {sources[ref['src']]} · p.{ref.get('page','?')} · {ref['loc']} — {ref['quote']} ({ref['check']})")
        for it in pg['items']:
            if it.get('label'):
                lines.append(f"- {it['label']} → [{it['ref']}]")
        if pg.get('decision'):
            lines.extend(['',str(pg['decision'])])
        lines.extend(['',*r['issues'],''])
    (out/'evidence.md').write_text('\n'.join(lines),encoding='utf-8')
    print('slides',len(pages),'build flags',len(report['issues'])+sum(len(x['issues']) for x in report['pages']))
    return report

if __name__ == '__main__':
    compile_plan(sys.argv[1],Path(sys.argv[2]))
