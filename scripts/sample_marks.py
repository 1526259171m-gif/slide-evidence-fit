"""Carry explicitly selected, static artwork from a template sample onto its own layout."""
from copy import deepcopy
import hashlib
import json

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from sources import geometry


REL_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def shape_by_id(slide, shape_id):
    for shape in slide.shapes:
        if shape.shape_id == shape_id:
            return shape
    raise ValueError(f'No top-level shape {shape_id} on {slide.part.partname}')


def pictures(node, slide):
    for element in node.iter():
        for attr, rid in list(element.attrib.items()):
            if attr.startswith(REL_NS):
                rel = slide.part.rels[rid]
                if rel.is_external or rel.reltype != RT.IMAGE:
                    raise ValueError('Template mark has a link or non-image dependency')
                yield element, attr, rel.target_part


def signature(shape, slide):
    node = deepcopy(shape._element)
    node.xpath('.//p:cNvPr')[0].set('id', 'local')
    for el, attr, part in pictures(node, slide):
        el.set(attr, hashlib.sha256(part.blob).hexdigest())
    # Expanded XML names make this independent of namespace prefix or attribute order.
    def describe(element):
        return [element.tag, sorted(element.attrib.items()), element.text or '',
                [describe(child) for child in element]]
    raw = json.dumps(describe(node), ensure_ascii=False).encode('utf-8')
    return hashlib.sha256(raw).hexdigest()


def apply_sample(slide, sample_slides, rule):
    if not rule:
        return []
    page, ids = rule['page'], rule.get('ids', [])
    if not isinstance(page, int) or not 1 <= page <= len(sample_slides):
        raise ValueError('Use a 1-based template sample page')
    source = sample_slides[page - 1]
    if source.slide_layout != slide.slide_layout:
        raise ValueError('Choose a sample using the destination layout')
    if len(set(ids)) != len(ids):
        raise ValueError('List distinct sample shape IDs')
    for sid in ids:
        shape_by_id(source, sid)
    # Source stacking order, behind authored content and above the master.
    tree = slide.shapes._spTree
    position = list(tree).index(tree.grpSpPr) + 1
    marks = []
    for shape in source.shapes:
        if shape.shape_id not in ids:
            continue
        if shape.is_placeholder or shape._element.tag not in (qn('p:pic'), qn('p:sp')):
            raise ValueError('Select a static, top-level picture, textbox or AutoShape')
        node = deepcopy(shape._element)
        if any(el.tag in (qn('a:hlinkClick'), qn('a:hlinkMouseOver'), qn('a:fld')) for el in node.iter()):
            raise ValueError('Dynamic fields and interactive marks require manual migration')
        expected = signature(shape, source)
        new_id = slide.shapes._next_shape_id
        node.xpath('.//p:cNvPr')[0].set('id', str(new_id))
        for element, attr, part in pictures(node, source):
            element.set(attr, slide.part.relate_to(part, RT.IMAGE))
        tree.insert(position, node)
        position += 1
        marks.append(dict(sample_page=page, source_id=shape.shape_id, id=new_id,
                          name=shape.name, signature=expected))
    return marks


def sample_frames(slide, samples, rule):
    """Reuse sample-level overrides on real slots. Never import example text or links."""
    if not rule or not rule.get('use_frames', True):
        return {}
    sample = samples[rule['page']-1]
    source = {s.placeholder_format.idx:s for s in sample.placeholders}
    refs = {}
    for placeholder in slide.placeholders:
        idx=placeholder.placeholder_format.idx
        shape=source.get(idx)
        if shape is None or None in geometry(shape) or min(shape.width,shape.height)<=0:
            continue
        if shape._element.tag!=qn('p:sp'):
            continue
        if geometry(placeholder)!=geometry(shape):
            placeholder.left,placeholder.top,placeholder.width,placeholder.height=geometry(shape)
        if not shape.has_text_frame or not placeholder.has_text_frame:
            continue
        for tag in ('a:bodyPr','a:lstStyle'):
            old = placeholder._element.xpath('./p:txBody/'+tag)
            example = shape._element.xpath('./p:txBody/'+tag)
            if old and example and safe_style(example[0]):
                old[0].getparent().replace(old[0],deepcopy(example[0]))
        refs[idx]=shape
    return refs


def safe_style(node):
    return not any(attr.startswith(REL_NS) for sub in node.iter() for attr in sub.attrib)


def match_text_style(target, exemplar, item):
    """Preserve a representative run per paragraph and explicit plan overrides."""
    base=exemplar.text_frame.paragraphs
    for i,paragraph in enumerate(target.text_frame.paragraphs):
        source=base[min(i,len(base)-1)]
        source_props=source._p.find(qn('a:pPr'))
        props=paragraph._p.get_or_add_pPr()
        if source_props is not None and safe_style(source_props):
            for key,val in source_props.attrib.items():
                if (key=='algn' and 'align' in item) or (key=='lvl' and 'level' in item):
                    continue
                props.set(key,val)
            for child in source_props:
                if props.find(child.tag) is not None:
                    continue
                pos=props.find(qn('a:defRPr'))
                props.insert(props.index(pos) if pos is not None else len(props),deepcopy(child))
        if not source.runs:
            continue
        original=source.runs[0]._r.find(qn('a:rPr'))
        if original is None or not safe_style(original):
            continue
        for run in paragraph.runs:
            style=deepcopy(original)
            for override,attr in [('pt','sz'),('bold','b')]:
                if override in item:
                    style.attrib.pop(attr,None)
            for node in list(style):
                tag=node.tag.split('}')[-1]
                if (tag.startswith('hlink') or ('font' in item and tag in ('latin','ea','cs'))
                        or ('color' in item and tag.endswith('Fill'))):
                    style.remove(node)
            old=run._r.get_or_add_rPr()
            old.getparent().replace(old,style)
    return any(len(p.runs)>1 for p in base)
