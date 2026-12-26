"""Carry explicitly selected, static artwork from a template sample onto its own layout."""
from copy import deepcopy
import hashlib
import json

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn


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
    page, ids = rule['page'], rule['ids']
    if not isinstance(page, int) or not 1 <= page <= len(sample_slides):
        raise ValueError('Use a 1-based template sample page')
    source = sample_slides[page - 1]
    if source.slide_layout != slide.slide_layout:
        raise ValueError('Choose a sample using the destination layout')
    if not ids or len(set(ids)) != len(ids):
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
