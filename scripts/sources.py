"""Index real source files. PDF page numbers and PPTX slide numbers start at one."""
import collections.abc
import hashlib
import json
import re
import shutil
import subprocess
import sys
import unicodedata
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from xml.etree import ElementTree as ET

def save(path, data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False), encoding='utf-8')

def read(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))

def sha(path):
    with open(path, 'rb') as f:
        h = hashlib.sha256()
        for block in iter(lambda: f.read(1048576), b''):
            h.update(block)
        return h.hexdigest()

def norm(s):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', s).replace('\u00ad', '')).casefold()

def layouts(deck):
    return [l for master in deck.slide_masters for l in master.slide_layouts]

def geometry(obj):
    return [getattr(obj, k) for k in ('left', 'top', 'width', 'height')]

def in_inches(box):
    return [round(v / 914400, 4) if v is not None else None for v in box]

def unpack(shapes):
    for s in shapes:
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from unpack(s.shapes)
        else:
            yield s

def content(s):
    if s.has_text_frame:
        return s.text
    if s.has_table:
        return '\n'.join('\t'.join(c.text for c in row.cells) for row in s.table.rows)
    if s.has_chart:
        chart = s.chart
        label = chart.chart_title.text_frame.text if chart.has_title and chart.chart_title.has_text_frame else ''
        try:
            cats = [str(c.label) for c in chart.plots[0].categories]
            return json.dumps([label, cats, {ser.name: list(ser.values) for ser in chart.series}], ensure_ascii=False)
        except Exception:
            return label + ' [inspect chart and embedded data manually]'
    return ''

def info(s):
    d = dict(id=s.shape_id, name=s.name, inches=in_inches(geometry(s)), text=content(s),
             shape_type=str(s.shape_type))
    if s.is_placeholder:
        d.update(idx=s.placeholder_format.idx, kind=str(s.placeholder_format.type))
    return d

def design(master):
    node = ET.fromstring(master.part.part_related_by(RT.THEME).blob)
    ns = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    colors,fonts = {},{}
    for c in node.findall(f'.//{ns}clrScheme/*'):
        if len(c):
            colors[c.tag.split('}')[-1]] = c[0].get('lastClr',c[0].get('val'))
    for role in ['majorFont','minorFont']:
        fonts[role] = {}
        for f in node.findall(f'.//{ns}{role}/*'):
            script = f.get('script',f.tag.split('}')[-1])
            if script in {'latin','ea','Hans','Hant','Jpan','Hang','cs'}:
                fonts[role][script] = f.get('typeface')
    return dict(master=str(master.part.partname),colors=colors,fonts=fonts,
                fixed=[info(s) for s in master.shapes if not s.is_placeholder])

def inventory(path, media=None):
    p = Presentation(path)
    ls = layouts(p)
    result = dict(file=str(path), sha256=sha(path), size=in_inches([p.slide_width, p.slide_height]),
                  masters=[design(m) for m in p.slide_masters], layouts=[], slides=[])
    for i, l in enumerate(ls):
        result['layouts'].append(dict(layout=i, name=l.name, master=str(l.slide_master.part.partname),
            slots=[info(s) for s in l.placeholders],
            fixed=[info(s) for s in l.shapes if not s.is_placeholder]))
    for i, slide in enumerate(p.slides, 1):
        shapes = []
        for s in unpack(slide.shapes):
            row = info(s)
            if media is not None:
                try:
                    img=getattr(s,'image',None)
                    if img is not None:
                        media.mkdir(parents=True, exist_ok=True)
                        file = media / f'slide{i}-shape{s.shape_id}.{img.ext}'
                        file.write_bytes(img.blob)
                        row['original_image'] = str(file)
                        row['crop_ltrb'] = [s.crop_left, s.crop_top, s.crop_right, s.crop_bottom]
                except (ValueError,KeyError,AttributeError,NotImplementedError) as exc:
                    row['media_error']=str(exc)
            shapes.append(row)
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        result['slides'].append(dict(slide=i, layout=ls.index(slide.slide_layout),
                                     shapes=shapes, notes=notes.text if notes is not None else ''))
    return result

def pdf_text(path):
    try:
        import fitz
        with fitz.open(str(path)) as d:
            return [page.get_text() for page in d]
    except (ImportError, AttributeError):
        pass
    if shutil.which('pdftotext'):
        text = subprocess.check_output(['pdftotext','-layout','-enc','UTF-8',str(path),'-']).decode('utf-8')
        pages = text.split('\f')
        return pages[:-1] if not pages[-1].strip() else pages
    from pypdf import PdfReader
    return [p.extract_text() or '' for p in PdfReader(str(path)).pages]

def texts(path):
    ext = Path(path).suffix.lower()
    if ext == '.docx':
        import zipfile
        with zipfile.ZipFile(path) as z:
            tree=ET.fromstring(z.read('word/document.xml'))
        ns='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        return ['\n'.join(''.join(t.text or '' for t in p.iter(ns+'t')) for p in tree.iter(ns+'p'))]
    if ext == '.pdf':
        return pdf_text(path)
    if ext == '.pptx':
        return ['\n'.join([*(s['text'] for s in page['shapes']), page['notes']])
                for page in inventory(path)['slides']]
    if ext in {'.csv','.txt','.tsv','.md','.json','.tex'}:
        return [Path(path).read_text(encoding='utf-8-sig')]
    return []

def verify(ref, sources, cache):
    key = ref['src']
    path = sources[key]
    if not ref['loc'].strip() or not ref['quote'].strip():
        raise ValueError('empty evidence')
    if key not in cache:
        try:
            cache[key] = texts(path)
        except Exception as e:
            cache[key] = str(e)
    pages = cache[key]
    if isinstance(pages, str):
        return 'extraction failed: ' + pages
    if not pages or ref.get('visual'):
        if pages and not 1 <= ref.get('page', 1) <= len(pages):
            return 'invalid page'
        return 'requires visual verification'
    if 'page' not in ref and len(pages)>1:
        return 'page not established'
    n = ref.get('page', 1)
    if not isinstance(n,int) or not 1 <= n <= len(pages):
        return 'invalid page'
    ref['page'] = n
    return 'located' if norm(ref['quote']) in norm(pages[n-1]) else 'quote not found on page'

if __name__ == '__main__':
    file, out = map(Path, sys.argv[1:3])
    out.mkdir(parents=True, exist_ok=True)
    if file.suffix.lower() == '.pptx':
        data = inventory(file, out / 'media')
        save(out / 'inventory.json', data)
        print(len(data['layouts']), 'layouts,', len(data['slides']), 'slides')
    else:
        pages = texts(file)
        if not pages:
            raise ValueError('No supported text layer. Inspect original visually or use format-specific parser.')
        for n, text in enumerate(pages, 1):
            (out / f'p{n:04}.txt').write_text(text, encoding='utf-8')
        print(len(pages), 'pages. Sparse pages, check OCR:', [n for n,t in enumerate(pages,1) if len(t.strip())<40])
