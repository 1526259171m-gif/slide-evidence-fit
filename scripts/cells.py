"""Bind editable grid values to actual row AND column labels, without inferring units."""
import csv
import io
from pathlib import Path
from sources import norm


def matrix(item, ref, sources):
    path = Path(sources[ref['src']])
    ext = path.suffix.lower()
    if ref.get('check') != 'located':
        return None
    # For CSV/TSV use the file itself. Whitespace normalization can erase cell boundaries.
    if ext in ('.csv', '.tsv'):
        text = path.read_text(encoding='utf-8-sig')
        sep = ',' if ext == '.csv' else '\t'
        offset = 0
    else:
        text = ref['quote']
        first = text.strip().splitlines()[0]
        sep = next((s for s in ('\t','|',',',';') if s in first), None)
        offset = None
        if not sep:
            return None
    rows = []
    for row in csv.reader(io.StringIO(text), delimiter=sep):
        if sep=='|' and row and not row[0].strip() and not row[-1].strip():
            row = row[1:-1]
        if row and any(v.strip() for v in row):
            rows.append(row)
    if len(rows)<2 or len(rows[0])<2 or any(len(r)!=len(rows[0]) for r in rows):
        return None
    return rows, 'file record' if offset==0 else 'quote record'


def bind(item, ref, sources, values):
    parsed = matrix(item, ref, sources)
    if parsed is None:
        return []
    rows, origin = parsed
    if 'table' in item:
        columns = item['table'][0][1:]
        body = item['table'][1:]
    else:
        ch = item['chart']
        columns = list(ch['series'])
        body = [[label]+[ch['series'][k][i] for k in columns]
                for i,label in enumerate(ch['categories'])]
    want = item.get('source_columns', columns)
    if not isinstance(want,list) or len(want)!=len(columns):
        raise ValueError('source_columns must list the source header for each value column or series')
    headers = [norm(str(x)) for x in rows[0][1:]]
    groups = [norm(r[0]) for r in rows[1:]]
    out = []
    for i,row in enumerate(body,1):
        group = norm(str(row[0]))
        for j,col in enumerate(want):
            shown = row[j+1]
            name = norm(str(col))
            cell = dict(group=row[0],field=columns[j],shown=shown,
                        target_data_rc=[i,j+1],status='unresolved',origin=origin)
            out.append(cell)
            if not group or groups.count(group)!=1 or not name or headers.count(name)!=1:
                continue
            r,c = groups.index(group)+1, headers.index(name)+1
            raw = rows[r][c].strip()
            cell.update(source_rc=[r+1,c+1],source_header=rows[0][c],source_value=raw)
            if not raw or shown is None or str(shown).strip()=='':
                continue
            match = norm(raw)==norm(str(shown))
            # Compare only scalar numbers. Keep nonnumeric cells and intervals literal.
            def scalar(s):
                import re, unicodedata
                v = unicodedata.normalize('NFKC',str(s)).strip().replace('−','-')
                if re.fullmatch(r'[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?\s*%?',v):
                    return next(iter(values(v)),None)
            original,display = scalar(raw),scalar(shown)
            if original and display:
                if 'chart' in item and '%' in item['chart'].get('format','') and original[1]=='%':
                    original = (original[0]/100,'')
                match = original==display
            cell['status'] = 'matched' if match else 'mismatch'
    return out
