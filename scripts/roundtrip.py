"""Reproducible synthetic control. Run from an empty folder with a real renderer."""
import sys
from copy import deepcopy
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from sources import read, save
from workflow import build


def fixture():
    if any(Path('.').iterdir()):
        raise ValueError('Use a fresh empty directory')
    source = 'Group,Width (px)\nA,300\nB,600'
    Path('width.csv').write_text(source, encoding='utf8')
    template = Presentation()
    slide = template.slides.add_slide(template.slide_layouts[3])
    slide.shapes.title.text = 'Example title to discard'
    Image.new('RGB', (144, 72), '#126760').save('mark.png')
    mark = slide.shapes.add_picture('mark.png', Inches(9.2), Inches(.04), Inches(.65))
    mark.crop_left = .05
    stamp = slide.shapes.add_textbox(Inches(.4), Inches(7), Inches(6), Inches(.4))
    stamp.text = 'Calibration lab'
    template.save('target.pptx')
    page = dict(role='result',layout=3,claim='B is twice as wide as A',seconds=20,
                notes='Compare the two pixel widths. Neither value gives a physical length.',
                uncertainty='No physical scale was supplied.',changes='Keep the original units.',
                refs=[dict(src='D',loc='rows 1 to 3',quote=source)],
                blocks=[dict(table=[['Group','Width (px)'],['A',300],['B',600]],
                             label='Width table',ref=1,pt=18),
                        dict(chart=dict(categories=['A','B'],series={'Width':[300,600]},
                                        unit='px',minimum=0),label='Width plot',ref=1,source_columns=['Width (px)'],pt=15)])
    plan = dict(case_id='synthetic-row-binding',template='target.pptx',sources={'D':'width.csv'},
                samples={'3':dict(page=1,ids=[mark.shape_id,stamp.shape_id])},
                count=1,budget=20,audience='lab',pages=[page],style={'title':{'pt':30}})
    # Visible cross-reference serves both exhibits.
    page['title']='Width table and Width plot in pixels'
    bad=deepcopy(plan)
    table, chart = bad['pages'][0]['blocks']
    table['table'][1][1],table['table'][2][1] = 600,300
    chart['chart']['series']['Width'] = [600,300]
    save('swapped.json',bad)
    save('restored.json',plan)


def test(engine):
    fixture()
    bad=build('swapped.json','wrong',engine)
    ok=build('restored.json','corrected',engine)
    assert not bad['pages'][0]['numerics']['unanchored']
    for report,expected in ((bad,'mismatch'),(ok,'matched')):
        bindings=report['pages'][0]['numerics']['bindings']
        assert [r['status'] for b in bindings for r in b['rows']]==[expected]*4
    audit=read('corrected/audit.json')['slides'][0]
    assert [r['intact'] for r in audit['sample_marks']]==[True,True]
    saved=Presentation('corrected/talk.pptx').slides[0]
    assert sorted(s.placeholder_format.idx for s in saved.placeholders)==[0,1,2]
    assert saved.placeholders[1].has_table and saved.placeholders[2].has_chart
    assert saved.shapes.title.text=='Width table and Width plot in pixels'
    assert 'Calibration lab' in [getattr(s,'text',None) for s in saved.shapes]
    if engine!='check':
        cells=next(r for r in audit['region_checks'] if 'cells_checked' in r)
        assert cells['cells_checked']==6 and not cells['cell_mismatches'], cells
    print('PASS swaps in both outputs, restored rows, picture crop, static text and real layout')


if __name__=='__main__':
    test(sys.argv[1] if len(sys.argv)>1 else 'auto')
