"""Small, reproducible sensitivity tests. All data here are synthetic."""
from copy import deepcopy
from pathlib import Path
from PIL import Image, ImageDraw, ImageOps
from pptx import Presentation
from sources import save,read
from workflow import build,scan
from handoff import prepare,commit
from physical import picture_delta
from finish import validate
import sys


def fixture():
    if any(Path('.').iterdir()):
        raise FileExistsError('use a fresh directory')
    d=Path('input')
    d.mkdir()
    source='Group,Early,Late\nA,14,21\nB,28,35'
    (d/'times.csv').write_text(source,encoding='utf8')
    pic=Image.new('RGB',(1400,700),'white')
    draw=ImageDraw.Draw(pic)
    for i,w in enumerate([280,560,840,1120]):
        draw.rectangle((56,42+i*168,w,154+i*168),fill='#105c77')
    pic.save(d/'target.png')
    template=Presentation()
    template.slides.add_slide(template.slide_layouts[3])
    template.save(d/'template.pptx')
    case=dict(case_id='synthetic-time-columns',output_contract={'type':'object',
         'properties':{'summary':{'type':'string'},'status':{'enum':['partial','complete']}}})
    save(d/'case.json',case)
    pg=dict(layout=3,role='result',seconds=20,claim='Table and Chart compare two observation windows',
        notes='Compare group A at the two windows before comparing groups.',
        changes='Retain time window labels.',uncertainty='Synthetic data with no sampling information.',
        refs=[dict(src='D',loc='records 1 through 3',quote=source)],
        blocks=[dict(table=[['Group','Early','Late'],['A',14,21],['B',28,35]],pt=17,ref=1,label='Table'),
                dict(chart=dict(categories=['A','B'],series={'Early':[14,28],'Late':[21,35]},
                                minimum=0,unit='days'),ref=1,pt=16,label='Chart')])
    pg2=dict(layout=1,role='appendix',seconds=10,claim='Plate shows four calibration strips',
        notes='The strips test reproduction only.',changes='Preserve full frame.',
        uncertainty='Calibration illustration only, unrelated to observations.',
        refs=[dict(src='I',loc='full image',quote='Four strips',visual=True,page=1)],
        blocks=[dict(image='input/target.png',ref=1,label='Plate')])
    plan=dict(case_id=case['case_id'],template='input/template.pptx',
        sources={'D':'input/times.csv','I':'input/target.png'},audience='lab',
        count=2,budget=30,pages=[pg,pg2],style={'title':{'pt':28}})
    save('right.json',plan)
    bad=deepcopy(plan)
    table,chart=bad['pages'][0]['blocks']
    table['table'][1][1:]=[21,14]
    chart['chart']['series']={'Early':[21,28],'Late':[14,35]}
    save('fault.json',bad)
    scan(d,'index')


def test(engine):
    fixture()
    bad=build('fault.json','bad',engine)
    ok=build('right.json','corrected',engine)
    assert bad['stats']['unanchored']==0
    rows=[r for b in bad['pages'][0]['numerics']['bindings'] for r in b['rows']]
    assert len(rows)==4 and all(r['status']=='matched' for r in rows)
    assert bad['stats']['source_cells']=={'matched':4,'mismatch':4,'unresolved':0}
    assert ok['stats']['source_cells']=={'matched':8,'mismatch':0,'unresolved':0}
    assert read('corrected/dossier.json')['sources']['D']['cited_on']=={'1':[1]}
    prepare('input/case.json','corrected','draft')
    assert read('draft/result.json')['summary'] is None
    try:
        commit('input/case.json','corrected','draft')
    except ValueError as exc:
        assert 'science' in str(exc)
    else:
        raise AssertionError('empty inspection accepted')
    if engine!='check':
        a=read('corrected/audit.json')
        r=next(x for x in a['slides'][1]['region_checks'] if 'appearance' in x)
        assert r['appearance']['status'].startswith('similar'),r
        rect=a['slides'][1]['objects'][1]['box']
        x,y,w,h=rect
        with Image.open('corrected/previews/002.png') as image:
            crop=image.crop([round(v*k) for v,k in zip([x/10,y/7.5,(x+w)/10,(y+h)/7.5],image.size*2)])
            mirrored=picture_delta('input/target.png',ImageOps.mirror(crop))
            assert mirrored['status']=='inspect difference'
            print('Image comparison',r['appearance'],mirrored)
        save('corrected/result.json',dict(case_id=ok['case_id'],status='partial',summary='Synthetic test. Visual review pending.'))
        assert not validate('input/case.json','corrected')
        original=Path('input/times.csv').read_bytes()
        try:
            Path('input/times.csv').write_bytes(original+b'\n')
            assert any('changed since build' in v for v in validate('input/case.json','corrected'))
        finally:
            Path('input/times.csv').write_bytes(original)
    print('PASS row vs cell binding, source map, draft guard and export tests for',engine)


if __name__=='__main__':
    test(sys.argv[1] if len(sys.argv)>1 else 'auto')
