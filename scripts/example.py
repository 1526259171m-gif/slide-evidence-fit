"""Generate local test fixtures and run assertions. Use an empty working directory."""
import collections.abc
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from pptx import Presentation
from PIL import Image
from sources import save,read,inventory
from compose import compile_plan
from review import run

def demo():
    if any(Path(n).exists() for n in ('demo-template.pptx','draft.pptx','sample.txt','strip.png','example.json','built')):
        raise FileExistsError('choose an empty scratch directory')
    base=Presentation()
    base.slides.add_slide(base.slide_layouts[0]).shapes.title.text='Remove this sample'
    base.save('demo-template.pptx')
    old=Presentation()
    for title in ['Which strip is wider?', 'A is wider']:
        old.slides.add_slide(old.slide_layouts[5]).shapes.title.text=title
    old.save('draft.pptx')
    title_id=inventory('draft.pptx')['slides'][0]['shapes'][0]['id']
    Path('sample.txt').write_text('Synthetic calibration. Widths: A: 300 px. B: 600 px. Both heights: 200 px.',encoding='utf-8')
    Image.new('RGB',(600,200),'#156660').save('strip.png')
    ref=dict(src='log',loc='line 1',quote='Widths: A: 300 px. B: 600 px.')
    pg1=dict(layout=0,claim='Two test widths',seconds=8,notes='Explain the calibration task.',
             changes='Retain the original question.',uncertainty='Synthetic example only.',refs=[ref],
             items=[dict(idx=0,old=[1,title_id],pt=36),dict(idx=1,text='Calibration example',pt=22)])
    pg1['from']=[1]
    pg2=dict(layout=3,claim='B is twice as wide as A',seconds=22,notes='Compare the two bars in pixels.',
             changes='Correct the reversed comparison and rebuild the chart.',uncertainty='No physical scale.',
             refs=[ref],items=[dict(idx=0,text='B is twice as wide as A',pt=32),
                 dict(idx=1,label='Widths',ref=1,chart=dict(categories=['A','B'],series={'Width':[300,600]},unit='px',minimum=0)),
                 dict(idx=2,label='Dimensions',ref=1,pt=18,table=[['Strip','Width (px)'],['A','300'],['B','600']])])
    pg2['from']=[2]
    pg3=dict(layout=8,claim='B has a 3:1 aspect ratio',seconds=10,notes='Explain 600 divided by 200.',
             changes='Add full-frame image check.',uncertainty='No measurement of physical length.',
             refs=[dict(src='log',loc='line 1',quote='Widths: A: 300 px. B: 600 px. Both heights: 200 px.')],
             items=[dict(idx=0,text='B has a 3:1 aspect ratio',pt=24),
                    dict(idx=1,image='strip.png',label='Synthetic B',ref=1),
                    dict(idx=2,text='600 × 200 px',pt=18)])
    plan=dict(case_id='example',audience='lab',budget=40,count=3,template='demo-template.pptx',
              start='draft.pptx',sources={'log':'sample.txt'},pages=[pg1,pg2,pg3])
    save('example.json',plan)
    r=compile_plan('example.json','built')
    assert r['seconds']==40 and all(p['evidence'][0]['check']=='located' for p in r['pages'])
    a=run('built',sys.argv[1] if len(sys.argv)>1 else 'check')
    assert not a['flags'] and not any(s['flags'] for s in a['slides']), a['slides']
    deck=Presentation('built/talk.pptx')
    assert len(deck.slides)==3 and deck.slides[0].shapes.title.text=='Which strip is wider?'
    assert deck.slides[2].placeholders[1].is_placeholder
    assert '600 × 200 px' in deck.slides[2].placeholders[2].text
    assert all(s.has_notes_slide for s in deck.slides)
    print('PASS positive controls')
    with TemporaryDirectory(dir='.') as tmp:
        t=Path(tmp)
        if a.get('pdf_count')==3:
            from finish import validate
            save(t/'case.json',dict(case_id='example',output_contract={'required':['summary']}))
            save('built/result.json',dict(case_id='example',summary='Synthetic test only. B is 600 pixels wide.'))
            assert not validate(t/'case.json','built')
            save(t/'case.json',dict(case_id='example',output_contract={'fields':['summary','other']}))
            assert validate(t/'case.json','built')==['unfilled field: other']
            print('PASS intact export and intentional missing field')
        bad=read('example.json')
        bad['pages'][1]['refs'][0]['quote']='A: 600 px'
        bad['pages'][1]['items'][0]['text']='标题过长'*80
        bad['pages'][2]['items'].append(dict(rect=[9,7,2,1],reason='negative control',text='edge',pt=18))
        save(t/'bad.json',bad)
        x=compile_plan(t/'bad.json',t/'checks')
        assert any('not found' in v for v in x['pages'][1]['issues'])
        assert any('overflow' in v for v in x['pages'][1]['issues'])
        assert any('outside' in v for v in run(t/'checks','check')['slides'][2]['flags'])
        bad['pages'][1]['from']=[]
        save(t/'lost.json',bad)
        try:
            compile_plan(t/'lost.json',t/'lost')
        except ValueError as err:
            assert 'account for' in str(err)
        else:
            raise AssertionError('unmapped source slide missed')
    print('PASS missing quote, overflow, off-slide object, omitted old slide')

if __name__=='__main__':
    demo()
