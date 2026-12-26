"""Synthetic end-to-end fixture. Only this optional demo needs reportlab."""
import collections.abc
from pathlib import Path
import sys
from pptx import Presentation
from pptx.util import Inches
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from sources import read,save,sha
from desk import index,make


def fixtures():
    from reportlab.pdfgen.canvas import Canvas
    if any(Path('.').iterdir()):
        raise ValueError('Start in an empty demonstration folder')
    inp=Path('input')
    inp.mkdir()
    contract={'type':'object','properties':{
        'summary':{'type':'string'},'status':{'enum':['complete','partial']},
        'slides':{'type':'array','minItems':6,'maxItems':6},
        'source_map':{'type':'object'},'changes':{'type':'array'},
        'artifacts':{'type':'array'},'limitations':{'type':'array'}}}
    save(inp/'case.json',dict(case_id='synthetic-calibration',output_contract=contract))
    (inp/'task.md').write_text('Edit the draft for a lab methods seminar. Six slides including cover, 180 seconds. '
        'Use the target design. Explain measurement, conditions, results, bias and next test. '
        'Include the original panel and an editable data comparison. Cite both sources.',encoding='utf8')
    paper=Canvas('input/report.pdf',pagesize=(600,760),invariant=1)
    def page(title,lines):
        paper.setFont('Helvetica-Bold',19)
        paper.drawString(42,704,title)
        paper.setFont('Helvetica',12)
        for i,v in enumerate(lines):
            paper.drawString(42,660-23*i,v)
    page('Calibration study   /   Synthetic teaching example',[
        'Question: How stable is the optical reading after a warm start?',
        'Methods: One bench sensor was observed at 20 C under fixed light.',
        'Cold was tested first. Warm was tested second, after a 10 minute warm-up.',
        'Five repeat readings per condition were taken against the same reference.',
        'The endpoint was mean absolute deviation in millivolts (mV), lower is better.'])
    paper.showPage()
    page('Findings and limits',[
        'Results: Mean absolute deviation was 8 mV cold and 6 mV warm.',
        'Figure A. Deviation by test order. Bars show condition means in mV.',
        'Discussion: The fixed order confounds time drift with warm-up.',
        'Only one instrument was tested. No uncertainty interval was reported.',
        'Repeat with counterbalanced order across sensors before changing practice.'])
    paper.setFont('Helvetica-Bold',18)
    paper.drawString(54,465,'Figure A. Mean absolute deviation (mV)')
    for n,(condition,val) in enumerate([('Cold',8),('Warm',6)]):
        y=368-n*83
        paper.setFillColorRGB(.09,.19,.27)
        paper.drawString(55,y+16,condition)
        paper.setFillColorRGB(.07,.38,.45)
        paper.rect(133,y,42*val,45,stroke=0,fill=1)
        paper.drawString(145+42*val,y+14,str(val))
    paper.setFont('Helvetica',14)
    paper.drawString(54,243,'Single sensor, fixed order. Lower deviation is better.')
    paper.save()
    (inp/'readings.csv').write_text('State,Mean (mV),Repeats\nCold,8,5\nWarm,6,5',encoding='utf8')
    old=Presentation()
    for t in ['Sensor update','Setup','Warm reading is 8 mV','This proves a universal effect','Roll out immediately']:
        s=old.slides.add_slide(old.slide_layouts[5])
        s.shapes.title.text=t
    old.slides[2].shapes.add_textbox(Inches(8.4),Inches(2),Inches(3),Inches(1)).text='Check the units'
    old.save(inp/'old.pptx')
    tpl=Presentation()
    tpl.slide_width=Inches(13+1/3)
    for m in tpl.slide_masters:
        theme=m.part.part_related_by(RT.THEME)
        theme._blob=theme.blob.replace(b'4F81BD',b'146674').replace(b'C0504D',b'B84A2A')
        for shape in [m,*m.slide_layouts]:
            for transform in shape._element.xpath('.//a:xfrm'):
                for sub,key in (('a:off','x'),('a:ext','cx')):
                    children=transform.xpath('./'+sub)
                    if children and children[0].get(key):
                        children[0].set(key,str(round(int(children[0].get(key))*4/3)))
    tpl.slides.add_slide(tpl.slide_layouts[0]).shapes.title.text='Do not retain this sample'
    tpl.save(inp/'target.pptx')
    evidence={
        'q':['P','1:1-2','Question and report heading'],
        'm':['P','1:3-6','Methods and endpoint'],
        'r':['P','2:2-3','Results, Figure A'],
        'l':['P','2:4-5','Discussion'],
        'next':['P','2:6','Proposed test'],
        'd':['D','1:1-3','State by mean deviation and repeat count']}
    def pg(old,role,t,claim,cite,body,notes,changes,limit):
        fields={'body':body} if isinstance(body,str) else {'blocks':body}
        return {'from':[old],'role':role,'seconds':t,'claim':claim,'cite':cite,
                'notes':notes,'changes':changes,'uncertainty':limit,**fields}
    pages=[
        pg(1,'cover',15,'Does a warm start improve sensor stability?','q',
           'Optical calibration study for the methods seminar',
           'We need to decide whether to change how we prepare the sensor before taking a reading. What kind of evidence would justify a new routine? Start with the measurement itself.',
           'State the research question.','The study is a teaching example.'),
        pg(2,'method',35,'One sensor was tested in a fixed order','m',
           'Hold light and temperature constant at 20 C.\nTake 5 readings cold, then 5 after a 10 minute warm-up.\nCompare mean absolute deviation from the same reference.',
           'A smaller deviation means a reading is closer to the reference. We kept the lighting and temperature fixed, and compared each reading with that same reference. Taking repeat readings gives us information about this instrument. It does not give us a sample of different instruments. Notice also that we always measured the cold condition first. That detail becomes important when we interpret the results.',
           'Restore conditions and endpoint.','Cold always preceded warm.'),
        pg(3,'result',40,'Warm deviation was 6 mV, compared with 8 mV cold','d r',
           [dict(table=[['State','Mean (mV)','Repeats'],['Cold',8,5],['Warm',6,5]],label='Table A',ref='d',pt=19),
            'Table A shows a 2 mV difference.\nBoth means use 5 repeat readings.\nThe lower value was recorded after warm-up.'],
           'Begin with the cold row. The mean absolute deviation is eight millivolts. In the next row the mean falls to six. Subtracting the warm mean from the cold mean gives a difference of two millivolts. Both means use the same number of repeat readings. The report gives no uncertainty interval, so we cannot tell from these averages alone how much variation to expect. Let us check the direction of the comparison in the original panel.',
           'Correct the reversed warm value and restore units.','Means only. No interval is available.'),
        pg(3,'result',30,'The lower mean came from the second test','r m',
           [dict(panel=[.06,.35,.94,.705],label='Figure A',ref='r'),
            'Figure A places the cold condition first.\nThe shorter bar shows a smaller deviation, measured in mV.'],
           'Trace the ends of the bars to their printed means. The first bar represents the cold condition. The shorter second bar shows the lower deviation that we saw in the table. These lengths do not show how the individual readings varied. Now ask what else changed between the first and second measurements.',
           'Restore the original panel and reading order.','No inference from bar length alone.'),
        pg(4,'limits',35,'Time drift could explain part of the difference','l m',
           'Cold always came first.\nThe study cannot separate warm-up from time drift.\nOne instrument cannot establish a general effect.',
           'Imagine that the sensor reading drifted during the session independently of temperature. With the cold condition always tested first, that drift could look like an effect of warming. Using the same reference helps compare the means, but it does not resolve the timing problem. Even a consistent result for this sensor would leave open whether another instrument behaves the same way.',
           'Remove the unsupported universal claim.','No uncertainty interval was reported.'),
        pg(5,'conclusion',25,'Test both orders before changing practice','next l r',
           'Keep the observed difference separate from its cause.\nCounterbalance the order across sensors.\nReport uncertainty before setting a new protocol.',
           'We observed a lower deviation after warming in this test. To decide whether to change practice, we should vary the order across instruments. We should then report how much the difference varies and whether it persists across orders. That is the comparison I would ask for before adopting a protocol.',
           'Replace the rollout claim with a conditional next step.','A follow-up is proposed, not completed.')]
    pages[1]['body']=pages[1]['body'].replace('5 readings cold, then 5','five readings cold, then five')
    pages[2]['calc']=[dict(name='cold minus warm',op='difference',inputs=[8,6],result=2,refs=['d'])]
    pages[2]['decision']='Use the tabulated means exactly. Show the difference in mV without an interval.'
    book=dict(case='input/case.json',template='input/target.pptx',start='input/old.pptx',
        audience='lab methods seminar',count=6,budget=180,auto_footer=True,timed_talk=True,
        sources={'P':'input/report.pdf','D':'input/readings.csv'},evidence=evidence,
        style={'title':{'pt':31,'bold':True,'color':'ACCENT_1'},'body':{'pt':22,'space_after':12}},
        pages=pages)
    save('book.json',book)


if __name__=='__main__':
    mode=sys.argv[1] if len(sys.argv)>1 else 'auto'
    fixtures()
    index('input')
    make('book.json','out',mode)
    summary=read('out/comparison.json')['summary']
    before,after=summary['before'],summary['after']
    assert before['pages']==5 and before['target_design']==0 and before['off_canvas_pages']==1
    assert after['pages']==after['target_design']==after['with_notes']==6 and not after['off_canvas_pages']
    assert [p['layout'] for p in read('out/plan.json')['pages']]==[0,1,3,3,1,1]
    assert read('out/review.json')['stats']['source_cells']['matched']==4
    if mode!='check':
        assert read('out/audit.json')['pdf_count']==6
    print('PASS synthetic seminar. Inspect out and book-work/check1. No automatic sign-off.')
