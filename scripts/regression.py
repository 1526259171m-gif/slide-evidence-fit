"""Reproducible fault-injection experiment. Use a fresh directory; no official cases."""
import collections.abc
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from copy import deepcopy
from pptx import Presentation
from sources import read,save
from workflow import build

def run_test(engine='auto'):
    if any(Path(n).exists() for n in ('target.pptx','log.txt','old.pptx','clean.json','fault.json','out')):
        raise FileExistsError('Please run in an empty work directory')
    template=Presentation()
    template.slides.add_slide(template.slide_layouts[0])
    template.save('target.pptx')
    old=Presentation()
    for title in ('校准记录','B 的宽度为 A 的三倍','可换算真实长度'):
        old.slides.add_slide(old.slide_layouts[5]).shapes.title.text=title
    old.save('old.pptx')
    text='校准记录。A 宽 300 px，B 宽 600 px。未给出物理标尺。'
    Path('log.txt').write_text(text,encoding='utf-8')
    def page(n,role,claim,notes,blocks,changes):
        return {'from':[n],'role':role,'claim':claim,'seconds':20,'notes':notes,
                'changes':changes,'uncertainty':'未提供像素与物理长度之间的换算。',
                'short_source':'合成校准记录','refs':[{'src':'s','loc':'校准记录，首行','quote':text}],
                'blocks':blocks}
    pg1=page(1,'cover','两条校准带的像素宽度','比较两条带，限定在像素坐标内。',['实验室测量示例'],'限定比较单位')
    pg2=page(2,'result','B 的像素宽度为 A 的 2 倍','请看宽度表。B 除以 A 得到像素宽度之比。',
             [{'table':[['校准带','宽度 (px)'],['A',300],['B',600]],'label':'宽度表','ref':1,'pt':22},
              '宽度表中，B 为 600 px，A 为 300 px。\n两者相差 300 px。'],'纠正旧稿倍数，恢复原始表值')
    pg2['calc']=[{'op':'ratio','inputs':[600,300],'result':2,'refs':[1],'name':'像素宽度之比'}]
    pg2['decision']='两个精确读数用表格保留单位，倍数不舍入。'
    pg3=page(3,'limit','不能从像素宽度推出实物长度','换算需要已知标尺或空间分辨率。',['记录未给出物理标尺。'],'撤回旧稿的外推')
    plan={'case_id':'synthetic-width','audience':'实验室成员','template':'target.pptx','start':'old.pptx',
          'sources':{'s':'log.txt'},'budget':60,'count':3,'auto_footer':True,
          'style':{'title':{'pt':30},'body':{'pt':21,'space_after':8}},
          'pages':[pg1,pg2,pg3],
          'answers':{'status':'partial','finding':'B 的像素宽度为 A 的 2 倍。未做人工视觉签核。'}}
    save('clean.json',plan)
    bad=deepcopy(plan)
    bad['pages'][1]['blocks'][0]['table'][2][1]=630
    bad['pages'][1]['calc'][0]['result']=3
    bad['pages'][1]['claim']='B 的像素宽度为 A 的 3 倍'
    bad['pages'][2]['blocks']=['记录未给出物理标尺。']
    # Keep text on the page but outside its nominal textbox, which geometry-only checks can miss.
    bad['pages'][2]['layout']=1
    bad['pages'][2]['items']=[dict(idx=0,text=pg3['claim'],pt=30),
        dict(rect=[.7,2,6,.18],reason='overflow negative control',text='记录未给出物理标尺。',pt=24)]
    save('fault.json',bad)
    before=build('fault.json','out',engine)
    flags=before['pages'][1]['flags']
    assert any('calculation' in x for x in flags)
    assert '630' in before['pages'][1]['numerics']['unanchored']
    assert any('data absent' in x for x in flags)
    assert any('overflow' in x for x in before['pages'][2]['flags'])
    save('before.json',before)
    save('before-audit.json',read('out/audit.json'))
    after=build('clean.json','out',engine)
    assert after['previous']['pptx_sha256']==before['pptx_sha256']
    assert after['stats']['unanchored']==0
    assert after['stats']['located']==3
    assert after['pages'][1]['numerics']['calculations'][0]['verified']
    assert after['pages'][1]['selection']['used_layout']=='Two Content'
    if engine!='check':
        assert after['stats']['pdf_pages']==3
    print('PASS source anchors, table defect, calculation, overflow, repeat run')
    print('Inspect out/review.json and out/previews/contact.png (if rendered).')

if __name__=='__main__':
    run_test(*sys.argv[1:])
