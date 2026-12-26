"""Synthetic transfer trial. Run in an empty directory. No external data or access needed."""
import collections.abc
from copy import deepcopy
from pathlib import Path
import sys

from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from sources import read, save


def fixture():
    if any(Path.cwd().iterdir()):
        raise ValueError("Run fixture in a new directory")
    report = [
        "监测记录比较两个样区的土壤含水率。",
        "每个样区在雨前、雨后各测一次，单位为百分比。",
        "未设对照样区，未报告测量误差和降雨量。",
    ]
    Path("field.txt").write_text("\n".join(report), encoding="utf8")
    csv_text = "样区,雨前,雨后\n甲,12.5,20.5\n乙,17.5,24.5"
    Path("field.csv").write_text(csv_text, encoding="utf8")
    deck = Presentation()
    deck.slide_width = Inches(13+1/3)
    for layout in (0, 1, 3):
        slide = deck.slides.add_slide(deck.slide_layouts[layout])
        title = slide.shapes.title
        title.text = "示范题目"
        title.left, title.top = Inches(.75), Inches(2 if layout==0 else .35)
        title.width, title.height = Inches(11.8), Inches(1.1)
        para = title.text_frame.paragraphs[0]
        para.alignment = PP_ALIGN.LEFT
        run = para.runs[0]
        run.font.size = Pt(36 if layout==0 else 28)
        run.font.bold = True
        run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        body = slide.placeholders[1]
        body.left,body.top=Inches(.75), Inches(3.4 if layout==0 else 1.75)
        body.width,body.height=Inches(5.5 if layout==3 else 11.8),Inches(1 if layout==0 else 4.9)
        if layout==3:
            second=slide.placeholders[2]
            second.left,second.top=Inches(6.75),body.top
            second.width,second.height=Inches(5.8),body.height
        slide.shapes.add_textbox(Inches(10.1), Inches(6.95), Inches(3), Inches(.36)).text="野外观测组"
    deck.save("template.pptx")
    draft=Presentation()
    for heading in ["土壤含水率","两次测量","雨后数值更低","降雨导致变化"]:
        draft.slides.add_slide(draft.slide_layouts[1]).shapes.title.text=heading
    draft.save("original.pptx")

    def page(n,role,layout,sample,claim,blocks,notes,reason,source):
        badge=deck.slides[sample-1].shapes[-1].shape_id
        ref=dict(src="M",loc=f"记录第 {source+1} 行",quote=report[source])
        return dict(role=role,layout=layout,sample=dict(page=sample,ids=[badge],use_frames=True),
                    claim=claim,blocks=blocks,seconds=25,notes=notes,changes=reason,
                    uncertainty=report[2],refs=[ref],**{"from":[n]})

    first=page(1,"cover",0,1,"两片样区的土壤含水率如何变化？",["雨前与雨后的现场记录"],
               "先看测量设计，再比较两片样区的结果。","把比较问题写明。",0)
    methods=page(2,"method",1,2,"每个样区各有一次雨前和雨后测量",
                 ["使用同一单位比较各自的前后读数。\n单次测量无法估计组内波动。"],
                 "按同一行从左向右读，避免混淆两次测量。","补充重复次数和单位。",1)
    table=dict(table=[["样区","雨前","雨后"],["甲",12.5,20.5],["乙",17.5,24.5]],
               label="观测表",pt=20,ref=2)
    results=page(3,"result",3,3,"两个样区的雨后读数均较高",
                 [table,"观测表中的含水率以百分比表示。\n两个样区的变化方向一致。"],
                 "逐行比较两列。两片样区雨后读数都较高，幅度并不完全相同。","纠正原稿的比较方向。",1)
    results["refs"].append(dict(src="D",loc="观测表，全部行",quote=csv_text))
    end=page(4,"limit",1,2,"两次观测不足以确认降雨的因果效应",
             ["记录缺少对照样区、误差和降雨量。\n复测和对照可帮助排除其他解释。"],
             "读数上升只是两次观测的差异，不能把全部变化归因于降雨。","撤回因果断言。",2)
    end["refs"].append(dict(src="D",loc="观测表，全部行",quote=csv_text))
    plan=dict(case_id="synthetic-monitoring",template="template.pptx",start="original.pptx",
              audience="环境科学本科生",budget=100,count=4,sources={"M":"field.txt","D":"field.csv"},
              answers=dict(status="partial",summary="两个样区雨后读数较高，因果关系未确定。",
                           limitations=["示例需逐页复核。"]),bind={"slides":"slides"},
              pages=[first,methods,results,end],style={"body":{"pt":22,"space_after":10}})
    save("clean.json",plan)
    faulty=deepcopy(plan)
    wrong=faulty["pages"][2]
    wrong["blocks"][0]["table"][1]=["甲",20.5,12.5]
    wrong["notes"]="测量覆盖了 99 个样区。"
    save("fault.json",faulty)
    save("case.json",dict(case_id=plan["case_id"],output_contract={"required":["summary","slides","limitations"]}))


def inspect(directory):
    root=Path(directory)
    deck=Presentation(root/"talk.pptx")
    model=Presentation("template.pptx")
    report=read(root/"review.json")
    geometry_matches=0
    styled=0
    for slide,page in zip(deck.slides,read("clean.json")["pages"]):
        sample=model.slides[page["sample"]["page"]-1]
        for s in slide.placeholders:
            base=sample.placeholders[s.placeholder_format.idx]
            if all(abs(getattr(s,k)-getattr(base,k))<=100 for k in ("left","top","width","height")):
                geometry_matches+=1
        title=slide.shapes.title.text_frame.paragraphs[0]
        expected=sample.shapes.title.text_frame.paragraphs[0].runs[0].font
        actual=title.runs[0].font
        if (actual.size==expected.size and actual.bold and title.alignment==PP_ALIGN.LEFT
            and actual.color.type==expected.color.type and actual.color.theme_color==expected.color.theme_color):
            styled+=1
    print(directory,dict(matched_boxes=geometry_matches,matched_title_styles=styled,
                         result_warnings=report["pages"][2]["flags"],pdf_pages=report["stats"]["pdf_pages"]))


if __name__=="__main__":
    if len(sys.argv)==1:
        fixture()
    else:
        for destination in sys.argv[1:]:
            inspect(destination)
