---
name: slide-evidence-fit
description: 按指定母版迁移论文、科研资料或旧演示稿。生成可编辑学术 PPTX、讲稿、真实 PDF 与逐页预览，核对证据、数字、图表比例、模板继承和整册一致性。用于定受众、页数和时间的学术汇报或原稿纠错。
---

# 学术 PPT 模板适配

先交付一份可打开、可追溯的真实稿，再把余下时间用于复核。当前任务书与原件优先于下面的默认设置。不要用演示样例、文件名、外部常识或旧稿替代论文事实。

## 1. 识别任务和实物

读取 /input/case.json、任务书、环境工具清单与真实附件。记录 case_id、output_contract 每个原始键及类型、文件名和路径、受众/语言、时长、固定页数及计数口径、旧稿必须保留项、模板规则、需覆盖的材料和禁止外推的内容。工作区 /app/work，交付区 /app/output。以下 shell 变量每次换终端需重设。

```sh
mkdir -p /app/work /app/output
cd /app/work
S=/skills/weekly-skill/scripts
O=/app/output
python "$S/workflow.py" scan /input index
```

- 查 index/catalog.json。每份 PPTX 的编号目录有 inventory.json，含 master 主题色、字体、所有版式与槽位、样页独立对象、旧稿文字和备注。用 `python "$S/workflow.py" preview 文件.pptx 预览目录` 看样稿与旧稿，识别附加标识、禁放区和跨页规则。样页装饰不一定属于母版。重建模式会丢弃样页，必要时提取指定标识并复位。
- 按编号读完所有指定原文和补充数据，记录一份材料列表，每份注明采用页或排除依据。PDF 物理页从 1 开始。重点核对图注、表头、脚注、单位、时间窗、样本、对照、效应量和区间。扫描页和跨栏内容回看原图，必要时 OCR。对标签与正文、正文与图表、旧稿与论文的冲突，注明两边位置、选用理由和保留的不确定性。
- 先用一句话给出核心问题与可证实的答案，再安排问题、设计、证据、边界和结论。每页一个主张，图表应当能回答该页问题。对受众解释术语，标题保留条件和方向，图旁保留图号、单位、分母与限定。备注写成讲者能说的话，解释怎么看图、与前页关系和下一步。分配秒数并试读，时间超限删次要论点，不能删掉关键条件。

## 2. 在工作目录写 plan.json

以下是**格式示意**，所有字段和值换成当次输入。可直接用 blocks，脚本自动选真实版式、补标题、处理图表和来源页脚。模板明定版式时写 layout 序号。每页如有专门约束请查 [精确控制与原位编辑](references/v2.md)。无需阅读脚本源码。

```json
{
  "case_id":"demo","template":"template.pptx","start":"old.pptx",
  "sources":{"P":"paper.pdf"},"audience":"实验室研究人员","count":1,"budget":45,
  "auto_footer":true,"style":{"title":{"pt":32,"min_pt":28},"body":{"pt":21,"min_pt":18}},
  "pages":[{
    "role":"result","from":[1],"seconds":40,
    "claim":"在相同条件下，B 的读数为 A 的 2 倍",
    "blocks":[{"table":[["组","读数 (px)"],["A",300],["B",600]],"pt":19,"ref":1,"label":"表 1"},
              "表 1 使用相同读数单位。\n差异仅描述这两次观测。"],
    "refs":[{"src":"P","page":4,"loc":"表 1 第 2 列","quote":"A 300 B 600"}],
    "calc":[{"name":"读数比","op":"ratio","inputs":[600,300],"result":2,"refs":[1]}],
    "short_source":"P，第 4 页，表 1","changes":"校正旧稿的组别方向",
    "notes":"先看两行的读数。以 A 为分母，600 除以 300 得到 2。没有重复测量，不能推断总体差异。",
    "uncertainty":"材料未报告重复次数及离散度。"
  }]
}
```

- 无旧稿去掉 start/from。有旧稿须逐页建立原页去向，删除项写入 retired。不同模板迁移用上面的方式，同一设计且要求保留原对象时用 native_edit。严禁只改封面。每页 refs 非空，包括封面和结论。引文从实际材料连续摘取；完整定位写到 loc。视觉证据写 visual=true，附可见信息与原图位置。复杂图使用原图，禁止虚构数列。单图写 `{"image":"panel.png","label":"图 2b","ref":1}`，原生图表写 `{"chart":{"categories":["A","B"],"series":{"宽度":[300,600]},"unit":"px","minimum":0},"label":"图 1","ref":1}`。ref 从 1 开始，对应同页 refs。图号还须出现在可见文字里。
- 模板强制字号或原生主题优先，删除相应 style 覆盖。cover 标为 role=cover。模板本身有页脚时关闭 auto_footer 并按模板保留。需要明确占位符、并排图、固定坐标、精确字体时参阅 [版式参数](references/guide.md)。模板缺槽时优先换版式，必要时限制在实测版心内，说明偏离原因。不要为塞下段落任意缩字。
- 在 `answers` 填入按真实 output_contract 写好的初稿对象或独立写 result.json。status 按实际完成程度和契约取值，不能把示意答案当成正式结果。保留原 case_id 与全部字段。尚未复核时标明部分完成。**每次 build 会以 answers 刷新结果，最后一次构建后须再核对。**

## 3. 用真实导出修整并交付

```sh
python "$S/workflow.py" build plan.json "$O"
python "$S/finish.py" /input/case.json "$O"
```

1. 读取 review.json 的全局和逐页 flags。查 mapping.json 的引文定位、槽位和修改记录，核对 evidence.md、旧稿、原图、原表与备注。使用原始数据复算方向、基线、单位和舍入，区分百分比与百分点、相关与因果、非显著与等效。数字命中只是候选依据，须检查是否来自正确组别与条件。图号、年份、换算等告警应逐条解释，不能删数据来消警。
2. 读 audit.json 并查看 previews/contact.png 和每页 PNG，重点查标题/正文/页脚对齐、表格换行、标识遮挡、字体缺字、图轴截断、PDF 顺序、导出文字栅格化与图像缺失。对照母版样页、源图、备注和 PPTX 重开结果。改计划并重跑，review.json 保留上轮指标。无法查看渲染时明确标注未核验，不声称通过。
3. 按 [签核格式](references/v2.md) 为最终文件逐页写 inspection.json，说明主张依据、渲染偏差、修复、复验和未决问题。制作最终 result.json，给出真正的科学结论、定位、产物路径、限制、版本和变更记录。不要只给脚本、占位答案或让读者自行找结果。最后再运行 finish.py，对照原始契约手工核对字段含义、枚举和文件名。若目录或文件名受限，在工作目录构建和检查后仅转交指定文件，同步修正引用。
4. 建议 64 次调用中前 12 次清点与研读，随后约 20 次完成全册与可用初稿，留至少 180 秒给查错和交付。工具缺失、格式复杂或渲染失败时看 [恢复路径](references/guide.md)，优先保住真实可编辑成稿与证据。区分材料缺失、判断不确定和执行失败，记录局限。
