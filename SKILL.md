---
name: slide-evidence-fit
description: 将论文、研究材料或旧演示稿适配到指定学术 PPT 模板。适用于固定页数、时长和受众的建稿、全册迁移与原位纠错，生成可编辑 PPTX、逐页讲稿和来源、真实 PDF 与 PNG，核查母版、数据和导出偏差。
---

# 学术 PPT 模板适配

## 确定交付边界

先读 /input/case.json、task.md、环境清单和真实附件，逐项记下 case_id、output_contract 原键与类型、指定文件名、受众、语言、时长、页数和计数口径、原稿保留项、强制模板规范、全文覆盖与不确定性要求。优先满足本次任务书。工作区 /app/work，最终结果 /app/output，输入与计划放在输出目录外。每次新开 shell 重新设置路径。

```sh
mkdir -p /app/work /app/output
cd /app/work
S=/skills/weekly-skill/scripts
O=/app/output
python "$S/workflow.py" scan /input index
```

- 读 index/catalog.json 和 index/contract.json。逐一检查材料目录中的 p0001.txt 等全文，稀疏页、跨栏、公式和图表回看原页或 OCR。用 `python "$S/workflow.py" preview 原件.pdf paper-pages` 生成逐页图。先查研究问题、方法、组别、分母、条件和观察窗，再核对效应量、区间、单位、图注、脚注、限制和补充材料。列出相互冲突的原文位置及采信依据。领域标签、文件名和旧稿均不可代替原始证据。
- 读每份 PPTX 的 inventory.json。用同一个 preview 命令分别查看模板和起始稿。记录实际母版、版式、占位符、主题色、字体、独立标识、页码与禁放区。选目标模板建页。指定保留原对象且设计一致时，使用 [原位编辑](references/workflow.md)。
- 建立旧页到新页的完整映射。按受众和时间安排问题、设计、结果、边界与结论，封面也计入实际页数。每页一句可独立核对的主张。正文给关键比较、数值、条件和图号。讲稿解释如何读图、与前后页的联系及能支持到哪一步。区分相关与因果、百分比与百分点、无显著差异与等效。试读超时先删次要细节。

## 先定内容，再写 plan.json

按任务要求把时间分给实质页面，首尾留出开场和收束。把摘要与结果图、方法及讨论交叉核对。多篇材料先分别记研究对象、干预、基线、时间点与局限，再比较共同问题。旧页逐项决定保留、更正、重排、合并或删除。若原稿数值与论文冲突，写出原值、修正值和位置。固定页数时，用图注说明怎么读图，把支撑条件和过渡句放入讲稿。结尾明确哪些结论成立、哪些证据仍不足。

以下仅示意接口。替换全部示例内容。layout 从 0 开始，省略时自动选择真实版式。from、证据编号、模板样页号、PDF 物理页从 1 开始。无旧稿时删 start 和 from。每个旧页均须映射或在根节点 retired 中写明删页原因。count 为最终页数，budget 和 seconds 的单位为秒。

```json
{
  "case_id":"demo","template":"template.pptx","start":"old.pptx",
  "sources":{"P":"paper.pdf"},"audience":"实验室成员","count":1,"budget":45,
  "auto_footer":true,"style":{"chart":{"pt":16}},
  "pages":[{
    "role":"result","from":[1],"seconds":40,
    "claim":"B 的像素宽度为 A 的 2 倍",
    "blocks":[{"table":[["组","宽度 (px)"],["A",300],["B",600]],"pt":19,"ref":1,"label":"表 1"},
              "表 1 记录了两次像素测量。\n未提供实物标尺。"],
    "refs":[{"src":"P","page":4,"loc":"表 1 第 2 列","quote":"A 300\nB 600"}],
    "calc":[{"name":"宽度比","op":"ratio","inputs":[600,300],"result":2,"refs":[1]}],
    "short_source":"P，第 4 页，表 1","changes":"按原表纠正旧稿的组别方向",
    "notes":"先看 A 行，以 300 像素为基准。再看 B 行，600 除以 300 得到 2。要换算实物长度还需要标尺。",
    "uncertainty":"未报告重复测量和标尺。"
  }]
}
```

- 封面用 role=cover。每页 refs 非空，给原文连续短引文与图号、章节、行列或面板定位。视觉证据用 visual=true，quote 写可见信息，说明人工核对状态。sources 列全材料，在 excluded 记录合规排除理由。要求全文覆盖时逐份写明采用页。
- blocks 接受至多三个正文块。文本、表格和类别图可编辑。表格首列或图表 categories 用原组名，quote 保留分行，分散的行证据用 row_refs。图表写 `{"chart":{"categories":["A","B"],"series":{"宽度":[300,600]},"unit":"px","minimum":0},"label":"图 1","ref":1}`。复杂图用 `python "$S/workflow.py" clip paper.pdf 4 0.10,0.22,0.90,0.65 panel.png`，四数是实测的左上右下相对坐标。用 `{"image":"panel.png","label":"图 2b","ref":1}` 放置，检查图例、坐标轴和显著性标记。label 还要写入可见文字。不要猜测缺少的数列。
- 模板有页码时关闭 auto_footer。仅在模板样页上单独放置的标识用 `"sample":{"page":1,"ids":[5,6]}` 按真实对象选择。模板规定字号时遵守规定，其他情况先继承主题。多图、指定占位符、版式缺失和溢出见 [版式与恢复](references/guide.md)。数值复算、来源裁切、样页继承和签核见 [详细流程](references/workflow.md)。
- 在 answers 中提供符合原契约的结果对象初稿，或构建后独立写 result.json。每次 build 若带 answers 会更新结果，最终核对须在最后一次构建之后完成。

普通短表优先用实际 CSV/TSV，首列组名，表头或图例沿用原列名。若翻译表头，在该块加 `"source_columns":["Early","Late"]`，按输出列顺序列出原名，跳过首列组名。给每个图表与关键文本块写本页 ref。若同页包含多个实验，给每个实验单独的引文和可见标识。讲稿出现的数值同样需要依据。主观取舍用 decision 记录依据、允许范围与不确定性。

## 实际构建和复核

```sh
python "$S/workflow.py" build plan.json "$O"
python "$S/handoff.py" prepare /input/case.json "$O" review1
```

1. 尽早完成全册初稿，在 900 秒预算内预留至少 180 秒复核。先查 review.json 的 flags、numerics、未引用材料，再查 mapping.json 和 evidence.md。按原文核对条件、组别、数值、公式与舍入。数字命中仍需判断其含义。写清每个取舍的依据和可接受范围。
2. 打开 previews/contact.png 和每页 PNG。按 audit.json 核对主题、字号、字体替换、留白、页脚、页码、重叠、可读性、图表和备注。看表格 cell_mismatches 与原图比例。修正原计划并重跑，核对上轮与本轮差异。用 [签核格式](references/workflow.md) 写 inspection.json，记录每页结论依据、偏差、修复与复验、剩余风险及当前文件散列。没有看过的预览须标明未验。
3. 打开 dossier.json 对照逐页主张、讲稿、对象与原页。排查 sources、uncited_ranges 和 input_files_outside_map，核实全文和附录阅读范围。核查 numerics.bindings 的 cells 与导出区域 appearance、pdf_pt_range，对照 [判读规则](references/workflow.md)。未引页不能据此判定已读或漏读。
4. 在工作区 review1/inspection.json 按页填写 science、render、action。在 review1/result.json 按原契约完成 case_id 与全部字段，注明证据、变更、路径、版本和不确定性。区分材料缺失、无法判断和执行失败。重建后再 prepare 到新目录并复查。最后运行以下命令并核对输出目录。若契约限制文件名，先在工作区完成检查，再复制允许的文件并同步引用。导出失败时保留 PPTX，直接在最终目录按契约写部分结果，注明失败原因。

```sh
python "$S/handoff.py" commit /input/case.json "$O" review1
python "$S/finish.py" /input/case.json "$O"
```
