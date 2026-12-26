---
name: slide-evidence-fit
description: 按指定模板制作或修订学术汇报，迁移起始稿、核对论文全文和图表，交付可编辑 PPTX、逐页讲稿、证据映射、真实 PDF 和 PNG 预览。适用于固定受众、时长、页数或需保持单位母版与样页样式的任务。
---

# 学术汇报的模板迁移与证据核对

先读 /input/case.json、task.md 和环境清单。**本次任务书优先**。逐项记录原 case_id、output_contract 的所有键与类型、必交文件名、受众、语言、时长、页数及计数口径、必改与禁改对象、材料范围和不确定性规则。不要以文件名、领域标签或旧稿代替原始证据。工作区用 /app/work，最终交付到 /app/output。新开 shell 需重设路径。

```sh
mkdir -p /app/work /app/output
cd /app/work
S=/skills/weekly-skill/scripts
O=/app/output
python "$S/workflow.py" scan /input index
```

## 先确认内容和模板

1. 读 index/catalog.json、contract.json 和各编号目录。按全文页码查看 p0001.txt 等文件，逐一检查补充材料。先找研究问题、组别、方法和主要结论，再查样本量、条件、时间窗、分母、效应量、区间、阴性结果和限制。跨栏、公式、稀疏页和图表回看原图，必要时 OCR。冲突时列出两边位置、判定依据和保留的不确定性。
2. 用 `python "$S/workflow.py" preview 文件名 预览目录` 分别查看论文、指定模板与起始稿。读 inventory.json 的母版、主题、样页、版式编号和对象 ID。区分母版固定标记、样页新增标记、样页单独调整的占位框和示意内容。以模板实测尺寸、字体、主题色、留白和页脚为准。
3. 将所有旧页映射到新页，说明删合理由。以受众能理解的问题开场，按研究设计、关键证据、解释和边界推进。每页标题表达一个有条件的结论，图旁给出可见图号、比较对象、单位与必要限定。备注写成能直接说出口的讲稿，解释如何读图、怎样衔接及结论边界。区分相关与因果、差异与比值、不显著与等效。

## 在工作区写 plan.json

下例仅示意接口。正式输入使用实际原件和本次任务的科学结论。时间单位为秒。无起始稿删 start 和 from。版式 layout 从 0 开始，样页、旧页、PDF 物理页和页内 ref 从 1 开始。

```json
{
  "case_id":"demo","template":"target.pptx","start":"old.pptx",
  "sources":{"P":"paper.pdf"},"audience":"研究组","count":1,"budget":45,
  "evidence":{"width":{"src":"P","page":4,"loc":"表 1，宽度列","quote":"A 300\nB 600"}},
  "pages":[{
    "role":"result","from":[1],"seconds":40,"sample":{"page":2,"ids":[]},
    "claim":"B 的像素宽度为 A 的 2 倍",
    "blocks":[{"table":[["组","宽度 (px)"],["A",300],["B",600]],"ref":1,"label":"表 1","pt":19},
              "表 1 记录的是像素宽度。\n实物长度还取决于比例尺。"],
    "refs":["width"],"calc":[{"op":"ratio","inputs":[600,300],"result":2,"refs":[1]}],
    "changes":"按原表纠正旧稿的组别方向","uncertainty":"记录中未提供实物标尺。",
    "notes":"先以 A 行的 300 像素为基准。B 行是 600 像素，两者相除得到 2。换算长度还需要标尺。"
  }]
}
```

- **模板选择**。有目标样页时用 sample.page，沿用该页真实版式和同编号占位框的坐标、段落及首个文字片段的样式。ids 只列需额外保留的静态图标或固定文字的顶层 ID。模板只有母版时删 sample，指定 layout 或让脚本按内容选。封面 role=cover。auto_footer 仅在需要新增来源与页码且底栏有空位时启用。相同设计须原位保留对象时用 [native_edit](references/workflow.md)。指定槽位、缺槽、多图和字体规则见 [版面参数](references/guide.md)。
- **论文证据**。每页含来源，封面、结论也要可追溯。refs 可直接放证据对象或复用 evidence 的键。quote 使用连续原文，loc 写到图、表、行列、章节或面板。纯视觉证据设 visual=true，写明观察和未决项。sources 列全材料，excluded 记录允许排除的理由。每个旧页有 from 去向或根节点 retired 原因。decision 写主张采用理由、可接受范围与分歧。
- **原图与数据**。blocks 最多三个，支持字符串、原生表、图表和图片。表格引用保留表头和完整分行，方便逐行逐列复核。原生图示例为 `{"chart":{"categories":["A","B"],"series":{"宽度":[300,600]},"unit":"px","minimum":0},"label":"图 1","ref":1}`。复杂图用 `python "$S/workflow.py" clip paper.pdf 4 0.10,0.22,0.90,0.65 panel.png`，坐标取实测左上右下相对值。放入 `{"image":"panel.png","label":"图 2b","ref":1}`，保留坐标轴、图例和显著性。图号还须出现在页面文字里。严禁推测缺失数列。

## 先交付成稿，再校正

```sh
python "$S/workflow.py" build plan.json "$O"
python "$S/finish.py" /input/case.json "$O"
```

1. 前半程完成全册。若任务限定文件名或数量，先把 O 设为独立工作子目录，检查完成后只复制允许的文件并同步引用。渲染失败保住 PPTX 与证据，读 audit.json 并按 [恢复说明](references/guide.md) 重试。保留至少 180 秒复核。
2. 读 review.json 逐页 flags、numerics 和未用来源。按原文复算，特别检查新旧稿争议、数值所属列、百分比与百分点、舍入及讲稿里的数字。对照样页与原图看 previews/contact.png 和全部逐页 PNG，核对真实 PDF 字体、表格错格、图形比例、溢出、页脚和备注。改原计划重跑，查 previous。不可为消警改写事实。
3. 依据 [签核格式](references/workflow.md) 写 inspection.json。逐页记录可定位的科学判断、实际渲染偏差、修复、复验和未检查项。使用当前 PPTX/PDF 散列。只有实际核对过的内容才声明通过。
4. **最终 result.json 必须按本次契约完成**。用 briefing.json 里的 slides、old_to_new、sources、artifacts 复用真实记录。可直接编辑结果，或经 [answers 和 bind](references/workflow.md) 生成。补齐科学结论、证据、版本与修改说明，分别列明缺失材料、判断不确定和运行失败。去掉草稿标识，按实际完成度选状态。最后重跑 finish.py，核对 case_id、字段含义、枚举、类型和真实路径。
