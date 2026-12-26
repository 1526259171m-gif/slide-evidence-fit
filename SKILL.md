---
name: slide-evidence-fit
description: 需要把实际论文、研究资料、原有 PPTX 迁入指定学术模板，或在固定页数、时间和受众下改稿时使用。生成继承真实母版的可编辑 PPTX、逐页讲稿和证据、PDF 与 PNG，比较迁移前后并核验交付契约。
---

# 学术汇报的模板迁移与证据核对

以本次任务书、原始文件和 output_contract 为准。先完成可打开的全册，再据原文和真实预览修订。在 900 秒上限内给复核和落盘留出时间。正式任务无需运行演示或通读脚本。

## 1　找到材料和约束

```sh
mkdir -p /app/work /app/output
cd /app/work
S=/skills/weekly-skill/scripts
python "$S/desk.py" index /input
```

每次新开 shell 重设路径。读实际 case.json、task.md、index/contract.json、index/brief.md。确定受众、语言、时长、页数口径、文件名、模板规则、原稿必留项、资料范围与契约字段类型。index/NN/lines.txt 以“物理页:行”标示原文。逐份看完整材料，回看跨栏、公式、图表、附录与稀疏页，必要时 OCR 并标记不确定。领域标签和原稿中的论断都不能代替论文证据。

```sh
python "$S/workflow.py" preview /input/实际模板.pptx template-view
python "$S/workflow.py" preview /input/实际论文.pdf paper-view
```

对原稿也做预览。依据原件与 inventory.json 区分模板、旧稿和材料。查看实际标题位置、内容框、主题色、双语字体、样页图标、禁放区和页码。模板与旧稿设计不同时从模板建页。必须保留原对象且设计相同时按[原位编辑说明](references/workflow.md)使用 native_edit。

## 2　把证据写进 book.json

每页先写听众应该记住的一句话，再选最能核对它的图、表或短文。按任务取舍问题、设计、关键结果、异质性、失败或反例、局限、结论。结果页保留组别、单位、分母、阶段、效应方向、区间与图号。讲稿解释读图顺序、关键比较、下一页为何必要。结论不超出研究设计，避免把相关当因果、未显著当等效、百分点当百分比。多篇文章先分别交代证据，再说明哪些结论可比。若原文与旧稿冲突，留下原值、更正值和定位。

以下一页仅说明接口。替换全部内容，用真实页数及逐页记录。case 默认 /input/case.json，case_id 从原件读取。无原稿则删 start 和 from。

```json
{
  "template":"/input/target.pptx","start":"/input/draft.pptx",
  "audience":"方法组","count":1,"budget":30,"auto_footer":true,
  "sources":{"P":"/input/report.pdf","D":"/input/means.csv"},
  "evidence":{"r":["P","2:2-3","结果与图 A"],"d":["D","1:1-3","数据表第 1–3 行"]},
  "pages":[{
    "from":[1],"role":"result","seconds":30,"cite":"d r",
    "claim":"预热后的平均偏差比冷启动低 2 mV",
    "blocks":[
      {"table":[["State","Mean (mV)"],["Cold",8],["Warm",6]],"pt":18,"label":"表 A","ref":"d"},
      "表 A 比较同一台传感器的两次测试。\n冷启动总是先测，不能排除时间漂移。"
    ],
    "calc":[{"name":"冷启动减预热","op":"difference","inputs":[8,6],"result":2,"refs":["d"]}],
    "notes":"先看冷启动行，再看预热行。两次偏差分别是八和六毫伏。差值描述本次观察。要区分预热和时间漂移，需要交换测试顺序。",
    "uncertainty":"未给不确定性区间，不能外推到其他仪器。",
    "changes":"按原表把预热值从 8 更正为 6 mV。",
    "decision":"原表以整数毫伏报告，照录原精度，保留测试顺序的局限。"
  }]
}
```

- count 包括实际生成的全册，预算与每页时长单位为秒。逐个覆盖旧页，允许合并和拆分。删页写根字段 `"retired":{"3":"具体原因"}`。changes 记录改动，decision 记录主观选择、来源和可接受边界。
- evidence 每项用来源代号、页内行范围或唯一连续原文、章节或图表定位。cite 按空格列证据代号。也可用 `{"src":"P","page":3,"loc":"图 2b","quote":"实际可见信息","visual":true}` 表示视觉证据。全文阅读与引用是两件事，在 source_review 按材料记录已查页、冲突和取舍，excluded 写排除原因。
- 纯文字可用 `"body":"第一段\n第二段"` 替代 blocks。封面 role 为 cover，章节分隔为 section。普通页面用 1–3 块，省略 layout 自动选真实版式，强制版式用清单里的零基序号。关闭与原页码重复的 auto_footer。样页独有标识用 `"sample":{"page":1,"ids":[5,6]}`，依据实际对象编号选择。
- 原图用 `{"panel":[0.08,0.2,0.94,0.7],"ref":"r","label":"图 2b"}`，坐标按原 PDF 页面左、上、右、下比例实测。也可用 image 指向原图。保留坐标轴、图例和脚注。图号须出现在可见文字，图旁说明读法和局限。
- 可编辑图表例 `{"chart":{"categories":["Cold","Warm"],"series":{"Mean (mV)":[8,6]},"unit":"mV","minimum":0},"ref":"d","label":"图 A","pt":16}`。不要从模糊图像猜数据。译过列名时用 source_columns 列出对应的原值列名。固定字号、颜色、槽位、长标题、并排图及恢复见[版式说明](references/guide.md)。

## 3　真实渲染，修订并交付

```sh
cd /app/work
S=/skills/weekly-skill/scripts
python "$S/desk.py" make book.json /app/output
```

1. 看 review.md、review.json 的 flags、cells 与复算，按 dossier.json 逐页回查证据、旧页映射和漏读材料。检查 comparison.json 的模板匹配、越界和旧稿去向。speaker.md 可计时试讲，讲稿要能说清楚结果为何重要。
2. 查看 previews/contact.png 及每张 PNG，对照模板、原图与 audit.json。特别查中后页标题基线、图例、数据方向、脚注、裁切、单位、字体替换和可读性。先删冗余或换匹配版式，保留关键数值。修订 book.json 后重跑。每次使用打印出的最新 check 目录。
3. 在 book-work/check1/inspection.json 按页填写 science、render、action，记录证据判断、实际所见、修复复验、剩余风险。未见预览明确写未核验。在同目录 result.json 按原契约填全字段、文件名与真实状态。字段结构相符时可用字符串 `@pages`、`@notes`、`@sources`、`@changes`、`@artifacts`、`@render`、`@inspection` 或 `@comparison` 嵌入[真实记录](references/desk.md)。要求特定结构时自行按契约转换。
4. 执行以下命令并打开最终 result.json 检查。若文件名或目录受限，先在工作区检查，再按要求只复制允许文件、同步所有路径。不能让默认 partial 草稿代替最终回答。

```sh
python "$S/desk.py" close book-work/check1
python "$S/finish.py" /input/case.json /app/output
```

没有适配版式时用明确 items、rect 和 reason，保留实际模板的母版关系。渲染失败先保留可编辑文件与证据，核查 audit.json 和工具路径。必要时用 make 的末参数 check 仅建稿，手填最终目录下的部分结果。分别列出材料缺失、证据不确定和执行错误，说明受影响页及复跑方法。
