# 多页构建与复核说明

## 最短路径

安装和底层参数见 [guide.md](guide.md)。在一个空目录里运行 `python /skills/weekly-skill/scripts/regression.py auto`，得到 clean.json（完整示例输入）、fault.json（人为错误）、before.json、before-audit.json 与 out/（示例输出）。省略渲染时用 check。测试目的仅为理解接口和验证本机依赖。正式任务不要跑测试耗费预算。

## 输入清点与证据

```sh
S=/skills/weekly-skill/scripts
python "$S/workflow.py" scan /input index
python "$S/workflow.py" preview template.pptx sample
python "$S/workflow.py" clip paper.pdf 4 0.12,0.21,0.88,0.62 panel.png
python "$S/workflow.py" build plan.json /app/output
```

scan 给每个实物独立编号。PDF 每页对应 p0001.txt 等，查找命中后回到原页。DOCX 段落提取不含所有图表或公式，使用实际文档复核，保留原件与派生文本的对应。clip 的四个数依次是相对页面的左、上、右、下坐标，输出 252 dpi PNG 及同名 .json 记录。选择边界前看原页，裁切后检查图注、全部坐标、图例、显著性与脚注。图片项目 ref 指向 PDF 的正确物理页，脚本将比对源文件、页码与截图散列。原图和 PDF 的物理页、印刷页不一定相同。

每页 refs 中必须有 src、loc 和 quote。没有 page 时从该来源查找唯一命中页；若歧义，须选择正确页，不能默认第一处正确。多个结论用多条 refs，给短引文和面板/行列，必要时在页内 decision 写明主张→证据、范围与采用理由。材料全集写到 sources，排除说明例如 `"excluded":{"supp":"附表只给筛查流程，不含终点数据，见 S1"}`。材料要求全覆盖时不能用排除替代研读。多行 OCR、图像证据、DOCX 及电子表格原件无法可靠全文匹配时明确视觉核验状态，原文件和派生表双向定位。

calc 是可选复算表。每项写 name、op、inputs（顺序固定为 a、b）、result、refs（从 1 开始的证据序号）、tolerance（绝对容差，默认 0，按显示精度说明依据）、suffix（显示百分号时为 %）。支持 difference 为 a−b，ratio 为 a/b，percent 为 100a/b，relative_percent 为 100(a−b)/b，另有 sum 和 product。百分数输入用引文显示值，百分点之差直接相减。零分母不能计算。不能据汇总量推个体效应；均值、区间、离散度、样本量和显著性各有含义，未报告的数值不要填零。校验只检查数值出现与算式，仍须查组别、处理顺序、单位、基线、条件和因果边界。图号、年份、样本编号、取整及范围等可能被标记。不要为消除提示添加虚假引文。

## 模板与原位编辑

优先选以下一种页面写法，混合使用时每页只选一种。

- **blocks 模式**。每页零至三个正文块，可用字符串、text、image、table、chart。claim 默认兼作标题，可用 title 单独指定。按角色、标题宽度、横竖排、块类型、可用面积和重叠情况筛选槽位。cover 优先居中标题与副标题。可传 layout 固定明定版式，或 master 指定清单中的母版部件路径。必须竖排时 vertical=true 并指定原生竖排版式。只有单个内容槽时可用 weights 数组在槽内分栏。竖排、板式上的图案与独立样页装饰需要再看预览。selection 记录选择和替代候选。
- **items 模式**。用 [版面参数](guide.md) 明确 layout、idx 或 rect 与 reason，自己提供标题。除缺槽和特殊图注外优先继承槽位。多图不要覆盖在同一占位符中。表格 widths 是各列相对权重，如 [2,1,1]。颜色可用主题枚举名 DARK_1、ACCENT_1 等，align 可用 LEFT、CENTER 或 RIGHT。仅明确需要时设置。auto_footer 会在模板底栏添加来源和页码，模板自带页码时关掉，或改用 footer 自定义定位。封面单页 footer=false 可以跳过。
- **native_edit 原位模式**。要求 start 与 template 的画布尺寸、版式、母版和主题相符，不能调序增删页。仅修改指定对象与讲者备注；必须通读未改对象和旧稿备注并保留必要信息。根节点设置 `"native_edit":true`，每页写 `"from":[原页号]`、旧稿清单的 layout 以及 items。用 target 引用原 shape_id。例如 `{"target":2,"before":"原题","text":"校订标题","keep_runs":true}`，before 防止改错，keep_runs 适用于段落数不变、每段仅一个 run 的文字。保留旧表尺寸用 target 加 table，保留分类图结构用 target 加 chart，均需 label、ref。表内更新过的单元格可能需要恢复局部样式。其他原对象写到 keep_ids，再核对图像、链接、遮挡和动画。保留对象的顶层文本参与 PDF 全页检索，嵌套对象需单独检查。组内、嵌套或复杂公式请逐一编辑验证。若模板不同，关闭 native_edit，按原页和对象映射迁移内容。不要谎称完整保留旧对象。

## 随模板迁移背景标识

先看模板的预览和 inventory.json。以零基 layout 编号选版式，母版与版式中已有的标识会随它继承。样页另放的图标、页眉色条或固定文字可用根节点 `"samples":{"3":{"page":1,"ids":[5,6]}}` 选取。这里 3 是目标版式编号，1 是模板页号，5 与 6 是该页顶层形状 ID。单页用 `"sample":{"page":1,"ids":[5,6]}` 自动选取该样页的版式，`"sample":null` 跳过全局规则。背景和内容的 Z 顺序需要看导出预览。只允许同一版式、无外链的静态图片、普通文本框与自选图形，复制时重建图片关系并保留裁切、位置与原样式，重开后校验散列。禁止复制样页上的范例数据、动态页码和旧人名。成组、带动作或跨版式对象改用人工映射。原位模式不使用此规则。

默认生成新的讲稿。需要保留旧稿备注时逐页核实内容，再用 `"preserve_notes":true` 把 from 中各页的原备注附到新讲稿后。时间预警按每分钟 220 个汉字或 130 个英文词粗估新讲稿，超出排定时间 15% 时提示试讲。讲者读公式、切换图表和互动的用时另行核算。

## 逐行定位与逐格复核

输入表的第一列应是组名，图表以 categories 为组名。把实际短表或带行名的连续文本放入本页 ref 的 quote，保留换行。若正文分散，给表格或图表项目增加 `"row_refs":[2,3]`，每个数据行或类别引用一条本页证据，排除表头。各引文从组名开始并仅含本组数据，例如第一条为表题，第 2、3 条分别为 `A,300` 和 `B,600`。逐行与主引用一起检查。不同年份、不同条件下重复的组名应补上原有条件并复核。图表使用 Excel 百分比格式时序列写小数，原文引文保留百分号。

review.json 的 numerics.bindings 列出逐行定位、未命中数字和单位。matched 表示数字出现在行内，mismatch 提醒核对交换或单位，unresolved 要求回到原表。多列顺序、显著性、区间端点和分母仍需逐列核验。audit.json 的 region_checks 使用实际行高列宽比对导出件，cell_mismatches 中的行列号从 1 开始且含表头。跨格注释、合并单元格和不可提取文字需要看 PNG 复核。

## 导出、记录与提交

### 列名、单位和读图检查

- 表格和类别图的主引用尽量指向 CSV/TSV，第一列是组名，第一行为标题。脚本用文件里的原值独立查找每行和每列。其他材料只解析引文中列数一致、以制表符、竖线、逗号或分号分隔的矩形表。source_rc 从 1 开始，按非空记录计数并包含表头，target_data_rc 只数数据区。依据 notes_only_unanchored 核对讲稿中新出现的数值。
- 例如图表序列为「早期」「晚期」，源列为 Early、Late，在项目中并列写 `"label":"图 2","ref":1,"source_columns":["Early","Late"],"pt":16`。同名列、缺值、歧义组名、单位换算与非矩形表须逐项回查。没有 cells 记录表示没有逐格证据。数字相同也要看分母、时间窗与单位。CSV 整表只有一页，loc 写实际行列。DOCX 文本按一份逻辑单元核验，loc 另写章节和段落。
- style.chart.pt 设新建图的坐标、图例字号。chart.legend 默认 BOTTOM，可设 RIGHT，关闭覆盖绘图区。指定坐标单位用 chart.unit，无轴图请改用图注。真实 PDF 中 pdf_fonts、pdf_pt_range 按对象区域提取，Poppler 降级时无逐区字体。旋转文字可能拆字，低于指定下限的 94% 会提示。检查字体子集名称、上标和旋转轴，避免把字形度量差异直接判成字号错误。
- appearance 为源图与导出图区域缩到 32×32 的粗略差异。忽略透明像素，RGB 平均绝对差超过 12 或灰度差至少 40 的面积超过 6.5% 时提示。阈值仅用于查错，细线、小字和局部修改须放大复核。源图为独立图片时再比文件散列，原图经过必要变换须写原因。

### 从页码回到来源

默认从工作区 index/catalog.json 按文件散列读取页数，可用计划根字段 catalog 改路径。dossier.json 的 cited_on 将原页映射到汇报页，uncited_ranges 只说明哪些页没有直接引用。对照 input_files_outside_map 排查漏读附件。多篇文章按各自研究对象、实验和限制分别记录，再写综合判断。不得为了消除未引范围而添加无关引文。

`python "$S/handoff.py" prepare /input/case.json "$O" review1` 在全新工作目录生成草稿。填写两个文件，按原任务逐字段检查类型、枚举值、路径和案例编号，再执行 `python "$S/handoff.py" commit /input/case.json "$O" review1`。仅写入本地结果。发现版本错位、检查缺项或未渲染会拒绝覆盖。重建后用 review2 重新核对。若无法导出，保留 PPTX 并手动写真实部分结果，报告错误信息和受影响页。

### 检查顺序

build 按计划构建、重开、渲染、核对及写报告。Linux 默认调用 LibreOffice，Windows 可用 PowerPoint。无法渲染可调用 `build plan.json out check` 保留部分成果。失败时查 audit.json，重新构建前把旧导出与当前稿分开保存。避免把旧 PDF 或前轮 inspection.json 当成新结果。脚本读取当前工作目录下的相对路径。原始计划和全套输入留在工作区，输出 plan.json 为已解析版本。使用原始计划重跑，保留首轮 review.json。报告中的 build_s 和 review_s 分别记录主要构建及重开导出阶段，不包括全程模型时间。

1. 打开 review.json 和 review.md，核对每页与未引用材料。物理检测优先 PyMuPDF，次选 pdfplumber 或 Poppler 的 pdftotext -bbox。它检查原始文本框在实际 PDF 同一区域内能否找回文字，溢出 3 pt 以上作提示。图像检查在有图片坐标的引擎中计算重合率，低于 85% 时回看，另查渲染区域是否近乎纯色。背景通栏、纯色条和复杂裁剪会误报；未报错也不能跳过视觉核验。整页 PDF 文字可搜到仍可能是错位。图标、坐标轴和表格文字必须人工或视觉模型逐页看。
2. 先改不实结论、错位图号和缺失依据，然后修布局。标题挤压先简化或改宽标题版式，正文挤压先移细节到备注，保留条件与数值。按模板允许的字号下限调整。图表以投影尺寸读图例，必要时用同一张图的清晰分面，加原图定位。字体不可用时核实 fc-match、原主题和导出子集，记录替代及断行变化。重跑后 review.previous 有上轮摘要。对比相同输入和同一渲染器下的变动，避免把不同样例或总页数减少当成增益。
3. 对照旧页、原图、模板和最终 PNG 签核。按实际结果写 inspection.json，格式示意见下方。两个散列从最后的 review.json 复制，pages 按 1 至 N 排列，science 写结论、证据与可接受边界，render 写预览对应、字体/图形/留白偏差和未核验项，action 写问题、改动与复验。不能查看时明确该限制，不得自动填“通过”。
```json
{"pptx_sha256":"实际散列","pdf_sha256":"实际散列","pages":[
  {"page":1,"science":"来源定位及核对结论","render":"实际看到的版面证据或未检原因","action":"改动、复验和保留风险"}
]}
```
4. 将正式任务书 output_contract 对应的内容写入 result.json，文件路径按真实要求填写。finish.py 检查常见字段、部分嵌套类型、枚举、数组长度与文件版本，不是完整的 JSON Schema 验证器。若输出有额外限制，把内部检查目录放在工作区，只复制准许文件，保留必要的页级证据。签核、结果文件和最终 PPTX 需要同一版本。
