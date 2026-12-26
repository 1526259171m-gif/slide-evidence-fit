# Slide Evidence Fit 4.0 底层接口与恢复

## 环境和输入

脚本来自本项目，运行时无网络请求。Python 3.10+，推荐 3.12 和 PyPI 的 python-pptx 1.0.2、Pillow 10+。本地可在虚拟环境中执行 `python -m pip install python-pptx==1.0.2 "Pillow>=10" "pypdf>=4" "pypdfium2>=4" "pdfplumber>=0.11"`。Linux 使用发行版的 LibreOffice Impress、Poppler 的 pdftotext 和 pdftoppm，或 PyMuPDF 1.23+。Windows 可选 Microsoft PowerPoint 加 pywin32。优先用现有运行时。缺包且不能安装时使用下方降级路径。

输入为可读的 .pptx 模板，必要时将 .potx 通过 Office 另存副本。模板须有真实版式及标题或内容占位符。提供一页样稿说明自定义区块、留白与品牌规范，标明纸张尺寸、允许的字体、层级、强调色和禁放区。仅有背景图时不宣称继承。保留不可改写的原件。所有相对文件路径从运行命令的工作目录解析，重跑用同一目录。输出用全新目录。

## 最小可运行示例

在空目录执行 `python /skills/weekly-skill/scripts/example.py auto`。脚本生成一份合成记录、两个旧页、一份含示例页的模板和一张比例测试图。它把颠倒的比较方向改正，生成图、表及原比例图片，检查可编辑内容、旧页和证据，并注入负例。仅测结构可省去 auto。示意输出为 `built/talk.pptx`、`built/plan.json`、`built/evidence.md`、`built/mapping.json`、`built/audit.json`，完整渲染时还包括 `built/talk.pdf`、`built/previews/001.png` 等以及示例专用 result.json。预计第三页提示低分辨率，负例报告缺字段 other 和越界。不得将示例带入正式案例。

下面是另一个一页的示意输入，沿用示例生成的文件。保存为 one.json 后执行 `python /skills/weekly-skill/scripts/compose.py one.json run1` 和 `python /skills/weekly-skill/scripts/review.py run1`。实际使用时从模板清点结果取索引。

```json
{
  "case_id":"illustration","audience":"实验室成员","budget":30,"count":1,
  "template":"demo-template.pptx","sources":{"s":"sample.txt"},
  "pages":[{
    "layout":1,"seconds":25,"claim":"B 的像素宽度是 A 的两倍",
    "notes":"同高条件下，600 除以 300 等于 2。像素比不能证明实物长度比。",
    "uncertainty":"未给出物理比例尺。","changes":"改用相同单位直接比较。",
    "refs":[{"src":"s","page":1,"loc":"第 1 行，像素宽度","quote":"Widths: A: 300 px. B: 600 px. Both heights: 200 px."}],
    "items":[
      {"idx":0,"text":"B 的像素宽度是 A 的两倍","pt":32,"min_pt":28},
      {"idx":1,"text":"A 宽 300 px，B 宽 600 px。两者高度均为 200 px。\n来源为合成记录第 1 行。","pt":22}
    ]
  }]
}
```

## 参数和版式决策

- 根节点 `budget` 是秒数上限，`count` 是最终页数，`sources` 把短代号映射到原文件。`start` 是起始 PPTX 路径。指定时每个旧页必须出现在新页 `"from":[1,2]` 或根节点 `"retired":{"3":"与旧页 2 重复"}` 中。拆页可复用旧页号。文字项目 `{"idx":0,"old":[1,2]}` 取第 1 页 shape_id 2，显式给 text 时可改写并保留出处。旧表、图不要以 old 压平，使用下方原生对象。重建原图前核对清单里的裁切比例，导出的是未裁切底图。
- `layout` 是清单跨所有母版的零基序号，`idx` 是占位符自身的编号，可能不连续。标题、正文、图、表优先放入同类型槽位。普通 OBJECT 槽会把原占位符标记与对象 ID 转给内嵌图片、图表或表格。重开后核查 idx 和所属版式。仅用坐标放置的对象记作 `native_slot=false`。固定页脚、日期、页码常不会被 python-pptx 自动复制，查看实际渲染。需要统一来源或页码时可设置根节点 `"footer":{"rect":[0.5,6.9514,9,0.3993],"reason":"样稿底栏","text":"{source}     {n}/{total}","pt":14}`，使用实测坐标。单页 `short_source` 替代首条定位，`footer:false` 跳过。切勿重复覆盖现有页码。
- `rect` 是相对左上角的 x、y、宽、高，单位英寸，配 `reason` 标记缺槽或分区原因。先从清单复制同角色内容区边界。在宽 W 的区域内排 k 张图，间距 g 取模板相邻列间距，单格宽 (W−(k−1)g)/k，等高或按比例居中，预留题注。先查母版标志和固定文字。缺必要槽先换兼容版式，禁止默认套空白页。
- 正文不指定 pt 时继承字号。指定时从 pt 每次减 1 至 min_pt，默认不缩。溢出估值基于中西文字宽，不涵盖字距、缩进和精确行高。优先压缩句子、调整分栏和段后距，再用模板允许的字号阶梯。模板未规定时试用标题 32→28、正文 22→18、图注 16→14 pt，投影复核。可设置 `space_after`（磅）、`level`（0–8）、`bold`。字号、颜色以明确规范为先，默认继承主题。检查 `fc-match` 的实际文件和导出字体子集。仅在缺字或指定替代时覆盖 `font` 和东亚 `ea`，如 Arial 与 Noto Sans CJK SC，先确认存在。必要时在工作副本里给 run 设置主题色，按模板实测对比度，文字要在灰度下可辨，不能只用红绿区分结论。
- `refs` 每条对应一项证据。`page` 是从 1 开始的 PDF 物理页或旧页号，纯文本用 1。`loc` 写印刷页、章节、图表面板、条件和行列。`quote` 给短而连续的原文。图像证据加 `"visual":true` 并写可见标签，在旁证记人工读图、OCR 置信度或不可判定原因。PDF 可用 `pdftoppm -f 4 -l 4 -r 220 -png -singlefile paper.pdf page4` 后按原图坐标取图，切勿误切图注与轴。CSV、Excel 核对表头、分组、分母、有效位和缺失项。按任务书要求保留材料全覆盖清单，注明每份材料采用或排除的依据。
- 每个非文本项目给 `label` 和从 1 开始的 `ref` 指向本页证据。label 是对象名或替代文字，另写可见图号、数据来源及题注。`{"idx":1,"image":"panel.png","label":"图 2b","ref":1}` 按 EXIF 旋正并等比放入，不裁切。低于 120 ppi 为启发式提示。矢量图先按目标尺寸高分辨率渲染，保留原矢量路径。需可编辑时从真实数据重建。
- `{"idx":1,"table":[["组","人数"],["A","12"]],"pt":18,"label":"表 1","ref":1}` 使用等宽列，可在工作副本中按长短调列宽。`{"idx":2,"chart":{"categories":["A","B"],"series":{"宽度":[300,600]},"unit":"px","minimum":0,"type":"COLUMN_CLUSTERED"},"label":"图 1","ref":1}` 带嵌入工作簿。类别长度必须与数值一致。格式 `"format":"0.0%"` 使用比例值。柱图从零开始，折线用 LINE_MARKERS 并核对类别间距。散点、不等距横轴、误差条、多轴或复杂图用对应原生类型另写数据层或保留论文原图，不能丢掉误差来简化。对照图注复核正负方向、置信区间、校正和样本层级。
- 可在页内增加 `decision` 描述金标准、可接受区间与取舍，`changes` 记录相对旧稿的动作，`uncertainty` 写研究局限和读图边界。`notes` 只写能口述的内容。构建会附主张、秒数、定位和局限。不要以方法学审计文字填满投影页。

## 实际检查与失败恢复

1. `sources.py 文件 输出目录` 将 PPTX 写成 inventory.json 并提取原图，PDF 和文本写成逐页文件。文本抽取支持 PyMuPDF、Poppler 或 pypdf。OCR 要看原图纠正。压缩重复文字和错误领域标签时记录依据。源缺失、证据冲突和工具失败分别写明，保留可查部分。
2. `compose.py 计划 输出目录` 在模板副本中去掉样稿与旧分节，按顺序建页。依赖 python-pptx 私有 slide id 与文字属性接口，升级后先跑 example。没有有效模板时不伪造来源。需要保留对象动画、链接、SmartArt 或原位编辑时，先看 [原位分支](workflow.md)。遇到脚本不支持的对象时，打开起始稿副本逐项修改原 shape 的 run、cell 或 chart.replace_data，避免赋值整页 text。不同模板且禁止重建时用 Office 的应用模板和重置版式，在受限环境记录未能迁移项目。对原位稿用 sources.py 再清点、单独调用 review.export 和 review.raster，独立制作新旧对应记录，别套用构建脚本的审计结论。
3. `review.py 输出目录 [auto|lo|powerpoint|check]` 用实际 Office 另存 PDF，并按约 115 dpi 生成 PNG。check 只检查结构。导出超时先在新输出目录关闭同名文件占用，核对字体与权限，必要时换渲染器。若无 Office，优先保留 PPTX、证据和失败日志，明确缺预览。没有 python-pptx 时可用现有 LibreOffice UNO 打开模板副本、复制目标样页并写入标题、文本与注释，导出 Impress MS PowerPoint 2007 XML 和 impress_pdf_Export，并用 zipfile 检查 relationships。不要用截图替代可编辑文件。
4. `mapping.json` 有首轮风险、耗时、文件散列和槽位映射。`audit.json` 有母版路径、主题散列、对象几何、图表读回值的比较结果、导出字体与文字缺失候选。接触表只定位异常。逐页对照 PNG 与证据，留意固定母版元素、图例、特殊符号和字体。自动重叠仅看已写对象矩形交集超过较小面积 2% 的情况，不判断装饰或旋转。PDF 提取会漏字或重排；字体子集前缀不等于字体替换。逐页写下“页号｜原稿→新稿｜主张与证据｜图表/备注｜渲染偏差｜修复与复验｜未决限制”。复查首尾页和中间全部页，复跑时按原路径还原输入并比对散列，比较语义与几何，不要求 ZIP 时间戳一致。
5. `finish.py case.json 输出目录` 对常见键列表或 properties 检查字段、当前文件散列、页数与预览，非零码需逐项核查。它不解释任意契约或验证学术结论。不得把程序返回码当作任务状态。按实际 output_contract 处理可选、空值、限定文件名和枚举，沿用任务书状态词。对失败页明确已完成范围、失败原因和后续复核动作。
