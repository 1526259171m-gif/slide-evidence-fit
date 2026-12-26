# 案例工作台

## 三个命令

1. 在工作区执行 `python /skills/weekly-skill/scripts/desk.py index /input`。简表 index/brief.md 按文件列出标题、槽位、图表和章节候选。它只提供线索。逐份看 index/NN/lines.txt、inventory.json 与实际文件。PDF 和 CSV 的行号包括空行，PDF 用物理页。数据表若换行复杂，改用逐行短引文。DOCX 按段落读实际原件。不得把文档转成图片后当作可编辑稿。
2. 执行 `python /skills/weekly-skill/scripts/desk.py make book.json /app/output`。可用末参数 lo、powerpoint 或 check。工作目录生成 book-work/input-plan.json、裁片及来源、check1 等复核草稿。book.json 沿用 [底层参数](guide.md)，额外支持 case、evidence、cite、body、panel、source_review、timed_talk。根级 case 是题目 JSON 路径。evidence 保存在工作区，裁片采用 252 dpi。每一条带行号的引用均从实际源文件重新提取。按页的 refs 与 cite 二选一。使用 body 时写字符串，blocks 为列表。图表项目内 ref 可使用本页 cite 中的代号。calc.inputs 顺序为被减数与减数或分子与分母。复核 notes 的读速，完整定时讲稿可启用 timed_talk，估算少于预算 65% 时查看是否预留了演示时间。禁止仅用时长标签证明满足要求。
3. 修改最新复核目录中的两个 JSON 后执行 `python /skills/weekly-skill/scripts/desk.py close book-work/check1`。重跑后编号递增。close 检查并写入两个结果文件，不发起网络请求。手工改最终稿后原散列失效，优先改输入计划并重新生成。

## 输出字段和插入方式

只在字段含义和类型与原契约一致时，用以下字符串作为 JSON 值，支持嵌套。它们不会猜测题目中特有的键。close 后复查枚举、数组元素和相对路径。原任务要求短字符串时写实际结论，不能嵌入对象代替。

| 值 | 展开后的数据 |
| --- | --- |
| @pages | 按汇报页排列，含 page、role、claim、notes、seconds、sources、objects、uncertainty、change、preview 与 flags |
| @notes | 按页的 page、seconds、notes |
| @sources | 以来源代号为键的文件散列、页数、原页到目标页索引及未引范围 |
| @changes | 原页、原标题与新版目标页的主张、改动、证据或移除原因 |
| @artifacts | 实际存在的文件，以输出目录为基准的 path 与 sha256。为防自引用不包含 result 和 inspection |
| @render | 引擎、PDF 页数、导出散列和全局提示。逐页问题看 audit.json |
| @inspection | 真实填写的逐页复核记录 |
| @comparison | 旧稿和成稿的结构测量、迁移清单与 source_review |

## 对照与判读

comparison.json 对原稿和成稿按同一方法，检查画布、真实版式与母版 XML、主题、直接引用的图像。相同只意味着结构一致。重新序列化也可能产生差异，回看 PPTX 内的实际关系和渲染。原稿页数变化时按迁移清单比较，不能把多写几页当作质量提升。没有原稿时 before 为 null。

audit.json 的 ink_sample 来自真实渲染，对每个文本区抽取最多 12 个 PDF 词框的像素，计算线性亮度的 97% 与 3% 分位之比，亮度各加 0.05。中位数低于 3 时提示。渐变、细字、图文混排和字体替代都可能影响结果。它是筛查信号，不代表通过无障碍认证。必须放大看原图、图例、下标和实际投影大小。

## 恢复

- 证据短语多页命中时改成确定的行范围。PDF 跨栏提取错序时回看原页，分段引用或用视觉证据说明。
- 指定模板不存在时报告缺失，不得把旧稿配色充作新模板。题目允许自定替代方案时说明其范围。输入和中间计划放在输出之外。
- 图像或表格失败时先修 ref、素材路径、页码和坐标。母版缺少匹配占位符时参考 [显式位置与样页规则](workflow.md)。段落过密时保留数值和限定，移出次要推导，拆页须符合固定页数。
- 完整导出前不能宣称成功。有部分产物但 close 不通过时，检查大纲、页号、文件、散列和契约键。不能修复时保留部分交付，按任务规定的类型和枚举手工写清缺失项与复核路径。
