# Slide Evidence Fit 5.0　科研汇报换模板后，如何核对每一页

## 好任务

一份组会稿把预热后的平均偏差从 6 mV 错写为 8 mV。两者都在论文里，搜索数字发现不了错误。稿件又把固定顺序下的观察写成了普遍因果效应。换成宽屏模板后，原图下方“仅一台仪器”的注释也可能被裁掉。任何一项都会改变听众对结论的理解。

本作品解决一项具体工作。给定论文、图表、目标模板和可选起始稿，将汇报迁入真实版式，使报告人能沿着结论找回期望的行列、图注、原文和原页去向，并检查保存与导出后是否仍然成立。

## 好作品

[Skill 入口](SKILL.md)面向执行任务的 Agent。[工作台说明](references/desk.md)介绍三条命令与输出，[模板接口](references/guide.md)列安装、参数和版式恢复，[进阶说明](references/workflow.md)涵盖原位修改、样页标识、裁图与核验。无需联网服务或作者机器上的文件。

### 实际调用

```sh
cd /app/work
S=/skills/weekly-skill/scripts
python "$S/desk.py" index /input
# 按原文与任务约束编写 book.json
python "$S/desk.py" make book.json /app/output
# 核对每页真实渲染，补全最新 check 目录中的结果和检查记录
python "$S/desk.py" close book-work/check1
python "$S/finish.py" /input/case.json /app/output
```

1. index 识别真实附件、版式、样页、旧页标题、图形编号、原文页和行号。Agent 负责核对材料范围、冲突、研究主线、听众、页数和时长。引用可以只写一次，在多页使用同一证据代号，具体页号和原文由脚本回读。
2. make 将主张、证据、讲稿和旧页来源转为对象计划。目标模板提供母版、版式、主题与占位符。文稿保留可编辑文字，数据表保留单元格，类别图附嵌入工作簿。原图按容器等比放置，PDF 取图保存页码、原件与裁片散列和区域。页级引用保存在备注与 dossier.json。
3. comparison.json 用同一套规则检查旧稿和成稿。设计匹配要求尺寸一致，版式和母版 XML、主题及直接引用的图像内容一致。旧页可拆分、合并或带理由删除。speaker.md 按播放顺序列出时间、讲稿、证据、取舍和待核项。review.json 核对讲稿数字、行列归属、复算、引文和前次问题。audit.json 记录导出引擎、文字区域、字号、字体、图片、单元格和逐页 PNG。
4. close 用实际文件、版本和检查记录填入契约所需的字段。它拒绝空检查、过期的计划和不一致的文件。没有运行视觉核验时不能宣称已通过。材料缺失或导出失败时保留真实部分结果，说明影响和补救路径。

### 最小可复现实例

在空目录运行 `python /skills/weekly-skill/scripts/seminar.py auto`。依赖 Python 3.10+、python-pptx 1.0.2、Pillow 10+、PDF 文本及栅格工具、LibreOffice Impress 或 Windows PowerPoint。仅该合成样例需要额外的 `python -m pip install "reportlab>=4"`。无渲染器可改用 check，只检查结构。

**示例输入**由 [seminar.py](scripts/seminar.py) 本地生成，包含两页模拟报告、CSV、五页 4:3 旧稿、16:9 目标模板、六页 180 秒的任务契约与 book.json。**示例输出**位于 out 下，包含 talk.pptx、talk.pdf、逐页 PNG、讲稿、对照和证据。脚本留出待核草稿，供使用者查看原件和预览后练习真实复核。

在 book-work/check1/inspection.json 填写每页 science、render、action 后，在同目录 result.json 中写出本次判断。下方是该示例的字段示意，状态需符合实际，不能照搬到正式任务。

```json
{
  "case_id":"synthetic-calibration",
  "status":"partial",
  "summary":"后测平均偏差较前测低 2 mV。固定测试顺序妨碍因果解释。",
  "slides":"@pages","source_map":"@sources","changes":"@changes",
  "artifacts":"@artifacts","limitations":["仅一台仪器，未报告区间。"]
}
```

执行 `python /skills/weekly-skill/scripts/desk.py close book-work/check1` 与 `python /skills/weekly-skill/scripts/finish.py input/case.json out`。查看 out/result.json，数组和对象应已展开。旧稿第 3 页对应新稿第 3、4 页。真实任务使用组织方原件和原字段。

## 好效果

### 同一份计划能否完成旧稿和原图的联合迁移

复跑环境为 Windows、Python 3.12.16、python-pptx 1.0.2、PowerPoint 16 和 pdfplumber 0.11.9。使用相同的示例工作目录、输入、计划和结构检查模式。在该示例目录执行以下两行，其中 OLD 是 [4.0 发布源码](https://github.com/1526259171m-gif/slide-evidence-fit/tree/b272f9e5f45ef9b91d5669e33c51f4999f119b00) 的 scripts 路径，S 是本版 scripts 路径。

```sh
python "$OLD/workflow.py" build book-work/input-plan.json previous check
python "$S/workflow.py" build book-work/input-plan.json revised check
```

4.0 保存了可编辑稿，但遇到带旧页来源的论文插图后，汇总函数将旧页列表替换为图片路径，随后在读取长度时抛出 TypeError，未写出 review.json。5.0 分开保存两者，写出完整六页报告。check 模式均不评价导出。

### PowerPoint 实际回放

| 核对指标 | 起始稿 | 5.0 成稿 | 复核位置 |
| --- | --- | --- | --- |
| 严格匹配目标设计的页 | 0/5 | 6/6 | comparison.json 的 designs 和 matching_layouts |
| 有讲稿的页 | 0/5 | 6/6 | 重新打开 PPTX 读取备注，与 speaker.md 对照 |
| 含越界对象的页 | 1 | 0 | 同一边界检查，按对象 ID 定位 |
| 编辑和证据 | 旧稿预热值误写 8 mV | 6 mV，保留 8 mV 冷启动基线，差值 2 mV | 原 CSV、原生表、复算和原图均可相互核查 |

在六页成稿中，11 次引文定位均命中，4 个数据单元格符合来源。PDF 表格的 9 格可在对应区域读回。导出 6 页 PDF 和 6 幅逐页 PNG，14 个内容对象保持原生占位符联系。版式初选曾将 3 张正文页放入章节版式，标题位于段落下方。修正规则检查版式类型、标题上下关系与正文容量，复跑后三页均采用上标题的正文版式。讲稿估读 153.2 秒，180 秒分配中保留指图和停顿时间。完成实际检查后，练习契约验证为 0 结构错误。改动 book.json 后尝试沿用旧检查记录会被拒绝。

另可在不同空目录运行 `challenge_checks.py auto`、`roundtrip.py auto`、`regression.py auto`、`example.py auto`。它们分别注入同组早晚列互换、跨组互换、错误倍数与溢出、旧页遗漏与导出问题。列互换例中，仅按行检查漏掉的 4 个位置可以按列名全部定位。上述数据只来自合成样例。旧稿是结构检查的参照，平台基础 Agent 与 Skill Agent 的正式增益由组织方测量。

### 适用边界与维护

复杂图表、动画、组合标识、跨栏 OCR、公式、未嵌入字体和不唯一的行列均应回看原件。版式 XML 重新序列化可能造成严格匹配失败。抽样对比度和低分辨率图像差异只能筛查，无法证明细字清晰、统计推论成立。升级依赖后应重跑示例，保留版本与偏差记录。反馈可在仓库附最小脱敏计划、错误页号、导出引擎和版本，不附未公开论文。
