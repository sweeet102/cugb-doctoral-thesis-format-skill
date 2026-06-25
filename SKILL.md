---
name: cugb-doctoral-thesis-format
description: Use when editing, auditing, or finalizing university thesis DOC/DOCX files. Default: Jiangsu University undergraduate thesis (2026 template). Also supports CUGB doctoral thesis. Covers thesis templates, format detection reports, cover pages, declarations, abstracts, TOC, section breaks, headers, page numbers, headings, captions, formulas, punctuation, GB7714 references, and final Word submission.
---

# 大学论文排版（默认：江苏大学本科 2026 版）

## Overview

把论文排版当成 `Word 结构 + 检测系统` 问题处理，不只是刷字体。封面表格、摘要关键词分号、目录域、分节页眉、图表题、参考文献数量和全半角标点都会影响检测结论。

**当前默认学校：江苏大学本科毕业设计（论文）2026 版**。如需使用 CUGB 博士论文规则，告知我切换。

## Version Scope

本 skill 默认使用 `江苏大学毕业设计（论文）通用格式模板（理工农医教）2026版`。后续如果学校或学院发布新版模板、归档通知或检测规则，必须优先采用最新文件，并同步更新 `references/` 和检查脚本。

## Required Workflow

1. 先确认用户要做的是预检、局部修复，还是最终定稿。提示中已经指定本 skill 时，不要求用户重复学校全称。
2. 先读 `references/jiangsu-undergraduate-format-rules.md`，锁定模板和书写指南中的硬规则。
3. 如果用户给了格式检测报告，继续读 `references/jiangsu-detection-failure-modes.md`，按严重/错误/提醒分层处理。
4. 编辑前复制出新文件版本，不覆盖原论文；修改后输出改动清单。
5. 如果输入是旧版 `.doc`，先转成 `.docx`。Windows + Word 环境优先用 `scripts/convert_doc_to_docx_with_word.ps1`。
6. 先跑诊断：
```bash
python3 scripts/extract_jiangsu_docx_format.py path/to/thesis.docx
python3 scripts/check_jiangsu_undergraduate_docx.py path/to/thesis.docx
python3 scripts/precheck_jiangsu_undergraduate_thesis.py path/to/thesis.docx --output-dir output_dir
```
7. **优先使用渐进式修复脚本**，按安全顺序逐项修改：
```bash
python3 scripts/fix_jiangsu_undergraduate_docx.py path/to/thesis.docx
```
也可只跑某几步（如 `--step margins,styles,headings`）。脚本只改样式定义、清除 run 级覆盖、加分页符、修关键词标记，不直接碰段落内容。

8. 修复脚本覆盖不到的问题时，手动修：
   - 封面个人信息（占位符替换为真实信息）
   - 页眉/页脚（前置罗马页码 + 正文阿拉伯页码，需在 Word 中操作）
   - 目录域更新（Word 中 `Ctrl+A` → `F9`）
   - 交叉引用、公式编号、图表位置
9. 最终导出 PDF 或截图复核关键页：封面、原创性声明、摘要、目录、第 1 章首页、每章首页、图表密集页、参考文献页、致谢页。

## Modification Strategy

修改文档时应遵循以下原则，避免格式混乱：

1. **样式优先**：优先修改 Word 样式定义（`doc.styles['Heading 2']`），而不是逐个 run 改字体。样式级别的修改会让所有使用该样式的段落自动继承。
2. **清除 run 覆盖**：如果段落 run 上有显式的 `rFonts`/`sz`/`b` 元素，它们会覆盖样式。修改样式后必须清除这些 run 级别的覆盖，样式才能生效。
3. **分页符不与分节符叠加**：如果段落已经因为分节符而另起新页，不要再加 `page_break_before`，否则会出现双倍跳页（空白页）。先检查前后段落是否已有 `sectPr`。
4. **逐步骤验证**：每改一步都在 Word 中确认效果，不要批量改完再回头看。
5. **改风格不碰内容**：只改字体、字号、行距、缩进、分页、页边距，不改段落文字本身（关键词标记 `Key words` → `KEY WORDS:` 是例外）。

## Hard Rules

- 以当年学校/学院最新通知为准；不要把 2026 版资产当成永久有效的规范。
- 模板页面为 A4 纵向，页边距上 2.54 cm、下 2.54 cm、左 2.22 cm、右 1.95 cm，页眉距边界 1.5 cm，页脚距边界 1.75 cm。
- 封面为表格格式，字段四号宋体：学院名称、专业班级、学生姓名、学生学号、指导教师姓名、指导教师职称。
- 页眉从原创性声明开始。前置部分（声明/摘要/ABSTRACT/目录）左侧章节名+右侧 `江苏大学本科毕业设计（论文）`；正文仅右侧 `江苏大学本科毕业设计（论文）`。小五号宋体。
- 前置部分页码用罗马数字（Ⅰ、Ⅱ、Ⅲ），正文从绪论开始用阿拉伯数字，小五号 Times New Roman 居中。
- 中文摘要≥400 字，关键词 3-5 个，**用中文分号 `；` 分隔**。
- 英文摘要合打一页，所有英文数字用 Times New Roman。英文关键词标记必须为 `KEY WORDS:`（全大写），关键词用英文分号 `;` 分隔。
- 目录一级（章标题）：黑体四号；二级/三级：宋体小四，左缩进 2/4 字符。
- 正文章标题：`1 绪论`，黑体小二（18pt）居中，段前段后 1 行。每章另起一页。
- 二级标题：宋体四号（14pt）加粗左对齐；三级标题：宋体小四（12pt）加粗左对齐。
- 正文段落：小四（12pt），中文宋体+英文数字 Times New Roman，1.5 倍行距，首行缩进 2 字符。
- 图题在图下方，表题在表上方，五号（10.5pt）宋体，无首行缩进，末尾不加标点。编号按章连续。
- 参考文献 ≥15 篇，外文 ≥2 篇，每条以 `.` 结束。GB/T 7714-2015。英文参考文献标点后加空格（`-` 除外）。
- 中文段落使用中文标点；英文段落和英文参考文献按英文标点规则处理。

## Modification Boundaries

- 当前脚本以检查、汇总和定位问题为主；修改由 agent 基于报告另存新文件后执行，不直接覆盖原稿。
- 适合自动或半自动修改：页边距、页眉页脚文本、常规段落样式、标题样式、图题表题样式、参考文献段落格式、明显空段、部分全角/半角标点。
- 必须谨慎修改：封面个人信息、目录页码、交叉引用、公式编号、图片位置、横向页、页末大空白、图题是否与图片分离。
- 不要承诺"一键通过"。学校检测系统的隐藏规则、Word/WPS/PDF 渲染差异、人工审美问题，只能通过最终 PDF 和学校检测报告复核。

## Quick Commands

这些脚本主要用于预检，不会直接改写论文文件。`fix_jiangsu_undergraduate_docx.py` 例外——它会复制原文件后修改副本。

旧版 `.doc` 转 `.docx`：
```powershell
powershell -ExecutionPolicy Bypass -File scripts/convert_doc_to_docx_with_word.ps1 -InputPath path/to/input.doc -OutputPath path/to/output.docx
```

提取结构和样式：
```bash
python3 scripts/extract_jiangsu_docx_format.py path/to/thesis.docx
```

启发式格式检查：
```bash
python3 scripts/check_jiangsu_undergraduate_docx.py path/to/thesis.docx
```

一键本地预检报告：
```bash
python3 scripts/precheck_jiangsu_undergraduate_thesis.py path/to/thesis.docx --output-dir output_dir
```

渐进式修复（推荐）：
```bash
# 完整修复
python3 scripts/fix_jiangsu_undergraduate_docx.py path/to/thesis.docx
# 只修页边距+标题样式
python3 scripts/fix_jiangsu_undergraduate_docx.py path/to/thesis.docx --step margins,styles,headings
# 只加分页
python3 scripts/fix_jiangsu_undergraduate_docx.py path/to/thesis.docx --step breaks
# 查看所有步骤
python3 scripts/fix_jiangsu_undergraduate_docx.py --list-steps
```

带学校 HTML 检测报告一起汇总：
```bash
python3 scripts/precheck_jiangsu_undergraduate_thesis.py path/to/thesis.docx --detection-report path/to/format-report.html
python3 scripts/summarize_jiangsu_detection_report.py path/to/format-report.html
```

## Resources

### 江苏大学本科（默认）

- `references/jiangsu-undergraduate-format-rules.md`：江苏大学本科论文结构、页面、封面、摘要、目录、正文、图表公式和参考文献规则。
- `references/jiangsu-detection-failure-modes.md`：预期高频扣分点和修复顺序（待真实检测报告补充）。
- `references/jiangsu-revision-playbook.md`：从草稿到检测合格的推荐处理流程。
- `scripts/extract_jiangsu_docx_format.py`：提取 section、页眉页脚、段落、表格和样式概览。
- `scripts/check_jiangsu_undergraduate_docx.py`：按江苏大学 2026 模板做启发式检查。
- `scripts/fix_jiangsu_undergraduate_docx.py`：**渐进式修复脚本**——样式优先、清除 run 覆盖、分页符/分节符不叠加。每步独立、可单独运行。
- `scripts/summarize_jiangsu_detection_report.py`：汇总学校格式检测 HTML 报告。
- `scripts/precheck_jiangsu_undergraduate_thesis.py`：一键生成 Markdown/JSON 本地预检报告。
- `assets/jiangsu-undergraduate-thesis-template-2026.docx`：江苏大学 2026 版本科毕业设计（论文）通用格式模板。

### CUGB 博士（备用）

- `references/cugb-doctoral-format-rules.md`：CUGB 博士论文规则。
- `references/cugb-detection-failure-modes.md`：CUGB 检测报告高频扣分点。
- `references/cugb-revision-playbook.md`：CUGB 定稿排版顺序。
- `assets/cugb-doctoral-writing-guide-2021.doc` / `.docx`：2021 版 CUGB 博士论文书写指南。
- `assets/cugb-doctoral-thesis-template-2021.doc` / `.docx`：2021 版 CUGB 博士论文模板。
- `scripts/check_cugb_doctoral_docx.py`：CUGB 博士启发式检查。
- `scripts/precheck_cugb_doctoral_thesis.py`：CUGB 博士一键预检。
- `scripts/summarize_cugb_detection_report.py`：CUGB 检测报告汇总。
- `scripts/convert_doc_to_docx_with_word.ps1`：使用 Microsoft Word COM 将旧 `.doc` 转成 `.docx`。
