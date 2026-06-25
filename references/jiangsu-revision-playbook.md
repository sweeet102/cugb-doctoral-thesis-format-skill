# 江苏大学本科论文定稿排版顺序

## 1. 建立工作副本

- 复制原论文，文件名加日期或 `format-pass`。
- 关闭 Word 中正在打开的同名文件，避免锁文件。
- 如果源文件是 `.doc`，先转成 `.docx` 再处理。

## 2. 先诊断，不先批量修改

运行诊断脚本：
```bash
python3 scripts/extract_jiangsu_docx_format.py thesis.docx
python3 scripts/check_jiangsu_undergraduate_docx.py thesis.docx
python3 scripts/precheck_jiangsu_undergraduate_thesis.py thesis.docx --output-dir precheck-output
```

重点看：
- section 数量、页边距（上 2.54、下 2.54、左 2.22、右 1.95 cm）。
- 页眉页脚：前置部分左栏章节名+右栏"江苏大学本科毕业设计（论文）"，正文右栏即可。macOS 下通过 ZIP 中的 `header*.xml` 可离线查看。
- 封面是否含标准字段（学院名称、专业班级、学生姓名、学生学号、指导教师姓名、指导教师职称）。
- 目录是否为 Word 域。
- 标题是否有编号空格和错误缩进，各级标题字体是否正确。
- 图题、表题、参考文献编号是否连续。

## 3. 优先用渐进式修复脚本

**大部分结构性修改交给脚本**，避免手写逐段修改导致格式混乱：

```bash
# 完整修复（推荐）
python3 scripts/fix_jiangsu_undergraduate_docx.py thesis.docx --output thesis_fixed.docx

# 分步修复（逐步确认）
python3 scripts/fix_jiangsu_undergraduate_docx.py thesis.docx --step margins
python3 scripts/fix_jiangsu_undergraduate_docx.py thesis.docx --step styles
python3 scripts/fix_jiangsu_undergraduate_docx.py thesis.docx --step headings,breaks
python3 scripts/fix_jiangsu_undergraduate_docx.py thesis.docx --step keywords,refs,cover
```

脚本采用的策略：
- **样式优先**：修改 Heading 1/2/3 的样式定义，不逐 run 改字体
- **清除 run 覆盖**：删除 run 上的显式 rFonts/sz/b，让样式定义接管
- **分页不叠加**：已有分节符的段落不再加分页符，避免空白页
- **每步独立**：每步修改一种东西，可单独运行或跳过

## 4. 修前置部分

- 封面用模板表格格式，字段为四号宋体。
- 中文关键词 3-5 个，用中文分号 `；` 分隔。
- 英文关键词标记必须为 `KEY WORDS:`（全大写），用英文分号 `;` 分隔。
- 摘要标题为论文题目（黑体三号居中），"摘要"二字黑体四号首行缩进 2 字符。

## 5. 修正文和图表

- 标题编号与标题之间补 1 个空格。
- 标题段落去掉正文首行缩进。
- L1（章）：黑体小二 18pt 居中；L2：宋体四号 14pt 加粗左对齐；L3：宋体小四 12pt 加粗左对齐。
- 正文段落：小四 12pt、中文宋体+英文数字 Times New Roman、1.5 倍行距、首行缩进 2 字符。
- 图题在图下、表题在表上，均无首行缩进。
- 核对图、表、公式编号连续性。

## 6. 修参考文献

- 正文引用上标和参考文献列表编号分开处理。
- 不少于 15 篇，外文不少于 2 篇。
- 按 GB/T 7714-2015 补齐出版地、页码、年卷期。
- 每条参考文献以 `.` 结束。
- 英文参考文献保留英文标点和逗号后空格（起止页码中 `-` 不加空格）。

## 7. 最后一轮更新字段

- 在 Word 中全选更新域。
- 更新整个目录。
- 更新交叉引用、页码和图表目录（如有）。
- 导出 PDF 后抽查封面、原创性声明、摘要、目录、每章首页、偶数页页眉、图表页、参考文献页、致谢页。

## 8. 再跑学校检测

- 先处理严重和错误。
- 提醒项只要不是误报，也尽量修掉；尤其是目录页码、标点、参考文献和页末空白。
- 如果检测系统误报，记录所在页和原因，便于人工说明。

## 脚本边界

- `check_jiangsu_undergraduate_docx.py`：检查 section、页眉（macOS 也通过 ZIP 解析 header XML）、标题、关键词、图表题、编号、参考文献。已修复：bold 检测会同时看 style 级别；TOC 条目不会误判为正文标题；分页检测同时看分页符和分节符。
- `fix_jiangsu_undergraduate_docx.py`：**渐进式修复脚本**。处理页边距、标题样式定义、run 覆盖清除、分页、KEY WORDS、参考文献标题、封面表格字号。不会修改段落文字内容。
- `precheck_jiangsu_undergraduate_thesis.py`：提交前入口，生成 Markdown/JSON 报告，Windows + Word 环境读取真实页眉页脚。
- `extract_jiangsu_docx_format.py`：导出 section、段落、表格和样式概览（默认 500 段，覆盖完整论文）。
- 目录实际页码、页末大片空白、图题是否与图片分离，必须依赖 Word 更新字段后的 PDF/学校检测系统复检。
- `summarize_jiangsu_detection_report.py`：只汇总检测报告，不会修改论文。
