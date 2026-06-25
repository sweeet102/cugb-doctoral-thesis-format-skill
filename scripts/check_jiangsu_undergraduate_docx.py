#!/usr/bin/env python
"""Heuristic checker for Jiangsu University undergraduate thesis DOCX files."""

from __future__ import annotations

import argparse
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


# Page geometry from Jiangsu University 2026 undergraduate thesis template
# Extracted from template DOCX: top 2.54, bottom 2.54, left 2.22, right 1.95 cm
EXPECTED_PAGE = {
    "page_width": 21.0,
    "page_height": 29.7,
    "top_margin": 2.54,
    "bottom_margin": 2.54,
    "left_margin": 2.22,
    "right_margin": 1.95,
    "header_distance": 1.5,
    "footer_distance": 1.75,
}

CHINESE_RE = re.compile(r"[一-鿿]")
HEADING_RE = re.compile(r"^(\d+(?:\.\d+)*)(\S)")
CHAPTER_RE = re.compile(r"^(\d+)\s+(.+)")
FIGURE_RE = re.compile(r"^图\s*(\d+)[-－](\d+)")
TABLE_RE = re.compile(r"^表\s*(\d+)[-－](\d+)")
REFERENCE_RE = re.compile(r"^\[(\d+)\]")

# Jiangsu University cover table expected field labels (四号宋体)
JIANGSU_COVER_FIELDS = [
    "学院名称",
    "专业班级",
    "学生姓名",
    "学生学号",
    "指导教师姓名",
    "指导教师职称",
]

# Header text expected throughout the document
JIANGSU_HEADER_TEXT = "江苏大学本科毕业设计（论文）"

# Front matter section names for header verification
FRONT_MATTER_SECTIONS = ["原创性声明", "摘要", "ABSTRACT", "目录"]


@dataclass
class Finding:
    level: str
    location: str
    message: str


def cm(value):
    return None if value is None else value.cm


def near(actual, expected, tolerance=0.08):
    return actual is not None and abs(actual - expected) <= tolerance


def clean(text: str) -> str:
    return " ".join(text.split())


def paragraph_text(paragraph) -> str:
    return clean(paragraph.text)


def emit(findings, level, location, message):
    findings.append(Finding(level, location, message))


# ── Section / Page Geometry ──────────────────────────────────────────

def check_sections(doc, findings):
    attrs = {
        "page_width": "纸张宽度",
        "page_height": "纸张高度",
        "top_margin": "上边距",
        "bottom_margin": "下边距",
        "left_margin": "左边距",
        "right_margin": "右边距",
        "header_distance": "页眉距边界",
        "footer_distance": "页脚距边界",
    }
    even_headers = []
    for index, section in enumerate(doc.sections, 1):
        width = cm(section.page_width)
        height = cm(section.page_height)
        is_landscape_a4 = near(width, 29.7) and near(height, 21.0)
        if is_landscape_a4:
            emit(findings, "WARN", f"section {index}",
                 "检测到横向 A4 section；若用于宽表/附录可保留，但需人工确认学校检测是否接受")
        for attr, label in attrs.items():
            actual = cm(getattr(section, attr))
            expected = EXPECTED_PAGE[attr]
            if is_landscape_a4 and attr in {"page_width", "page_height", "left_margin", "right_margin", "bottom_margin"}:
                continue
            if not near(actual, expected):
                emit(findings, "ERROR", f"section {index}",
                     f"{label}应约为 {expected:.2f} cm，实际 {actual:.2f} cm")

        header = clean(" ".join(p.text for p in section.header.paragraphs))
        even_header = clean(" ".join(p.text for p in section.even_page_header.paragraphs))
        if even_header:
            even_headers.append((index, even_header))

        # Main text sections (index >= 2, after cover) should have JIANGSU_HEADER_TEXT
        if index >= 2 and header and JIANGSU_HEADER_TEXT not in header:
            emit(findings, "WARN", f"section {index}",
                 f"页眉未见'{JIANGSU_HEADER_TEXT}'：{header[:60]}")

        # Residue detection: other university names or degree levels
        residue_patterns = ["硕士", "博士", "中国地质大学", "中国民航大学", "中南大学"]
        for pat in residue_patterns:
            if even_header and pat in even_header:
                emit(findings, "ERROR", f"section {index}",
                     f"偶数页页眉疑似残留其他模板文字（含'{pat}'）：{even_header[:60]}")
            if header and pat in header and JIANGSU_HEADER_TEXT not in header:
                emit(findings, "WARN", f"section {index}",
                     f"奇数页页眉疑似含残留文字'{pat}'：{header[:60]}")

    # Repeated even-page headers check
    repeated = {}
    for idx, eh in even_headers:
        repeated.setdefault(eh, []).append(idx)
    for eh, secs in repeated.items():
        if len(secs) >= 3 and eh != JIANGSU_HEADER_TEXT:
            where = ", ".join(str(item) for item in secs)
            emit(findings, "WARN", f"sections {where}",
                 f"多个 section 的偶数页页眉在 python-docx 视图中重复为'{eh}'；需用 Word 或学校检测复核")


# ── Utility helpers ───────────────────────────────────────────────────

def run_sizes(paragraph):
    values = []
    for run in paragraph.runs:
        if run.text.strip() and run.font.size is not None:
            values.append(round(run.font.size.pt, 1))
    return values


def has_nonzero_first_line(paragraph, threshold_cm=0.08):
    indent = cm(paragraph.paragraph_format.first_line_indent)
    return indent is not None and abs(indent) > threshold_cm


def line_spacing_number(paragraph):
    value = paragraph.paragraph_format.line_spacing
    return value if isinstance(value, float) else None


def run_font_names(paragraph):
    """Return all font names used in runs, including eastAsia font if set."""
    names = []
    for run in paragraph.runs:
        if not run.text.strip():
            continue
        if run.font.name:
            names.append(run.font.name)
        # Also check eastAsia font (Word uses separate CJK font)
        rpr = run._element.find(qn('w:rPr'))
        if rpr is not None:
            rFonts = rpr.find(qn('w:rFonts'))
            if rFonts is not None:
                ea = rFonts.get(qn('w:eastAsia'))
                if ea:
                    names.append(ea)
    return names


def heading_level_from_text(text):
    """Return heading level (1, 2, 3, or 0) from numbered heading text like '1.2 Title'."""
    match = re.match(r"^(\d+(?:\.\d+)*)\s+", text)
    if not match:
        return 0
    return match.group(1).count(".") + 1


def looks_like_numbered_heading(text, paragraph):
    if not HEADING_RE.match(text) and not re.match(r"^\d+(?:\.\d+)*\s+", text):
        return False
    if re.match(r"^\d{4}年", text):
        return False
    if re.match(r"^\d+\.\s", text):
        return False
    style_name = paragraph.style.name if paragraph.style else ""
    # Skip TOC entries — they are not body headings
    if "toc" in style_name.lower() or "目录" in style_name:
        return False
    if style_name.startswith("Heading") or "标题" in style_name:
        return True
    sizes = run_sizes(paragraph)
    if sizes and max(sizes) >= 14:
        return True
    text_len = len(text)
    return text_len <= 45 and paragraph.paragraph_format.first_line_indent is None


# ── Cover Table ───────────────────────────────────────────────────────

def check_headers_from_xml(path: Path, findings):
    """Parse header XML files from ZIP for offline header content check.

    Useful on macOS/Linux where Word COM is not available.
    """
    import zipfile

    try:
        with zipfile.ZipFile(path) as zf:
            header_files = sorted(
                [n for n in zf.namelist() if re.match(r"word/header\d*\.xml$", n)]
            )
            for name in header_files:
                data = zf.read(name).decode("utf-8", errors="ignore")
                # Extract all w:t text
                texts = re.findall(r"<w:t[^>]*>(.*?)</w:t>", data)
                full_text = "".join(texts).strip()
                if not full_text:
                    continue
                section_hint = re.search(r"header(\d*)", name)
                sec_num = section_hint.group(1) if section_hint else "?"
                if sec_num == "":
                    sec_num = "1"
                emit(findings, "INFO", f"header{sec_num}.xml",
                     f"检测到页眉文本：'{full_text[:100]}'" if len(full_text) <= 100
                     else f"检测到页眉文本：'{full_text[:100]}...'")
    except Exception:
        pass  # ZIP read can fail; not critical


# ── Cover Table ───────────────────────────────────────────────────────

def check_cover_table(doc, findings):
    """Check the cover page for Jiangsu UG format (table or paragraph-based)."""
    all_cover_text = ""

    if doc.tables:
        cover = doc.tables[0]
        all_cell_text = []
        for row in cover.rows:
            for cell in row.cells:
                all_cell_text.append(clean(cell.text))
        all_cover_text = " ".join(all_cell_text)

        # Check fonts in cover table cells
        for row_idx, row in enumerate(cover.rows[:10]):
            for col_idx, cell in enumerate(row.cells):
                for p in cell.paragraphs:
                    for run in p.runs:
                        if run.text.strip() and run.font.size is not None:
                            size_pt = round(run.font.size.pt, 1)
                            if abs(size_pt - 14.0) > 0.5:
                                emit(findings, "WARN",
                                     f"cover table row {row_idx+1}, col {col_idx+1}",
                                     f"封面字段字号应为四号 14pt，检测到 {size_pt}pt")
                        font_name = run.font.name
                        if run.text.strip() and font_name and "宋体" not in font_name and "SimSun" not in font_name:
                            if CHINESE_RE.search(run.text):
                                emit(findings, "WARN",
                                     f"cover table row {row_idx+1}, col {col_idx+1}",
                                     f"封面中文字体应为宋体，检测到 {font_name}")

    # Also scan first ~30 non-TOC paragraphs as fallback (some papers use paragraph-based covers)
    para_texts = []
    for i, para in enumerate(doc.paragraphs[:30]):
        t = clean(para.text)
        if t:
            para_texts.append(t)
    all_cover_text = all_cover_text + " " + " ".join(para_texts)

    # Check for expected field labels in cover (table or paragraph)
    for field in JIANGSU_COVER_FIELDS:
        if field not in all_cover_text:
            emit(findings, "WARN", "cover table", f"封面表格/段落中未找到字段'{field}'")


# ── TOC ───────────────────────────────────────────────────────────────

def check_toc(paragraphs, findings):
    """Check TOC: L1 (chapter) = 黑体四号 OK; L2/L3 = 宋体小四, 黑体 = error."""
    in_toc = False
    for index, paragraph in enumerate(paragraphs, 1):
        text = paragraph_text(paragraph)
        # TOC title detection: "目 录" or "目录"
        if text in {"目 录", "目录"}:
            in_toc = True
            continue
        # End of TOC region: first chapter heading
        if in_toc and CHAPTER_RE.match(text):
            break
        if not in_toc or not text:
            continue

        style_name = paragraph.style.name if paragraph.style else ""
        looks_like_toc_item = style_name.startswith("目录") or re.search(r"\s+\d+$", text)
        if not looks_like_toc_item:
            continue

        names = run_font_names(paragraph)
        style_font = paragraph.style.font.name if paragraph.style and paragraph.style.font else None
        has_hei = any("黑体" in name for name in names) or (style_font and "黑体" in style_font)

        # Determine TOC level: check style name for "TOC 1", "TOC 2", "TOC 3"
        # or infer from indentation / numbering depth
        level = 1  # default
        if "2" in style_name or "二" in style_name:
            level = 2
        elif "3" in style_name or "三" in style_name:
            level = 3
        # Heuristic: text starts with multi-digit numbering → deeper level
        if re.match(r"^\d+\.\d+\.\d+", text):
            level = 3
        elif re.match(r"^\d+\.\d+", text):
            level = 2

        if level == 1:
            # L1 TOC (chapter): 黑体四号 is REQUIRED
            if not has_hei:
                emit(findings, "WARN", f"paragraph {index}",
                     "一级目录项（章标题）应为黑体四号，当前未检测到黑体")
        else:
            # L2/L3 TOC: 宋体小四, 黑体 is FORBIDDEN
            if has_hei:
                emit(findings, "ERROR", f"paragraph {index}",
                     f"第{level}级目录项不应使用黑体，应使用宋体小四号")


# ── Keywords ──────────────────────────────────────────────────────────

def check_keywords(text, index, findings):
    """Jiangsu: Chinese keywords use ；semicolons; English label is 'KEY WORDS:' and uses ;"""
    # Chinese keywords
    if text.startswith("关键词") or "关键词：" in text:
        has_semicolon = "；" in text
        has_fullwidth_comma = "，" in text
        has_halfwidth_comma = "," in text
        if has_semicolon:
            # Top-level separator is correct. Commas inside English parentheticals are fine.
            pass
        elif has_fullwidth_comma and not has_semicolon:
            emit(findings, "ERROR", f"paragraph {index}",
                 "中文关键词分隔符应为中文分号'；'，不应使用中文逗号")
        elif has_halfwidth_comma and not has_semicolon:
            emit(findings, "WARN", f"paragraph {index}",
                 "中文关键词建议使用中文分号'；'分隔")
        if "；" not in text:
            emit(findings, "WARN", f"paragraph {index}",
                 "中文关键词未检测到中文分号分隔符，请确认使用'；'分隔 3-5 个关键词")

    # English keywords — must be exactly "KEY WORDS:" (all caps)
    if re.match(r"(?i)^key\s*words", text) or re.match(r"(?i)^keywords", text):
        if not text.startswith("KEY WORDS:"):
            emit(findings, "ERROR", f"paragraph {index}",
                 "英文关键词标记应为精确的 'KEY WORDS:'（全大写，冒号后空一格）")
        after = text.split(":", 1)[-1] if ":" in text else text
        if "," in after or "，" in after:
            emit(findings, "ERROR", f"paragraph {index}",
                 "英文关键词应使用半角分号';'分隔，不应使用逗号")


# ── Headings ──────────────────────────────────────────────────────────

def check_heading(text, paragraph, index, findings):
    """Check heading numbering spacing, first-line indent, and font by level."""
    if not looks_like_numbered_heading(text, paragraph):
        return

    # Number-to-title spacing check
    match = HEADING_RE.match(text)
    if match and not re.match(r"^\d+(?:\.\d+)*\s+", text):
        emit(findings, "ERROR", f"paragraph {index}",
             "标题编号与标题文字之间应有 1 个空格")

    # No first-line indent for headings
    if re.match(r"^\d+(?:\.\d+)*\s+", text) and has_nonzero_first_line(paragraph):
        emit(findings, "ERROR", f"paragraph {index}",
             "标题段落不应保留正文首行缩进")

    # Font check by level
    check_heading_font_by_level(text, paragraph, index, findings)


def check_heading_font_by_level(text, paragraph, index, findings):
    """Verify heading font, size, bold, alignment per Jiangsu UG rules."""
    level = heading_level_from_text(text)
    if level == 0:
        return

    sizes = run_sizes(paragraph)
    names = run_font_names(paragraph)
    alignment = paragraph.paragraph_format.alignment

    # Check bold at both run level AND style level
    run_bold = any(run.font.bold for run in paragraph.runs if run.text.strip())
    style_bold = False
    if paragraph.style and paragraph.style.font:
        style_bold = paragraph.style.font.bold
    is_bold = run_bold or style_bold

    if level == 1:
        # 章标题: 黑体小二(18pt), bold, centered
        if names and not any("黑体" in n for n in names):
            emit(findings, "ERROR", f"paragraph {index}",
                 f"一级标题（章）应为黑体，检测到 {names}")
        if sizes and any(abs(s - 18.0) > 0.5 for s in sizes):
            emit(findings, "WARN", f"paragraph {index}",
                 f"一级标题字号应为小二 18pt，检测到 {sorted(set(sizes))}")
        if alignment is not None and alignment != 1:  # CENTER = 1
            emit(findings, "WARN", f"paragraph {index}",
                 "一级标题（章）应居中")
    elif level == 2:
        # 二级标题: 宋体四号(14pt), bold, left-aligned
        if names and not any(("宋体" in n or "SimSun" in n) for n in names):
            emit(findings, "ERROR", f"paragraph {index}",
                 f"二级标题应为宋体，检测到 {names}")
        if not is_bold:
            emit(findings, "WARN", f"paragraph {index}",
                 "二级标题应加粗")
        if sizes and any(abs(s - 14.0) > 0.5 for s in sizes):
            emit(findings, "WARN", f"paragraph {index}",
                 f"二级标题字号应为四号 14pt，检测到 {sorted(set(sizes))}")
    elif level == 3:
        # 三级标题: 宋体小四(12pt), bold, left-aligned
        if names and not any(("宋体" in n or "SimSun" in n) for n in names):
            emit(findings, "ERROR", f"paragraph {index}",
                 f"三级标题应为宋体，检测到 {names}")
        if not is_bold:
            emit(findings, "WARN", f"paragraph {index}",
                 "三级标题应加粗")
        if sizes and any(abs(s - 12.0) > 0.5 for s in sizes):
            emit(findings, "WARN", f"paragraph {index}",
                 f"三级标题字号应为小四 12pt，检测到 {sorted(set(sizes))}")


# ── Captions ──────────────────────────────────────────────────────────

def check_caption(text, paragraph, index, findings, captions):
    fig = FIGURE_RE.match(text)
    table = TABLE_RE.match(text)
    kind = None
    match = None
    if fig:
        kind, match = "图", fig
    elif table:
        kind, match = "表", table
    if not match:
        return

    # Heuristic: real captions are short; body text mentioning tables/figures is long
    # Avoid false positives like "表4-1列出了WDM发射机模型的主要仿真参数。总仿真带宽..."
    if len(text) > 60 or "。" in text:
        return

    chapter, number = int(match.group(1)), int(match.group(2))
    captions.setdefault(kind, []).append((chapter, number, index, text))
    if has_nonzero_first_line(paragraph):
        emit(findings, "ERROR", f"paragraph {index}", f"{kind}题不应有首行缩进")
    if text[-1:] in "，。；：,.、;:":
        emit(findings, "ERROR", f"paragraph {index}", f"{kind}题末尾通常不应加标点")
    sizes = run_sizes(paragraph)
    if sizes and any(abs(size - 10.5) > 0.2 for size in sizes):
        emit(findings, "WARN", f"paragraph {index}",
             f"{kind}题字号通常应为五号 10.5 pt，检测到 {sorted(set(sizes))}")


def check_caption_sequence(captions, findings):
    for kind, rows in captions.items():
        by_chapter = {}
        for chapter, number, index, text in rows:
            by_chapter.setdefault(chapter, []).append((number, index, text))
        for chapter, items in by_chapter.items():
            seen = set()
            expected = 1
            for number, index, _ in sorted(items):
                if number in seen:
                    emit(findings, "ERROR", f"paragraph {index}",
                         f"{kind}{chapter}-{number} 编号重复")
                seen.add(number)
                if number != expected:
                    emit(findings, "WARN", f"paragraph {index}",
                         f"{kind}{chapter}-{number} 可能不连续，期望 {kind}{chapter}-{expected}")
                    expected = number
                expected += 1


# ── Body Text Font ────────────────────────────────────────────────────

def check_body_text_font(text, paragraph, index, findings):
    """Check that body paragraphs use 宋体 for Chinese and TNR for English/digits."""
    # Skip headings, captions, TOC entries, empty text
    if looks_like_numbered_heading(text, paragraph):
        return
    if CHAPTER_RE.match(text) or re.match(r'^第[一二三四五六七八九十\d]+章', text):
        return  # Chapter headings use 黑体 - correct
    if re.match(r'^附录[A-Z]', text):
        return  # Appendix headings
    if FIGURE_RE.match(text) or TABLE_RE.match(text):
        return
    # Skip TOC entries (tab+page number, or TOC style name)
    if re.search(r'\t\d+$', text) or re.search(r'\t\d+', text):
        return
    style_name = paragraph.style.name if paragraph.style else ""
    if 'toc' in style_name.lower() or '目录' in style_name:
        return
    # Also skip short lines that look like TOC items (end with page number)
    if re.match(r'^[\d.]+.+?\d+$', text) and len(text) < 60:
        return
    if not CHINESE_RE.search(text):
        return  # Skip pure English/numbers paragraphs (may be in references)
    if len(text) < 10:
        return  # Skip very short lines

    for run in paragraph.runs:
        if not run.text.strip():
            continue
        font_name = run.font.name
        if not font_name:
            continue
        has_cjk = bool(CHINESE_RE.search(run.text))
        has_ascii = bool(re.search(r"[a-zA-Z0-9]", run.text))
        if has_cjk and font_name and "宋体" not in font_name and "SimSun" not in font_name:
            emit(findings, "REMIND", f"paragraph {index}",
                 f"中文文字字体应为宋体，检测到 '{font_name}'：{run.text[:40]}")
        # Only warn if a run with ASCII uses a purely Chinese font AND the whole
        # paragraph doesn't already mix fonts per-run (which is the correct approach)
        # This is hard to detect perfectly; only flag obvious issues
        if has_ascii and has_cjk:
            # This run has both Chinese and ASCII with a single font name
            # Word may auto-substitute, but it's a risk for detection
            emit(findings, "REMIND", f"paragraph {index}",
                 f"同一 run 中混合中文和英文/数字，字体为'{font_name}'；建议英文和数字单独设为 Times New Roman")


# ── Chapter Page Breaks ───────────────────────────────────────────────

def check_chapter_page_break(doc, findings):
    """Verify each chapter heading starts on a new page."""
    for index, paragraph in enumerate(doc.paragraphs, 1):
        text = paragraph_text(paragraph)
        match = CHAPTER_RE.match(text)
        if not match:
            continue

        # Check page break via both python-docx property AND raw XML
        page_break = paragraph.paragraph_format.page_break_before
        if not page_break:
            # Double-check raw XML (bare <w:pageBreakBefore/> without val attr IS enabled)
            pPr = paragraph._element.find(qn("w:pPr"))
            if pPr is not None:
                pbb_el = pPr.find(qn("w:pageBreakBefore"))
                if pbb_el is not None:
                    val = pbb_el.get(qn("w:val"))
                    if val is None or val not in ("false", "0"):
                        page_break = True
            # Also check if this paragraph is first in section (has section break before it)
            if not page_break:
                # Check previous paragraphs for sectPr
                paras = list(doc.paragraphs)
                for j in range(max(0, index - 2), index):
                    prev_pPr = paras[j]._element.find(qn("w:pPr"))
                    if prev_pPr is not None and prev_pPr.find(qn("w:sectPr")) is not None:
                        page_break = True
                        break

        if not page_break:
            emit(findings, "WARN", f"paragraph {index}",
                 f"章标题'{text[:30]}'可能未设置段前分页；江苏大学要求每章另起一页")


# ── Chinese Punctuation ───────────────────────────────────────────────

def check_chinese_punctuation(text, index, findings, in_references=False):
    if in_references or not CHINESE_RE.search(text):
        return
    if '"' in text:
        emit(findings, "REMIND", f"paragraph {index}",
             "中文段落中出现半角双引号，通常应改为中文引号")
    if ";" in text:
        emit(findings, "REMIND", f"paragraph {index}",
             "中文段落中出现半角分号，通常应改为中文分号")
    if re.search(r"[一-鿿],[一-鿿]", text):
        emit(findings, "REMIND", f"paragraph {index}",
             "中文词语之间出现半角逗号，通常应改为中文逗号")
    if "（" in text and ")" in text or "(" in text and "）" in text:
        emit(findings, "REMIND", f"paragraph {index}",
             "括号全角/半角混用")


# ── References ────────────────────────────────────────────────────────

def check_references(paragraphs, findings):
    start = None
    for i, paragraph in enumerate(paragraphs):
        if clean(paragraph.text) == "参考文献":
            start = i + 1
            break
    if start is None:
        emit(findings, "WARN", "document", "未找到独立的参考文献标题")
        return

    ref_count = 0
    foreign_count = 0
    expected = 1
    for offset, paragraph in enumerate(paragraphs[start:], start + 1):
        text = paragraph_text(paragraph)
        if not text:
            continue
        # End markers for reference section
        if text in {"致谢", "致 谢", "附录", "附 录"}:
            break
        match = REFERENCE_RE.match(text)
        if not match:
            continue
        ref_count += 1
        number = int(match.group(1))
        if number != expected:
            emit(findings, "ERROR", f"paragraph {offset}",
                 f"参考文献编号不连续，期望 [{expected}]，实际 [{number}]")
            expected = number
        expected += 1

        # Count foreign references: entries with mostly Latin characters in the title/author
        after_bracket = text[text.index("]") + 1:].strip() if "]" in text else ""
        if after_bracket and re.match(r"^[A-Za-z]", after_bracket):
            foreign_count += 1

        # Check journal references for missing page numbers
        if "[J]" in text and "：" not in text and ":" not in text:
            emit(findings, "REMIND", f"paragraph {offset}",
                 "期刊参考文献可能缺少年卷期后的页码")
        # Check English comma spacing
        if re.search(r"[A-Za-z],\S", text):
            emit(findings, "REMIND", f"paragraph {offset}",
                 "英文参考文献逗号后可能缺少空格")
        # Check that each entry ends with period per Jiangsu rules
        if text.rstrip()[-1:] != ".":
            emit(findings, "REMIND", f"paragraph {offset}",
                 "参考文献条目末尾应以'.'结束（江苏大学要求）")

    # Reference count checks
    emit(findings, "INFO", "document",
         f"参考文献共 {ref_count} 篇，其中外文 {foreign_count} 篇")
    if ref_count < 15:
        emit(findings, "WARN", "document",
             f"参考文献数量 {ref_count} 篇，应不少于 15 篇")
    if foreign_count < 2:
        emit(findings, "WARN", "document",
             f"外文文献 {foreign_count} 篇，应不少于 2 篇")


# ── XML-level ─────────────────────────────────────────────────────────

def xml_counts(path: Path):
    counts = {"toc": 0, "page": 0, "omath": 0}
    with zipfile.ZipFile(path) as package:
        for name in package.namelist():
            if not name.startswith("word/") or not name.endswith(".xml"):
                continue
            data = package.read(name).decode("utf-8", errors="ignore")
            counts["toc"] += data.count("TOC ")
            counts["page"] += data.count(" PAGE ")
            counts["omath"] += data.count("<m:oMath")
    return counts


def check_xml(path, findings):
    counts = xml_counts(path)
    if counts["toc"] == 0:
        emit(findings, "WARN", "document.xml",
             "未检测到 Word 自动目录 TOC 域；若目录为手打文本，需人工逐项核对页码")
    if counts["page"] == 0:
        emit(findings, "WARN", "document.xml",
             "未检测到 PAGE 页码域；需确认页码是否为真实字段")
    emit(findings, "INFO", "document.xml",
         f"TOC fields={counts['toc']}, PAGE fields={counts['page']}, OMath objects={counts['omath']}")


# ── Orchestration ─────────────────────────────────────────────────────

def check_document(path: Path):
    doc = Document(path)
    findings = []
    captions = {}

    check_sections(doc, findings)
    check_headers_from_xml(path, findings)
    check_cover_table(doc, findings)
    check_toc(doc.paragraphs, findings)
    check_chapter_page_break(doc, findings)

    in_references = False
    for index, paragraph in enumerate(doc.paragraphs, 1):
        text = paragraph_text(paragraph)
        if not text:
            continue
        if text == "参考文献":
            in_references = True
        check_keywords(text, index, findings)
        check_heading(text, paragraph, index, findings)
        check_caption(text, paragraph, index, findings, captions)
        check_chinese_punctuation(text, index, findings, in_references)
        check_body_text_font(text, paragraph, index, findings)

    check_caption_sequence(captions, findings)
    check_references(doc.paragraphs, findings)
    check_xml(path, findings)
    return findings


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("--fail-on-error", action="store_true")
    args = parser.parse_args()

    findings = check_document(args.docx)
    order = {"ERROR": 0, "WARN": 1, "REMIND": 2, "INFO": 3}
    findings.sort(key=lambda item: (order.get(item.level, 9), item.location, item.message))
    for item in findings:
        print(f"[{item.level}] {item.location}: {item.message}")

    error_count = sum(1 for item in findings if item.level == "ERROR")
    warn_count = sum(1 for item in findings if item.level == "WARN")
    remind_count = sum(1 for item in findings if item.level == "REMIND")
    print(f"Summary: errors={error_count}, warnings={warn_count}, reminders={remind_count}")
    if args.fail_on_error and error_count:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
