#!/usr/bin/env python3
"""
Progressive format fix for Jiangsu University undergraduate thesis DOCX.

Applies fixes in safe order, each step idempotent. Run all steps or pick one:

  python3 fix_jiangsu_undergraduate_docx.py thesis.docx [--step margins|styles|headings|breaks|keywords|refs|cover|all]

Strategy:
  - Prefer modifying Word style definitions over individual runs.
  - Clear run-level font overrides on headings so the corrected style takes effect.
  - Check for existing section breaks before adding page breaks.
  - Always creates an output file (never overwrites original).
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

try:
    from lxml import etree as _ET
except ImportError:
    import xml.etree.ElementTree as _ET


EXPECTED_MARGINS = {
    "top": 2.54,
    "bottom": 2.54,
    "left": 2.22,
    "right": 1.95,
    "header_distance": 1.5,
    "footer_distance": 1.75,
}

FIX_STEPS = ["margins", "styles", "headings", "breaks", "keywords", "refs", "cover"]


def cm(value):
    return None if value is None else round(value.cm, 2)


def _ensure_rFonts(run):
    """Get or create the w:rFonts element on a run."""
    rpr = run._element.get_or_add_rPr()
    rFonts = rpr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = _ET.SubElement(rpr, qn("w:rFonts"))
    return rFonts


def _remove_run_font_overrides(run, clear_bold=False, clear_size=False):
    """Remove run-level rFonts so the paragraph style can take over."""
    rpr = run._element.find(qn("w:rPr"))
    if rpr is None:
        return
    rFonts = rpr.find(qn("w:rFonts"))
    if rFonts is not None:
        rpr.remove(rFonts)
        run.font.name = None
    if clear_bold:
        b = rpr.find(qn("w:b"))
        if b is not None:
            rpr.remove(b)
            run.font.bold = None
    if clear_size:
        sz = rpr.find(qn("w:sz"))
        if sz is not None:
            rpr.remove(sz)
            run.font.size = None


def _remove_para_font_overrides(para):
    """Remove run-level font/size/bold overrides from all runs in a paragraph."""
    for run in para.runs:
        _remove_run_font_overrides(run, clear_bold=True, clear_size=True)


# ── Step: margins ───────────────────────────────────────────────────────

def fix_margins(doc: Document) -> list[str]:
    """Set all sections to Jiangsu UG expected margins."""
    changes = []
    for i, sec in enumerate(doc.sections, 1):
        before = {
            "top": cm(sec.top_margin),
            "bottom": cm(sec.bottom_margin),
            "left": cm(sec.left_margin),
            "right": cm(sec.right_margin),
            "header": cm(sec.header_distance),
            "footer": cm(sec.footer_distance),
        }
        sec.top_margin = Cm(EXPECTED_MARGINS["top"])
        sec.bottom_margin = Cm(EXPECTED_MARGINS["bottom"])
        sec.left_margin = Cm(EXPECTED_MARGINS["left"])
        sec.right_margin = Cm(EXPECTED_MARGINS["right"])
        sec.header_distance = Cm(EXPECTED_MARGINS["header_distance"])
        sec.footer_distance = Cm(EXPECTED_MARGINS["footer_distance"])
        after = {
            "top": cm(sec.top_margin),
            "bottom": cm(sec.bottom_margin),
            "left": cm(sec.left_margin),
            "right": cm(sec.right_margin),
            "header": cm(sec.header_distance),
            "footer": cm(sec.footer_distance),
        }
        changed = {k for k in before if abs((before[k] or 0) - (after[k] or 0)) > 0.05}
        if changed:
            changes.append(f"  Section {i}: 修正 {', '.join(changed)}")
    return changes


# ── Step: styles ────────────────────────────────────────────────────────

def _set_heading_style_font(style, east_asia: str, size_pt: float, bold: bool, alignment):
    """Set heading style definition without touching any runs."""
    style.font.name = east_asia
    style.font.size = Pt(size_pt)
    style.font.bold = bold

    rPr = style.element.find(qn("w:rPr"))
    if rPr is None:
        rPr = _ET.SubElement(style.element, qn("w:rPr"))
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = _ET.SubElement(rPr, qn("w:rFonts"))
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")

    pf = style.paragraph_format
    pf.alignment = alignment
    pf.line_spacing = 1.5


def fix_styles(doc: Document) -> list[str]:
    """Modify Heading 1/2/3 style definitions only."""
    changes = []

    # Heading 1: 黑体 小二(18pt) bold centered
    if "Heading 1" in [s.name for s in doc.styles]:
        h1 = doc.styles["Heading 1"]
        _set_heading_style_font(h1, "黑体", 18, True, WD_ALIGN_PARAGRAPH.CENTER)
        changes.append("  Heading 1 样式: 黑体 18pt 加粗居中")

    # Heading 2: 宋体 四号(14pt) bold left
    if "Heading 2" in [s.name for s in doc.styles]:
        h2 = doc.styles["Heading 2"]
        _set_heading_style_font(h2, "宋体", 14, True, WD_ALIGN_PARAGRAPH.LEFT)
        changes.append("  Heading 2 样式: 宋体 14pt 加粗左对齐")

    # Heading 3: 宋体 小四(12pt) bold left
    if "Heading 3" in [s.name for s in doc.styles]:
        h3 = doc.styles["Heading 3"]
        _set_heading_style_font(h3, "宋体", 12, True, WD_ALIGN_PARAGRAPH.LEFT)
        changes.append("  Heading 3 样式: 宋体 12pt 加粗左对齐")

    return changes


# ── Step: headings ──────────────────────────────────────────────────────

def fix_headings(doc: Document) -> list[str]:
    """Clear run-level font overrides on Heading 1/2/3 paragraphs so styles take effect."""
    changes = []
    counts = {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0}

    for para in doc.paragraphs:
        sn = para.style.name if para.style else ""
        if sn in counts:
            for run in para.runs:
                if run.font.name or run.font.size or run.font.bold is not None:
                    _remove_run_font_overrides(run, clear_bold=True, clear_size=True)
                    counts[sn] += 1

    for sn, n in counts.items():
        if n:
            changes.append(f"  {sn}: 清除 {n} 个 run 的显式字体/字号/粗体覆盖")
    return changes


# ── Step: breaks ────────────────────────────────────────────────────────

def _build_section_start_map(doc: Document) -> set:
    """Return set of paragraph indices that are first in their section.

    A paragraph is first in section if it is index 0, or if any of the
    3 preceding paragraphs contain a w:sectPr in their w:pPr.
    We use indices (not lxml identity) because Element identity is unreliable
    across doc.paragraphs iterations.
    """
    paras = list(doc.paragraphs)
    starts = {0}  # para 0 is always first in section 1
    for i in range(1, len(paras)):
        for j in range(max(0, i - 3), i):
            pPr = paras[j]._element.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                starts.add(i)
                break
    return starts


def _has_page_break_before(para) -> bool:
    """Check if paragraph already has a page break before it.

    A bare <w:pageBreakBefore/> means enabled.
    Only <w:pageBreakBefore w:val="false"/> or w:val="0" disables it.
    """
    pPr = para._element.find(qn("w:pPr"))
    if pPr is not None:
        pbb = pPr.find(qn("w:pageBreakBefore"))
        if pbb is not None:
            val = pbb.get(qn("w:val"))
            # Missing val attribute = enabled (equiv to val="true")
            if val is None:
                return True
            return val not in ("false", "0")
    return False


def fix_breaks(doc: Document) -> list[str]:
    """Add page break before each Heading 1, skipping those already after section breaks."""
    changes = []
    section_starts = _build_section_start_map(doc)

    for i, para in enumerate(doc.paragraphs):
        if para.style.name != "Heading 1":
            continue

        text = para.text.strip()[:35]
        already_pbb = _has_page_break_before(para)
        already_section = i in section_starts

        if already_section:
            # Already starts new page via section break — remove redundant pageBreakBefore
            if already_pbb:
                para.paragraph_format.page_break_before = False
                changes.append(f"  移除冗余分页: {text}（已有分节符）")
            continue

        if not already_pbb:
            para.paragraph_format.page_break_before = True
            changes.append(f"  加分页: {text}")
    return changes


# ── Step: keywords ──────────────────────────────────────────────────────

def fix_keywords(doc: Document) -> list[str]:
    """Fix KEY WORDS label to exact 'KEY WORDS:'."""
    changes = []
    for para in doc.paragraphs:
        for run in para.runs:
            old = run.text
            # Fix any variant: "Key words", "Key Words", "KEY WORDS" (with/without colon)
            new = re.sub(
                r"\bKEY\s*WORDS?:?\b|\bKey\s*[Ww]ords?:?\b",
                "KEY WORDS:",
                run.text,
                count=1,
            )
            # Clean up duplicate colons
            while "::" in new:
                new = new.replace("::", ":")
            if new != old:
                run.text = new
                changes.append(f"  KEY WORDS 修正: '{old[:50]}...' → '{new[:50]}...'")
                break
        else:
            continue
        break
    return changes


# ── Step: refs ──────────────────────────────────────────────────────────

def fix_refs(doc: Document) -> list[str]:
    """Promote '参考文献' title to Heading 1; remove any trailing colon."""
    changes = []
    for para in doc.paragraphs:
        t = para.text.strip().rstrip("：:")
        t_norm = t.replace(" ", "")
        if t_norm == "参考文献" and para.style.name != "Heading 1":
            # Clean the text (remove colon)
            for run in para.runs:
                run.text = run.text.rstrip("：:")
            # Clear run overrides so Heading 1 style applies
            _remove_para_font_overrides(para)
            para.style = doc.styles["Heading 1"]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.line_spacing = 1.5
            para.paragraph_format.first_line_indent = Cm(0)
            changes.append("  '参考文献' → Heading 1 样式（居中）")
            break
    return changes


# ── Step: cover ─────────────────────────────────────────────────────────

def fix_cover(doc: Document) -> list[str]:
    """Fix cover table cell font sizes to 四号(14pt)."""
    changes = []
    fixed_cells = 0
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        if run.text.strip() and run.font.size and run.font.size < Pt(14):
                            run.font.size = Pt(14)
                            run.font.name = "宋体"
                            rFonts = _ensure_rFonts(run)
                            rFonts.set(qn("w:eastAsia"), "宋体")
                            fixed_cells += 1
    if fixed_cells:
        changes.append(f"  封面表格: {fixed_cells} 个 run 字号 → 14pt（四号）")
    return changes


# ── Orchestration ───────────────────────────────────────────────────────

FIX_FUNCTIONS = {
    "margins": fix_margins,
    "styles": fix_styles,
    "headings": fix_headings,
    "breaks": fix_breaks,
    "keywords": fix_keywords,
    "refs": fix_refs,
    "cover": fix_cover,
}


def fix_document(input_path: Path, output_path: Path, steps: list[str]) -> list[str]:
    """Apply requested fix steps in order, return change log."""
    if not output_path.parent.exists():
        output_path.parent.mkdir(parents=True, exist_ok=True)

    # Copy original to output
    shutil.copy2(input_path, output_path)
    doc = Document(output_path)
    all_changes = []

    for step in steps:
        func = FIX_FUNCTIONS[step]
        try:
            changes = func(doc)
            if changes:
                all_changes.append(f"[{step}]")
                all_changes.extend(changes)
        except Exception as exc:
            all_changes.append(f"[{step}] ERROR: {exc}")

    doc.save(output_path)
    return all_changes


def main():
    parser = argparse.ArgumentParser(
        description="Progressive format fix for Jiangsu University undergraduate thesis DOCX"
    )
    parser.add_argument("docx", type=Path, help="Input thesis DOCX file")
    parser.add_argument(
        "--output",
        type=Path,
        help="Output path (default: <input>_fixed.docx in same directory)",
    )
    parser.add_argument(
        "--step",
        choices=FIX_STEPS + ["all"],
        default="all",
        help="Which step to run (default: all). Use comma to run multiple: margins,styles",
    )
    parser.add_argument(
        "--list-steps",
        action="store_true",
        help="List available steps",
    )
    args = parser.parse_args()

    if args.list_steps:
        print("Available fix steps (order matters):")
        for s in FIX_STEPS:
            print(f"  {s}")
        return 0

    if not args.docx.exists():
        print(f"Error: {args.docx} not found", file=sys.stderr)
        return 1

    # Resolve steps
    if args.step == "all":
        steps = FIX_STEPS
    else:
        steps = [s.strip() for s in args.step.split(",")]
        for s in steps:
            if s not in FIX_STEPS:
                print(f"Error: unknown step '{s}'. Use --list-steps to see options.", file=sys.stderr)
                return 1
        # Reorder to canonical order
        steps = [s for s in FIX_STEPS if s in steps]

    # Output path
    if args.output:
        output_path = args.output
    else:
        output_path = args.docx.parent / f"{args.docx.stem}_fixed.docx"

    print(f"输入: {args.docx}")
    print(f"输出: {output_path}")
    print(f"步骤: {', '.join(steps)}")
    print()

    changes = fix_document(args.docx, output_path, steps)

    for line in changes:
        print(line)

    if not changes:
        print("(无修改 — 所有步骤已就绪)")
    else:
        print(f"\n共 {len([l for l in changes if not l.startswith('[')])} 处修改，已保存到 {output_path}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
