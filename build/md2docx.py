# -*- coding: utf-8 -*-
"""把 Markdown 文档转成排版好的 Word（标题/列表/表格/代码/引用）。"""

import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

INK = RGBColor(0x24, 0x1F, 0x19)
BRAND = RGBColor(0xC0, 0x56, 0x21)
MUTED = RGBColor(0x6D, 0x63, 0x57)
FONT = "PingFang SC"


def set_run(run, size=10.5, bold=False, color=INK, name=FONT, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)


def add_inline(par, text, size=10.5, color=INK, bold=False):
    """支持 **加粗** 与 `代码`。"""
    parts = re.split(r"(\*\*.+?\*\*|`[^`]+`)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = par.add_run(part[2:-2])
            set_run(r, size=size, bold=True, color=color)
        elif part.startswith("`") and part.endswith("`"):
            r = par.add_run(part[1:-1])
            set_run(r, size=size - 0.5, color=RGBColor(0x9C, 0x3F, 0x13), name="Menlo")
        else:
            r = par.add_run(part)
            set_run(r, size=size, bold=bold, color=color)


def shade(cell, color="F6F2EA"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def convert(md_path, docx_path, title, subtitle):
    lines = Path(md_path).read_text(encoding="utf-8").splitlines()
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.4)
    sec.right_margin = Cm(2.4)

    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = INK
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    # 封面
    for _ in range(4):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("聊食有方")
    set_run(r, size=30, bold=True, color=BRAND)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title)
    set_run(r, size=22, bold=True, color=INK)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(subtitle)
    set_run(r, size=11, color=MUTED)
    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("聊城大学《校园应用黑客松式开发与测试》\n2026 年 12 月")
    set_run(r, size=11, color=MUTED)
    doc.add_page_break()

    i = 0
    n = len(lines)
    first_h1 = True
    while i < n:
        line = lines[i].rstrip()
        if not line:
            i += 1
            continue
        if line.startswith("```"):
            i += 1
            code = []
            while i < n and not lines[i].startswith("```"):
                code.append(lines[i])
                i += 1
            i += 1
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run("\n".join(code))
            set_run(r, size=8.5, color=RGBColor(0x4A, 0x3D, 0x31), name="Menlo")
            continue
        if line.startswith("# "):
            text = line[2:].strip()
            if first_h1:
                first_h1 = False
            doc.add_heading(level=1)
            p = doc.paragraphs[-1]
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(8)
            r = p.add_run(text)
            set_run(r, size=18, bold=True, color=BRAND)
            i += 1
            continue
        if line.startswith("## "):
            p = doc.add_heading(level=2)
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(line[3:].strip())
            set_run(r, size=14, bold=True, color=INK)
            i += 1
            continue
        if line.startswith("### "):
            p = doc.add_heading(level=3)
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(line[4:].strip())
            set_run(r, size=11.5, bold=True, color=INK)
            i += 1
            continue
        if line.startswith(">"):
            text = line.lstrip("> ").strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(text)
            set_run(r, size=9.5, color=MUTED, italic=True)
            i += 1
            continue
        if line.startswith("|"):
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                row = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{2,}:?", c.replace(" ", "")) for c in row):
                    rows.append(row)
                i += 1
            if rows:
                cols = max(len(r) for r in rows)
                table = doc.add_table(rows=len(rows), cols=cols)
                table.style = "Table Grid"
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                for ri, row in enumerate(rows):
                    for ci in range(cols):
                        cell = table.cell(ri, ci)
                        cell.text = ""
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_after = Pt(1)
                        txt = row[ci] if ci < len(row) else ""
                        add_inline(p, txt, size=8.5, bold=(ri == 0))
                        if ri == 0:
                            shade(cell, "F1E7DA")
                doc.add_paragraph()
            continue
        if re.match(r"^[-*] ", line):
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(2)
            add_inline(p, line[2:].strip())
            i += 1
            continue
        if re.match(r"^\d+\. ", line):
            p = doc.add_paragraph(style="List Number")
            p.paragraph_format.space_after = Pt(2)
            add_inline(p, re.sub(r"^\d+\. ", "", line))
            i += 1
            continue
        if line.strip() in ("---", "***"):
            p = doc.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pbdr = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), "6")
            bottom.set(qn("w:color"), "E5DED2")
            pbdr.append(bottom)
            pPr.append(pbdr)
            i += 1
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.55
        add_inline(p, line)
        i += 1

    doc.save(str(docx_path))
    print("saved", docx_path)


if __name__ == "__main__":
    ROOT = Path(__file__).resolve().parents[1]
    D = ROOT / "docs"
    jobs = [
        ("需求规格说明书.md", "01_需求规格说明书.docx", "需求规格说明书", "聊食有方 · 校园体质 / 三餐 / 健身智能体"),
        ("过程性文档.md", "02_过程性文档.docx", "过程性文档", "选题 · 需求 · 方案 · 开发 · 测试 · 总结"),
        ("测试报告.md", "03_测试报告.docx", "测试报告", "自动化 · 接口 · 端到端 · 智能体评测"),
        ("演示脚本.md", "06_演示脚本与分镜.docx", "演示脚本与分镜", "4 分 50 秒路演"),
        ("07_分工与自评表.md", "07_分工与自评表.docx", "组员分工与自评表", "分工 · 测试执行 · 自评"),
    ]
    for src, dst, t, sub in jobs:
        convert(D / src, D / dst, t, sub)
