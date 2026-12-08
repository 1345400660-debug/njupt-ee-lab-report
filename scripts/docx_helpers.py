# -*- coding: utf-8 -*-
"""
Helpers for NJUPT 电工电子实验 reports built on 电子报告官方格式.docx.

Typical use:
    import sys
    sys.path.insert(0, r"<skill dir>\\scripts")
    from docx_helpers import *

    doc = load_official_template(r"...\\电子报告官方格式.docx")
    fill_cover(doc, project="差动放大电路", class_name="BXXXXXX",
               student_id="BXXXXXXXX", name="姓名", teacher="指导教师")
    clear_placeholder_body(doc)          # keep cover + its page break
    add_title(doc, "差动放大电路")
    heading(doc, "一、 实验目的")
    para(doc, "……")
    disable_snap_for_body(doc)           # important: honours 1.32 line spacing
    doc.save(out_docx)
"""

import os
import subprocess

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ---------------------------------------------------------------- template ----
def load_official_template(path):
    """Load 电子报告官方格式.docx (the cover and styles must stay untouched)."""
    return Document(path)


def set_font(run, name="宋体", size=12, bold=False, underline=False):
    run.font.name = "Times New Roman"
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.underline = underline
    return run


def _clear_runs(p):
    for r in list(p.runs):
        r._r.getparent().remove(r._r)


def fill_cover(doc, course="电工电子实验", project="", college="通信与信息工程学院",
               class_name="", student_id="", name="", teacher="",
               year="2026-2027", term="1"):
    """
    Fill the official cover.

    The paragraph indices are fixed by 电子报告官方格式.docx:
      3 = 课程名称, 4 = 实验项目,
      8..12 = 学院/班级/学号/姓名/指导教师, 13 = 学期, 14 = page-break paragraph.
    Values are underlined exactly like the official blanks.
    """
    P = doc.paragraphs

    def field(idx, label, value, size):
        p = P[idx]
        _clear_runs(p)
        set_font(p.add_run(label), "宋体", size)
        set_font(p.add_run(" " + value), "宋体", size, underline=True)

    field(3, "课程名称：", course, 16)
    field(4, "实验项目：", project, 16)
    field(8, "学    院：", college, 14)
    field(9, "班    级：", class_name, 14)
    field(10, "学    号：", student_id, 14)
    field(11, "姓    名：", name, 14)
    field(12, "指导教师：", teacher, 14)

    p = P[13]
    _clear_runs(p)
    set_font(p.add_run("学    期："), "宋体", 14)
    set_font(p.add_run(year), "宋体", 14, underline=True)
    set_font(p.add_run(" 学年第 "), "宋体", 14)
    set_font(p.add_run(term), "宋体", 14, underline=True)
    set_font(p.add_run(" 学期"), "宋体", 14)


def clear_placeholder_body(doc, pagebreak_paragraph_index=14):
    """Delete every placeholder body element after the cover page break (keep sectPr)."""
    body = doc.element.body
    pb = doc.paragraphs[pagebreak_paragraph_index]._p
    started = False
    for el in list(body):
        if el is pb:
            started = True
            continue
        if started and el.tag != qn("w:sectPr"):
            body.remove(el)


# ---------------------------------------------------------------- layout -----
def no_snap(paragraph):
    """Turn off snap-to-grid on one paragraph (template uses w:docGrid)."""
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:snapToGrid")) is not None:
        return
    snap = OxmlElement("w:snapToGrid")
    snap.set(qn("w:val"), "0")
    sp = pPr.find(qn("w:spacing"))
    if sp is not None:
        sp.addprevious(snap)
    else:
        pPr.append(snap)


def disable_snap_for_body(doc, start_index=15):
    """Apply no_snap() to all body paragraphs and table cells. Call before save."""
    for p in doc.paragraphs[start_index:]:
        no_snap(p)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    no_snap(p)


def add_title(doc, text, size=22):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.line_spacing = 1.5
    set_font(p.add_run(text), "宋体", size, True)
    return p


# ---------------------------------------------------------------- content ----
def para(doc, text="", size=12, bold=False, font="宋体", align=None, indent=True,
         before=0, after=0, line=1.32):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if indent:
        pf.first_line_indent = Pt(size * 2)
    if align is not None:
        p.alignment = align
    if text:
        set_font(p.add_run(text), font, size, bold)
    return p


def heading(doc, text, before=9, after=5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.2
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.keep_with_next = True
    set_font(p.add_run(text), "宋体", 14, True)
    return p


def subheading(doc, text, before=6, after=3):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.2
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.keep_with_next = True
    set_font(p.add_run(text), "宋体", 12, True)
    return p


def formula(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.32
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.left_indent = Cm(0.85)
    set_font(p.add_run(text), "宋体", 12)
    return p


def figure(doc, path, width_cm, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(path, width=Cm(width_cm))

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(4)
    cap.paragraph_format.line_spacing = 1.0
    set_font(cap.add_run(caption), "宋体", 10.5)
    return p


def table_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_with_next = True
    set_font(p.add_run(text), "宋体", 10.5)
    return p


def add_table(doc, rows, widths_cm, row_height_cm=0.62):
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for i, row in enumerate(rows):
        tr = table.rows[i]
        tr.height = Cm(row_height_cm)
        for j, val in enumerate(row):
            cell = tr.cells[j]
            cell.width = Cm(widths_cm[j])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            set_font(p.add_run(val), "宋体", 10.5, bold=(i == 0))
    return table


def note_line(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.0
    set_font(p.add_run(text), "宋体", 10.5)
    return p


# ---------------------------------------------------------------- render -----
def render(docx_path, out_dir, dpi=90):
    """
    Convert docx to PDF and page PNGs with LibreOffice + Poppler.

    For a 预习报告 this is an internal visual check only -- do not deliver the
    PDF. For a 完整实验报告 the PDF is part of the deliverable.
    """
    os.makedirs(out_dir, exist_ok=True)
    exe = "soffice" if os.environ.get("PATH") else "soffice"
    subprocess.run([exe, "--headless", "--convert-to", "pdf",
                    "--outdir", out_dir, docx_path], check=False)
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    subprocess.run(["pdftoppm", "-png", "-r", str(dpi), pdf,
                    os.path.join(out_dir, "page")], check=False)
    return pdf
