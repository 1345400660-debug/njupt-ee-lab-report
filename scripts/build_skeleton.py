# -*- coding: utf-8 -*-
"""
Skeleton for a NJUPT 电工电子实验 report (preview or complete).

Copy this file into the workspace, edit the CONFIG / CONTENT block, run:
    python build_report.py
It loads 电子报告官方格式.docx, fills the cover, removes the placeholder body
and writes a new report. Keep the cover code untouched.

Simulation values and Multisim screenshots come from the reference report --
do not run ngspice/Multisim yourself.
A preview report delivers the .docx only (no PDF); a complete report also
delivers a PDF.
"""

import os
import sys

SKILL_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(SKILL_DIR, "scripts"))  # when run from skill dir

# When the script lives in the workspace, point this at the skill's scripts dir:
# sys.path.insert(0, r"C:\Users\<you>\.agents\skills\njupt-ee-lab-report\scripts")

from docx_helpers import (load_official_template, fill_cover, clear_placeholder_body,
                          add_title, para, heading, subheading, formula,
                          figure, table_caption, add_table, note_line,
                          disable_snap_for_body, render)

BASE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(BASE, "电子报告官方格式.docx")
IMG = os.path.join(BASE, "img")

# True = 预习报告（只交 docx，不交付 PDF）；False = 完整报告（docx + PDF）。
PREVIEW = False
OUT = os.path.join(BASE, "实验预习报告_学号姓名.docx" if PREVIEW
                   else "实验报告_学号姓名.docx")

# ------------------------------------------------------------------ cover ----
doc = load_official_template(TEMPLATE)
fill_cover(doc,
           course="电工电子实验",
           project="差动放大电路",
           college="通信与信息工程学院",
           class_name="BXXXXXX",
           student_id="BXXXXXXXX",
           name="姓名",
           teacher="指导教师",
           year="2026-2027", term="1")

clear_placeholder_body(doc)          # keep the cover and its page break

# ------------------------------------------------------------------ body -----
add_title(doc, "差动放大电路")

heading(doc, "一、 实验目的")
para(doc, "1. ……")
para(doc, "2. ……")

heading(doc, "二、 主要仪器设备及软件")
para(doc, "硬件：……")
para(doc, "软件：Multisim 14.0。")

heading(doc, "三、 实验原理")
subheading(doc, "3.1 电路组成")
para(doc, "……")
formula(doc, "ICQ1 = ICQ2 = (|VEE| − VBE)/(2Re) ≈ 0.50 mA")

heading(doc, "四、 实验电路图")
figure(doc, os.path.join(IMG, "fig1_circuit.jpg"), 9.4, "图 1  差动放大电路原理图")
figure(doc, os.path.join(IMG, "fig2_hand.jpg"), 7.0, "图 2  实验电路（手绘）")

heading(doc, "五、 实验内容和实验结果")
para(doc, "……")

table_caption(doc, "表 1  静态工作点（理论值、仿真值与实测值）")
add_table(doc, [
    ["参数", "理论值", "仿真值", "实测值"],
    ["VBE/V", "0.70", "0.615", "0.619"],
    ["ICQ/mA", "0.50", "0.477", "0.477"],
], [3.4, 3.4, 3.4, 3.4])
note_line(doc, "注：……")

heading(doc, "六、 实验小结")
para(doc, "……")

heading(doc, "附  录")
figure(doc, os.path.join(IMG, "figA1_sim.jpg"), 10.6, "图 A1  仿真电路（Multisim）")

# ---------------------------------------------------------------- finish -----
disable_snap_for_body(doc)           # must be called before save
doc.save(OUT)
print("saved", OUT)

# Visual check: the PDF under rendered/ is only for checking.
# Preview report -> keep it there, do NOT deliver it.
# Complete report -> this PDF is delivered together with the docx.
render(OUT, os.path.join(BASE, "rendered"))
