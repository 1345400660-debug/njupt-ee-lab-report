# njupt-ee-lab-report

An agent skill for building **NJUPT 电工电子实验 reports** — both
**预习报告** (pre-lab) and **完整实验报告** (full lab report) — on the
university's official `电子报告官方格式.docx` layout.

The skill encodes a complete, verified workflow: read the official template,
take the simulation values / screenshots from the reference report (no
simulation is run), compute the theory values, align them with the measured
records, clean classmates' images (remove student numbers), generate the
`.docx` with the correct cover/typography, and deliver only what is needed —
a **预习报告 is `.docx` only**, a **完整实验报告 is `.docx` + PDF**.

> The official template itself is **not** included. Put your own copy of
> `电子报告官方格式.docx` next to the script (or edit the path in
> `scripts/build_skeleton.py`).

## Features

- **Official cover, not an imitation** — fills the real template's cover
  (42 pt title, 16 pt course/project lines, 14 pt fields with underlined
  values, official indents) instead of rebuilding it.
- **Correct body typography** — 宋体 12 pt body, 14 pt bold section headings,
  22 pt bold report title, 10.5 pt captions, `表题在上 / 图题在下`.
- **No simulation, by design** — simulation values, waveform screenshots and
  the Multisim circuit figure are taken from the reference report;
  ngspice/Multisim is never run.
- **Deliverable-aware** — 预习报告 ships as `.docx` only; 完整实验报告 ships as
  `.docx` + PDF.
- **`docGrid` fix** — the official template's line grid doubles the apparent
  line spacing; the helper sets `w:snapToGrid=0` for body paragraphs so
  1.32× spacing renders correctly.
- **Image cleanup helpers** — remove blue student-number/name watermarks by
  cloning a clean patch, crop scope photos to the graticule, brighten photos.
- **Render & check loop** — LibreOffice → PDF → PNG, plus a checklist for
  orphan pages, split figures and leftover template placeholders.

## Requirements

- Python 3.10+
- `python-docx`, `Pillow`
- LibreOffice (`soffice`) and Poppler (`pdftoppm`, `pdftotext`)
- Pandoc (optional, for reading reference reports)

## Install

Copy the folder into your agent's skills directory:

```text
# DSH / Claude-style skills
~/.agents/skills/njupt-ee-lab-report/
```

or clone this repo there:

```bash
git clone https://github.com/<owner>/njupt-ee-lab-report.git \
  ~/.agents/skills/njupt-ee-lab-report
```

## Usage

Ask your agent something like:

- “用 njupt-ee-lab-report 做差动放大电路的完整实验报告”
- “按官方格式做一份晶体管共射放大电路预习报告，图片用别人的，去掉学号”

Or run the skeleton directly:

```bash
python scripts/build_skeleton.py
```

Edit the `CONFIG` block in `scripts/build_skeleton.py` (student info, project
name, image paths) before running.

### Minimal API

```python
import sys
sys.path.insert(0, "scripts")
from docx_helpers import *

doc = load_official_template("电子报告官方格式.docx")
fill_cover(doc, project="差动放大电路", class_name="BXXXXXX",
           student_id="BXXXXXXXX", name="姓名", teacher="指导教师")
clear_placeholder_body(doc)

add_title(doc, "差动放大电路")
heading(doc, "一、 实验目的")
para(doc, "……")
formula(doc, "ICQ1 = ICQ2 = (|VEE| − VBE)/(2Re) ≈ 0.50 mA")
figure(doc, "img/fig1.jpg", 9.4, "图 1  ……")
table_caption(doc, "表 1  ……")
add_table(doc, [["参数", "理论值", "仿真值", "实测值"], ["ICQ/mA", "0.50", "0.477", "0.477"]], [3.4]*4)

disable_snap_for_body(doc)   # must be called before save
doc.save("report.docx")
```

## Repository structure

```text
njupt-ee-lab-report/
├── SKILL.md                  # the skill instructions (workflow, rules, pitfalls)
└── scripts/
    ├── docx_helpers.py       # cover fill, body build, tables/figures, snapToGrid, render
    ├── build_skeleton.py     # runnable full-report skeleton
    └── clean_photo.py        # crop / brighten / remove blue ID watermark
```

## Notes

- Keep the template cover paragraphs untouched; only replace their runs.
- The template's `w:docGrid` is the most common layout bug — see `SKILL.md`.
- 预习报告 does not deliver a PDF; the PDF used for the visual check stays
  under `rendered/`.
- Do not fabricate simulation data: if the reference report has none, leave the
  simulation column blank or state that it is unavailable.
- When reusing a classmate's screenshot, check every corner for a student
  number or name, and make sure any numbers visible in the image agree with
  the report's tables.
- The `电子报告官方格式.docx` template is the property of its author; this
  repository only provides tooling and instructions.

## License

MIT — see [LICENSE](LICENSE).
