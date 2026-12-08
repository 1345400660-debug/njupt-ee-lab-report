---
name: njupt-ee-lab-report
description: "Create NJUPT 电工电子实验 reports — both 预习报告 and 完整实验报告 — on the official 电子报告官方格式.docx layout. Use when the user asks for 南京邮电大学 电工电子实验 报告/预习报告/完整报告, mentions 电子报告官方格式, or names a lab such as 差动放大电路 / 晶体管共射放大电路; when they need theory + simulation + measured tables, want images reused from classmates' reports with student numbers/names removed, or want the cover (42pt title, underlined fields) and body (宋体、小四、图表编号) to match the official template exactly. Not for generic Word documents."
---

# NJUPT 电工电子实验报告（预习 / 完整）

## 产出
- `实验名报告_学号姓名.docx` + 同名 `.pdf`，封面/页眉/字体与官方模板一致，图表编号齐全。
- 预习报告：目的、仪器、原理与理论计算、电路图、内容与测试步骤、仿真、小结。
- 完整报告：目的、仪器、原理、电路图、内容与结果、误差分析、小结、附录；必须含"理论值 / 仿真值 / 实测值"三列对照。

## 开工前收集（缺什么问什么）
1. 官方模板 `电子报告官方格式.docx`（工作区一般都有，没有就让用户提供）。
2. 参考报告（同学/学长的好报告）——只学结构和版式，不照抄数据。
3. 数据来源：教材页（如 P109）、课堂手写记录、示波器照片、Multisim 截图。
4. 学生信息：姓名、学号、班级、学院、指导教师、学期、实验项目名。
5. 用户自己实验课拍的照片（**必须用上**，至少一处）。
6. 明确是预习还是完整报告。

## 工作流

### 1. 读材料（先看再动手）
```powershell
pandoc -t markdown "电子报告官方格式.docx" -o tpl.md
pandoc -t markdown "参考报告.docx" -o ref.md
soffice --headless --convert-to pdf --outdir render "参考报告.docx"
pdftoppm -png -r 80 render\参考报告.pdf render\ref
```
用 python-docx 检查模板的封面段落、字号、缩进、下划线、页眉页脚和 `w:docGrid`。

**官方封面固定参数**（来自 `电子报告官方格式.docx`，不要自己改）：
- 段落 0 = 42pt 居中标题（含浮动校徽，**不要动**）；3 = 课程名称、4 = 实验项目（16pt，首行缩进 1.693cm）；8~12 = 学院/班级/学号/姓名/指导教师（14pt，左缩进 2.748cm）；13 = 学期；14 = 分页符。
- 填写值加下划线；学期为"2026-2027 学年第 1 学期"，年份和"1"分别下划线。
- 页眉"电工电子教学实验中心"；页脚空（官方无页码）。

### 2. 定结构与数据
- 先列公式 → 算理论值 → 看仿真截图 → 对实测记录，三者必须能互相解释。
- 预习报告不要编实测数据；完整报告必须有实测列（照片读不出的项可注明"未测"）。
- 表格列：参数 / 理论值 / 仿真值 / 实测值；表题在上、图题在下。

### 3. 处理图片
- 从 docx 解压取 `word/media`，或复制参考报告的图。
- 去掉别人的学号/姓名：用 `scripts/clean_photo.remove_blue_watermark`（检测蓝色文字 → 用干净区域克隆覆盖）。
- 示波器照片裁到波形区，避免屏幕上的数字和正文表格打架；必要时提亮。
- 手绘电路/手写记录可直接用；用户的现场照片至少用一次。

### 4. 生成 docx（**以官方模板为底稿**）
```python
import sys
sys.path.insert(0, r"<skill>\scripts")
from docx_helpers import *

doc = load_official_template("电子报告官方格式.docx")
fill_cover(doc, project="差动放大电路", class_name="BXXXXXX",
           student_id="BXXXXXXXX", name="姓名", teacher="指导教师")
clear_placeholder_body(doc)          # 保留封面和分页符
add_title(doc, "差动放大电路")
heading(doc, "一、 实验目的"); para(doc, "……")
formula(doc, "ICQ1 = ICQ2 = (|VEE| − VBE)/(2Re) ≈ 0.50 mA")
figure(doc, "img/fig1.jpg", 9.4, "图 1  ……")
table_caption(doc, "表 1  ……"); add_table(doc, rows, [3.4]*4); note_line(doc, "注：……")
disable_snap_for_body(doc)           # 必须在 save 前调用
doc.save("报告.docx")
```
要点：
- **不要 `Document()` 新建**，否则封面永远仿不像；只替换模板封面段落的 run。
- 模板带 `w:docGrid`，正文会按网格取整，1.32 行距变两倍 → 给正文和表格单元格加 `w:snapToGrid val=0`。
- 字体：正文宋体 12pt；一级标题宋体 14pt 加粗（"一、 实验目的"中间留空格）；报告标题宋体 22pt 加粗居中；题注 10.5pt。
- 表格 Table Grid、表头加粗、行高 0.62cm；图宽 ≤14.6cm。
- 页脚不加页码；页眉保留模板的"电工电子教学实验中心"。

### 5. 渲染检查（必做）
```powershell
soffice --headless --convert-to pdf --outdir render report.docx
pdftoppm -png -r 90 render\report.pdf render\p
```
逐页看：
1. 封面和模板对照（标题字号、下划线、字段位置）。
2. 末页是否只剩一两行、有没有半页空白、图表是否被拆到两页。
3. `pdftotext report.pdf -` 搜旧学号/姓名（旧学号、旧姓名等）和模板占位（XXX、实验名称、正文部分采用）。
4. 表题图题编号连续、正文引用编号一致。

### 6. 交付
- 命名 `实验名报告_学号姓名.docx`，附同名 PDF；旧版备份到 `work/`，不覆盖用户原稿。

## 数据一致性（最容易翻车）
- 先确认电路真实接法。差动电路的调零电位器 W1（1kΩ）跨接在两发射极之间，差模半电路的发射极电阻是 **W1/2**：算进去 Aud≈4.3，按教材忽略则 Aud≈41。两种都出现过，**以用户照片/实测记录为准**，并让三列自洽。
- 用户给的照片优先级最高：从屏幕读数反算（例：Uid=28.8mV(pp)、Uod=1.20V(pp) → Aud=41.7），再据此选公式、写误差。
- 用别人的图时，图里的数字（Aud 标注、示波器读数）必须和表格一致；不一致就裁掉数字区或换图。
- 静态：ICQ=(|VEE|−VBE)/(2Re) 或含 W1/2 的版本，选定一个并在误差分析里解释（电阻 ±5%、VBE 实际值、W1 位置）。

## 常见坑
1. 直接 python-docx 新建 → 封面字体/缩进/下划线全不对。必须用模板。
2. 模板 docGrid → 正文行距翻倍。加 `snapToGrid=0`。
3. 图片和题注被分到两页 → 图片段落 `keep_with_next`。
4. 表格+图连排造成半页空白 → 表在前图在后，或缩小图宽。
5. 别人的图有学号 → 用 `clean_photo` 去掉，检查图片角落和示波器菜单。
6. 中文路径下 pandoc/soffice 报编码错 → `$env:PYTHONIOENCODING='utf-8'`；soffice 可用完整路径 `C:\Program Files\LibreOffice\program\soffice.com`。
7. `pdftoppm` 页数 ≥10 时文件名补零（page-01.png）。
8. 末页只剩一两行 → 精简小结或缩小图片/表格行高。

## 复用脚本
- `scripts/docx_helpers.py`：封面填写、清空模板正文、标题/正文/公式/图表/表格、snapToGrid、渲染。
- `scripts/build_skeleton.py`：完整报告骨架，改 CONFIG 即用。
- `scripts/clean_photo.py`：裁剪、提亮、去蓝色学号水印。
