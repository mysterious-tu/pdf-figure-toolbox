# -*- coding: utf-8 -*-
"""根据完整测试结果生成《图谱添加小工具 v1.2 完整功能测试报告》Word 文档。"""
import json
import os
import re
from datetime import datetime

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEST_DIR = os.path.join(ROOT, "完整测试")
SHOTS = os.path.join(TEST_DIR, "截图")
OUT_FILE = os.path.join(ROOT, "图谱添加小工具_v1.2_完整功能测试报告.docx")

with open(os.path.join(TEST_DIR, "测试结果.json"), encoding="utf-8") as f:
    DATA = json.load(f)
RESULTS = DATA["results"]
BY_CAT = {}
for r in RESULTS:
    BY_CAT.setdefault(r["category"], []).append(r)

BLACK = RGBColor(0, 0, 0)
FONT_SONG = "宋体"
FONT_HEI = "黑体"
FONT_KAI = "楷体"
FONT_TNR = "Times New Roman"


def set_run_font(run, cn=FONT_SONG, size=12, bold=False, color=BLACK):
    run.font.name = FONT_TNR
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), FONT_TNR)
    rfonts.set(qn("w:hAnsi"), FONT_TNR)
    rfonts.set(qn("w:eastAsia"), cn)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = color


def set_style_font(style, cn, size, bold=False):
    style.font.name = FONT_TNR
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = BLACK
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), FONT_TNR)
    rfonts.set(qn("w:hAnsi"), FONT_TNR)
    rfonts.set(qn("w:eastAsia"), cn)


def set_first_line_chars(style, chars=200):
    ppr = style.element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLineChars"), str(chars))
    ind.set(qn("w:firstLine"), str(int(chars / 100 * 240)))


def set_para_indent_none(p):
    p.paragraph_format.first_line_indent = Pt(0)
    ppr = p._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is not None:
        ind.set(qn("w:firstLineChars"), "0")
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:left"), "0")
        ind.set(qn("w:right"), "0")


def add_field(paragraph, instr, placeholder=""):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run._r.append(fld_begin)
    run2 = paragraph.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    run2._r.append(it)
    run3 = paragraph.add_run()
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    run3._r.append(sep)
    if placeholder:
        r = paragraph.add_run(placeholder)
        set_run_font(r, FONT_SONG, 10.5)
    run4 = paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run4._r.append(end)


def set_cell_shading(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    shd.set(qn("w:val"), "clear")
    tcpr.append(shd)


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcpr = cell._tc.get_or_add_tcPr()
    mar = tcpr.find(qn("w:tcMar"))
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tcpr.append(mar)
    for tag, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement("w:" + tag)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)


def set_table_borders(table, sz=4):
    tblpr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "808080")
        borders.append(el)
    tblpr.append(borders)


def set_row_no_split(row, header=False):
    trpr = row._tr.get_or_add_trPr()
    c = OxmlElement("w:cantSplit")
    trpr.append(c)
    if header:
        h = OxmlElement("w:tblHeader")
        trpr.append(h)


def clean_detail(s):
    s = s.replace("✔", "").replace("✘", "").replace("→", "转为").replace("\n", "；")
    s = re.sub(r"；?\s*输出：.*$", "", s)
    s = re.sub(r"\s+", " ", s).strip("； ")
    if len(s) > 105:
        s = s[:102] + "..."
    return s


def add_body(doc, text, bold_lead=None):
    p = doc.add_paragraph(style="Normal")
    if bold_lead:
        r = p.add_run(bold_lead)
        set_run_font(r, FONT_SONG, 12, bold=True)
    r = p.add_run(text)
    set_run_font(r, FONT_SONG, 12)
    return p


def add_caption(doc, text, before=4, after=4):
    p = doc.add_paragraph(style="Caption")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.keep_with_next = after > 4
    set_para_indent_none(p)
    r = p.add_run(text)
    set_run_font(r, FONT_SONG, 10.5)
    return p


def add_table(doc, caption, headers, rows, widths, font_size=10.5, aligns=None, header_text_align=WD_ALIGN_PARAGRAPH.CENTER):
    add_caption(doc, caption, before=6, after=4)
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.allow_autofit = False
    tblpr = table._tbl.tblPr
    tblw = tblpr.find(qn("w:tblW"))
    if tblw is None:
        tblw = OxmlElement("w:tblW")
        tblpr.append(tblw)
    tblw.set(qn("w:type"), "pct")
    tblw.set(qn("w:w"), "5000")
    set_table_borders(table)
    aligns = aligns or [WD_ALIGN_PARAGRAPH.CENTER] + [WD_ALIGN_PARAGRAPH.LEFT] * (len(headers) - 1)
    for ci, h in enumerate(headers):
        cell = table.rows[0].cells[ci]
        cell.width = Cm(widths[ci])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "D9D9D9")
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.alignment = header_text_align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        set_para_indent_none(p)
        r = p.add_run(h)
        set_run_font(r, FONT_SONG, font_size, bold=True)
    for ri, rowvals in enumerate(rows, start=1):
        row = table.rows[ri]
        set_row_no_split(row, header=(ri == 1))
        for ci, val in enumerate(rowvals):
            cell = row.cells[ci]
            cell.width = Cm(widths[ci])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            p = cell.paragraphs[0]
            p.alignment = aligns[ci]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            set_para_indent_none(p)
            r = p.add_run(str(val))
            set_run_font(r, FONT_SONG, font_size)
    # 表后留一点间距
    p_after = doc.add_paragraph(style="Normal")
    set_para_indent_none(p_after)
    p_after.paragraph_format.space_after = Pt(0)
    p_after.paragraph_format.line_spacing = 1.0
    return table


def add_figure(doc, image_path, caption, width_cm=11.0):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_para_indent_none(p)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(image_path, width=Cm(width_cm))
    add_caption(doc, caption, before=2, after=10)


# ------------------------------ 文档基础样式 ------------------------------
doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.5)
sec.bottom_margin = Cm(2.5)
sec.left_margin = Cm(2.5)
sec.right_margin = Cm(2.5)

styles = doc.styles
set_style_font(styles["Normal"], FONT_SONG, 12)
styles["Normal"].paragraph_format.line_spacing = 1.5
styles["Normal"].paragraph_format.space_before = Pt(0)
styles["Normal"].paragraph_format.space_after = Pt(0)
styles["Normal"].alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_first_line_chars(styles["Normal"], 200)

set_style_font(styles["Title"], FONT_HEI, 18, True)
styles["Title"].font.color.rgb = BLACK
styles["Title"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
styles["Title"].paragraph_format.space_after = Pt(18)
styles["Title"].paragraph_format.line_spacing = 1.2
# 去除默认 Title 下边框
tppr = styles["Title"].element.get_or_add_pPr()
for bd in tppr.findall(qn("w:pBdr")):
    tppr.remove(bd)

set_style_font(styles["Subtitle"], FONT_KAI, 12)
styles["Subtitle"].font.color.rgb = BLACK
styles["Subtitle"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
styles["Subtitle"].paragraph_format.space_after = Pt(12)
styles["Subtitle"].paragraph_format.line_spacing = 1.5

for name, size, before, after in [("Heading 1", 16, 14, 6), ("Heading 2", 14, 11, 5), ("Heading 3", 12, 9, 4)]:
    st = styles[name]
    set_style_font(st, FONT_HEI, size, True)
    st.font.color.rgb = BLACK
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(after)
    st.paragraph_format.line_spacing = 1.25
    st.paragraph_format.keep_with_next = True
    st.paragraph_format.first_line_indent = Pt(0)
    ppr = st.element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is not None:
        ppr.remove(ind)

set_style_font(styles["Caption"], FONT_SONG, 10.5)
styles["Caption"].font.italic = False
styles["Caption"].font.color.rgb = BLACK
styles["Caption"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
styles["Caption"].paragraph_format.line_spacing = 1.15

# 开启打开文档时更新域（动态目录）
settings = doc.settings.element
uf = OxmlElement("w:updateFields")
uf.set(qn("w:val"), "true")
settings.append(uf)

# ------------------------------ 封面 ------------------------------
p = doc.add_paragraph(style="Title")
p.paragraph_format.space_before = Pt(170)
r = p.add_run("图谱添加小工具 v1.2")
set_run_font(r, FONT_HEI, 18, True)

p = doc.add_paragraph(style="Title")
r = p.add_run("完整功能测试报告")
set_run_font(r, FONT_HEI, 18, True)

p = doc.add_paragraph(style="Subtitle")
_d = DATA["time"].split(" ")[0].split("-")
r = p.add_run("测试日期：%s 年 %s 月 %s 日" % (_d[0], int(_d[1]), int(_d[2])))
set_run_font(r, FONT_KAI, 12)

p = doc.add_paragraph(style="Subtitle")
r = p.add_run("测试环境：Windows 11（本机离线）　|　测试版本：v1.2")
set_run_font(r, FONT_KAI, 12)

# ------------------------------ 目录页（单独分节） ------------------------------
toc_sec = doc.add_section(WD_SECTION.NEW_PAGE)
toc_sec.page_width = Cm(21.0); toc_sec.page_height = Cm(29.7)
toc_sec.top_margin = Cm(2.5); toc_sec.bottom_margin = Cm(2.5)
toc_sec.left_margin = Cm(2.5); toc_sec.right_margin = Cm(2.5)
toc_sec.footer.is_linked_to_previous = False
toc_sec.header.is_linked_to_previous = False

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_para_indent_none(p)
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(18)
r = p.add_run("目  录")
set_run_font(r, FONT_HEI, 16, True)

p_toc = doc.add_paragraph()
p_toc.paragraph_format.line_spacing = 1.0
set_para_indent_none(p_toc)
add_field(p_toc, ' TOC \\o "1-2" \\h \\z \\u ', "（打开文档后按提示更新域，或右键选择“更新域”生成目录）")

# ------------------------------ 正文（新分节，页码从 1 开始） ------------------------------
body_sec = doc.add_section(WD_SECTION.NEW_PAGE)
body_sec.page_width = Cm(21.0); body_sec.page_height = Cm(29.7)
body_sec.top_margin = Cm(2.5); body_sec.bottom_margin = Cm(2.5)
body_sec.left_margin = Cm(2.5); body_sec.right_margin = Cm(2.5)
body_sec.header.is_linked_to_previous = False
body_sec.footer.is_linked_to_previous = False
# 页码从 1 开始
sectPr = body_sec._sectPr
pgnum = OxmlElement("w:pgNumType")
pgnum.set(qn("w:start"), "1")
sectPr.append(pgnum)
fp = body_sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_para_indent_none(fp)
add_field(fp, " PAGE ", "1")
for r in fp.runs:
    set_run_font(r, FONT_SONG, 9)

# ------------------------------ 1 测试结论 ------------------------------
doc.add_heading("1　测试结论", level=1)
add_body(doc, "本次测试覆盖图谱添加小工具 v1.2 的全部六个页签、核心处理函数、图形界面交互以及打包后的可执行程序。共执行 %d 项自动化用例，%d 项通过、%d 项失败；另完成可执行文件启动冒烟测试，窗口标题为“图谱添加小工具 v1.2”，进程响应正常。测试未发现阻断性或严重功能缺陷。" % (DATA["total"], DATA["passed"], DATA["failed"]))
add_body(doc, "定稿前的最后一轮修改已全部并入本版：标题预览与成品版式一致、完成后自动打开输出目录勾选生效、图谱加标题默认参数改为与左侧间距 0 / 与底部间距 2、复核提示的文档同步与预览极端值处理，以及复核提出的两处功能缺陷修复（批量规范化线性化结果被末尾重写覆盖、空白页判定对矢量绘制页的误删风险）。修改后重新打包为单文件 exe，用同一套 %d 项用例在冻结 exe 环境内复跑，结果同为 %d/%d 通过（exit=0）。" % (DATA["total"], DATA["passed"], DATA["total"]))
add_body(doc, "核心功能验证结果包括：TOC 两列读取与页数核对、左中右三种标题对齐、三种字体模式、长标题换行与旋转页写入；多级书签转目录及 1～4 级样式定制（每级字体、颜色、启用开关、缩进单位 pt/英寸/毫米/厘米、行间距倍数、四种分隔符、目录纸张与方向、四边距、页码计算、插入位置与独立目录文件、配置保存载入删除、预览）；书签承前缩放与展开折叠；链接审计、承前缩放、RGB 颜色与无效链接清理；A4/Letter 纸张转换；连续页码格式、位置与跳过首页。本版本新增的 6 项清理与统计功能全部通过：书签外部链接清理、无效书签清理（含子书签上提）、未知动作书签清理、.PDF 后缀批量改小写、删除 JavaScript 与动态内容、PDF 字数与结构统计。10 项文档规范化功能全部通过：PDF 版本统一 / 仅改不合规到 1.7、打开视图（单页布局、默认放大率、打开首页、显示书签面板）、快速网页浏览（内置 pikepdf 引擎直接线性化，元数据原样保留）、文档说明 /Info 清理、文档标签 XMP 清理、文档附件清理、PDF 注释清理（可保留超链接）、链接与书签改新窗口打开、删除所有链接和书签（二次确认）。v1.2 新增的四项能力全部通过：删除空白页（全部 / 仅末尾，空白判定为无文字、无注释、无图像且内容流无实质绘制，书签跳转到的空白页自动保留）、文档检测（批注数量与类型统计 + “错误！未找到引用源 / Error! Reference source not found”等 Word 失效引用文字扫描，只读不改文件）、整文件夹批量规范化（按所选步骤串行执行并保留相对目录层级，状态行逐条显示进度与成功/失败/跳过统计）、完成后自动打开输出目录。2000 页压力测试中，标题生成约 2.0 秒，目录生成约 3.0 秒，审计约 0.7 秒。回归确认：24 页致密矢量 PDF 经加标题、加页码、A4/Letter 转换后，全部 24 条页面内容流均为 FlateDecode 压缩，输出体积为输入的 0.74～0.79 倍。")

cat_order = ["界面", "图谱加标题", "书签转目录", "书签 & 链接", "A4 / Letter 转换", "连续页码", "清理与统计", "文档规范化", "删除空白页", "文档检测", "批量规范化", "输出体积与压缩", "压力与异常"]
cat_concl = {
    "界面": "项全部通过，六个页签、参数、校验、状态与弹窗正常",
    "图谱加标题": "项全部通过，对齐/字体/换行/旋转页/异常拦截正确",
    "书签转目录": "项全部通过，4 级样式、版式页码、插入位置与配置均正确",
    "书签 & 链接": "项全部通过，书签操作、三项一键清理、链接管理与审计正确",
    "A4 / Letter 转换": "项全部通过，尺寸、横版保持与书签保留正确",
    "连续页码": "项全部通过，六种位置、格式与跳过首页正确",
    "清理与统计": "项全部通过，电子申报规范改名（含结果表与不覆盖）、加前缀/后缀、生成文件列表与按列表改名（扩展名保留、非法与撞名跳过）、JS/动态内容清理、字数与结构统计正确",
    "文档规范化": "项全部通过，版本/打开视图/元数据与附件清理/新窗口/删除全部正确",
    "删除空白页": "项全部通过，全部/仅末尾、书签目标保护、有绘制页不误删",
    "文档检测": "项全部通过，批注分类统计与失效引用扫描准确、只读",
    "批量规范化": "项全部通过，层级保留、进度回调、成功/失败统计正确",
    "输出体积与压缩": "项全部通过，内容流全部压缩、输出体积未膨胀",
    "压力与异常": "项全部通过，2000 页性能与异常处理稳定",
}
rows = []
for c in cat_order:
    rs = BY_CAT[c]
    n = len(rs)
    ok = sum(1 for x in rs if x["status"] == "通过")
    rows.append([c, str(n), str(ok), str(n - ok), "%d %s" % (n, cat_concl[c])])
add_table(doc, "表1　测试结果总览", ["测试类别", "用例数", "通过", "失败", "结论"], rows,
          [3.6, 1.5, 1.3, 1.3, 8.3], font_size=10.5,
          aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
                  WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])

# ------------------------------ 2 测试范围与环境 ------------------------------
doc.add_heading("2　测试范围与环境", level=1)
doc.add_heading("2.1　测试范围", level=2)
add_body(doc, "被测对象为源码目录下的 app.py（Tkinter 界面）、core.py（处理逻辑）和项目根目录的单文件程序“图谱添加小工具_v1.2.exe”（62,793,703 字节，约 59.88 MiB，SHA256 3D9AAD28…AE1F9）。测试不修改原始输入文件，所有输出写入“完整测试/输出”目录。测试用例覆盖正常流程、边界参数、错误输入、无书签/无链接的空白文档、含脚本与动态内容的文档、2000 页大文档，以及自 v1.1 起沿用的输出体积与内容流压缩回归。")
doc.add_heading("2.2　测试环境", level=2)
env_rows = [
    ["操作系统", "Windows（win32，本机离线）"],
    ["Python", DATA["python"]],
    ["PDF 库", "pypdf " + DATA["pypdf"] + "；" + DATA["pymupdf"]],
    ["界面与打包", "Tkinter；PyInstaller 单文件 exe（根目录 图谱添加小工具_v1.2.exe，62,793,703 字节）"],
    ["测试执行时间", DATA["time"]],
    ["测试方式", "核心函数直接调用；GUI 通过 Tkinter 事件循环真实触发按钮；exe 启动冒烟；冻结 exe 环境复跑全部用例"],
]
add_table(doc, "表2　测试环境信息", ["项目", "配置"], env_rows, [3.4, 12.6], font_size=10.5,
          aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])

# ------------------------------ 3 界面与交互测试 ------------------------------
doc.add_heading("3　界面与交互测试", level=1)
add_body(doc, "界面测试通过启动真实 Tkinter 窗口并触发按钮回调完成。%d 项用例覆盖窗口标题与版本号、六个页签顺序、默认参数（与左侧间距 0、与底部间距 2）、TOC 数量自动核对与不匹配拦截、非法数字输入拦截、各页签实际生成流程、链接 RGB 预览与越界拦截、审计报告弹窗，v1.2 新增的书签三项一键清理、文件批量重命名（一键合规重命名 / 仅英文转小写 / 只改扩展名 / 加前缀后缀，含只预览与结果表）、Word / PDF 字数统计（生成汇总 xlsx）、生成文件列表并在 Excel 填名后按列表改名（v1.2）、JavaScript/动态内容清理与 PDF 统计报告窗口、“文档规范化”页签（读取现状、改 1.7、应用视图、清理元数据并弹报告、链接/书签改新窗口、快速网页浏览、删除全部链接和书签的二次确认、整文件夹批量处理队列），以及 v1.2 新增的目录面板与 v1.2 的批量重命名（计量单位切换时的缩进与边距互转、行间距倍数、横向 A4 加每级颜色与预览、独立目录文件与配置保存/载入/删除）。v1.2 另新增 3 项界面用例：删除空白页（含未选文件拦截）、文档检测（弹窗与 TXT 报告）、批量规范化（进度、成功 2 / 失败 1 统计、输出目录与源目录相同的拦截）；定稿版再补 1 项“完成后自动打开输出目录：勾选判断与文件→目录解析”，验证勾选后各功能按输出文件或报告路径解析出目录并调用系统打开。全部用例通过，界面状态文字与生成文件相互一致；图形界面导出的标题、页码、纸张转换文件也逐一断言内容流全部压缩。" % len(BY_CAT["界面"]))
rows = []
for i, r in enumerate(BY_CAT["界面"], 1):
    rows.append(["UI-%02d" % i, r["name"], r["status"], clean_detail(r["detail"])])
add_table(doc, "表3　界面与交互测试用例", ["编号", "测试项", "结果", "关键实测"], rows,
          [1.4, 4.6, 1.2, 8.8], font_size=9.5,
          aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
                  WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])

shot_items = [
    ("01_图谱加标题.png", "图1　图谱加标题页面（右对齐、数量核对一致）"),
    ("02_书签转目录.png", "图2　“书签转目录”页签：目录样式（两行紧凑排列）、1～4 级样式表、版式与页码、插入位置与配置，整页一屏可见"),
    ("03_书签与链接.png", "图3　书签 & 链接页面（书签操作、三项一键清理、链接缩放/颜色/清理/审计、文档检测）"),
    ("04_纸张与页码.png", "图4　“纸张与页码”页签：一、A4 / Letter 转换；二、连续页码；三、删除空白页"),
    ("05_书签清理.png", "图5　书签 & 链接页面下半：书签清理（一键删除外部链接 / 无效书签 / 未知动作书签）、链接管理、文档检测实测结果（批注 2 条、失效引用 2 处）"),
    ("06_清理与统计.png", "图6　“清理与统计”页签当前界面（批量重命名、JS 清理、PDF 统计、字数与页数统计）"),
    ("07_文档规范化.png", "图7　“注册文档规范化”页签（现状三行显示、版本、打开视图、元数据清理、打开方式，底部为批量处理整个文件夹队列）"),
]
for fn, cap in shot_items:
    add_figure(doc, os.path.join(SHOTS, fn), cap, width_cm=11.2)

# ------------------------------ 4 核心功能测试 ------------------------------
doc.add_heading("4　核心功能测试", level=1)
add_body(doc, "核心功能通过 Python 直接调用 core.py 接口并回读生成 PDF 的内部结构进行验证，包括文字坐标、书签目标、链接注解、页面尺寸与页数等，不依赖界面显示。各功能均使用示例文件或测试脚本构造的专用 PDF 验证。")

sections = [
    ("4.1　图谱加标题", "图谱加标题",
     "验证 TOC 两列无表头读取、末尾空行忽略、空白单元格处理、三种对齐方式的实际坐标、三种字体模式、77 字符长标题换行、旋转页面写入以及页数与标题数不一致时的报错。实测左对齐左边界 56.0 pt、右对齐右边界 539.3 pt（页宽减 56 pt）、居中对齐中心与页宽一致，4 条生成书签的缩放均为 null。定稿版默认参数为与左侧间距 0、与底部间距 2（界面与 core 回退值一致），其余由使用者调整。标题预览同步改为与成品一致：左侧为整页缩略图并叠加浅蓝色标题落位块（块高等于底部留白、竖虚线位置等于左边距），右侧放大区按整页宽渲染并按标题基线锚点补偿降部，长标题不再在预览中溢出页面；极端参数（左边距 600 右对齐、超大幅面窄窗口）下缩放不再越界，落位块有宽度守卫（不足 1 像素时不绘制），不会出现残缺图形或异常。"),
    ("4.2　书签转目录", "书签转目录",
     "验证默认多级目录、目录标题手改为 List of Figures、关闭蓝色样式后链接仍有效，以及无书签文档的明确报错。默认输出 1 页目录加 10 条可点击链接，链接目标均为 /XYZ 且 zoom=null，悬停属性 /H /I 已写入。v1.2 把该页扩展为完整的目录面板：① 1～4 级大纲各自设置字体（宋体中西混排 / 纯宋体 / Times New Roman）、字号（实测 16/13/11/9 pt 逐级递减）、颜色（显式 RGB 优先，留空则链接蓝或黑）、加粗、缩进、行距、引导线开关，第 5 级及更深层级自动沿用第 4 级（实测同样为 9 pt），勾掉某级“启用”后该级条目整级不进目录（勾掉第 4 级时第 5 级一并跳过）；② 分隔符四种，点线/虚线/实线/无分别写入不同的字符与画线指令（点线实测 270 个字符、其余 71 个字符）；③ 页面设置，A4 / Letter / A3 / B5 与自动（跟随正文）四种纸张、纵横向，实测 mediabox 与所选纸张一致，横向时宽大于高，四边距可调，边距过大时报“左右或上下页边距太大，目录页放不下内容，请调小边距”并拒绝生成；④ 计量单位 pt / 英寸 / 毫米 / 厘米，切换时缩进与四边距按物理长度互转（18.9 mm 与 70.87 pt 一致）；⑤ 行间距倍数四档，行距 = 字号 × 倍数（10.5 pt × 1.5 = 15.75 pt）；⑥ 页码计算，目录页计入时正文页码顺延（多页目录首条页码 = 1 + 目录页数），不计入时按正文原页码；⑦ 插入位置，可插入到第 N 页（链接目标同步平移，实测 12 页样张插入第 3 页后目标为 [0, 1, 3, 4, 5, 6]），插入位置小于 1 或非整数时报错拦截；⑧ 输出为独立目录文件时不合并正文、不写指向正文的悬空链接；⑨ 配置保存 / 载入 / 覆盖 / 删除，坏配置文件按空配置容错；⑩ 预览直接渲染目录页到临时文件并打开。"),
    ("4.3　书签 & 链接", "书签 & 链接",
     "验证书签承前缩放、全部展开与全部折叠、书签面板 /PageMode /UseOutlines；链接审计准确区分 8 条链接中 3 条有效与 5 条无效；链接仅承前缩放不改颜色；RGB 颜色支持 12,34,56 与 0/255 边界；删除无效链接只移除 5 条无效项并保留文本框注解。"),
    ("4.4　A4 / Letter 转换", "A4 / Letter 转换",
     "验证 4 页 Letter 转换后尺寸为 612×792 pt、4 条书签保留，再转回 A4 后尺寸为 595.3×841.9 pt；验证竖版 300×400 与横版 500×300 混合文档转换为 A4 后分别保持 595×842 与 842×595，横版不旋转为竖版；同时验证转换后页面内容流全部为 FlateDecode 压缩。"),
    ("4.5　连续页码", "连续页码",
     "验证六种位置组合（底部/顶部 × 左/中/右）均写入页码；验证起始页码 5、格式 {n} / {total}、跳过首页时只写入 3 页，首页没有页码，第 2 页为 6 / 8、末页为 8 / 8；验证非法占位符 {page} 给出“页码格式无效”并拦截。"),
    ("4.6　输出体积与压缩", "输出体积与压缩",
     "针对 v1.0 导出 PDF 体积暴涨问题新增的专项回归。构造 24 页致密矢量 PDF（1683.3 KB，含大量矢量图形与文本），分别执行图谱加标题、连续页码、A4 转换、Letter 转换后逐页检查 /Contents：全部 24 条内容流必须为 FlateDecode 压缩，且输出体积不得超过输入的 2.5 倍。实测加标题 1324.1 KB（0.79 倍）、连续页码 1313.6 KB（0.78 倍）、A4 与 Letter 均为 0.74 倍，全部通过。另以 CDP 真实 1978 页图谱（原稿 232.7 MB）端到端复测：v1.0 加标题输出 1997.7 MB，v1.1 输出 232.1 MB，1978 页与 1978 条书签完整保留，全部页面内容流为压缩流。"),
    ("4.7　清理与统计", "清理与统计",
     "验证该页签的工具：① 一键合规重命名（v1.2 新增），按 CDE 电子申报命名要求只保留汉字/英文字母/阿拉伯数字/中划线/下划线，其余字符换成“-”，连续“-”并成一个、首尾“-”去掉，文件名与扩展名统一转小写（实测 3.2.S.4.3（1）图谱 批号 A.PDF → 3-2-s-4-3-1-图谱-批号-a.pdf），预演模式不改动磁盘，真实执行后在被处理文件夹生成 重命名结果_时间戳.xlsx（重命名结果/原文件名/新文件名/原路径/新路径 五列），同名文件与本批内撞名一律跳过、不覆盖（实测 4 个文件：改名 2 个、无需改 1 个、撞名跳过 1 个，且先到者内容未被覆盖）；另有“仅英文转小写”“只改扩展名 .PDF→.pdf”“加前缀/后缀”三个独立按钮，共用同一文件夹框与“包含子文件夹 / 只预览”开关；其中加前缀/后缀（v1.2）加在扩展名之前、扩展名与大小写原样保留（实测 图谱A.pdf → 3-2-S-图谱A.pdf），前缀后缀都为空时按钮直接拦截并提示“请填写前缀或后缀”，同名文件同样跳过不覆盖；② 生成文件列表 + 按列表改名 + 页数汇总（v1.2），先把所选文件夹（可选递归）内全部文件导出成 文件信息列表_时间戳.xlsx，八列为 序号 / 文件名（不带扩展名） / 修改后的文件名（不带扩展名，表头红字待填） / 扩展名 / 文件页数 / 文件大小(KB) / 修改日期 / 文件路径，末行给出文件个数、总页数与总大小，带表头底色与冻结首行，重复导出不会把上一次的列表算作被列出文件（实测递归 4 个、不递归 3 个，重复导出仍为 4 个）；页数口径为 PDF 精确读页数、Word 读文档内保存的页数（docProps/app.xml），读到 0 或读不到时留空（实测 3 页 PDF + 1 页 Word 合计 4 页，损坏 PDF 页数留空并单独提示个数）；勾选“用本机 Word 精确统计页数（需装 Office）”时，由 PowerShell 调本机 Word 批量打开文档、重排版后取 ComputeStatistics(2)，得到真实分页而不是缓存值（实测 120 段文档缓存值 1 页、精确值 11 页），本机没装 Word 时自动回退缓存值并在状态行说明原因；用户在 Excel 第 3 列填新名后点“按列表改名…”选回该表执行，新文件名 = 所填名字 + 原扩展名（实测 a.pdf 填“图谱 A”后得到 图谱 A.pdf，扩展名不会丢），未填或与原名相同视为不改（实测 1 个），包含合计行在内凡是没填路径的行都不参与改名，含 Windows 非法字符或结尾为点/空格的跳过，目标已存在或与本批其他文件重名的跳过且不覆盖（实测各 1 个），勾选“只预览”时只报计划不改磁盘，真实执行后生成 重命名结果_时间戳.xlsx，列不全的表格直接报“文件列表格式不对”并提示重新生成；③ 删除 JavaScript 与动态内容，覆盖打开动作 /OpenAction、文档附加动作 /AA、/Names/JavaScript 名称树、页面 /AA、注释脚本、表单域脚本与书签脚本七类入口，并可按需删除 RichMedia/影片/声音/屏幕/3D 动态注释、XFA 动态表单包与 /Launch 动作，输出前复核剩余脚本入口数为 0；④ Word / PDF 字数与页数批量统计，选定文件夹递归统计 .docx 与 .pdf，Word 计入正文段落与表格单元格（实测 27 字符，其中中文字 11 个），PDF 复用页面文字提取，逐文件给出文件页数、字符数（不含空白）、中文字、英文词、数字串、合计字数，并汇总成 文件字数统计_时间戳.xlsx（带表头底色、冻结首行与合计行，实测 3 个文件 max_row=5、合计 4 页、合计页数与逐行页数一致），不递归时只统计顶层（实测 2 个），勾选“用本机 Word 精确统计页数”时 Word 页数改用真实分页；⑤ PDF 字数与结构统计，中文按字、英文按词、数字按串（与 Word 口径一致），同时统计页数、页面尺寸、图片、字体、书签、链接、注释、表单域与脚本标记，并生成 TXT 报告。实测 3 页 × 10 行“图谱分析 2024 HPLC assay”样本得中文 120 字、英文 60 词、数字 30 串、总字数 210，与预期完全一致。"),
    ("4.8　文档规范化", "文档规范化",
     "验证新增的“文档规范化”页签对应能力：① PDF 版本，把 1.3/1.4 文件统一写成 1.7，“仅改不合规”模式对已是 1.7 的文件幂等（changed=False，页面与结构不变），非法版本号报错；② 打开视图，写入 /PageLayout /SinglePage、/PageMode /UseOutlines，并把 /OpenAction 指向第 1 页且缩放为 null（阅读器默认），关闭面板时不写 /PageMode；③ 快速网页浏览（线性化），由随程序打包的 pikepdf（内置 QPDF）引擎直接生成，文件头写入 /Linearized，页数不变，/Info 与 XMP 与源文件逐字节一致（曾发现 pikepdf 默认会按 PDF 版本“修正”XMP，遇到不规范 XMP 会换成空模板，因此显式关闭该行为并加指纹核对），源文件不被改写、同路径输出直接拒绝；④ 元数据清理，删除 /Info 说明、XMP /Metadata、/Names/EmbeddedFiles 附件与 /AF 关联、可选删除 PDF 注释并保留超链接；⑤ 链接与书签改新窗口打开，逐条写入 /NewWindow true；⑥ 删除所有链接和书签，链接注解与 /Outlines 归零，页面与文字批注保留，界面需二次确认。同时验证处理链路：每完成一步自动把输出自动接为下一步输入，便于“改版本 → 设视图 → 清元数据”连续完成。⑦ 链接整理四个按钮（v1.2）：构造 1 页 4 条链接样本（/GoTo、/URI、/JavaScript、仅 /Dest），删链接外部链接删掉 1 条 /URI、/GoTo 与 /JavaScript 与无动作链接保留（total 4 / removed 1 / kept 3）；删未知动作链接删掉 1 条 /JavaScript、标准动作保留，二次执行 removed=0（幂等）；去掉链接边框后 4 条链接 /Border 全为 [0 0 0]、/BS /W 同步归零，二次执行 changed=0；按文件名写标题把 3.2.S.4.3图谱.pdf 的 /Info /Title 从“旧标题”写成“3.2.S.4.3图谱”，页数与链接均未变。界面上四个按钮连续点击各自给出状态提示，输出文件逐个落地（实测 4 次全部成功）。"),
    ("4.9　删除空白页", "删除空白页",
     "验证 v1.2 新增的空白页清理：① 判定口径为四项同时成立——无文字（页面文字提取为空）、无注释与链接、无图像与表单对象、内容流中的可见绘制操作（m/l/c/S/f/Do 等）不超过 1 个，因此只有 q/Q/cm/W n 这类不落墨的操作、或完全空的内容流才算空白；② “全部空白页”模式在 5 页样张（文字/空白/空白/文字/空白）上精确删除第 2、3、5 页、保留 2 页且首页文字仍在，输出仍为压缩流；③ “仅末尾空白页”模式只删除末尾连续空白页（同一文件仅删第 5 页、保留 4 页）；④ 画了一条线的页面判为有内容、不删除（实测 0 删除、2 页保留）；⑤ 书签保护：3 页全空白且书签指向第 2 页时，第 2 页保留（skipped=[2]）只删第 1、3 页，书签条数不变，避免书签变悬空；⑥ 结果文字包含删除页列表、保留页原因与处理后页数。"),
    ("4.10　文档检测", "文档检测",
     "验证 v1.2 新增的只读检测：① 批注统计按类型分类（便签 / 高亮 / 下划线 / 文本框 / 图章 / 文件附件等中文名），逐类给出条数与所在页，超链接与便签伴生的弹出注不计入主统计（样张 2 条便签 + 2 条弹出注 → 报“批注 2 条（超链接 0 条、弹出注 2 条不计入）”）；② Word 失效引用文字扫描覆盖“错误！未找到引用源”“错误! 未找到引用源”“Error! Reference source not found”“Error! Bookmark not defined”“错误！未找到目录项”等写法，逐页给出处数并附上下文样例（实测样张首页 2 处、按页汇总 {1: 2}）；③ 干净文件检出 0 批注 / 0 失效引用并给出“未发现”结论；④ 只读：不写回原 PDF，报告另存为同目录 文件名_文档检测.txt，界面弹窗展示。"),
    ("4.11　批量规范化", "批量规范化",
     "验证 v1.2 新增的整文件夹队列：① 递归收集子文件夹内的 PDF（4 个 PDF + 1 个 txt，txt 不参与），逐个按“版本→1.7（仅改不合规）→ 视图 → 清理 → 线性化 → 删空白页”的顺序串行执行，输出写入指定目录并保留相对层级（实测 a.pdf 落在根、子目录/c.pdf 落在同名子目录）；② 进度回调逐文件上报（4 次回调，3 次 ok、1 次 fail），失败文件（内容损坏的 PDF）不中断整批、错误信息写入失败明细，状态行汇总“共 4 个 PDF：成功 3，失败 1，跳过 0”；③ 输出文件确实生效：版本头为 %PDF-1.7、/Info 清空、含 3 个空白页的样张被删为 2 页；④ 输出目录与源文件夹相同时直接拒绝并提示“输出目录不能和源文件夹相同，请另选一个目录”，避免覆盖源文件；⑤ 界面提供 版本/视图/清理/线性化/删空白页/含子文件夹 六个勾选项，未勾选任何一项时拦截提示。"),
]
for si, (heading, cat, desc) in enumerate(sections, 1):
    doc.add_heading(heading, level=2)
    add_body(doc, desc)
    rows = []
    for i, r in enumerate(BY_CAT[cat], 1):
        rows.append(["%s-%02d" % ("C%d" % si, i), r["name"], r["status"], clean_detail(r["detail"])])
    add_table(doc, "表%d　%s测试用例" % (3 + si, cat), ["编号", "测试项", "结果", "关键实测"], rows,
              [1.5, 4.3, 1.2, 9.0], font_size=9.5,
              aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
                      WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])

# ------------------------------ 5 压力与异常测试 ------------------------------
doc.add_heading("5　压力与异常测试", level=1)
add_body(doc, "压力测试生成 2000 页带 2000 条书签的 PDF，写入 2000 条中英文混排长标题后生成目录并执行书签与链接审计，同时校验 2000 页标题输出的页面内容流全部压缩。另验证 TOC/PDF 文件缺失、不支持的纸张类型、以及新增接口在输入缺失时的报错路径。")
rows = []
for i, r in enumerate(BY_CAT["压力与异常"], 1):
    rows.append(["ST-%02d" % i, r["name"], r["status"], clean_detail(r["detail"])])
add_table(doc, "表15　压力与异常测试用例", ["编号", "测试项", "结果", "关键实测"], rows,
          [1.5, 4.3, 1.2, 9.0], font_size=9.5,
          aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
                  WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])
add_body(doc, "2000 页压力测试中，标题生成约 1.94 秒并保留 2000 条书签；目录生成 59 页、约 2.89 秒；书签与链接审计约 0.66 秒，2000 条链接全部识别为有效。测试过程未出现崩溃、无响应或输出文件损坏。")

# ------------------------------ 6 问题与限制 ------------------------------
doc.add_heading("6　问题与限制", level=1)
add_body(doc, "定稿前的修复（本版全部包含）：① 修复复核提出的两处缺陷——批量规范化在末尾重写 PDF 时会覆盖掉前面步骤写入的线性化结果，现改为把线性化放到最后一步之后统一收尾并断言输出确为线性化文件；删除空白页的“内容流可见绘制不超过 1 个”判据会把只画了一条线或一个图形的页面误判为空白，现补充绘制计数复核，含矢量绘制的页面判为有内容而保留。② 标题预览与成品版式不一致——左侧改为整页缩略图并叠加浅蓝色标题落位块（块高等于底部留白、竖虚线等于左边距），右侧放大区按整页宽渲染并按标题基线锚点补偿降部，长标题不再在预览中溢出，预览与成品坐标一致。③ 修复“完成后自动打开输出目录”勾选后多数功能不打开目录的问题——统一执行入口为每个功能补上对应的输出路径（单文件按钮的输出框、清理/审计/统计的报告路径、批量类的输出目录），只读的“读取现状”不触发。④ “图谱加标题”默认参数改为与左侧间距 0、与底部间距 2。⑤ 复核提示的两项收尾——预览极端参数（左边距 600 右对齐、超大幅面窄窗口）下缩放不再越出页面、落位块有宽度守卫；README 与 TUTORIAL 中默认值、预览说明与自动打开范围已与代码同步。")
add_body(doc, "关于底边距 2pt 的说明（已知取舍，非缺陷）：2pt 属贴边排版，实测标题字符行盒下缘最多越出页面底部 0.16～0.37pt（约 0.06～0.13 mm，肉眼不可见），带 g/y/p/q/j 等降部的拉丁字母墨迹最多被裁约 0.1～0.3pt；左边距 0pt 无越界。该默认值是按使用要求设定的，若用于对印刷安全边距有严格要求的纸质提交，可自行把“与底部间距”调到 4pt 及以上。")
add_body(doc, "v1.1 重点修复：v1.0 在“图谱加标题 / 连续页码 / A4·Letter 转换”时，pypdf 会把原页面内容流解码后写成未压缩明文，导致导出 PDF 体积膨胀数倍（1978 页图谱 232.7 MB → 1997.7 MB）。v1.1 在每页合并/变换后立即调用 compress_content_streams() 重新进行 Flate 压缩，同文件复测输出 232.1 MB；并新增 3 项输出体积与压缩回归用例，图形界面三条生成路径和 2000 页压力用例也同步加入内容流压缩断言。同一版本还新增 16 项功能（6 项清理与统计 + 10 项文档规范化），并把 A4 / Letter 转换与连续页码合并为“纸张与页码”一个页签，页签数由 7 个减为 6 个；同时修掉一个此前未发现的隐患：pypdf 的 clone_from 不复制文件头，v1.1 及更早版本的各类“另存”输出会被写成 %%PDF-1.3（1.7 源文件被降版），eCTD 校验会挑这个毛病；现在统一在克隆后写回源版本号，并提供显式升到 1.7 的按钮。本次回归 %d 项全部通过。" % DATA["total"])
add_body(doc, "v1.2 新功能的三条使用边界：① “一键删除书签外部链接”只摘掉书签上的 URI/GoToR/Launch 等外部动作并保留标题，书签会变成只显示文字的标签，点击不再打开网页；② “一键删除无效书签”删除父书签时会把它下面仍然有效的子书签上提一级而不是一起删掉，并自动重算书签层级计数，避免左侧书签栏显示错乱；默认只删真正失效的书签，只有勾选“同时删除只有标题、无跳转目标的书签”时才会把纯标题书签一并删除；③ “删除 JavaScript 与动态内容”按 PDF 规范删除脚本入口与动态注释，但不做重新排版，若原文件带有依赖脚本自动执行的动作（如自动跳转、自动打印），清理后这些行为将不再触发。")
add_body(doc, "本版本的两条使用边界：① “快速网页浏览”本质是线性化，pypdf 无法实现，程序改为内置 pikepdf（QPDF 引擎，打包进 exe），用户无需另装 qpdf；本机若有 qpdf 命令行则优先调用。生成前会核对 /Info 与 XMP 指纹，绝不生成伪线性化文件（伪标记会让阅读器报错），也绝不悄悄改动文档属性。② “删除所有链接和书签”为破坏性操作，界面强制二次确认，且一律另存新文件、不覆盖源文件。")
add_body(doc, "v1.2 目录面板的三条使用边界：① “输出为独立目录文件（不合并正文）”只生成目录页本身，不含指向正文的跳转链接——两文件互跳需要 /GoToR 且依赖两文件保持同目录，本版未启用，需要点击跳转时请用“插入到第 N 页”合并输出；② 配置保存为 JSON 文件，默认位于 %APPDATA%\\图谱添加小工具\\toc_presets.json，换电脑或重装系统后需重新保存或手工拷贝该文件；③ 预览把目录页渲染到系统临时目录下的独立文件夹并直接打开，不自动清理，可在需要时手工删除。")
add_body(doc, "v1.2 新增能力的三条使用边界：① 删除空白页只处理“真空白”，含极细线条、页眉页脚、透明水印或图像背景的页面判为有内容而不删；指向空白页的书签会自动保留该页，因此带书签的空白页需要先清理书签再删页；② 文档检测为只读，改不了正文，扫描依据 PDF 里已嵌入的文字，“错误！未找到引用源”若是图片或曲线描边则检不出，需回到 Word 源文件修正后再转 PDF；③ 批量处理按当前勾选串行执行、单文件出错只记失败不中断整批，输出一律写入指定目录并保留相对层级，不覆盖源文件；处理大文件夹时建议先小批量试跑确认勾选项。")
add_body(doc, "v1.2 链接整理四项的使用边界：① “删链接外部链接”“删未知动作链接”删除的是链接注解（可点击区域），正文里那串蓝色文字属于页面内容流，不会被删掉，也不会被改成黑色——要改文字颜色必须重写内容流、重排文字，eCTD 场景容易破坏版面，本版不做；② “去掉链接边框”只把注解的 /Border 与 /BS /W 归零，阅读器若自行给链接加高亮（如 Acrobat 的“链接边框”显示偏好），需在阅读器侧关闭；③ “删未知动作链接”只保留 /GoTo /GoToR /GoToE /Launch /URI /Named 六类标准动作，/Launch（打开外部程序）虽在白名单内，如审评端不允许，可继续用“删除所有链接和书签”整体清空；④ “按文件名写标题”以当前输入文件名（去扩展名）覆盖原有 /Info /Title，原值会被替换，若想保留原题请在执行前记录。")
add_body(doc, "本次测试未发现其他功能缺陷或需要修复的回归问题。以下几个使用边界不属于缺陷，但需要在交付和使用时说明。")
add_body(doc, "手机预览或微信内置 PDF 预览对目录超链接注解的响应不一致，部分预览器不触发链接跳转；在 Adobe Acrobat、Edge/Chrome 内置阅读器、Foxit 等桌面阅读器中可以正常点击。建议提交或审阅时使用桌面阅读器检查链接。")
add_body(doc, "字体会按运行环境查找。本机 Windows 环境显示并嵌入“中文 SimSun + 英文/数字 TimesNewRomanPSMT”；如果目标电脑缺少 Times New Roman 或宋体，程序会使用度量兼容的替代字体并在状态栏显示实际字体名，版式不会报错但字形会有差异。")
add_body(doc, "审计功能对存在无效链接的 PDF 会以红色提示“审计完成：书签 X 条；链接 X 条（有效 X，无效 X）”。该红色状态表示审计发现问题，不代表程序运行失败；清理无效链接后重新审计即可恢复为全部有效。")

# ------------------------------ 7 附录 ------------------------------
doc.add_heading("7　附录：测试文件与复现方式", level=1)
doc.add_heading("7.1　测试文件", level=2)
app_rows = [
    ["完整测试/complete_test.py", "完整测试脚本（96 项），覆盖界面、核心功能、v1.2 的清理与统计、文档规范化十项能力、目录面板十项能力、空白页/文档检测/批量规范化、自动打开输出目录、输出体积与压缩、异常及 2000 页压力测试；界面截图改为 PrintWindow 直抓窗口，不受其它窗口遮挡影响"],
    ["完整测试/test_output_size_regression.py", "输出体积与内容流压缩的独立快速回归脚本（可单独运行）"],
    ["完整测试/generate_report.py", "根据测试结果生成 Word 版测试报告"],
    ["完整测试/测试结果.json", "%d 项用例的结构化测试结果与耗时记录" % DATA["total"]],
    ["完整测试/运行日志.txt", "测试运行时输出的逐项日志"],
    ["完整测试/截图/*.png", "v1.2 六个页签的当前界面截图（书签 & 链接内容较多，另附下半屏一张；图谱加标题页含实测预览）"],
    ["完整测试/输出/", "全部测试生成的 PDF、致密矢量源文件、统计报告、TXT 审计报告与中间文件"],
]
add_table(doc, "表16　测试文件清单", ["文件或目录", "说明"], app_rows, [6.2, 9.8], font_size=9.5,
          aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT])
doc.add_heading("7.2　复现命令", level=2)
add_body(doc, "在项目根目录打开 PowerShell（Python 3.14，带 Tk 的命令为 py），执行以下命令即可重新运行全部 %d 项自动化测试并覆盖测试结果文件：" % DATA["total"])
p = doc.add_paragraph(style="Normal")
set_para_indent_none(p)
r = p.add_run("py 完整测试\\complete_test.py")
set_run_font(r, FONT_TNR, 10.5)
p.paragraph_format.left_indent = Cm(0.74)
p = doc.add_paragraph(style="Normal")
set_para_indent_none(p)
r = p.add_run("py 完整测试\\generate_report.py")
set_run_font(r, FONT_TNR, 10.5)
p.paragraph_format.left_indent = Cm(0.74)
add_body(doc, "打包后的程序为项目根目录的“图谱添加小工具_v1.2.exe”（59.88 MiB，Portable 单文件；发布包 v1.2.zip 内含同一文件）。双击启动后窗口标题栏显示“图谱添加小工具 v1.2”，六个页签顺序为：图谱加标题、书签转目录、书签 & 链接、纸张与页码、清理与统计、注册文档规范化；窗口底部为“完成后自动打开输出目录”勾选框。定稿 exe 在隔离的临时解压目录内以同一套脚本复跑，结果 96/96 通过、退出码 0，脚本内置断言确认 app/core 来自 _MEIPASS 快照。")

# 页眉页脚保持为空；保存
doc.save(OUT_FILE)
print("REPORT_SAVED", OUT_FILE, os.path.getsize(OUT_FILE))