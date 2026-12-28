# -*- coding: utf-8 -*-
"""图谱添加小工具 v1.2 完整功能回归测试。

运行： .venv\\Scripts\\python.exe 完整测试\\complete_test.py
输出： 完整测试\\输出\\*、完整测试\\测试结果.json、完整测试\\截图\\*

v1.2 对齐：六个页签；版本号 v1.2；缩放方式下拉（承前缩放/适合页面/适合宽度/适合可见/实际大小/百分比）
书签、链接、目录条目、打开视图四处共用；
新增用例——PDF 版本改 1.7（全部 / 仅不合规）、打开视图（布局 / 放大率 / 首页 / 书签面板）、
快速网页浏览（内置 pikepdf 引擎直接线性化）、文档说明 / XMP / 附件 / 注释清理、
链接与书签改新窗口打开、删除所有链接和书签。
同时保留 v1.1 的输出体积回归，v1.2 的书签清理 / 后缀 / JS / 统计 / 文档规范化用例。
v1.2 第一档目录面板：4 级样式 + 每级字体/颜色/启用、单位切换、行间距倍数、分隔符（点线/虚线/实线/无）、
页码计算、纸张/方向/边距、插入第 N 页/独立目录文件、配置保存删除、预览。
"""
import ctypes
import io
import json
import os
import re
import shutil
import sys
import time
import traceback
from datetime import datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.chdir(ROOT)

import fitz  # PyMuPDF
import pypdf
from openpyxl import Workbook, load_workbook
from docx import Document as DocxDocument
from pypdf import PdfReader, PdfWriter
from pypdf.generic import (
    ArrayObject, BooleanObject, DecodedStreamObject, DictionaryObject, FloatObject, IndirectObject,
    NameObject, NullObject, NumberObject, RectangleObject, TextStringObject,
)

import core
import app as A
from PIL import ImageGrab

TEST_DIR = os.path.join(ROOT, "完整测试")
OUT = os.path.join(TEST_DIR, "输出")
SHOTS = os.path.join(TEST_DIR, "截图")
os.makedirs(OUT, exist_ok=True)
os.makedirs(SHOTS, exist_ok=True)


def _cleanup(path, **kwargs):
    """清理中间产物；设 KEEP_TEST_OUTPUT=1 时保留，便于排查或避免一次性大批删除。"""
    if os.environ.get("KEEP_TEST_OUTPUT") == "1":
        return
    shutil.rmtree(path, **kwargs)


def _cleanup_file(path):
    """删除单个中间文件；同样受 KEEP_TEST_OUTPUT 开关控制。"""
    if os.environ.get("KEEP_TEST_OUTPUT") == "1":
        return
    import pathlib
    try:
        pathlib.Path(path).unlink()
    except OSError:
        pass

SAMPLE_PDF = os.path.join(ROOT, "示例", "Original.pdf")
SAMPLE_TOC = os.path.join(ROOT, "示例", "TOC.xlsx")
MULTI_PDF = os.path.join(ROOT, "示例", "多级书签目录测试", "多级书签_原始.pdf")
TOC_BASE = os.path.join(ROOT, "示例", "多级书签目录测试", "多级书签_原始.pdf")

RESULTS = []


def norm(s):
    return "".join((s or "").split())


def test(category, name):
    def deco(fn):
        t0 = time.time()
        detail = ""
        try:
            detail = fn() or "断言通过"
            status = "通过"
        except Exception as e:  # noqa: BLE001
            status = "失败"
            detail = "%s: %s" % (type(e).__name__, e)
            traceback.print_exc()
        dt = round(time.time() - t0, 3)
        RESULTS.append({"category": category, "name": name, "status": status,
                        "detail": str(detail), "seconds": dt})
        print("[%s] %s / %s (%.2fs) - %s" % (status, category, name, dt, detail))
        return fn
    return deco


def make_xlsx(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    return path


def make_outline5_pdf(path, pages=12):
    """12 页 + 5 级大纲的样张（每级 1 条 + 第二章）。"""
    from reportlab.pdfgen import canvas as rc
    tmp = path + ".base.pdf"
    c = rc.Canvas(tmp, pagesize=(595, 842))
    for i in range(pages):
        c.setFont("Helvetica", 20)
        c.drawString(60, 700, "page %d" % (i + 1))
        c.showPage()
    c.save()
    w = PdfWriter(clone_from=PdfReader(tmp))
    a = w.add_outline_item("第一章 方法", 0)
    b = w.add_outline_item("1.1 试剂", 1, parent=a)
    cc = w.add_outline_item("1.1.1 色谱柱", 2, parent=b)
    dd = w.add_outline_item("1.1.1.1 柱温", 3, parent=cc)
    w.add_outline_item("1.1.1.1.1 梯度", 4, parent=dd)
    w.add_outline_item("第二章 结果", 5)
    with open(path, "wb") as f:
        w.write(f)
    _cleanup_file(tmp)
    return path


def make_outline_many(path, count):
    """一页正文 + count 条一级书签，用来造多页目录。"""
    from reportlab.pdfgen import canvas as rc
    tmp = path + ".base.pdf"
    c = rc.Canvas(tmp, pagesize=(595, 842))
    c.setFont("Helvetica", 16)
    c.drawString(60, 760, "page 1")
    c.showPage()
    c.save()
    w = PdfWriter(clone_from=PdfReader(tmp))
    for i in range(count):
        w.add_outline_item("图%d 对照品色谱图（批号 B2026%03d）" % (i + 1, i), 0)
    with open(path, "wb") as f:
        w.write(f)
    _cleanup_file(tmp)
    return path


def make_badlink_pdf(path):
    def make_link(rect, **kw):
        a = DictionaryObject()
        a[NameObject("/Type")] = NameObject("/Annot")
        a[NameObject("/Subtype")] = NameObject("/Link")
        a[NameObject("/Rect")] = RectangleObject(rect)
        a[NameObject("/Border")] = ArrayObject([NumberObject(0), NumberObject(0), NumberObject(0)])
        for k, v in kw.items():
            a[NameObject(k)] = v
        return a
    w = PdfWriter()
    w.add_blank_page(595, 842)
    w.add_blank_page(595, 842)
    ref2 = w.pages[1].indirect_reference or w._add_object(w.pages[1])
    # 1 有效内部 XYZ 固定缩放 1.5，带自定义颜色
    w.add_annotation(0, make_link([50, 750, 200, 770], **{
        "/Dest": ArrayObject([ref2, NameObject("/XYZ"), NumberObject(0), NumberObject(842), FloatObject(1.5)]),
        "/C": ArrayObject([FloatObject(0.2), FloatObject(0.3), FloatObject(0.4)])}))
    # 2 有效内部 FitH
    w.add_annotation(0, make_link([50, 700, 200, 720], **{
        "/Dest": ArrayObject([ref2, NameObject("/FitH"), NumberObject(842)])}))
    # 3 有效外部 URI
    act = DictionaryObject(); act[NameObject("/S")] = NameObject("/URI")
    act[NameObject("/URI")] = TextStringObject("https://example.com/test")
    w.add_annotation(0, make_link([50, 650, 200, 670], **{"/A": act}))
    # 4 无效：无 Dest 无 A
    w.add_annotation(0, make_link([50, 600, 200, 620]))
    # 5 无效：GoTo 缺 /D
    act_gt = DictionaryObject(); act_gt[NameObject("/S")] = NameObject("/GoTo")
    w.add_annotation(0, make_link([50, 550, 200, 570], **{"/A": act_gt}))
    # 6 无效：空 URI
    act_empty = DictionaryObject(); act_empty[NameObject("/S")] = NameObject("/URI")
    act_empty[NameObject("/URI")] = TextStringObject("   ")
    w.add_annotation(0, make_link([50, 500, 200, 520], **{"/A": act_empty}))
    # 7 无效：命名目标不存在
    w.add_annotation(0, make_link([50, 450, 200, 470], **{"/Dest": TextStringObject("NoSuchDest")}))
    # 8 无效：指向不存在页
    w.add_annotation(0, make_link([50, 400, 200, 420], **{
        "/Dest": ArrayObject([IndirectObject(9999, 0, w), NameObject("/Fit")])}))
    # 非链接注解
    note = DictionaryObject(); note[NameObject("/Type")] = NameObject("/Annot")
    note[NameObject("/Subtype")] = NameObject("/Text"); note[NameObject("/Rect")] = RectangleObject([300, 300, 340, 340])
    note[NameObject("/Contents")] = TextStringObject("备注")
    w.add_annotation(0, note)
    w.add_outline_item("第 1 页书签", 0)
    w.add_outline_item("第 2 页书签", 1)
    with open(path, "wb") as f:
        w.write(f)
    return path


def make_messy_bookmark_pdf(path):
    """构造书签混杂的 PDF：有效内部 2 条（含 1 条子书签）、外部 URI 1 条、
    JavaScript 动作 1 条、目标页不存在 1 条、纯标题无跳转 1 条，共 6 条。"""
    w = PdfWriter()
    for _ in range(5):
        w.add_blank_page(595, 842)
    top = w.add_outline_item("1 有效书签", page_number=0)
    w.add_outline_item("1.1 有效子书签", page_number=1, parent=top)
    w.add_outline_item("2 有效书签", page_number=2)
    uri = w.add_outline_item("3 网址书签", page_number=3)
    d = uri.get_object()
    d[NameObject("/A")] = DictionaryObject({NameObject("/S"): NameObject("/URI"),
                                            NameObject("/URI"): TextStringObject("https://example.com")})
    d.pop(NameObject("/Dest"), None)
    js = w.add_outline_item("4 脚本书签", page_number=4)
    d = js.get_object()
    d[NameObject("/A")] = DictionaryObject({NameObject("/S"): NameObject("/JavaScript")})
    d.pop(NameObject("/Dest"), None)
    bad = w.add_outline_item("5 坏书签", page_number=0)
    bad.get_object()[NameObject("/Dest")] = ArrayObject([IndirectObject(9999, 0, w), NameObject("/Fit")])
    plain = w.add_outline_item("6 纯标题书签", page_number=1)
    plain.get_object().pop(NameObject("/Dest"), None)
    plain.get_object().pop(NameObject("/A"), None)
    with open(path, "wb") as f:
        w.write(f)
    return path


def make_nested_bad_bookmark_pdf(path):
    """坏父书签（目标页不存在）+ 两个有效子书签 + 1 条尾书签。"""
    w = PdfWriter()
    for _ in range(4):
        w.add_blank_page(595, 842)
    bad = w.add_outline_item("坏父书签", page_number=0)
    bad.get_object()[NameObject("/Dest")] = ArrayObject([IndirectObject(8888, 0, w), NameObject("/Fit")])
    w.add_outline_item("子书签A", page_number=1, parent=bad)
    w.add_outline_item("子书签B", page_number=2, parent=bad)
    w.add_outline_item("尾书签", page_number=3)
    with open(path, "wb") as f:
        w.write(f)
    return path


def make_js_pdf(path):
    """构造带 JavaScript 与动态内容的 PDF：打开动作脚本、文档附加动作、
    名称树脚本、页面动作、注释脚本、表单域脚本、书签脚本 + RichMedia 注释 + XFA。"""
    w = PdfWriter()
    for _ in range(3):
        w.add_blank_page(595, 842)
    js = lambda: DictionaryObject({NameObject("/S"): NameObject("/JavaScript"),
                                   NameObject("/JS"): TextStringObject("x=1")})
    root = w._root_object
    root[NameObject("/OpenAction")] = js()
    root[NameObject("/AA")] = DictionaryObject({NameObject("/WC"): js()})
    root[NameObject("/Names")] = DictionaryObject({NameObject("/JavaScript"): DictionaryObject({
        NameObject("/Names"): ArrayObject([TextStringObject("init"), js()])})})
    p0 = w.pages[0]
    p0[NameObject("/AA")] = DictionaryObject({NameObject("/O"): js()})
    link = DictionaryObject({NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Link"),
                             NameObject("/Rect"): RectangleObject([10, 10, 60, 30]), NameObject("/A"): js()})
    rich = DictionaryObject({NameObject("/Type"): NameObject("/Annot"),
                             NameObject("/Subtype"): NameObject("/RichMedia"),
                             NameObject("/Rect"): RectangleObject([10, 40, 60, 60])})
    note = DictionaryObject({NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Text"),
                             NameObject("/Rect"): RectangleObject([10, 70, 60, 90]),
                             NameObject("/Contents"): TextStringObject("保留的备注")})
    p0[NameObject("/Annots")] = ArrayObject([w._add_object(link), w._add_object(rich), w._add_object(note)])
    field = DictionaryObject({NameObject("/FT"): NameObject("/Tx"), NameObject("/T"): TextStringObject("f1"),
                              NameObject("/AA"): DictionaryObject({NameObject("/K"): js()})})
    root[NameObject("/AcroForm")] = DictionaryObject({
        NameObject("/Fields"): ArrayObject([w._add_object(field)]),
        NameObject("/XFA"): ArrayObject([TextStringObject("xfa")])})
    item = w.add_outline_item("脚本动作书签", page_number=0)
    d = item.get_object()
    d[NameObject("/A")] = js()
    d.pop(NameObject("/Dest"), None)
    with open(path, "wb") as f:
        w.write(f)
    return path


def make_norm_pdf(path):
    """构造“待规范化”样本：3 页、2 条书签、2 条链接（内部 + URI）、1 条文字批注、
    1 个附件、XMP 标签、/Info 标题与作者。"""
    w = PdfWriter()
    for _ in range(3):
        w.add_blank_page(595, 842)
    ref2 = w.pages[1].indirect_reference or w._add_object(w.pages[1])

    link = DictionaryObject()
    link[NameObject("/Type")] = NameObject("/Annot")
    link[NameObject("/Subtype")] = NameObject("/Link")
    link[NameObject("/Rect")] = RectangleObject([50, 750, 200, 770])
    link[NameObject("/Border")] = ArrayObject([NumberObject(0), NumberObject(0), NumberObject(0)])
    link[NameObject("/Dest")] = ArrayObject([ref2, NameObject("/XYZ"), NumberObject(0),
                                             NumberObject(842), FloatObject(1.0)])
    w.add_annotation(0, link)

    act = DictionaryObject()
    act[NameObject("/S")] = NameObject("/URI")
    act[NameObject("/URI")] = TextStringObject("https://example.com/ectd")
    link2 = DictionaryObject()
    link2[NameObject("/Type")] = NameObject("/Annot")
    link2[NameObject("/Subtype")] = NameObject("/Link")
    link2[NameObject("/Rect")] = RectangleObject([50, 700, 200, 720])
    link2[NameObject("/Border")] = ArrayObject([NumberObject(0), NumberObject(0), NumberObject(0)])
    link2[NameObject("/A")] = act
    w.add_annotation(0, link2)

    note = DictionaryObject()
    note[NameObject("/Type")] = NameObject("/Annot")
    note[NameObject("/Subtype")] = NameObject("/Text")
    note[NameObject("/Rect")] = RectangleObject([300, 300, 340, 340])
    note[NameObject("/Contents")] = TextStringObject("待删除的批注")
    w.add_annotation(1, note)

    w.add_attachment("原始数据.txt", b"HPLC assay raw data (demo)")
    xmp = DecodedStreamObject()
    xmp.set_data(b'<?xpacket begin=""?><x:xmpmeta xmlns:x="adobe:ns:meta/"/><?xpacket end="w"?>')
    xmp[NameObject("/Type")] = NameObject("/Metadata")
    xmp[NameObject("/Subtype")] = NameObject("/XML")
    w._root_object[NameObject("/Metadata")] = w._add_object(xmp)
    w.add_metadata({"/Title": "旧标题（应被清理）", "/Author": "旧作者"})
    w.add_outline_item("第 1 页书签", 0)
    w.add_outline_item("第 2 页书签", 1)
    with open(path, "wb") as f:
        w.write(f)
    return path


def make_newwin_pdf(path):
    """新窗口打开专项样本：2 条链接（内部 /GoTo + 外部 GoToR）、2 条书签（内部 + GoToR）。
    按 PDF 规范 /NewWindow 仅对 GoToR/GoToE 外部目标文档动作有效；内部 /GoTo、/Dest 不写。"""
    w = PdfWriter()
    for _ in range(3):
        w.add_blank_page(595, 842)
    ref0 = w.pages[0].indirect_reference or w._add_object(w.pages[0])

    # 链接 1：内部跳转 /GoTo
    goto = DictionaryObject()
    goto[NameObject("/S")] = NameObject("/GoTo")
    goto[NameObject("/D")] = ArrayObject([ref0, NameObject("/Fit")])
    ln1 = DictionaryObject()
    ln1[NameObject("/Type")] = NameObject("/Annot")
    ln1[NameObject("/Subtype")] = NameObject("/Link")
    ln1[NameObject("/Rect")] = RectangleObject([50, 750, 200, 770])
    ln1[NameObject("/A")] = goto
    w.add_annotation(0, ln1)

    # 链接 2：外部目标文档 /GoToR
    gor = DictionaryObject()
    gor[NameObject("/S")] = NameObject("/GoToR")
    gor[NameObject("/F")] = TextStringObject("other.pdf")
    gor[NameObject("/D")] = ArrayObject([NumberObject(0), NameObject("/Fit")])
    ln2 = DictionaryObject()
    ln2[NameObject("/Type")] = NameObject("/Annot")
    ln2[NameObject("/Subtype")] = NameObject("/Link")
    ln2[NameObject("/Rect")] = RectangleObject([50, 700, 200, 720])
    ln2[NameObject("/A")] = gor
    w.add_annotation(0, ln2)

    # 书签 1：内部跳转
    w.add_outline_item("内部书签", page_number=0)
    # 书签 2：外部目标文档 GoToR
    ext = w.add_outline_item("外部文档书签", page_number=0)
    d = ext.get_object()
    d[NameObject("/A")] = DictionaryObject({
        NameObject("/S"): NameObject("/GoToR"),
        NameObject("/F"): TextStringObject("other.pdf"),
        NameObject("/D"): ArrayObject([NumberObject(0), NameObject("/Fit")]),
    })
    d.pop(NameObject("/Dest"), None)

    with open(path, "wb") as f:
        w.write(f)
    return path


def make_link_kinds_pdf(path):
    """构造链接类型样本：1 页 4 条链接 —— /GoTo、/URI、/JavaScript、仅 /Dest（无 /A）。
    /GoTo 与 /JavaScript 带 1pt 边框，/URI 与 /Dest 不带边框；/Info 标题为「旧标题」。"""
    w = PdfWriter()
    w.add_blank_page(595, 842)
    ref0 = w.pages[0].indirect_reference or w._add_object(w.pages[0])
    specs = [("goto", True), ("uri", False), ("js", True), ("dest", False)]
    for i, (kind, border) in enumerate(specs):
        a = DictionaryObject()
        a[NameObject("/Type")] = NameObject("/Annot")
        a[NameObject("/Subtype")] = NameObject("/Link")
        a[NameObject("/Rect")] = RectangleObject([50, 620 - i * 40, 200, 660 - i * 40])
        if border:
            a[NameObject("/Border")] = ArrayObject(
                [NumberObject(0), NumberObject(0), FloatObject(1)])
        if kind == "goto":
            act = DictionaryObject()
            act[NameObject("/S")] = NameObject("/GoTo")
            act[NameObject("/D")] = ArrayObject([ref0, NameObject("/Fit")])
            a[NameObject("/A")] = act
        elif kind == "uri":
            act = DictionaryObject()
            act[NameObject("/S")] = NameObject("/URI")
            act[NameObject("/URI")] = TextStringObject("https://example.com/ectd")
            a[NameObject("/A")] = act
        elif kind == "js":
            act = DictionaryObject()
            act[NameObject("/S")] = NameObject("/JavaScript")
            act[NameObject("/JS")] = TextStringObject("app.alert(1)")
            a[NameObject("/A")] = act
        else:
            a[NameObject("/Dest")] = ArrayObject([ref0, NameObject("/Fit")])
        w.add_annotation(0, a)
    w.add_metadata({"/Title": "旧标题"})
    with open(path, "wb") as f:
        w.write(f)
    return path


def link_action_kinds(path):
    """按注解顺序返回 /Link 的动作类型，无 /A 时返回空串。"""
    r = PdfReader(path)
    kinds = []
    for page in r.pages:
        for ref in (page.get("/Annots") or []):
            a = ref.get_object() if hasattr(ref, "get_object") else ref
            if str(a.get("/Subtype", "")) != "/Link":
                continue
            act = a.get("/A")
            act = act.get_object() if hasattr(act, "get_object") else act
            kinds.append(str(act.get("/S", "")) if act is not None else "")
    return kinds


def make_text_pdf(path, pages=3, lines=10):
    """构造文字内容已知的 PDF：每行「图谱分析 2024 HPLC assay」
    → 每行 中文 4 字 / 数字 1 串 / 英文 2 词。"""
    doc = fitz.open()
    for _ in range(pages):
        pg = doc.new_page(width=595, height=842)
        for i in range(lines):
            pg.insert_text((60, 100 + i * 30), "图谱分析 2024 HPLC assay", fontsize=11,
                           fontname="china-s")
    doc.save(path, deflate=True)
    doc.close()
    return path


def make_blank_pdf(path):
    """构造「文字 / 空白 / 空白 / 文字 / 空白」五页 PDF，用于删除空白页用例。"""
    doc = fitz.open()
    for kind in ("text", "blank", "blank", "text", "blank"):
        pg = doc.new_page(width=595, height=842)
        if kind == "text":
            pg.insert_text((60, 120), "HPLC assay page", fontsize=12)
    doc.save(path, deflate=True)
    doc.close()
    return path


def make_detect_pdf(path):
    """构造带 2 条便签批注 + 失效引用文字的 PDF。"""
    doc = fitz.open()
    pg = doc.new_page(width=595, height=842)
    pg.insert_text((60, 100), "HPLC assay page", fontsize=12)
    pg.insert_text((60, 140), "\u9519\u8bef\uff01\u672a\u627e\u5230\u5f15\u7528\u6e90", fontsize=11,
                   fontname="china-s")
    pg.insert_text((60, 180), "Error! Reference source not found", fontsize=11)
    pg.add_text_annot((120, 300), "check here")
    pg.add_text_annot((200, 420), "second note")
    doc.new_page(width=595, height=842)
    doc.save(path, deflate=True)
    doc.close()
    return path


def close_popups(a):
    for w in list(a.winfo_children()):
        try:
            if isinstance(w, A.tk.Toplevel):
                w.destroy()
        except Exception:
            pass


def link_infos(path):
    r = PdfReader(path)
    res = []
    for pn, p in enumerate(r.pages):
        for a in (p.get("/Annots") or []):
            a = a.get_object()
            if str(a.get("/Subtype")) == "/Link":
                c = [round(float(x), 3) for x in a["/C"]] if "/C" in a else None
                dest = a.get("/Dest")
                if dest is not None:
                    d = dest.get_object() if hasattr(dest, "get_object") else dest
                    if isinstance(d, ArrayObject):
                        kind = str(d[1]) if len(d) > 1 else ""
                        zoom = d[4] if len(d) > 4 else None
                        zoom = zoom.get_object() if hasattr(zoom, "get_object") else zoom
                        zoom_s = _zoom_text(zoom) if kind == "/XYZ" else None
                    else:
                        kind = "/Named"
                        zoom_s = None
                else:
                    kind = "/URI" if "/A" in a and str(a["/A"].get_object().get("/S")) == "/URI" else "/Other"
                    zoom_s = None
                res.append({"page": pn + 1, "kind": kind, "zoom": zoom_s, "color": c})
    return res


def outline_items(path):
    r = PdfReader(path)
    out = []
    def walk(items, lvl):
        for it in items:
            if isinstance(it, list):
                walk(it, lvl + 1)
            else:
                try:
                    pn = r.get_destination_page_number(it)
                except Exception:
                    pn = None
                out.append((lvl, it.title, pn))
    walk(r.outline, 0)
    return out


def _zoom_text(z):
    if z is None or isinstance(z, NullObject) or str(z) == "NullObject":
        return "null"
    return str(z)


def outline_raw_dest_zoom(path):
    """返回书签目标的 zoom 值列表（仅 XYZ；pypdf 会把 /A GoTo 解析为 Destination）。"""
    r = PdfReader(path)
    vals = []
    def walk(items):
        for it in items:
            if isinstance(it, list):
                walk(it)
                continue
            if not hasattr(it, "get"):
                continue
            if str(it.get("/Type", "")) == "/XYZ":
                vals.append(_zoom_text(it.get("/Zoom")))
                continue
            d = it.get("/Dest")
            if d is None:
                act = it.get("/A")
                act = act.get_object() if hasattr(act, "get_object") else act
                if isinstance(act, DictionaryObject) and str(act.get("/S", "")) == "/GoTo":
                    d = act.get("/D")
            if d is not None:
                d = d.get_object() if hasattr(d, "get_object") else d
                if isinstance(d, ArrayObject) and len(d) > 1 and str(d[1]) == "/XYZ":
                    vals.append(_zoom_text(d[4] if len(d) > 4 else None))
    walk(r.outline)
    return vals


def outline_dest_arrays(path):
    """返回书签目标数组的 (fit 关键字, zoom 文本) 列表；直接读原始对象，/Fit、/FitH 也能拿到。"""
    r = PdfReader(path)
    res = []
    root = r.trailer["/Root"].get("/Outlines")
    if root is None:
        return res
    root = root.get_object()

    def one(d):
        d = d.get_object() if hasattr(d, "get_object") else d
        if isinstance(d, ArrayObject) and len(d) > 1:
            res.append((str(d[1]), _zoom_text(d[4]) if len(d) > 4 else None))

    def walk(first):
        cur = first
        while cur is not None:
            it = cur.get_object() if hasattr(cur, "get_object") else cur
            d = it.get("/Dest")
            if d is None:
                a = it.get("/A")
                a = a.get_object() if hasattr(a, "get_object") else a
                if isinstance(a, DictionaryObject) and str(a.get("/S", "")) == "/GoTo":
                    d = a.get("/D")
            if d is not None:
                one(d)
            if it.get("/First") is not None:
                walk(it.get("/First").get_object())
            cur = it.get("/Next")

    if root.get("/First") is not None:
        walk(root.get("/First"))
    return res


def _run_tag():
    """本次运行唯一后缀，避免旧输出文件残留/占用导致 PyMuPDF 无法写入。"""
    return "%d_%d" % (os.getpid(), int(time.time()))


def make_rotated_pdf(path):
    doc = fitz.open()
    p = doc.new_page(width=595, height=842)
    p.insert_text((72, 100), "Rotated page content", fontsize=14)
    p.set_rotation(90)
    doc.save(path)
    doc.close()
    return path


def make_dense_pdf(path, pages=24):
    """构造致密矢量 PDF（正常压缩），用于检验输出是否被写成未压缩明文。"""
    doc = fitz.open()
    for pno in range(pages):
        pg = doc.new_page(width=612, height=792)
        shape = pg.new_shape()
        for k in range(900):
            x = 40 + (k * 37) % 520
            y = 60 + (k * 53) % 680
            shape.draw_circle((x, y), 6 + (k % 5))
            shape.finish(color=(0.1, 0.2, 0.6), fill=(0.9, 0.8, 0.3), width=0.4)
        shape.commit()
        for k in range(120):
            pg.insert_text((40 + (k % 4) * 130, 80 + (k // 4) * 22),
                           "Fig %d-%03d sample chromatogram 12.345" % (pno + 1, k), fontsize=7)
    doc.save(path, deflate=True, garbage=3)
    doc.close()
    return path


def content_stats(path):
    """返回 (内容流总数, 未压缩内容流条数, 未压缩字节数)。"""
    r = PdfReader(path)
    total = bad = bad_bytes = 0
    for p in r.pages:
        c = p.get("/Contents")
        if c is None:
            continue
        obj = c.get_object()
        streams = obj if isinstance(obj, list) else [obj]
        for s in streams:
            s = s.get_object()
            total += 1
            flt = s.get("/Filter")
            ok = (flt == "/FlateDecode") or (isinstance(flt, list) and "/FlateDecode" in [str(x) for x in flt])
            if not ok:
                bad += 1
                try:
                    bad_bytes += len(s.get_data())
                except Exception:
                    pass
    return total, bad, bad_bytes


def assert_output_compressed(path, label, max_ratio=None, src_size=None):
    total, bad, bad_bytes = content_stats(path)
    assert total > 0, "%s: 没有页面内容流" % label
    assert bad == 0, "%s: %d/%d 条内容流未压缩（%.1f KB 明文）" % (label, bad, total, bad_bytes / 1024.0)
    if max_ratio is not None and src_size:
        ratio = os.path.getsize(path) / float(src_size)
        assert ratio <= max_ratio, "%s: 输出是输入的 %.2f 倍（上限 %.1f 倍）" % (label, ratio, max_ratio)
    return total


def run_gui():
    app = A.App()
    app.update()

    def pump(sec=0.15):
        end = time.time() + sec
        while time.time() < end:
            app.update(); time.sleep(0.02)

    def wait_status(label, timeout=25):
        end = time.time() + timeout
        while time.time() < end:
            app.update(); time.sleep(0.03)
            txt = label.cget("text")
            if txt and ("完成" in txt or "✘" in txt or "必须" in txt or "请先" in txt):
                return txt
        return label.cget("text")

    def wait_text(label, key, timeout=25):
        """等状态栏出现指定关键字（用于“预览”这类不含“完成”的提示）。"""
        end = time.time() + timeout
        while time.time() < end:
            app.update(); time.sleep(0.03)
            if key in (label.cget("text") or ""):
                return label.cget("text")
        return label.cget("text")

    def select_tab(i):
        app.nb.select(i); app.update(); pump(0.1)

    def _capture_window_pw(hwnd, path):
        """用 PrintWindow(PW_RENDERFULLCONTENT) 直接抓窗口自身画面，不受其它窗口遮挡/屏保影响。"""
        import ctypes
        from ctypes import wintypes

        class _BMIH(ctypes.Structure):
            _fields_ = [("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG), ("biHeight", wintypes.LONG),
                        ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
                        ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG),
                        ("biYPelsPerMeter", wintypes.LONG), ("biClrUsed", wintypes.DWORD),
                        ("biClrImportant", wintypes.DWORD)]

        from PIL import Image
        user32, gdi32 = ctypes.windll.user32, ctypes.windll.gdi32
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        w, h = rect.right - rect.left, rect.bottom - rect.top
        hdc_win = user32.GetWindowDC(hwnd)
        hdc_mem = gdi32.CreateCompatibleDC(hdc_win)
        hbmp = gdi32.CreateCompatibleBitmap(hdc_win, w, h)
        gdi32.SelectObject(hdc_mem, hbmp)
        user32.PrintWindow(hwnd, hdc_mem, 2)
        bmi = _BMIH()
        bmi.biSize = ctypes.sizeof(_BMIH); bmi.biWidth = w; bmi.biHeight = -h
        bmi.biPlanes = 1; bmi.biBitCount = 32; bmi.biCompression = 0
        buf = ctypes.create_string_buffer(w * h * 4)
        gdi32.GetDIBits(hdc_mem, hbmp, 0, h, buf, ctypes.byref(bmi), 0)
        img = Image.frombuffer("RGB", (w, h), buf, "raw", "BGRX", 0, 1).copy()
        gdi32.DeleteObject(hbmp); gdi32.DeleteDC(hdc_mem); user32.ReleaseDC(hwnd, hdc_win)
        img.save(path)

    def grab(path):
        app.update_idletasks(); app.update(); time.sleep(0.25)
        hwnd = ctypes.windll.user32.GetAncestor(app.winfo_id(), 2)
        _capture_window_pw(hwnd, path)

    gui_outputs = {}

    @test("界面", "窗口标题、版本号与六个页签顺序")
    def t_gui_meta():
        assert app.title() == "图谱添加小工具 v1.2", app.title()
        tabs = [app.nb.tab(i, "text").strip() for i in range(app.nb.index("end"))]
        expect = ["图谱加标题", "书签转目录", "书签 & 链接", "纸张与页码",
                  "清理与统计", "注册文档规范化"]
        assert tabs == expect, tabs
        assert app.title_size.get() == "10" and app.title_align.get() == "居中对齐"
        assert app.title_left.get() == "0" and app.title_bottom.get() == "2", (app.title_left.get(), app.title_bottom.get())
        assert app.link_r.get() == "0" and app.link_g.get() == "0" and app.link_b.get() == "255"
        return "标题=%s；页签=%s" % (app.title(), " / ".join(tabs))

    @test("界面", "自动打开输出目录：勾选判断与文件→目录解析")
    def t_gui_auto_open():
        sample_file = os.path.join(OUT, "auto_open_probe.pdf")
        with open(sample_file, "wb") as f:
            f.write(b"%PDF-1.4 probe")
        opened = []
        orig = A.os.startfile
        try:
            A.os.startfile = lambda pth: opened.append(pth)
            # 未勾选：即使传了路径也不打开
            app.auto_open.set(False)
            app._auto_open_dir(sample_file)
            assert opened == [], opened
            # 勾选：文件路径解析到其所在目录
            app.auto_open.set(True)
            app._auto_open_dir(sample_file)
            assert len(opened) == 1 and opened[0] == OUT, opened
            # 勾选：直接传文件夹原样打开
            opened.clear()
            app._auto_open_dir(OUT)
            assert opened == [OUT], opened
            # 空路径不报错、不打开
            opened.clear()
            app._auto_open_dir("")
            assert opened == [], opened
        finally:
            A.os.startfile = orig
            _cleanup_file(sample_file)
        return "未勾选不打开；勾选后文件解析到所在目录、文件夹直开"

    @test("界面", "左侧导航 6 项、图标与页签条隐藏")
    def t_gui_nav():
        assert len(app._nav_rows) == 6, len(app._nav_rows)
        names = [app.nb.tab(i, "text").strip() for i in range(6)]
        nav_names = [str(x[1]).strip() for x in A.NAV_ITEMS]
        assert nav_names == names, (nav_names, names)
        assert A.ttk.Style(master=app).layout("TNotebook.Tab")[0][0] == "null"   # 顶部页签条整条隐藏
        # 导航点击能切页且不报错
        app._nav_click(2); app.update()
        assert app.nb.index("current") == 2
        app._nav_click(0); app.update()
        assert app.nb.index("current") == 0
        return "导航 6 项：%s" % " / ".join(names)

    @test("界面", "预览卡：选 PDF 后渲染真实第 1 页")
    def t_gui_preview_real():
        select_tab(0)
        app.pdf1.set(SAMPLE_PDF); app.update()
        app._draw_title_preview(); app.update()
        img = app._pv_pixmap(None, 200, "h")
        assert img is not None, "第 1 页未能渲染"
        assert img[1] > 50 and img[2] > 100, img[1:3]
        items = app.pv_canvas.find_all()
        assert len(items) >= 6, len(items)
        return "渲染 %dx%d，画布 %d 个元素" % (img[1], img[2], len(items))

    @test("界面", "图谱加标题默认参数与 TOC 数量自动核对")
    def t_gui_toc_match():
        select_tab(0)
        app.pdf1.set(SAMPLE_PDF); app.toc_path.set(SAMPLE_TOC)
        app._load_toc_params()
        assert app._check_toc_pages(True) is True
        assert "数量一致" in app.title_match.cget("text")
        return app.title_match.cget("text")

    @test("界面", "TOC 少一条时红字提示并拦截生成")
    def t_gui_toc_mismatch():
        select_tab(0)
        bad_toc = make_xlsx(os.path.join(OUT, "TOC_少1条.xlsx"), [("图1", "A"), ("图2", "B"), ("图3", "C")])
        out = os.path.join(OUT, "GUI_数量不一致_不应生成.pdf")
        if os.path.exists(out):
            _cleanup_file(out)
        app.pdf1.set(SAMPLE_PDF); app.toc_path.set(bad_toc); app.title_out.set(out)
        ok = app._check_toc_pages(True)
        assert ok is False
        app.btn1.configure(state="normal")
        app.btn1.invoke(); pump(0.2)
        st = app.status1.cget("text")
        assert "数量不一致" in st and "少了 1 条" in st, st
        assert not os.path.exists(out)
        return st.replace("\n", " ")

    @test("界面", "图谱加标题页面：非法字号拦截")
    def t_gui_title_badnum():
        select_tab(0)
        app.pdf1.set(SAMPLE_PDF); app.toc_path.set(SAMPLE_TOC)
        app._default_title_out(); app.title_out.set(os.path.join(OUT, "GUI_非法字号_不应生成.pdf"))
        app.title_size.set("abc")
        app.btn1.configure(state="normal"); app.btn1.invoke(); pump(0.15)
        st = app.status1.cget("text")
        assert "必须是数字" in st, st
        app.title_size.set("10")
        return st

    @test("界面", "图谱加标题页面：一键生成标题+书签（右对齐）")
    def t_gui_titles_run():
        select_tab(0)
        out = os.path.join(OUT, "GUI_Original_标题.pdf")
        gui_outputs["title_pdf"] = out
        app.pdf1.set(SAMPLE_PDF); app.toc_path.set(SAMPLE_TOC); app._load_toc_params()
        app.title_out.set(out)
        app.title_size.set("10"); app.title_left.set("56"); app.title_bottom.set("28")
        app.title_wrap.set("42"); app.title_align.set("右对齐"); app.title_font.set(core.MIXED_CN_LATIN)
        app.btn1.configure(state="normal"); app.btn1.invoke(); pump(0.2)
        st = wait_status(app.status1)
        assert "完成" in st and os.path.isfile(out), st
        assert len(PdfReader(out).pages) == 4
        assert len(outline_items(out)) == 4
        page = fitz.open(out)[0]
        lines = [l for b in page.get_text("dict")["blocks"] for l in b.get("lines", [])
                 if l["bbox"][1] > page.rect.height - 80]
        assert lines and abs(max(l["bbox"][2] for l in lines) - (page.rect.width - 56)) < 1.5
        assert_output_compressed(out, "GUI 图谱加标题输出")
        return st.replace("\n", " ")

    @test("界面", "书签转目录页面：恢复默认样式与非法行距拦截")
    def t_gui_toc_style():
        select_tab(1)
        app.toc2_pdf.set(MULTI_PDF); app._default_toc2_out()
        app.toc2_out.set(os.path.join(OUT, "GUI_非法样式_不应生成.pdf"))
        app._reset_toc_level_vars()
        assert app.toc2_level_vars[0]["size"].get() == "10.5"
        assert app.toc2_level_vars[1]["indent"].get() == "18.9"
        assert app.toc2_level_vars[0]["dots"].get() is True
        app.toc2_level_vars[2]["leading"].set("5")
        app.btn2.configure(state="normal"); app.btn2.invoke(); pump(0.15)
        st = app.status2.cget("text")
        assert "1.05" in st and "✘" in st, st
        assert not os.path.exists(os.path.join(OUT, "GUI_非法样式_不应生成.pdf"))
        app._reset_toc_level_vars()
        return st

    @test("界面", "书签转目录页面：自定义目录标题与按级别样式生成")
    def t_gui_toc_run():
        select_tab(1)
        out = os.path.join(OUT, "GUI_多级目录_自定义.pdf")
        gui_outputs["toc_pdf"] = out
        app.toc2_pdf.set(MULTI_PDF); app.toc2_out.set(out)
        app.toc2_heading.set("Table of Contents")
        app.toc2_size.set("12")
        app._reset_toc_level_vars()
        styles = [
            ("12", True, "0", "26", True),
            ("11", True, "16", "22", True),
            ("10", False, "34", "18", False),
            ("9", False, "50", "15", False),
        ]
        for row, vals in zip(app.toc2_level_vars, styles):
            row["size"].set(vals[0]); row["bold"].set(vals[1]); row["indent"].set(vals[2])
            row["leading"].set(vals[3]); row["dots"].set(vals[4])
        app.toc2_font.set(core.MIXED_CN_LATIN); app.toc2_link.set(True)
        app.btn2.configure(state="normal"); app.btn2.invoke(); pump(0.2)
        st = wait_status(app.status2)
        assert "完成" in st and os.path.isfile(out), st
        r = PdfReader(out)
        assert len(r.pages) == 11
        links = [a.get_object() for a in (r.pages[0].get("/Annots") or [])
                 if str(a.get_object().get("/Subtype")) == "/Link"]
        assert len(links) == 10
        doc = fitz.open(out)
        txt = norm(doc[0].get_text())
        assert "TableofContents" in txt
        assert "第1章" in txt
        return st.replace("\n", " ")

    @test("界面", "书签转目录页面：单位切换、行间距倍数与非法取值拦截")
    def t_gui_toc_units():
        select_tab(1)
        app.toc2_pdf.set(MULTI_PDF); app._default_toc2_out()
        app.toc2_size.set("10.5"); app._reset_toc_level_vars()
        app.toc2_unit.set("毫米"); app._on_toc_unit_change()
        assert abs(float(app.toc2_level_vars[1]["indent"].get()) - 6.667) < 0.01, \
            app.toc2_level_vars[1]["indent"].get()
        assert abs(float(app.toc2_margin["上"].get()) - 28.222) < 0.01, app.toc2_margin["上"].get()
        assert "毫米" in app._toc_indent_head.cget("text"), app._toc_indent_head.cget("text")
        app.toc2_unit.set("pt"); app._on_toc_unit_change()
        assert abs(float(app.toc2_level_vars[1]["indent"].get()) - 18.9) < 0.05, \
            app.toc2_level_vars[1]["indent"].get()
        app.toc2_factor.set("1.5 倍"); app._apply_leading_factor()
        assert app.toc2_level_vars[0]["leading"].get() == "15.75", app.toc2_level_vars[0]["leading"].get()
        app.toc2_factor.set(core.TOC_LEADING_DEFAULT); app._apply_leading_factor()
        assert app.toc2_level_vars[0]["leading"].get() == "19.95"

        app.toc2_level_vars[0]["color"].set("300,0,0")
        try:
            app._toc_params()
            raise AssertionError("颜色越界未拦截")
        except ValueError as e:
            assert "颜色" in str(e), e
        app.toc2_level_vars[0]["color"].set("1,2")
        try:
            app._toc_params()
            raise AssertionError("颜色个数不对未拦截")
        except ValueError as e:
            assert "颜色" in str(e), e
        app.toc2_level_vars[0]["color"].set("")
        for row in app.toc2_level_vars:
            row["enabled"].set(False)
        try:
            app._toc_params()
            raise AssertionError("全禁用未拦截")
        except ValueError as e:
            assert "至少启用一级" in str(e), e
        for row in app.toc2_level_vars:
            row["enabled"].set(True)
        bad_out = os.path.join(OUT, "GUI_边距过大_不应生成.pdf")
        if os.path.exists(bad_out):
            _cleanup_file(bad_out)
        try:
            app.toc2_out.set(bad_out)
            app.toc2_margin["左"].set("400")
            app.toc2_margin["右"].set("300")
            app.btn2.configure(state="normal"); app.btn2.invoke(); pump(0.2)
            st = wait_status(app.status2)
            assert "边距" in st and "✘" in st, st
            assert not os.path.exists(bad_out), "边距过大时不应生成文件"
        finally:
            for name, val in (("上", "80"), ("下", "72"), ("左", "72"), ("右", "72")):
                app.toc2_margin[name].set(val)
            app._reset_toc_level_vars()
        return "毫米↔pt 换算 18.9→6.667 往返；行间距 1.5 倍=15.75；颜色/全禁用/边距三类非法均被拦"

    @test("界面", "书签转目录页面：按参数生成并预览（横向 A4 + 每级颜色）")
    def t_gui_toc_run_full():
        select_tab(1)
        out = os.path.join(OUT, "GUI_目录_横向A4.pdf")
        app.toc2_pdf.set(MULTI_PDF); app.toc2_out.set(out)
        app._reset_toc_level_vars()
        app.toc2_page.set("A4"); app.toc2_orient.set("横向")
        app.toc2_dot.set("虚线")
        app.toc2_count.set("目录页不计入页码（按正文原页码）")
        app.toc2_level_vars[0]["color"].set("0,102,204")
        app.toc2_level_vars[0]["size"].set("13")
        app.toc2_level_vars[0]["leading"].set("24")
        app.btn2.configure(state="normal"); app.btn2.invoke(); pump(0.2)
        st = wait_status(app.status2)
        assert "完成" in st and os.path.isfile(out), st
        mb = PdfReader(out).pages[0].mediabox
        assert float(mb.width) > float(mb.height), mb
        assert abs(float(mb.width) - 841.89) < 1.5, mb
        stream = PdfReader(out).pages[0].get_contents().get_data()
        assert b".4 .8 rg" in stream, "未写入自定义蓝色"
        opened = []
        orig = A.os.startfile
        try:
            A.os.startfile = lambda pth: opened.append(pth)
            app.preview_toc()
        finally:
            A.os.startfile = orig
        assert app._toc_preview_path and os.path.isfile(app._toc_preview_path), app._toc_preview_path
        assert len(PdfReader(app._toc_preview_path).pages) == 1
        assert opened and opened[0].endswith(".pdf"), opened
        assert "预览已生成" in app.status2.cget("text"), app.status2.cget("text")
        app._reset_toc_level_vars()
        app.toc2_page.set("自动（跟随正文）"); app.toc2_orient.set("纵向")
        app.toc2_dot.set("点线"); app.toc2_count.set("目录页计入页码（正文页码顺延）")
        return st.replace("\n", " ")[:56] + "；预览 " + os.path.basename(app._toc_preview_path)

    @test("界面", "书签转目录页面：独立目录文件与配置保存/载入/删除")
    def t_gui_toc_separate_preset():
        select_tab(1)
        pf = os.path.join(OUT, "GUI_目录配置.json")
        if os.path.exists(pf):
            _cleanup_file(pf)
        orig_file = core.toc_preset_file
        core.toc_preset_file = lambda path=None: pf
        try:
            app.toc2_pdf.set(MULTI_PDF)
            app.toc2_sep.set(True); app._on_toc_sep()
            assert str(app.toc2_insert_spin.cget("state")) == "disabled"
            assert app.toc2_out.get().endswith("多级书签_原始_目录.pdf"), app.toc2_out.get()
            solo = os.path.join(OUT, "GUI_目录_独立.pdf")
            app.toc2_out.set(solo)
            app.btn2.configure(state="normal"); app.btn2.invoke(); pump(0.2)
            st = wait_status(app.status2)
            assert "独立文件" in st and os.path.isfile(solo), st
            rs = PdfReader(solo)
            assert len(rs.pages) == 1 and not (rs.pages[0].get("/Annots") or [])

            app.toc2_sep.set(False); app._on_toc_sep()
            app.toc2_heading.set("附图目录"); app.toc2_dot.set("实线")
            app.toc2_level_vars[2]["enabled"].set(False)
            app.toc2_level_vars[0]["color"].set("0,0,0")
            orig_ask = A.simpledialog.askstring
            try:
                A.simpledialog.askstring = lambda *a, **k: "GUI配置"
                app.save_toc_preset_dialog()
            finally:
                A.simpledialog.askstring = orig_ask
            assert "已保存配置" in app.status2.cget("text"), app.status2.cget("text")
            assert "GUI配置" in app.toc2_preset_cb.cget("values"), app.toc2_preset_cb.cget("values")

            app.toc2_heading.set("改坏了"); app.toc2_dot.set("无")
            app.toc2_level_vars[2]["enabled"].set(True); app.toc2_level_vars[0]["color"].set("")
            app.toc2_preset.set("GUI配置")
            app.load_toc_preset()
            assert app.toc2_heading.get() == "附图目录" and app.toc2_dot.get() == "实线"
            assert app.toc2_level_vars[2]["enabled"].get() is False
            assert app.toc2_level_vars[0]["color"].get() == "0,0,0"
            assert "已载入配置" in app.status2.cget("text")

            orig_yes = A.messagebox.askyesno
            try:
                A.messagebox.askyesno = lambda *a, **k: True
                app.delete_toc_preset()
            finally:
                A.messagebox.askyesno = orig_yes
            assert core.load_toc_presets() == {}, core.load_toc_presets()
            assert app.toc2_preset_cb.cget("values") == () or "GUI配置" not in app.toc2_preset_cb.cget("values")
        finally:
            core.toc_preset_file = orig_file
            app.toc2_sep.set(False); app._on_toc_sep()
            app._reset_toc_level_vars()
        return "独立目录 1 页无链接；配置保存→载入（标题/分隔符/隐藏级别/颜色全恢复）→删除"

    @test("界面", "书签 & 链接：书签承前缩放、展开、折叠")
    def t_gui_bookmarks():
        select_tab(2)
        if not os.path.exists(MULTI_PDF):
            raise FileNotFoundError(MULTI_PDF)
        app.bm_pdf.set(MULTI_PDF); app.bm_panel.set(True)
        out1 = os.path.join(OUT, "GUI_书签承前缩放.pdf"); app.bm_out.set(out1)
        app._update_link_swatch()
        app.btn_bm_zoom.configure(state="normal"); app.btn_bm_zoom.invoke(); pump(0.2)
        st = wait_status(app.status6)
        assert "完成" in st and "承前缩放" in st, st
        vals = outline_raw_dest_zoom(out1)
        assert vals and all(v == "null" for v in vals), vals
        out2 = os.path.join(OUT, "GUI_书签展开.pdf"); app.bm_out.set(out2)
        app.btn_bm_expand.configure(state="normal"); app.btn_bm_expand.invoke(); pump(0.2)
        st2 = wait_status(app.status6)
        assert "展开" in st2 and os.path.isfile(out2), st2
        out3 = os.path.join(OUT, "GUI_书签折叠.pdf"); app.bm_out.set(out3)
        app.btn_bm_collapse.configure(state="normal"); app.btn_bm_collapse.invoke(); pump(0.2)
        st3 = wait_status(app.status6)
        assert "折叠" in st3 and os.path.isfile(out3), st3
        return "承前缩放 %d 条；展开/折叠完成" % len(vals)

    @test("界面", "书签 & 链接：链接承前缩放、RGB 颜色、无效清理、审计窗口")
    def t_gui_links():
        select_tab(2)
        bad = make_badlink_pdf(os.path.join(OUT, "GUI_坏链接测试.pdf"))
        app.bm_pdf.set(bad)
        # 缩放
        out_zoom = os.path.join(OUT, "GUI_链接仅承前缩放.pdf"); app.bm_out.set(out_zoom)
        app.btn_link_zoom.configure(state="normal"); app.btn_link_zoom.invoke(); pump(0.2)
        st = wait_status(app.status6)
        assert "共检查 8 条链接" in st and "2 条内部链接已按" in st and "承前缩放" in st, st
        infos = link_infos(out_zoom)
        assert infos[0]["zoom"] == "null" and infos[1]["zoom"] == "null"
        assert infos[0]["color"] == [0.2, 0.3, 0.4], infos[0]
        # 非法 RGB
        app.link_r.set("300"); pump(0.1)
        out_bad = os.path.join(OUT, "GUI_非法RGB_不应生成.pdf"); app.bm_out.set(out_bad)
        app.btn_link_color.configure(state="normal"); app.btn_link_color.invoke(); pump(0.15)
        stb = app.status6.cget("text")
        assert "0～255" in stb and not os.path.exists(out_bad), stb
        # RGB 橙色
        app.link_r.set("255"); app.link_g.set("128"); app.link_b.set("0"); pump(0.1)
        assert app.link_swatch.cget("bg").lower() == "#ff8000", app.link_swatch.cget("bg")
        out_col = os.path.join(OUT, "GUI_链接RGB橙色.pdf"); app.bm_out.set(out_col)
        app.btn_link_color.configure(state="normal"); app.btn_link_color.invoke(); pump(0.2)
        stc = wait_status(app.status6)
        assert "RGB(255,128,0)" in stc and os.path.isfile(out_col), stc
        ci = link_infos(out_col)
        assert ci[0]["color"] == [1.0, 0.502, 0.0] and ci[0]["zoom"] == "1.5", ci[0]
        # 清理
        out_clean = os.path.join(OUT, "GUI_链接清理后.pdf"); app.bm_out.set(out_clean)
        app.btn_link_clean.configure(state="normal"); app.btn_link_clean.invoke(); pump(0.2)
        stcl = wait_status(app.status6)
        assert "删除 5 条无效链接" in stcl and os.path.isfile(out_clean), stcl
        assert len(link_infos(out_clean)) == 3
        # 审计
        app.bm_pdf.set(bad); app.status6.configure(text="")
        app.btn_audit.configure(state="normal"); app.btn_audit.invoke(); pump(0.2)
        end = time.time() + 15
        st_a = ""
        while time.time() < end:
            app.update(); time.sleep(0.03)
            st_a = app.status6.cget("text")
            if "审计完成" in st_a:
                break
        assert "审计完成" in st_a and "书签 2 条" in st_a and "链接 8 条" in st_a, st_a
        tops = [w for w in app.winfo_children() if isinstance(w, __import__("tkinter").Toplevel)]
        assert tops, "未弹出审计结果窗口"
        rep = os.path.join(OUT, "GUI_坏链接测试_书签链接审计.txt")
        assert os.path.isfile(rep)
        tops[0].destroy(); pump(0.1)
        return "缩放/颜色/清理/审计全部通过；审计状态：%s" % st_a.split("\n")[0]

    @test("界面", "A4 / Letter 转换页面：Letter 转换")
    def t_gui_convert():
        select_tab(3)
        out = os.path.join(OUT, "GUI_Original_Letter.pdf")
        app.conv_pdf.set(SAMPLE_PDF); app.conv_target.set("Letter"); app.conv_out.set(out)
        app.btn4.configure(state="normal"); app.btn4.invoke(); pump(0.2)
        st = wait_status(app.status4)
        assert "完成" in st and os.path.isfile(out), st
        r = PdfReader(out)
        assert len(r.pages) == 4
        assert abs(float(r.pages[0].mediabox.width) - 612) < 0.1 and abs(float(r.pages[0].mediabox.height) - 792) < 0.1
        assert_output_compressed(out, "GUI A4/Letter 转换输出")
        return st.replace("\n", " ")

    @test("界面", "连续页码页面：格式/起始/位置/跳过首页")
    def t_gui_pagenum():
        select_tab(3)
        out = os.path.join(OUT, "GUI_Original_页码.pdf")
        app.pn_pdf.set(SAMPLE_PDF); app.pn_out.set(out)
        app.pn_fmt.set("{n} / {total}"); app.pn_start.set("5"); app.pn_size.set("9")
        app.pn_pos.set("顶部靠右"); app.pn_margin.set("20"); app.pn_skip.set(True)
        app.btn5.configure(state="normal"); app.btn5.invoke(); pump(0.2)
        st = wait_status(app.status5)
        assert "已为 3 页添加页码" in st and os.path.isfile(out), st
        doc = fitz.open(out)
        assert "5/8" not in norm(doc[0].get_text())
        assert "6/8" in norm(doc[1].get_text()) and "8/8" in norm(doc[3].get_text())
        assert_output_compressed(out, "GUI 连续页码输出")
        return st.replace("\n", " ")

    @test("界面", "连续页码页面：非法数字拦截")
    def t_gui_pagenum_bad():
        select_tab(3)
        app.pn_pdf.set(SAMPLE_PDF); app.pn_out.set(os.path.join(OUT, "GUI_页码非法_不应生成.pdf"))
        app.pn_start.set("abc")
        app.btn5.configure(state="normal"); app.btn5.invoke(); pump(0.15)
        st = app.status5.cget("text")
        assert "必须是数字" in st, st
        app.pn_start.set("1")
        return st

    @test("界面", "书签 & 链接：三个一键清理按钮（外部链接/无效/未知动作）")
    def t_gui_bookmark_clean():
        select_tab(2)
        src = make_messy_bookmark_pdf(os.path.join(OUT, "GUI_书签混杂.pdf"))
        stem = os.path.splitext(os.path.basename(src))[0]
        app.bm_pdf.set(src)
        results = {}
        for btn, key, tag in ((app.btn_bm_del_ext, "ext", "_无外部链接书签"),
                              (app.btn_bm_del_invalid, "inv", "_无无效书签"),
                              (app.btn_bm_del_unknown, "unk", "_无未知动作书签")):
            app.status6.configure(text="")
            btn.configure(state="normal"); btn.invoke(); pump(0.2)
            st = wait_status(app.status6)
            out = os.path.join(OUT, stem + tag + ".pdf")
            assert os.path.isfile(out), st
            results[key] = (st, out)
            for w in [x for x in app.winfo_children() if isinstance(x, __import__("tkinter").Toplevel)]:
                w.destroy()
            pump(0.1)
        st_ext, out_ext = results["ext"]
        assert "已去掉 1 条书签的外部链接" in st_ext and "共 7 条书签" in st_ext, st_ext
        assert len(outline_items(out_ext)) == 7, outline_items(out_ext)
        r = PdfReader(out_ext)
        acts = [core._outline_action_type(d) for _a, d, _b, _c in core._walk_outline(r)]
        assert "/URI" not in acts, acts
        st_inv, out_inv = results["inv"]
        assert "删除 1 条无效书签" in st_inv, st_inv
        items_inv = outline_items(out_inv)
        assert len(items_inv) == 6 and "5 坏书签" not in [t for _l, t, _p in items_inv], items_inv
        st_unk, out_unk = results["unk"]
        assert "删除 1 条未知动作书签" in st_unk, st_unk
        items_unk = outline_items(out_unk)
        assert len(items_unk) == 6 and "4 脚本书签" not in [t for _l, t, _p in items_unk], items_unk
        return "外部 %s / 无效 %s / 未知 %s" % (st_ext.split("\n")[0], st_inv.split("\n")[0],
                                             st_unk.split("\n")[0])

    @test("界面", "清理与统计：.PDF 后缀批量改名（预览模式与真实改名）")
    def t_gui_suffix():
        select_tab(4)
        d = os.path.join(OUT, "GUI_后缀目录")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        for n in ("图谱A.PDF", "图谱B.Pdf", "已是小写.pdf", "说明.txt"):
            with open(os.path.join(d, n), "wb") as f:
                f.write(b"%PDF-1.4\n")
        app.sfx_dir.set(d); app.sfx_recursive.set(True)
        app.sfx_dry.set(True); app.status7.configure(text="")
        app.btn_sfx.configure(state="normal"); app.btn_sfx.invoke(); pump(0.2)
        st_dry = wait_text(app.status7, "预览")
        assert "预览" in st_dry and "将改名 2 个" in st_dry, st_dry
        assert os.path.exists(os.path.join(d, "图谱A.PDF"))
        app.sfx_dry.set(False); app.status7.configure(text="")
        app.btn_sfx.configure(state="normal"); app.btn_sfx.invoke(); pump(0.2)
        st = wait_status(app.status7)
        assert "已改名 2 个" in st, st
        names = sorted(os.listdir(d))
        assert "图谱A.pdf" in names and "图谱B.pdf" in names and "说明.txt" in names, names
        return st.replace("\n", " ")

    @test("界面", "清理与统计：一键合规重命名（GUI，预览 + 真实改名 + 结果表）")
    def t_gui_ectd_rename():
        select_tab(4)
        d = os.path.join(OUT, "GUI_合规重命名")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        for n in ("图谱 A（1）.PDF", "图谱B.Pdf", "已合规-2.pdf", "说明.txt"):
            with open(os.path.join(d, n), "wb") as f:
                f.write(b"%PDF-1.4\n")
        app.sfx_dir.set(d); app.sfx_recursive.set(False)
        app.sfx_dry.set(True); app.status7.configure(text="")
        app.btn_rn.configure(state="normal"); app.btn_rn.invoke(); pump(0.2)
        st_dry = wait_text(app.status7, "预览")
        assert "将改名 2 个" in st_dry, st_dry
        assert os.path.exists(os.path.join(d, "图谱 A（1）.PDF"))
        app.sfx_dry.set(False); app.status7.configure(text="")
        app.btn_rn.configure(state="normal"); app.btn_rn.invoke(); pump(0.2)
        st = wait_status(app.status7)
        assert "已改名 2 个" in st, st
        names = sorted(os.listdir(d))
        assert "图谱-a-1.pdf" in names and "图谱b.pdf" in names, names
        assert "已合规-2.pdf" in names and "说明.txt" in names, names
        reports = [n for n in names if n.startswith("重命名结果_") and n.endswith(".xlsx")]
        assert len(reports) == 1, names
        assert "重命名结果_" in st, st
        return st.replace("\n", " ")

    @test("界面", "清理与统计：加前缀 / 后缀（GUI，含空前缀后缀拦截）")
    def t_gui_affix():
        select_tab(4)
        d = os.path.join(OUT, "GUI_前后缀")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        for n in ("图谱A.pdf", "图谱B.pdf"):
            with open(os.path.join(d, n), "wb") as f:
                f.write(b"%PDF-1.4\n")
        app.sfx_dir.set(d); app.sfx_recursive.set(False); app.sfx_dry.set(False)
        app.affix_prefix.set(""); app.affix_suffix.set("")
        app.status7.configure(text="")
        app.btn_affix.configure(state="normal"); app.btn_affix.invoke(); pump(0.2)
        st_err = wait_status(app.status7)
        assert "请填写前缀或后缀" in st_err, st_err
        app.affix_prefix.set("3-2-S-")
        app.status7.configure(text="")
        app.btn_affix.configure(state="normal"); app.btn_affix.invoke(); pump(0.2)
        st = wait_status(app.status7)
        assert "已改名 2 个" in st, st
        names = sorted(os.listdir(d))
        assert "3-2-S-图谱A.pdf" in names and "3-2-S-图谱B.pdf" in names, names
        return st.replace("\n", " ")

    @test("界面", "清理与统计：Word / PDF 字数统计（GUI，生成汇总 xlsx）")
    def t_gui_count_chars():
        select_tab(4)
        d = os.path.join(OUT, "GUI_字数统计")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        doc = DocxDocument()
        doc.add_paragraph("图谱分析 2024 HPLC assay")
        doc.save(os.path.join(d, "图谱说明.docx"))
        make_text_pdf(os.path.join(d, "图谱报告.pdf"), pages=2, lines=5)
        app.mm_dir.set(d); app.mm_recursive.set(True); app.status11.configure(text="")
        app.btn_mm.configure(state="normal"); app.btn_mm.invoke(); pump(0.3)
        st = wait_status(app.status11)
        assert "完成" in st and "2 个文件" in st, st
        reports = [n for n in os.listdir(d) if n.startswith("文件字数统计_") and n.endswith(".xlsx")]
        assert len(reports) == 1, os.listdir(d)
        return st.replace("\n", " ")

    @test("界面", "清理与统计：生成文件列表 → 填新名 → 按列表改名（GUI 全流程）")
    def t_gui_rename_by_list():
        select_tab(4)
        d = os.path.join(OUT, "GUI_文件列表")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        for n in ("图谱1.pdf", "图谱2.pdf"):
            with open(os.path.join(d, n), "wb") as f:
                f.write(b"%PDF-1.4\n")
        app.list_file.set("")
        app.sfx_dir.set(d); app.sfx_recursive.set(False); app.sfx_dry.set(False)
        app.status7.configure(text="")
        app.btn_list.configure(state="normal"); app.btn_list.invoke(); pump(0.3)
        st = wait_status(app.status7)
        assert "已导出 2 个文件" in st, st
        lists = [n for n in os.listdir(d) if n.startswith("文件信息列表_")]
        assert len(lists) == 1, os.listdir(d)
        p = os.path.join(d, lists[0])
        wb = load_workbook(p); ws = wb.active
        ws.cell(row=2, column=3, value="3-2-S-1-图谱")
        wb.save(p)
        app.list_file.set(p); app.status7.configure(text="")
        app.btn_list_rename.configure(state="normal"); app.btn_list_rename.invoke(); pump(0.3)
        st2 = wait_status(app.status7)
        assert "已改名 1 个" in st2, st2
        names = sorted(os.listdir(d))
        assert "3-2-S-1-图谱.pdf" in names and "图谱2.pdf" in names, names
        assert any(n.startswith("重命名结果_") for n in names), names
        app.list_file.set("")
        return (st.replace("\n", " ") + " → " + st2.replace("\n", " "))[:200]

    @test("界面", "清理与统计：删除 JavaScript 与动态内容（GUI）")
    def t_gui_js():
        select_tab(4)
        src = make_js_pdf(os.path.join(OUT, "GUI_含脚本.pdf"))
        out = os.path.join(OUT, "GUI_已清理JS.pdf")
        app.js_pdf.set(src); app.js_out.set(out)
        app.js_dynamic.set(True); app.js_xfa.set(True); app.js_launch.set(False)
        app.status8.configure(text="")
        app.btn_js.configure(state="normal"); app.btn_js.invoke(); pump(0.2)
        st = wait_status(app.status8)
        assert "完成" in st and os.path.isfile(out), st
        r = PdfReader(out)
        assert core._count_js_left(r) == 0, core._count_js_left(r)
        subs = [str(a.get_object().get("/Subtype")) for a in core._strict_get_annots(r.pages[0])]
        assert "/RichMedia" not in subs and "/Text" in subs, subs
        assert "/XFA" not in r.trailer["/Root"]["/AcroForm"], r.trailer["/Root"]["/AcroForm"]
        return st.replace("\n", " ")

    @test("界面", "清理与统计：PDF 字数统计与报告窗口（GUI）")
    def t_gui_stats():
        select_tab(4)
        src = make_text_pdf(os.path.join(OUT, "GUI_统计样本.pdf"), pages=3, lines=10)
        app.st_pdf.set(src); app.status9.configure(text="")
        app.btn_stat.configure(state="normal"); app.btn_stat.invoke(); pump(0.2)
        st = wait_status(app.status9)
        assert "统计完成" in st and "3 页" in st, st
        tops = [w for w in app.winfo_children() if isinstance(w, __import__("tkinter").Toplevel)]
        assert tops and tops[0].title() == "PDF 统计报告", [t.title() for t in tops]
        txt = tops[0].winfo_children()[0].winfo_children()[0].get("1.0", "end")
        assert "总字数" in txt and "一、字数统计" in txt, txt[:120]
        tops[0].destroy(); pump(0.1)
        rep = os.path.join(OUT, "GUI_统计样本_统计报告.txt")
        assert os.path.isfile(rep)
        return st.replace("\n", " ")

    @test("界面", "文档规范化页：读取现状 → 改 1.7 → 应用视图 → 清理元数据并弹报告")
    def t_gui_norm_chain():
        select_tab(5)
        src = make_norm_pdf(os.path.join(OUT, "GUI_规范化样本.pdf"))
        out = os.path.join(OUT, "GUI_规范化输出.pdf")
        if os.path.exists(out):
            _cleanup_file(out)
        app.norm_pdf.set(src); app.norm_out.set(out)
        app.btn_ov.configure(state="normal"); app.btn_ov.invoke(); pump(1.2)
        ov = app.ov_label.cget("text")
        assert "PDF 版本" in ov and "文档附件：1 个" in ov and "文档标签(XMP)：有" in ov, ov

        app.btn_ver_fix.configure(state="normal"); app.btn_ver_fix.invoke()
        st = wait_status(app.status10)
        assert "1.7" in st, st
        assert PdfReader(out).pdf_header.strip() == "%PDF-1.7"
        assert app.norm_pdf.get() == out, "处理后未把输入串到输出文件"

        app.btn_view.configure(state="normal"); app.btn_view.invoke()
        st = wait_status(app.status10)
        assert "第 1 页" in st and "单页" in st, st
        root_ = PdfReader(out).trailer["/Root"]
        assert str(root_["/PageLayout"]) == "/SinglePage", root_.get("/PageLayout")
        assert str(root_["/PageMode"]) == "/UseOutlines", root_.get("/PageMode")

        app.btn_clean.configure(state="normal"); app.btn_clean.invoke()
        st = wait_status(app.status10)
        assert "共处理" in st, st
        tops = [w for w in app.winfo_children() if isinstance(w, __import__("tkinter").Toplevel)]
        assert tops, "未弹出文档清理报告"
        tops[0].destroy(); pump(0.1)
        r = PdfReader(out)
        assert not r.metadata, r.metadata
        assert len(r.attachments) == 0
        assert "/Metadata" not in r.trailer["/Root"]
        return st.replace("\n", " ")

    @test("界面", "文档规范化页：链接/书签改新窗口打开（仅外部动作），快速网页浏览内置引擎直接出片")
    def t_gui_norm_newwin():
        select_tab(5)
        src = make_newwin_pdf(os.path.join(OUT, "GUI_规范化新窗口样本.pdf"))
        out = os.path.join(OUT, "GUI_规范化新窗口.pdf")
        app.norm_pdf.set(src); app.norm_out.set(out)
        app.btn_link_nw.configure(state="normal"); app.btn_link_nw.invoke()
        st = wait_status(app.status10)
        assert "1 条外部目标链接" in st, st
        rr = PdfReader(out)
        nw_ext = nw_inner = 0
        for p in rr.pages:
            for a in (p.get("/Annots") or []):
                o = a.get_object()
                if str(o.get("/Subtype", "")) != "/Link":
                    continue
                act = o.get("/A")
                act = act.get_object() if hasattr(act, "get_object") else act
                if act is not None and str(act.get(NameObject("/S"), "")) == "/GoToR":
                    assert act.get("/NewWindow") == True, "GoToR 动作字典应写 NewWindow"
                    nw_ext += 1
                else:
                    assert "/NewWindow" not in o, "内部跳转注解本体不应写 NewWindow"
                    nw_inner += 1
        assert nw_ext == 1 and nw_inner == 1, (nw_ext, nw_inner)
        app.btn_bm_nw.configure(state="normal"); app.btn_bm_nw.invoke()
        st = wait_status(app.status10)
        assert "1 条外部目标书签" in st, st
        nodes = core._walk_outline(PdfReader(out))
        assert len(nodes) == 2
        for _a, d, _b, _c in nodes:
            act = d.get("/A")
            act = act.get_object() if hasattr(act, "get_object") else act
            if act is not None and str(act.get(NameObject("/S"), "")) == "/GoToR":
                assert act.get("/NewWindow") == True
            else:
                assert "/NewWindow" not in d
        app.norm_pdf.set(src); lin_out = os.path.join(OUT, "GUI_线性化.pdf")
        app.norm_out.set(lin_out)
        app.btn_lin.configure(state="normal"); app.btn_lin.invoke()
        st = wait_status(app.status10, timeout=60)
        assert "完成" in st and "引擎" in st, st
        assert os.path.isfile(lin_out) and core._is_linearized(lin_out) is True
        assert len(PdfReader(lin_out).pages) == 3
        return st.replace("\n", " ")[:60]

    @test("界面", "文档规范化页：删除所有链接和书签需二次确认（取消不落地）")
    def t_gui_norm_dropall():
        select_tab(5)
        src = make_norm_pdf(os.path.join(OUT, "GUI_删除全部_样本.pdf"))
        out = os.path.join(OUT, "GUI_删除全部_结果.pdf")
        if os.path.exists(out):
            _cleanup_file(out)
        app.norm_pdf.set(src); app.norm_out.set(out)
        orig = A.messagebox.askyesno
        try:
            A.messagebox.askyesno = lambda *a, **k: False
            app.btn_drop_all.configure(state="normal"); app.btn_drop_all.invoke()
            st = wait_text(app.status10, "取消", timeout=5)
            assert "已取消" in st and not os.path.exists(out), (st, os.path.exists(out))
            A.messagebox.askyesno = lambda *a, **k: True
            app.btn_drop_all.invoke()
            st = wait_status(app.status10)
            assert "删除链接 2 条" in st and "书签 2 条" in st, st
        finally:
            A.messagebox.askyesno = orig
        r = PdfReader(out)
        assert "/Outlines" not in r.trailer["/Root"]
        assert len(core._walk_outline(r)) == 0 and len(r.pages) == 3
        subs = [str(a.get_object().get("/Subtype")) for p in r.pages for a in (p.get("/Annots") or [])]
        assert "/Link" not in subs and "/Text" in subs, subs
        return st.replace("\n", " ")

    @test("界面", "文档规范化页：链接整理 4 按钮（删外部 / 删未知动作 / 去边框 / 写标题）")
    def t_gui_norm_links():
        select_tab(5)
        src = make_link_kinds_pdf(os.path.join(OUT, "GUI_链接整理_样本.pdf"))
        jobs = [("btn_link_ext", "GUI_链接_删外部.pdf", "删除外部跳转 1"),
                ("btn_link_unk", "GUI_链接_删未知.pdf", "删除未知动作 1"),
                ("btn_link_noborder", "GUI_链接_去边框.pdf", "链接已去掉边框"),
                ("btn_doc_title", "GUI_链接_写标题.pdf", "文档标题写入")]
        texts = []
        for attr, name, expect in jobs:
            out = os.path.join(OUT, name)
            if os.path.exists(out):
                _cleanup_file(out)
            app.norm_pdf.set(src)
            app.norm_out.set(out)
            app.status10.configure(text="")
            btn = getattr(app, attr)
            btn.configure(state="normal")
            btn.invoke()
            st = wait_text(app.status10, expect, timeout=40)
            assert expect in st and os.path.isfile(out), (expect, st)
            texts.append(st.splitlines()[0])
        assert link_action_kinds(os.path.join(OUT, "GUI_链接_删外部.pdf")) == ["/GoTo", "/JavaScript", ""]
        assert PdfReader(os.path.join(OUT, "GUI_链接_写标题.pdf")).metadata.get("/Title") == "GUI_链接整理_样本"
        return " | ".join(texts)

    @test("删除空白页", "GUI：删除全部空白页并弹结果")
    def t_gui_blank():
        select_tab(3)
        src = make_blank_pdf(os.path.join(OUT, "GUI_空白页样本.pdf"))
        out = os.path.join(OUT, "GUI_去空白页.pdf")
        if os.path.exists(out):
            _cleanup_file(out)
        app.blank_pdf.set(src)
        app.blank_out.set(out)
        app.blank_mode.set("all")
        app.btn_blank.configure(state="normal")
        app.btn_blank.invoke()
        st = wait_status(app.status_blank)
        assert "已删除 3 页" in st and os.path.exists(out), st
        n_left = len(PdfReader(out).pages)
        assert n_left == 2, n_left
        close_popups(app)
        app.blank_pdf.set("")
        app.btn_blank.configure(state="normal")
        app.btn_blank.invoke()
        st2 = wait_text(app.status_blank, "请先选择", timeout=5)
        assert "请先选择" in st2, st2
        return st.replace("\n", " ")

    @test("文档检测", "GUI：批注统计 + 失效引用扫描")
    def t_gui_detect():
        select_tab(2)
        src = make_detect_pdf(os.path.join(OUT, "GUI_检测样本.pdf"))
        txt = os.path.join(os.path.dirname(src),
                           os.path.splitext(os.path.basename(src))[0] + "_文档检测.txt")
        if os.path.exists(txt):
            _cleanup_file(txt)
        app.bm_pdf.set(src)
        app.btn_detect.configure(state="normal")
        app.btn_detect.invoke()
        st = wait_status(app.status6)
        assert "批注 2 条" in st and "失效引用文字 2 处" in st, st
        assert os.path.exists(txt), txt
        body = io.open(txt, encoding="utf-8").read()
        assert "便签：2 条" in body and "第 1 页" in body, body[:200]
        close_popups(app)
        return st.replace("\n", " ")

    @test("批量规范化", "GUI：整文件夹队列 进度 + 成功/失败统计")
    def t_gui_batch():
        select_tab(5)
        folder = os.path.join(OUT, "GUI_批量源")
        outroot = os.path.join(OUT, "GUI_批量输出")
        _cleanup(folder, ignore_errors=True)
        _cleanup(outroot, ignore_errors=True)
        os.makedirs(os.path.join(folder, "子目录"))
        make_text_pdf(os.path.join(folder, "a.pdf"), pages=2)
        make_text_pdf(os.path.join(folder, "子目录", "b.pdf"), pages=1)
        with open(os.path.join(folder, "c.pdf"), "wb") as f:
            f.write(b"this is not a pdf")
        app.batch_in.set(folder)
        app.batch_out.set(outroot)
        app.bv_version.set(True)
        app.bv_view.set(False)
        app.bv_clean.set(True)
        app.bv_lin.set(False)
        app.bv_blank.set(False)
        app.bv_recursive.set(True)
        app.btn_batch.configure(state="normal")
        app.btn_batch.invoke()
        st = wait_text(app.status10, "批量完成", timeout=90)
        assert "成功 2" in st and "失败 1" in st, st
        assert os.path.exists(os.path.join(outroot, "a.pdf"))
        assert os.path.exists(os.path.join(outroot, "子目录", "b.pdf"))
        close_popups(app)
        # 输出目录与源相同时给出明确提示
        app.batch_out.set(folder)
        app.btn_batch.configure(state="normal")
        app.btn_batch.invoke()
        st2 = wait_text(app.status10, "失败", timeout=20)
        assert "不能和源文件夹相同" in st2, st2
        return st.replace("\n", " ")

    # 给各页填入示例路径并截图
    select_tab(0)
    app.pdf1.set(SAMPLE_PDF); app.toc_path.set(SAMPLE_TOC); app.title_out.set(gui_outputs.get("title_pdf", ""))
    app._load_toc_params(); app._default_title_out(); app.title_out.set(gui_outputs.get("title_pdf", ""))
    app.title_align.set("右对齐"); app._check_toc_pages(False); pump(0.1)
    grab(os.path.join(SHOTS, "01_图谱加标题.png"))
    select_tab(1)
    app.toc2_pdf.set(MULTI_PDF); app.toc2_out.set(gui_outputs.get("toc_pdf", ""))
    app.toc2_heading.set("Table of Contents"); app.toc2_size.set("12")
    grab(os.path.join(SHOTS, "02_书签转目录.png"))
    select_tab(2)
    app.bm_pdf.set(os.path.join(OUT, "GUI_坏链接测试.pdf")); app.bm_out.set(os.path.join(OUT, "GUI_链接RGB橙色.pdf"))
    grab(os.path.join(SHOTS, "03_书签与链接.png"))
    select_tab(3)
    app.conv_pdf.set(SAMPLE_PDF); app.conv_target.set("Letter"); app._default_conv_out()
    app.pn_pdf.set(SAMPLE_PDF); app._default_pn_out(); app.pn_fmt.set("{n} / {total}"); app.pn_pos.set("顶部靠右")
    app.pn_skip.set(False); app.pn_margin.set("24"); app.status5.configure(text="")
    app.blank_pdf.set(SAMPLE_PDF); app._default_blank_out(); app.blank_mode.set("all")
    app.status_blank.configure(text="空白页＝无文字、无注释、无图像；有书签跳转到的空白页会保留。", fg=A.MUTED)
    grab(os.path.join(SHOTS, "04_纸张与页码.png"))
    select_tab(2)
    app.bm_pdf.set(os.path.join(OUT, "GUI_书签混杂.pdf")); app.bm_out.set("")
    grab(os.path.join(SHOTS, "05_书签清理.png"))
    select_tab(4)
    app.sfx_dir.set(os.path.join(OUT, "GUI_后缀目录"))
    app.js_pdf.set(os.path.join(OUT, "GUI_含脚本.pdf")); app.js_out.set(os.path.join(OUT, "GUI_已清理JS.pdf"))
    app.st_pdf.set(os.path.join(OUT, "GUI_统计样本.pdf"))
    app.status7.configure(text=""); app.status8.configure(text=""); app.status9.configure(text="")
    grab(os.path.join(SHOTS, "06_清理与统计.png"))
    select_tab(5)
    app.norm_pdf.set(os.path.join(OUT, "GUI_规范化样本.pdf"))
    app.norm_out.set(os.path.join(OUT, "GUI_规范化输出.pdf"))
    app.batch_in.set(os.path.join(OUT, "GUI_批量源"))
    app.batch_out.set(os.path.join(OUT, "GUI_批量输出"))
    app.btn_ov.configure(state="normal"); app.btn_ov.invoke(); pump(1.2)
    grab(os.path.join(SHOTS, "07_文档规范化.png"))
    app.destroy()
    return gui_outputs


# ====================== 核心测试 ======================
def run_core(title_pdf_path=None):
    RUNTAG = _run_tag()
    dense_src = os.path.join(OUT, "致密矢量_24页_%s.pdf" % RUNTAG)

    @test("图谱加标题", "TOC 读取：两列无表头、自动忽略末尾空行")
    def t_toc_read():
        cfg = core.read_toc_xlsx(SAMPLE_TOC)
        exp = ["图1 对照品色谱图", "图2 供试品溶液色谱图", "图3 空白辅料色谱图", "图4 系统适用性溶液色谱图"]
        assert cfg["titles"] == exp, cfg["titles"]
        cfg2 = core.read_toc_xlsx(make_xlsx(os.path.join(OUT, "TOC_混合单元格.xlsx"), [
            ("1", "对照品"), ("", ""), ("", "仅名称"), ("图3", ""), ("  ", "")]))
        assert cfg2["titles"] == ["1 对照品", "", "仅名称", "图3"], cfg2["titles"]
        return "示例 TOC 读取 4 条；空白/数值/空行处理正确"

    @test("图谱加标题", "左/中/右对齐几何位置与书签承前缩放")
    def t_align():
        titles = core.read_toc_xlsx(SAMPLE_TOC)["titles"]
        info = []
        for mode, label in [("left", "左对齐"), ("center", "居中对齐"), ("right", "右对齐")]:
            out = os.path.join(OUT, "标题_%s.pdf" % label)
            core.add_titles(SAMPLE_PDF, out, titles, font=core.MIXED_CN_LATIN, size=10,
                            left_margin=56, bottom_margin=28, wrap_length=42, align=mode)
            doc = fitz.open(out); pg = doc[0]; W = pg.rect.width
            spans = [sp for b in pg.get_text("dict")["blocks"] for l in b.get("lines", [])
                     for sp in l.get("spans", []) if sp["bbox"][1] > pg.rect.height - 80]
            x0 = min(sp["bbox"][0] for sp in spans); x1 = max(sp["bbox"][2] for sp in spans)
            if mode == "left":
                assert abs(x0 - 56) < 1.5, x0
            elif mode == "right":
                assert abs(x1 - (W - 56)) < 1.5, (x1, W - 56)
            else:
                assert abs((x0 + x1) / 2 - W / 2) < 1.5
            rx = PdfReader(out)
            assert len(rx.pages) == 4 and len(outline_items(out)) == 4
            zs = outline_raw_dest_zoom(out)
            assert len(zs) == 4 and all(z == "null" for z in zs), zs
            info.append("%s x0=%.1f x1=%.1f" % (label, x0, x1))
            doc.close()
        return "；".join(info) + "；4 条书签 zoom=null"

    @test("书签转目录", "目录条目按级别对齐（左/居中/右）+ 目录标题对齐")
    def t_toc_align():
        def base_styles(level_align):
            st = {}
            for lv in range(1, 5):
                st[lv] = {"size": 10.5, "indent": (lv - 1) * 18, "bold": lv == 1,
                          "dots": True, "align": level_align}
            return st

        def gen(level_align, heading_align="居中"):
            out = os.path.join(OUT, "目录对齐_%s_%s.pdf" % (level_align, heading_align))
            core.bookmarks_to_toc(TOC_BASE, out, heading="目  录",
                                  level_styles=base_styles(level_align),
                                  heading_align=heading_align, separate=True)
            return out

        def span_bbox(path, needle):
            """取含 needle 的那一行（剔除点线引导符与纯数字页码）的合并 bbox。"""
            doc = fitz.open(path)
            pg = doc[0]
            hit = None
            for b in pg.get_text("dict")["blocks"]:
                for l in b.get("lines", []):
                    spans = [sp for sp in l.get("spans", [])
                             if "…" not in sp["text"] and not sp["text"].strip().isdigit()]
                    txt = "".join(sp["text"] for sp in spans)
                    if needle in txt and spans:
                        hit = (min(sp["bbox"][0] for sp in spans),
                               min(sp["bbox"][1] for sp in spans),
                               max(sp["bbox"][2] for sp in spans),
                               max(sp["bbox"][3] for sp in spans))
                        break
                if hit:
                    break
            pw = pg.rect.width
            doc.close()
            assert hit, "第一页找不到文字：%s" % needle
            return hit, pw

        pl, pw = span_bbox(gen("left"), "总则")
        pc, _ = span_bbox(gen("center"), "总则")
        pr, _ = span_bbox(gen("right"), "总则")
        assert abs(pl[0] - 72) < 2.0, ("左对齐应贴左边距", pl)
        assert pc[0] > pl[0] + 20, ("居中应明显右移", pl[0], pc[0])
        assert pr[0] > pc[0] > pl[0], (pl, pc, pr)
        assert (pw - 72) - 22 < pr[2] < pw - 72 + 2, ("右对齐应贴页码左侧", pr[2], pw - 72)

        hl, _ = span_bbox(gen("left", "左对齐"), "目")
        hc, _ = span_bbox(gen("left", "居中"), "目")
        hr, _ = span_bbox(gen("left", "右对齐"), "目")
        assert abs(hl[0] - 72) < 2.0, ("标题左对齐应贴左边距", hl)
        assert abs((hc[0] + hc[2]) / 2 - pw / 2) < 3.0, ("标题居中应居中于页面", hc, pw)
        assert abs(hr[2] - (pw - 72)) < 2.0, ("标题右对齐应贴右边距", hr, pw - 72)

        for bad in ("中间", "justify", ""):
            try:
                core.normalize_toc_level_styles(10.5, {1: {"align": bad}})
                if bad == "":
                    continue
                raise AssertionError("非法对齐未报错：%r" % bad)
            except ValueError:
                pass
        try:
            core.bookmarks_to_toc(TOC_BASE, os.path.join(OUT, "目录_坏对齐.pdf"),
                                  heading_align="中间", separate=True)
            raise AssertionError("非法标题对齐未报错")
        except ValueError:
            pass
        return ("条目 x0 左=%.1f 中=%.1f 右=%.1f，右对齐末端=%.1f（版心右=%.1f）；"
                "标题左 x0=%.1f / 中中心=%.1f / 右末端=%.1f；非法值均报错"
                % (pl[0], pc[0], pr[0], pr[2], pw - 72, hl[0],
                   (hc[0] + hc[2]) / 2, hr[2]))


    @test("图谱加标题", "字体三种模式与字体信息")
    def t_fonts():
        txts = []
        for f in [core.MIXED_CN_LATIN, core.PURE_SONG, core.PURE_TIMES]:
            d = core.describe_fonts(f)
            assert d, (f, d)
            txts.append(d)
        for f, tag in [(core.MIXED_CN_LATIN, "混排"), (core.PURE_SONG, "纯宋"), (core.PURE_TIMES, "TNR")]:
            out = os.path.join(OUT, "字体_%s.pdf" % tag)
            core.add_titles(SAMPLE_PDF, out, core.read_toc_xlsx(SAMPLE_TOC)["titles"], font=f,
                            size=10, left_margin=56, bottom_margin=28, wrap_length=42, align="center")
            assert os.path.getsize(out) > 1000
        return "；".join(txts)

    @test("图谱加标题", "长标题自动换行（64+ 字符）")
    def t_long_title():
        long_title = "图3.2.S.4.3-10 对照品色谱图（批号B20261220，保留时间15.2 min，检测波长254 nm，流速1.0 mL/min，柱温30 ℃）"
        assert len(long_title) >= 60
        out = os.path.join(OUT, "标题_长标题换行.pdf")
        core.add_titles(SAMPLE_PDF, out, [long_title] * 4, font=core.MIXED_CN_LATIN, size=10,
                        left_margin=56, bottom_margin=28, wrap_length=42, align="center")
        doc = fitz.open(out); pg = doc[0]
        lines = [l for b in pg.get_text("dict")["blocks"] for l in b.get("lines", [])
                 if l["bbox"][1] > pg.rect.height - 90]
        assert len(lines) >= 2, len(lines)
        assert "图3.2.S.4.3-10" in norm(pg.get_text())
        return "标题 %d 字符，折为 %d 行" % (len(long_title), len(lines))

    @test("图谱加标题", "旋转页面标题写入")
    def t_rotated():
        src = make_rotated_pdf(os.path.join(OUT, "旋转页原始_%s.pdf" % RUNTAG))
        out = os.path.join(OUT, "旋转页_加标题.pdf")
        core.add_titles(src, out, ["图1 旋转页标题"], font=core.MIXED_CN_LATIN, size=10,
                        left_margin=56, bottom_margin=28, wrap_length=42, align="center")
        assert len(PdfReader(out).pages) == 1
        assert "旋转页标题" in norm(fitz.open(out)[0].get_text())
        return "旋转页 /Rotate=%d 标题正常写入" % int(PdfReader(src).pages[0].rotation or 0)

    @test("图谱加标题", "页数与标题数不一致时核心层抛错")
    def t_title_mismatch():
        try:
            core.add_titles(SAMPLE_PDF, os.path.join(OUT, "不应生成_页数不一致.pdf"),
                            ["A", "B", "C"], align="center")
            raise AssertionError("未拦截")
        except ValueError as e:
            assert "页数与标题数不一致" in str(e)
            return str(e).splitlines()[0]

    @test("书签转目录", "默认样式目录、链接承前缩放与悬停属性")
    def t_toc_default():
        out = os.path.join(OUT, "多级目录_默认.pdf")
        k = core.bookmarks_to_toc(MULTI_PDF, out)
        assert k == 1 and len(PdfReader(out).pages) == 11
        r = PdfReader(out)
        links = [a.get_object() for a in (r.pages[0].get("/Annots") or [])
                 if str(a.get_object().get("/Subtype")) == "/Link"]
        assert len(links) == 10
        for a in links:
            assert str(a.get("/H")) == "/I"
            d = a["/Dest"]
            assert str(d[1]) == "/XYZ"
            z = d[4].get_object() if hasattr(d[4], "get_object") else d[4]
            assert isinstance(z, NullObject)
        assert len(outline_items(out)) == 10
        return "目录 1 页 + 原文 10 页；10 条链接 /XYZ null；/H /I"

    @test("书签转目录", "自定义目录标题、隐藏蓝色样式仍保留链接")
    def t_toc_custom_heading():
        out = os.path.join(OUT, "多级目录_ListOfFigures.pdf")
        k = core.bookmarks_to_toc(MULTI_PDF, out, heading="List of Figures", font=core.PURE_TIMES,
                                  size=11, link_style=False)
        assert k == 1 and len(PdfReader(out).pages) == 11
        txt = norm(fitz.open(out)[0].get_text())
        assert "ListofFigures" in txt
        r = PdfReader(out)
        links = [a for a in (r.pages[0].get("/Annots") or []) if str(a.get_object().get("/Subtype")) == "/Link"]
        assert len(links) == 10
        return "标题 List of Figures；链接 10 条仍有效"

    @test("书签转目录", "按 1～4 级大纲分别设置样式与参数校验")
    def t_toc_levels():
        d = core.normalize_toc_level_styles(10.5)
        assert d[1]["indent"] == 0 and abs(d[2]["indent"] - 18.9) < 1e-9
        for bad in [{1: {"size": 0}}, {1: {"indent": -1}}, {2: {"leading": 0}}, {3: {"size": "abc"}}]:
            try:
                core.normalize_toc_level_styles(10.5, bad)
                raise AssertionError("未拦截 %r" % (bad,))
            except ValueError:
                pass
        styles = {
            1: {"size": 14, "bold": True, "indent": 0, "leading": 26, "dots": True},
            2: {"size": 12, "bold": True, "indent": 16, "leading": 22, "dots": True},
            3: {"size": 10.5, "bold": False, "indent": 34, "leading": 19, "dots": False},
            4: {"size": 9, "bold": False, "indent": 50, "leading": 15, "dots": False},
        }
        out = os.path.join(OUT, "多级目录_自定义样式.pdf")
        k = core.bookmarks_to_toc(MULTI_PDF, out, heading="附图目录", size=10.5, level_styles=styles)
        assert k == 1 and len(PdfReader(out).pages) == 11
        doc = fitz.open(out); pg = doc[0]
        words = pg.get_text("words")
        def fx(prefix):
            return min([w[0] for w in words if w[4].startswith(prefix)] or [9999])
        x1, x2, x3, x4 = fx("第1章"), fx("1.1"), fx("1.1.1"), fx("1.1.1.1")
        assert x1 < x2 < x3 < x4, (x1, x2, x3, x4)
        ell = [ln for ln in pg.get_text("text").split("\n") if "…" in ln]
        assert len(ell) > 0
        return "四级缩进 x=%.1f/%.1f/%.1f/%.1f；非法参数拦截" % (x1, x2, x3, x4)

    @test("书签转目录", "无书签 PDF 明确报错")
    def t_toc_no_bookmark():
        try:
            core.bookmarks_to_toc(os.path.join(OUT, "无书签.pdf"), os.path.join(OUT, "不应生成.pdf"))
            raise AssertionError("未拦截")
        except Exception as e:
            # 先生成一份确实无书签的 PDF
            w = PdfWriter(); w.add_blank_page(595, 842)
            p = os.path.join(OUT, "无书签.pdf")
            with open(p, "wb") as f: w.write(f)
            try:
                core.bookmarks_to_toc(p, os.path.join(OUT, "不应生成.pdf"))
                raise AssertionError("未拦截")
            except ValueError as e2:
                assert "没有书签" in str(e2)
                return str(e2)

    @test("书签转目录", "四级样式：逐级字号缩进、每级字体与颜色、启用开关")
    def t_toc_four_levels():
        src = make_outline5_pdf(os.path.join(OUT, "四级书签_原始.pdf"))
        out = os.path.join(OUT, "四级目录_样式.pdf")
        styles = {1: {"size": 16, "bold": True, "color": (200 / 255.0, 0, 0),
                      "font": core.PURE_SONG, "leading": 26},
                  2: {"size": 13, "leading": 22},
                  3: {"size": 11, "leading": 19},
                  4: {"size": 9, "leading": 16}}
        k = core.bookmarks_to_toc(src, out, level_styles=styles)
        assert k >= 1
        doc = fitz.open(out)
        pg = doc[0]
        spans = [sp for b in pg.get_text("dict")["blocks"] for l in b.get("lines", [])
                 for sp in l.get("spans", []) if sp["text"].strip()]
        def first_span(needle):
            return [sp for sp in spans if needle in sp["text"]][0]
        s1, s2, s4, s5 = (first_span("第一章"), first_span("试剂"),
                          first_span("柱温"), first_span("梯度"))
        assert abs(s1["size"] - 16) < 0.6, s1["size"]
        assert abs(s2["size"] - 13) < 0.6, s2["size"]
        assert abs(s4["size"] - 9) < 0.6, s4["size"]
        assert abs(s5["size"] - 9) < 0.6, "第 5 级应沿用第 4 级字号：%s" % s5["size"]
        assert s1["bbox"][0] < s2["bbox"][0] < s4["bbox"][0] < s5["bbox"][0], (
            s1["bbox"], s2["bbox"], s4["bbox"], s5["bbox"])
        stream = PdfReader(out).pages[0].get_contents().get_data()
        assert b".784" in stream and b" rg" in stream, "未写入红色"
        assert b"2 Tr" in stream, "一级加粗应在内容流里用填充+描边（2 Tr）"
        fonts = {str(v.get_object().get("/BaseFont")) for v in
                 PdfReader(out).pages[0]["/Resources"]["/Font"].values()}
        assert len(fonts) >= 2, fonts
        doc.close()

        out2 = os.path.join(OUT, "四级目录_禁用四级.pdf")
        core.bookmarks_to_toc(src, out2, level_styles={4: {"enabled": False}})
        t2 = norm(fitz.open(out2)[0].get_text())
        assert "柱温" not in t2 and "梯度" not in t2 and "试剂" in t2, t2
        try:
            core.bookmarks_to_toc(src, os.path.join(OUT, "四级目录_全禁用.pdf"),
                                  level_styles={i: {"enabled": False} for i in range(1, 5)})
            raise AssertionError("全禁用未报错")
        except ValueError as e:
            assert "至少启用一级" in str(e), e
        try:
            core.bookmarks_to_toc(src, os.path.join(OUT, "四级目录_坏颜色.pdf"),
                                  level_styles={1: {"color": (2, 0, 0, 1)}})
            raise AssertionError("非法颜色未报错")
        except ValueError:
            pass
        return "16/13/11/9pt 四级生效（第 5 级沿用第 4 级：9pt），一级加粗红色、字体资源 %d 种；禁用四级后四级及更深层级消失" % len(fonts)

    @test("书签转目录", "分隔符四种：点线 / 虚线 / 实线 / 无")
    def t_toc_dot_styles():
        src = make_outline5_pdf(os.path.join(OUT, "样张书签_分隔符.pdf"))
        info = []
        for style in core.TOC_DOT_STYLES:
            out = os.path.join(OUT, "分隔符_%s.pdf" % style)
            core.bookmarks_to_toc(src, out, dot_style=style)
            r = PdfReader(out)
            txt = r.pages[0].extract_text()
            stream = r.pages[0].get_contents().get_data()
            if style == "点线":
                assert txt.count("…") > 5, txt
            else:
                assert "…" not in txt, (style, txt)
            if style == "虚线":
                assert b"2 2] 0 d" in stream, "虚线未写 dash 模式"
            if style == "实线":
                assert b" l" in stream and b"2 2] 0 d" not in stream, "实线应为连续描边"
            if style == "无":
                assert b" l" not in stream, "无分隔符不应画线"
            info.append("%s:%d 字符" % (style, len(txt)))
        try:
            core.bookmarks_to_toc(src, os.path.join(OUT, "分隔符_非法.pdf"), dot_style="波浪")
            raise AssertionError("未知分隔符未报错")
        except ValueError:
            pass
        return "；".join(info) + "；非法样式被拒绝"

    @test("书签转目录", "页面设置：A4/Letter、横向、四边边距、单位换算")
    def t_toc_page_setup():
        src = make_outline5_pdf(os.path.join(OUT, "样张书签_版式.pdf"))
        cases = [("A4", "纵向", 595.28, 841.89), ("A4", "横向", 841.89, 595.28),
                 ("Letter", "纵向", 612.0, 792.0), ("B5", "横向", 708.66, 498.9)]
        for size, orient, w, h in cases:
            out = os.path.join(OUT, "版式_%s_%s.pdf" % (size, orient))
            core.bookmarks_to_toc(src, out, page_size=size, orientation=orient)
            mb = PdfReader(out).pages[0].mediabox
            assert abs(float(mb.width) - w) < 1.5 and abs(float(mb.height) - h) < 1.5, (size, orient, mb)
        out = os.path.join(OUT, "版式_边距.pdf")
        core.bookmarks_to_toc(src, out, page_size="A4", margin_left=120, margin_right=60,
                              margin_top=100, margin_bottom=80)
        pg = fitz.open(out)[0]
        assert abs(pg.rect.width - 595.28) < 1.5
        spans = [sp for b in pg.get_text("dict")["blocks"] for l in b.get("lines", [])
                 for sp in l.get("spans", []) if sp["text"].strip()]
        left = min(sp["bbox"][0] for sp in spans)
        right = max(sp["bbox"][2] for sp in spans)
        assert abs(left - 120) < 2.5, left
        assert right <= 595.28 - 60 + 2.5, right
        top = min(sp["bbox"][1] for sp in spans)
        assert 80 < top < 120, top
        assert abs(core.toc_unit_to_pt("1", "英寸") - 72) < 1e-9
        assert abs(core.toc_unit_to_pt("25.4", "毫米") - 72) < 1e-6
        assert abs(core.toc_unit_to_pt("2.54", "厘米") - 72) < 1e-6
        assert abs(core.toc_unit_to_pt("10", "pt") - 10) < 1e-9
        assert abs(core.toc_pt_to_unit(72, "厘米") - 2.54) < 1e-9
        try:
            core.bookmarks_to_toc(src, os.path.join(OUT, "版式_边距过大.pdf"),
                                  page_size="A4", margin_left=400, margin_right=300)
            raise AssertionError("边距过大未报错")
        except ValueError as e:
            assert "边距" in str(e), e
        try:
            core.bookmarks_to_toc(src, os.path.join(OUT, "版式_坏纸张.pdf"), page_size="A0")
            raise AssertionError("未知纸张未报错")
        except ValueError:
            pass
        return "A4/Letter/B5 纵横共 4 组 mediabox 正确；左 120pt / 上 100pt 落位准；单位换算 4 项通过"

    @test("书签转目录", "页码计算：目录页计入 / 不计入（含多页目录）")
    def t_toc_page_numbers():
        src = make_outline5_pdf(os.path.join(OUT, "样张书签_页码.pdf"))
        o1 = os.path.join(OUT, "页码_计入.pdf")
        o2 = os.path.join(OUT, "页码_不计入.pdf")
        k1 = core.bookmarks_to_toc(src, o1, count_toc_pages=True)
        k2 = core.bookmarks_to_toc(src, o2, count_toc_pages=False)
        assert k1 == k2 == 1
        n1 = int(re.findall(r"(\d+)", PdfReader(o1).pages[0].extract_text().splitlines()[1])[-1])
        n2 = int(re.findall(r"(\d+)", PdfReader(o2).pages[0].extract_text().splitlines()[1])[-1])
        assert n2 == 1 and n1 == 2, (n1, n2)
        dense = make_outline_many(os.path.join(OUT, "密集书签_页码.pdf"), 70)
        o3 = os.path.join(OUT, "页码_计入_多页目录.pdf")
        k3 = core.bookmarks_to_toc(dense, o3)
        assert k3 >= 2, k3
        first = int(re.findall(r"(\d+)", PdfReader(o3).pages[0].extract_text().splitlines()[1])[-1])
        assert first == 1 + k3, (first, k3)
        return "1 页目录：计入=2 / 不计入=1；%d 页目录时首条 = 1+%d" % (k3, k3)

    @test("书签转目录", "插入第 N 页与独立目录文件")
    def t_toc_insert_separate():
        src = make_outline5_pdf(os.path.join(OUT, "样张书签_插入.pdf"))
        n_src = len(PdfReader(src).pages)
        out = os.path.join(OUT, "目录_插入第3页.pdf")
        if os.path.exists(out):
            _cleanup_file(out)
        k = core.bookmarks_to_toc(src, out, insert_at=3)
        r = PdfReader(out)
        assert len(r.pages) == n_src + k
        assert norm(r.pages[0].extract_text()).startswith("page1"), r.pages[0].extract_text()[:30]
        assert "目录" in norm(r.pages[2].extract_text()), r.pages[2].extract_text()[:30]
        assert norm(r.pages[3].extract_text()).startswith("page3"), r.pages[3].extract_text()[:30]
        pages_obj = list(r.pages)

        def idx_of(ref):
            obj = ref.get_object() if hasattr(ref, "get_object") else ref
            for i, pg in enumerate(pages_obj):
                if obj is pg or obj == pg:
                    return i
            return None

        dests = []
        for a in (r.pages[2].get("/Annots") or []):
            a = a.get_object()
            d = a.get("/Dest")
            d = d.get_object() if hasattr(d, "get_object") else d
            dests.append(idx_of(d[0]))
        assert dests and dests[0] == 0, dests[:3]
        assert dests == [0, 1, 3, 4, 5, 6], dests

        solo = os.path.join(OUT, "目录_独立文件.pdf")
        if os.path.exists(solo):
            _cleanup_file(solo)
        ks = core.bookmarks_to_toc(src, solo, separate=True)
        rs = PdfReader(solo)
        assert len(rs.pages) == ks and ks >= 1
        assert "page1" not in norm(rs.pages[0].extract_text())
        assert not (rs.pages[0].get("/Annots") or []), "独立目录文件不应带指向正文的链接"
        try:
            core.bookmarks_to_toc(src, os.path.join(OUT, "目录_非法插入.pdf"), insert_at=0)
            raise AssertionError("插入位置 0 未拦截")
        except ValueError:
            pass
        return "插入第 3 页：原文第 1 页在首、目录在第 3 页、链接落到正确目标；独立文件 %d 页无链接" % ks

    @test("书签转目录", "目录配置保存 / 覆盖 / 删除")
    def t_toc_presets():
        pf = os.path.join(OUT, "目录配置_测试.json")
        if os.path.exists(pf):
            _cleanup_file(pf)
        assert core.load_toc_presets(pf) == {}
        core.save_toc_preset("标准中文", {"size": "10.5", "dot": "点线"}, path=pf)
        core.save_toc_preset("英文 Times", {"size": "11", "font": core.PURE_TIMES}, path=pf)
        got = core.load_toc_presets(pf)
        assert set(got) == {"标准中文", "英文 Times"}, got
        core.save_toc_preset("标准中文", {"size": "12"}, path=pf)
        assert core.load_toc_presets(pf)["标准中文"]["size"] == "12"
        assert core.delete_toc_preset("英文 Times", path=pf) is True
        assert core.delete_toc_preset("英文 Times", path=pf) is False
        assert set(core.load_toc_presets(pf)) == {"标准中文"}
        try:
            core.save_toc_preset("   ", {"size": 1}, path=pf)
            raise AssertionError("空配置名未拦截")
        except ValueError:
            pass
        io.open(pf, "w", encoding="utf-8").write("{坏掉的 json")
        assert core.load_toc_presets(pf) == {}, "损坏的配置文件应安全返回空"
        return "保存 2 套 / 同名覆盖 / 删除 1 套 / 空名拒绝 / 坏文件容错"

    @test("书签 & 链接", "书签一键承前缩放（固定缩放/FitH 转 XYZ null）")
    def t_bm_zoom():
        w = PdfWriter(); w.add_blank_page(595, 842); w.add_blank_page(595, 842)
        from pypdf.generic import Fit
        w.add_outline_item("固定缩放书签", 0, fit=Fit.xyz(left=0, top=842, zoom=1.5))
        w.add_outline_item("FitH 书签", 1, fit=Fit.fit_horizontally(842))
        src = os.path.join(OUT, "书签缩放原始.pdf")
        with open(src, "wb") as f: w.write(f)
        out = os.path.join(OUT, "书签_承前缩放.pdf")
        n = core.bookmarks_inherit_zoom(src, out, show_panel=True)
        assert n == 2
        zs = outline_raw_dest_zoom(out)
        assert len(zs) == 2 and all(z == "null" for z in zs), zs
        assert str(PdfReader(out).trailer["/Root"].get("/PageMode")) == "/UseOutlines"
        return "2 条书签均改为 XYZ zoom=null，PageMode=UseOutlines"

    @test("书签 & 链接", "六种缩放方式：书签目标数组逐一校验")
    def t_zoom_modes_bookmarks():
        w = PdfWriter(); w.add_blank_page(595, 842); w.add_blank_page(595, 842)
        from pypdf.generic import Fit
        w.add_outline_item("缩放样本", 0, fit=Fit.xyz(left=0, top=842, zoom=1.5))
        src = os.path.join(OUT, "缩放方式_书签样本.pdf")
        with open(src, "wb") as f: w.write(f)
        expect = {"承前缩放": ("/XYZ", "null"), "适合页面": ("/Fit", None),
                  "适合宽度": ("/FitH", None), "适合可见": ("/FitBH", None),
                  "实际大小": ("/XYZ", "1"), "百分比": ("/XYZ", "1.5")}
        got = {}
        for mode in core.ZOOM_MODES:
            out = os.path.join(OUT, "缩放方式_%s.pdf" % mode)
            core.bookmarks_inherit_zoom(src, out, mode=mode, percent=150)
            got[mode] = outline_dest_arrays(out)[0]
            assert got[mode] == expect[mode], (mode, got[mode])
        try:
            core.bookmarks_inherit_zoom(src, os.path.join(OUT, "缩放方式_非法.pdf"),
                                        mode="百分比", percent=0)
            raise AssertionError("百分比 0 未报错")
        except ValueError:
            pass
        try:
            core.bookmarks_inherit_zoom(src, os.path.join(OUT, "缩放方式_非法2.pdf"), mode="放大")
            raise AssertionError("未知方式未报错")
        except ValueError:
            pass
        return "六种方式目标数组均正确：/XYZ null、/Fit、/FitH、/FitBH、/XYZ 1、/XYZ 1.5；非法入参被拒绝"

    @test("书签 & 链接", "缩放四处共用：链接 / 目录条目 / 打开视图")
    def t_zoom_shared_four():
        bad = os.path.join(OUT, "坏链接测试.pdf")
        if not os.path.isfile(bad):
            make_badlink_pdf(bad)
        out_l = os.path.join(OUT, "缩放_链接_适合宽度.pdf")
        core.links_inherit_zoom(bad, out_l, mode="适合宽度")
        infos = link_infos(out_l)
        assert infos[0]["kind"] == "/FitH" and infos[1]["kind"] == "/FitH", infos[:2]

        out_t = os.path.join(OUT, "缩放_目录_百分比.pdf")
        k = core.bookmarks_to_toc(MULTI_PDF, out_t, zoom_mode="百分比", percent=125)
        assert k >= 1
        r = PdfReader(out_t)
        tz = []
        for a in (r.pages[0].get("/Annots") or []):
            a = a.get_object()
            d = a.get("/Dest")
            d = d.get_object() if hasattr(d, "get_object") else d
            if isinstance(d, ArrayObject) and len(d) > 4:
                tz.append((str(d[1]), _zoom_text(d[4])))
        assert tz and all(t == ("/XYZ", "1.25") for t in tz), tz

        out_o = os.path.join(OUT, "缩放_打开视图_适合页面.pdf")
        res = core.set_open_view(bad, out_o, zoom_mode="适合页面")
        oa = PdfReader(out_o).trailer["/Root"]["/OpenAction"]
        oa = oa.get_object() if hasattr(oa, "get_object") else oa
        assert str(oa[1]) == "/Fit" and res["zoom"] == "适合页面", (list(oa), res)
        return "链接 /FitH、目录条目 /XYZ 1.25、打开视图 /Fit，三处与下拉一致"

    @test("书签 & 链接", "书签一键展开/折叠及书签面板设置")
    def t_bm_expand_collapse():
        out_e = os.path.join(OUT, "书签_全部展开.pdf")
        out_c = os.path.join(OUT, "书签_全部折叠.pdf")
        n = core.set_bookmarks_expanded(MULTI_PDF, out_e, expand=True, show_panel=True)
        core.set_bookmarks_expanded(MULTI_PDF, out_c, expand=False, show_panel=True)
        assert n == 10
        def counts(path):
            w = PdfWriter(clone_from=path)
            vals = []
            def walk(it):
                cur = it
                while cur is not None:
                    cur = cur.get_object() if hasattr(cur, "get_object") else cur
                    if cur.get(NameObject("/First")) is not None:
                        vals.append(int(cur.get(NameObject("/Count"), 0)))
                        walk(cur.get(NameObject("/First")))
                    cur = cur.get(NameObject("/Next"))
            root = w._root_object.get(NameObject("/Outlines"))
            if root is not None and root.get_object().get(NameObject("/First")) is not None:
                walk(root.get_object().get(NameObject("/First")))
            return vals
        ce, cc = counts(out_e), counts(out_c)
        assert ce and all(v > 0 for v in ce), ce
        assert cc and all(v < 0 for v in cc), cc
        for p in (out_e, out_c):
            assert str(PdfReader(p).trailer["/Root"].get("/PageMode")) == "/UseOutlines"
        return "展开 Count=%s；折叠 Count=%s；PageMode=UseOutlines" % (ce, cc)

    @test("书签 & 链接", "链接审计：8 条链接中有效 3 / 无效 5")
    def t_audit():
        bad = make_badlink_pdf(os.path.join(OUT, "坏链接测试.pdf"))
        rep = os.path.join(OUT, "坏链接测试_审计.txt")
        r = core.audit_bookmarks_links(bad, rep)
        lk = r["links"]; bm = r["bookmarks"]
        assert bm["total"] == 2 and bm["invalid_count"] == 0
        assert lk["total"] == 8 and lk["valid"] == 3 and lk["internal"] == 2
        assert lk["external"] == 1 and lk["invalid_count"] == 5
        assert os.path.isfile(rep) and "图谱添加小工具" in io.open(rep, encoding="utf-8").read()
        return "书签 2/2 有效；链接有效 3（内部 2、外部 1），无效 5；报告已写出"

    @test("书签 & 链接", "链接仅承前缩放：不改颜色、外部/无效链接原样")
    def t_link_zoom():
        bad = os.path.join(OUT, "坏链接测试.pdf")
        out = os.path.join(OUT, "链接_仅承前缩放.pdf")
        st = core.links_inherit_zoom(bad, out)
        assert st["total"] == 8 and st["internal"] == 2 and st["zoom_changed"] == 2, st
        infos = link_infos(out)
        assert infos[0]["kind"] == "/XYZ" and infos[0]["zoom"] == "null"
        assert infos[1]["kind"] == "/XYZ" and infos[1]["zoom"] == "null"
        assert infos[0]["color"] == [0.2, 0.3, 0.4], infos[0]
        assert infos[2]["kind"] == "/URI" and infos[2]["color"] is None
        return "内部 2 条转 XYZ null；原颜色 [0.2,0.3,0.4] 保留；外部 URI 未改"

    @test("书签 & 链接", "链接颜色 RGB(12,34,56) 与边界 0/255")
    def t_link_color():
        bad = os.path.join(OUT, "坏链接测试.pdf")
        for rgb in [(12, 34, 56), (0, 0, 0), (255, 255, 255)]:
            out = os.path.join(OUT, "链接_RGB_%d_%d_%d.pdf" % rgb)
            st = core.links_set_color(bad, out, color=rgb)
            assert st["total"] == 8 and st["colored"] == 3 and st["unresolved"] == 5, st
            infos = link_infos(out)
            exp = [round(v / 255.0, 3) for v in rgb]
            assert infos[0]["color"] == exp and infos[1]["color"] == exp and infos[2]["color"] == exp
            assert infos[0]["zoom"] == "1.5"
            assert all(i["color"] is None for i in infos[3:])
        for badc in [(256, 0, 0), (-1, 0, 0), (1, 2)]:
            try:
                core.links_set_color(bad, os.path.join(OUT, "不应生成.pdf"), color=badc)
                raise AssertionError("未拦截 %r" % (badc,))
            except ValueError:
                pass
        return "RGB(12,34,56)、黑、白三组正确；超范围拦截"

    @test("书签 & 链接", "一键删除无效链接：仅删 5 条无效，保留有效与文本框")
    def t_link_clean():
        bad = os.path.join(OUT, "坏链接测试.pdf")
        out = os.path.join(OUT, "链接_清理后.pdf")
        st = core.remove_invalid_links(bad, out)
        assert st["total"] == 8 and st["removed"] == 5 and st["kept"] == 3, st
        r = PdfReader(out)
        links = [a.get_object() for p in r.pages for a in (p.get("/Annots") or [])
                 if str(a.get_object().get("/Subtype")) == "/Link"]
        texts = [a for p in r.pages for a in (p.get("/Annots") or [])
                 if str(a.get_object().get("/Subtype")) == "/Text"]
        assert len(links) == 3 and len(texts) == 1
        r2 = core.audit_bookmarks_links(out)
        assert r2["links"]["invalid_count"] == 0 and r2["links"]["total"] == 3
        return "删除 5 条无效链接；保留 3 有效 + 1 文本框；复审计无效 0"

    @test("书签 & 链接", "无书签/无链接 PDF 平稳处理")
    def t_empty_doc():
        w = PdfWriter(); w.add_blank_page(595, 842)
        src = os.path.join(OUT, "空白单页.pdf")
        with open(src, "wb") as f: w.write(f)
        out = os.path.join(OUT, "空白_链接处理.pdf")
        st1 = core.links_inherit_zoom(src, out)
        st2 = core.links_set_color(src, out, color=(0, 0, 255))
        st3 = core.remove_invalid_links(src, out)
        assert st1["total"] == 0 and st2["total"] == 0 and st3["total"] == 0
        try:
            core.bookmarks_inherit_zoom(src, out)
            raise AssertionError("无书签未报错")
        except ValueError as e:
            assert "没有书签" in str(e)
        return "链接三项返回 total=0；无书签操作明确提示"

    @test("输出体积与压缩", "图谱加标题：24 页致密 PDF 内容流全部压缩、体积不膨胀")
    def t_size_titles():
        src = make_dense_pdf(dense_src)
        out = os.path.join(OUT, "致密_图谱加标题.pdf")
        titles = ["图%d 致密矢量页测试标题 Test Title %d" % (i + 1, i + 1) for i in range(24)]
        core.add_titles(src, out, titles, font=core.MIXED_CN_LATIN, size=10, align="center")
        n = assert_output_compressed(out, "图谱加标题", max_ratio=2.5, src_size=os.path.getsize(src))
        return "内容流 %d 条全部 FlateDecode；%.1fKB→%.1fKB（%.2f 倍）" % (
            n, os.path.getsize(src)/1024, os.path.getsize(out)/1024, os.path.getsize(out)/float(os.path.getsize(src)))

    @test("输出体积与压缩", "连续页码：24 页致密 PDF 内容流全部压缩、体积不膨胀")
    def t_size_pagenum():
        src = dense_src
        if not os.path.isfile(src):
            make_dense_pdf(src)
        out = os.path.join(OUT, "致密_连续页码.pdf")
        core.add_page_numbers(src, out, fmt="第 {n} 页 共 {total} 页", start=1, size=10,
                              position="bottom-center", margin=30, skip_first=False)
        n = assert_output_compressed(out, "连续页码", max_ratio=2.5, src_size=os.path.getsize(src))
        return "内容流 %d 条全部 FlateDecode；%.1fKB→%.1fKB（%.2f 倍）" % (
            n, os.path.getsize(src)/1024, os.path.getsize(out)/1024, os.path.getsize(out)/float(os.path.getsize(src)))

    @test("输出体积与压缩", "A4 / Letter 转换：内容流全部压缩、体积不膨胀")
    def t_size_convert():
        src = dense_src
        if not os.path.isfile(src):
            make_dense_pdf(src)
        res = []
        for target, tag in [("A4", "A4"), ("Letter", "Letter")]:
            out = os.path.join(OUT, "致密_转换_%s.pdf" % tag)
            core.convert_page_size(src, out, target=target)
            n = assert_output_compressed(out, "转换 %s" % tag, max_ratio=2.5, src_size=os.path.getsize(src))
            res.append("%s: %d 条压缩 / %.2f 倍" % (tag, n, os.path.getsize(out)/float(os.path.getsize(src))))
        return "；".join(res)

    @test("A4 / Letter 转换", "A4↔Letter 纸张尺寸、书签保留")
    def t_convert():
        src = title_pdf_path or os.path.join(OUT, "标题_居中对齐.pdf")
        out_l = os.path.join(OUT, "转换_Letter.pdf")
        n = core.convert_page_size(src, out_l, target="Letter")
        r = PdfReader(out_l)
        assert n == 4 and len(r.pages) == 4
        for pg in r.pages:
            assert abs(float(pg.mediabox.width) - 612) < 0.1 and abs(float(pg.mediabox.height) - 792) < 0.1
        assert len(outline_items(out_l)) == 4
        out_a = os.path.join(OUT, "转换_A4.pdf")
        core.convert_page_size(out_l, out_a, target="A4")
        ra = PdfReader(out_a)
        assert abs(float(ra.pages[0].mediabox.width) - 595.2756) < 0.3
        assert abs(float(ra.pages[0].mediabox.height) - 841.8898) < 0.3
        return "4 页 Letter 612×792，书签 4 条；回转 A4 595.3×841.9"

    @test("A4 / Letter 转换", "横版保持横版与内容等比居中")
    def t_convert_landscape():
        doc = fitz.open()
        doc.new_page(width=300, height=400).insert_text((30, 50), "portrait")
        doc.new_page(width=500, height=300).insert_text((40, 60), "landscape")
        doc.new_page(width=400, height=500).insert_text((30, 50), "portrait2")
        src = os.path.join(OUT, "混合方向原始_%s.pdf" % RUNTAG)
        doc.save(src); doc.close()
        out = os.path.join(OUT, "混合方向_A4.pdf")
        core.convert_page_size(src, out, target="A4")
        r = PdfReader(out)
        assert abs(float(r.pages[0].mediabox.width) - 595.2756) < 0.3
        assert abs(float(r.pages[0].mediabox.height) - 841.8898) < 0.3
        assert abs(float(r.pages[1].mediabox.width) - 841.8898) < 0.3
        assert abs(float(r.pages[1].mediabox.height) - 595.2756) < 0.3
        return "竖版 595×842；横版 842×595（自动保持横版）"

    @test("连续页码", "默认格式与六种位置组合")
    def t_pagenum_pos():
        labels = [("bottom-left", "底左"), ("bottom-center", "底中"), ("bottom-right", "底右"),
                  ("top-left", "顶左"), ("top-center", "顶中"), ("top-right", "顶右")]
        for pos, lab in labels:
            out = os.path.join(OUT, "页码_%s.pdf" % lab)
            n = core.add_page_numbers(SAMPLE_PDF, out, fmt="第 {n} 页 共 {total} 页", start=1,
                                      size=9, position=pos, margin=24)
            assert n == 4
            txt = norm(fitz.open(out)[0].get_text())
            assert "第1页共4页" in txt, (lab, txt[-100:])
        return "六种位置均写入成功：底左/底中/底右/顶左/顶中/顶右"

    @test("连续页码", "跳过首页、起始页码、格式 {n} / {total}")
    def t_pagenum_skip():
        out = os.path.join(OUT, "页码_跳过首页_起始5.pdf")
        n = core.add_page_numbers(SAMPLE_PDF, out, fmt="{n} / {total}", start=5, size=10,
                                  position="top-right", margin=20, skip_first=True)
        assert n == 3
        doc = fitz.open(out)
        assert "5/8" not in norm(doc[0].get_text())
        assert "6/8" in norm(doc[1].get_text())
        assert "8/8" in norm(doc[3].get_text())
        return "写入 3 页；首页无页码；第 2 页为 6 / 8，末页 8 / 8"

    @test("连续页码", "非法格式占位符明确报错")
    def t_pagenum_error():
        try:
            core.add_page_numbers(SAMPLE_PDF, os.path.join(OUT, "页码_非法.pdf"), fmt="{page}", start=1)
            raise AssertionError("未拦截")
        except ValueError as e:
            assert "页码格式无效" in str(e)
            return str(e)

    @test("书签 & 链接", "书签外部链接清理：只摘链接保留标题，其余书签与层级不动")
    def t_core_strip_external():
        src = make_messy_bookmark_pdf(os.path.join(OUT, "书签混杂_核心.pdf"))
        out = os.path.join(OUT, "书签混杂_无外部链接.pdf")
        res = core.strip_bookmark_external_links(src, out)
        assert res["total"] == 7 and res["removed"] == 1 and res["kept"] == 6, res
        assert [i["title"] for i in res["items"]] == ["3 网址书签"], res["items"]
        r = PdfReader(out)
        nodes = core._walk_outline(r)
        assert len(nodes) == 7
        assert core._outline_action_type(nodes[3][1]) == "", core._outline_action_type(nodes[3][1])
        assert nodes[1][3] == 2, [n[3] for n in nodes]   # 子书签层级未变
        assert len(outline_items(out)) == 7
        return "共 7 条，摘链 1 条，标题与层级保留"

    @test("书签 & 链接", "无效书签清理：删目标不存在项，子书签上提不丢失")
    def t_core_remove_invalid_bm():
        src = make_messy_bookmark_pdf(os.path.join(OUT, "书签混杂_核心2.pdf"))
        out = os.path.join(OUT, "书签混杂_无无效.pdf")
        res = core.remove_invalid_bookmarks(src, out)
        assert res["removed"] == 1 and [i["title"] for i in res["items"]] == ["5 坏书签"], res
        titles = [t for _l, t, _p in outline_items(out)]
        assert "5 坏书签" not in titles and len(titles) == 6, titles
        # 勾选“纯标题也算无效”后应再删 1 条
        out2 = os.path.join(OUT, "书签混杂_无无效含纯标题.pdf")
        res2 = core.remove_invalid_bookmarks(src, out2, include_plain=True)
        assert res2["removed"] == 2, res2
        assert "6 纯标题书签" not in [t for _l, t, _p in outline_items(out2)]
        # 嵌套：坏父书签删掉后两个有效子书签上提
        src_n = make_nested_bad_bookmark_pdf(os.path.join(OUT, "嵌套坏书签.pdf"))
        out_n = os.path.join(OUT, "嵌套坏书签_已清理.pdf")
        core.remove_invalid_bookmarks(src_n, out_n)
        nodes = core._walk_outline(PdfReader(out_n))
        assert [core._outline_title(d) for _r, d, _p, _l in nodes] == ["子书签A", "子书签B", "尾书签"], nodes
        assert all(lv == 1 for _r, _d, _p, lv in nodes)
        assert int(PdfReader(out_n).trailer["/Root"]["/Outlines"]["/Count"]) == 3
        return "删 1 条；含纯标题共删 2 条；坏父书签的 2 个子书签已上提，/Count=3"

    @test("书签 & 链接", "未知动作书签清理：删除 JS 动作书签并重算 /Count")
    def t_core_remove_unknown_bm():
        src = make_messy_bookmark_pdf(os.path.join(OUT, "书签混杂_核心3.pdf"))
        out = os.path.join(OUT, "书签混杂_无未知动作.pdf")
        res = core.remove_unknown_action_bookmarks(src, out)
        assert res["removed"] == 1 and res["items"][0]["action"] == "/JavaScript", res
        r = PdfReader(out)
        titles = [core._outline_title(d) for _a, d, _b, _c in core._walk_outline(r)]
        assert "4 脚本书签" not in titles and len(titles) == 6, titles
        assert int(r.trailer["/Root"]["/Outlines"]["/Count"]) == 6
        # 没有书签时明确报错
        blank = os.path.join(OUT, "无书签_核心.pdf")
        w = PdfWriter(); w.add_blank_page(595, 842)
        with open(blank, "wb") as f:
            w.write(f)
        try:
            core.remove_unknown_action_bookmarks(blank, os.path.join(OUT, "x.pdf"))
            raise AssertionError("无书签未报错")
        except ValueError:
            pass
        return "删 1 条 JS 书签；/Count 重算为 6；无书签文件明确报错"

    @test("清理与统计", "后缀批量改名：.PDF/.Pdf → .pdf、预览不改名、同名跳过、子目录可选")
    def t_core_suffix():
        d = os.path.join(OUT, "后缀测试_核心")
        sub = os.path.join(d, "子目录")
        _cleanup(d, ignore_errors=True)
        os.makedirs(sub, exist_ok=True)
        for base, names in ((d, ["A.PDF", "B.Pdf", "c.pdf", "说明.TXT"]), (sub, ["D.PDF"])):
            for n in names:
                with open(os.path.join(base, n), "wb") as f:
                    f.write(b"%PDF-1.4\n")
        dry = core.batch_lowercase_pdf_ext(d, recursive=False, dry_run=True)
        assert dry["scanned"] == 3 and len(dry["renamed"]) == 2, dry
        assert os.path.exists(os.path.join(d, "A.PDF"))
        res = core.batch_lowercase_pdf_ext(d, recursive=False)
        names = sorted(os.listdir(d))
        assert "A.pdf" in names and "B.pdf" in names and "c.pdf" in names and "说明.TXT" in names, names
        assert "D.PDF" in os.listdir(sub)          # 不递归时子目录不动
        res2 = core.batch_lowercase_pdf_ext(d, recursive=True)
        assert "D.pdf" in os.listdir(sub), os.listdir(sub)
        # 同名 .pdf 已存在时跳过（用 .Pdf 变体模拟）
        with open(os.path.join(d, "E.PDF"), "wb") as f:
            f.write(b"x")
        res3 = core.batch_lowercase_pdf_ext(d)
        assert any("E" in os.path.basename(x["dst"]) for x in res3["renamed"]), res3
        return "预览 2 个未改；改名 2 个；递归后子目录 1 个；共处理 %d 个 PDF" % (len(res["renamed"]) + len(res2["renamed"]))

    @test("清理与统计", "电子申报命名规则：非法字符换 -、连续并一、首尾去 -、全小写")
    def t_core_ectd_name():
        n1, s1, e1 = core.ectd_clean_name("3.2.S.4.3（1）图谱 批号 A.PDF")
        assert n1 == "3-2-s-4-3-1-图谱-批号-a.pdf", n1
        assert core.ectd_clean_name("Report  1.PDF")[0] == "report-1.pdf"
        assert core.ectd_clean_name("  空格开头.pdf")[0] == "空格开头.pdf"
        assert core.ectd_clean_name("已合规-1.pdf")[0] == "已合规-1.pdf"
        assert core.ectd_clean_name("RePort 1.PDF", lower_only=True)[0] == "report 1.pdf"
        return "括号/空格/点号→-；例：3.2.S.4.3（1）图谱 批号 A.PDF → %s" % n1

    @test("清理与统计", "一键合规重命名：批量改名 + 重名不覆盖 + 生成五列结果表")
    def t_core_ectd_batch():
        d = os.path.join(OUT, "重命名测试_核心")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        files = {"3.2.S.4.3（1）图谱 批号 A.PDF": b"one",
                 "已合规-1.pdf": b"two",
                 "x y.txt": b"three",
                 "x(y).txt": b"four"}
        for n, payload in files.items():
            with open(os.path.join(d, n), "wb") as f:
                f.write(payload)
        dry = core.batch_ectd_rename(d, dry_run=True)
        assert dry["scanned"] == 4 and len(dry["renamed"]) == 2, dry
        assert dry["report"] == "" and os.path.exists(os.path.join(d, "已合规-1.pdf"))
        res = core.batch_ectd_rename(d)
        names = sorted(os.listdir(d))
        assert "3-2-s-4-3-1-图谱-批号-a.pdf" in names, names
        assert "已合规-1.pdf" in names and "x-y.txt" in names, names
        assert len(res["skipped"]) == 1, res["skipped"]          # x(y).txt 撞 x-y.txt，不覆盖
        assert len(res["renamed"]) == 2 and res["unchanged"] == 1, res
        keep = open(os.path.join(d, "x-y.txt"), "rb").read()
        assert keep == b"three", keep                            # 先到者内容未被覆盖
        assert res["report"] and os.path.exists(res["report"]), res["report"]
        ws = load_workbook(res["report"]).active
        assert [c.value for c in ws[1]] == ["重命名结果", "原文件名", "新文件名", "原路径", "新路径"]
        assert ws.max_row == 5, ws.max_row                      # 表头 + 4 条（含 1 条失败）
        return "扫描 4 个 → 改名 2 个、无需改 1 个、重名跳过 1 个；结果表 %s" % os.path.basename(res["report"])


    @test("清理与统计", "加前缀 / 后缀：加在扩展名前、扩展名与大小写不动、重名跳过、空值报错")
    def t_core_affix():
        d = os.path.join(OUT, "前后缀测试_核心")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        for n in ("a.pdf", "b.PDF", "S-2024.csv"):
            with open(os.path.join(d, n), "wb") as f:
                f.write(b"x")
        dry = core.batch_add_affix(d, prefix="S-", dry_run=True)
        assert dry["scanned"] == 3 and len(dry["renamed"]) == 3, dry
        assert dry["report"] == "" and os.path.exists(os.path.join(d, "a.pdf"))
        res = core.batch_add_affix(d, prefix="S-", suffix="_V1")
        names = sorted(os.listdir(d))
        assert "S-a_V1.pdf" in names and "S-b_V1.PDF" in names, names     # 扩展名大小写不动
        assert "S-S-2024_V1.csv" in names, names
        assert len(res["renamed"]) == 3 and res["report"], res
        try:
            core.batch_add_affix(d)
            assert False, "空前缀后缀应报错"
        except ValueError as e:
            assert "前缀" in str(e), e
        d2 = os.path.join(OUT, "前后缀测试_撞名")
        _cleanup(d2, ignore_errors=True)
        os.makedirs(d2, exist_ok=True)
        with open(os.path.join(d2, "d.pdf"), "wb") as f:
            f.write(b"y")
        with open(os.path.join(d2, "d_v1.pdf"), "wb") as f:
            f.write(b"z")
        res2 = core.batch_add_affix(d2, suffix="_v1")
        assert len(res2["skipped"]) == 1, res2["skipped"]                # 同名不覆盖
        assert open(os.path.join(d2, "d.pdf"), "rb").read() == b"y"       # 未覆盖，原文件原地保留
        assert open(os.path.join(d2, "d_v1_v1.pdf"), "rb").read() == b"z"
        return "前缀后缀 3 个改名；扩展名不动；同名跳过 1 个；空前缀后缀报错"


    @test("清理与统计", "生成文件列表：8 列结构、PDF/Word 页数与合计行、红字待填列、递归开关")
    def t_core_export_list():
        d = os.path.join(OUT, "文件列表_核心")
        sub = os.path.join(d, "子目录")
        _cleanup(d, ignore_errors=True)
        os.makedirs(sub, exist_ok=True)
        make_text_pdf(os.path.join(d, "图谱报告.pdf"), pages=3, lines=5)       # 3 页
        doc = DocxDocument()
        doc.add_paragraph("图谱说明")
        doc.save(os.path.join(d, "图谱说明.docx"))                            # Word 页数读 app.xml
        with open(os.path.join(d, "S-2024.csv"), "wb") as f:
            f.write(b"x" * 2048)
        with open(os.path.join(sub, "损坏.pdf"), "wb") as f:
            f.write(b"not a pdf")                                            # 页数读不到应留空
        r1 = core.export_file_list(d, recursive=False)
        assert r1["files"] == 3, r1["files"]                  # 不递归只列顶层
        r = core.export_file_list(d, recursive=True)
        assert r["files"] == 4, r["files"]
        assert r["total_pages"] == 4, r["total_pages"]         # PDF 3 页 + Word 1 页
        assert r["page_read_failed"] == 1, r["page_read_failed"]
        assert os.path.basename(r["output"]).startswith("文件信息列表_"), r["output"]
        assert os.path.dirname(r["output"]) == d, r["output"]
        ws = load_workbook(r["output"]).active
        assert [c.value for c in ws[1]] == ["序号", "文件名（不带扩展名）", "修改后的文件名（不带扩展名）",
                                            "扩展名", "文件页数", "文件大小(KB)", "修改日期", "文件路径"], \
            [c.value for c in ws[1]]
        assert ws.cell(row=1, column=3).font.color.rgb.endswith("FF0000"), "第 3 列表头应为红字"
        assert ws.max_row == 4 + 2, ws.max_row                 # 表头 + 4 文件 + 合计
        by_name = {}
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row - 1, values_only=True):
            by_name[row[1]] = row
        assert by_name["图谱报告"][4] == 3, by_name["图谱报告"]      # PDF 页数
        assert by_name["图谱说明"][4] == 1, by_name["图谱说明"]      # Word 页数
        assert by_name["损坏"][4] in (None, ""), by_name["损坏"]     # 读不到留空
        assert by_name["S-2024"][4] in (None, ""), by_name["S-2024"]
        assert abs(by_name["S-2024"][5] - 2.0) < 0.1, by_name["S-2024"]   # 大小 2048B ≈ 2KB
        assert by_name["S-2024"][7].lower().endswith("s-2024.csv"), by_name["S-2024"]
        last = [ws.cell(row=ws.max_row, column=i).value for i in range(1, 9)]
        assert last[0] == "合计" and last[1] == "4 个文件" and last[4] == 4, last
        names = os.listdir(d)
        assert any(n.startswith("文件信息列表_") for n in names)
        r2 = core.export_file_list(d, recursive=True)        # 再导一次不能把上次的表算进去
        assert r2["files"] == 4, r2["files"]
        return "递归 4 个 / 不递归 3 个文件；PDF 3 页 + Word 1 页合计 4 页；坏 PDF 页数留空；8 列表头、合计行正确"

    @test("清理与统计", "按列表改名：扩展名不变、空名跳过、非法字符与撞名跳过、预览不改")
    def t_core_rename_by_list():
        d = os.path.join(OUT, "按列表改名_核心")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        for n in ("a.pdf", "b.PDF", "c.csv", "d.pdf"):
            with open(os.path.join(d, n), "wb") as f:
                f.write(n.encode())
        r = core.export_file_list(d, recursive=False)
        ws = load_workbook(r["output"]).active
        # 行顺序按路径排序：a.pdf / b.PDF / c.csv / d.pdf
        ws.cell(row=2, column=3, value="图谱 A")        # a.pdf → 图谱 A.pdf（扩展名必须还在）
        ws.cell(row=3, column=3, value="")              # 空 = 不改
        ws.cell(row=4, column=3, value="bad/name")      # 非法字符 → 跳过
        ws.cell(row=5, column=3, value="图谱 A")        # 与本批重名 → 跳过
        wb = ws.parent
        wb.save(r["output"])
        dry = core.rename_by_list(r["output"], dry_run=True)
        assert len(dry["renamed"]) == 1 and dry["unchanged"] == 1 and len(dry["skipped"]) == 2, dry
        assert dry["report"] == "" and os.path.exists(os.path.join(d, "a.pdf"))
        res = core.rename_by_list(r["output"])
        names = sorted(os.listdir(d))
        assert "图谱 A.pdf" in names, names                          # 扩展名 .pdf 没丢
        assert "b.PDF" in names and "c.csv" in names and "d.pdf" in names, names
        assert open(os.path.join(d, "图谱 A.pdf"), "rb").read() == b"a.pdf"
        assert len(res["renamed"]) == 1 and res["unchanged"] == 1 and len(res["skipped"]) == 2, res
        assert res["report"] and os.path.exists(res["report"]), res["report"]
        reasons = " ".join(x["reason"] for x in res["skipped"])
        assert "不允许的字符" in reasons and ("重名" in reasons or "已存在" in reasons), reasons
        bad = os.path.join(OUT, "按列表改名_格式错.xlsx")
        wb2 = Workbook(); wb2.active.append(["随便", "几列"]); wb2.save(bad)
        try:
            core.rename_by_list(bad)
            assert False, "列不全应报错"
        except ValueError as e:
            assert "格式不对" in str(e), e
        return "改名 1 个（.pdf 保留）、空名跳过 1 个、非法字符与撞名各跳过 1 个、预览不改名"

    @test("清理与统计", "Word / PDF 字数统计：段落+表格、递归开关、xlsx 汇总与合计行")
    def t_core_count_chars():
        d = os.path.join(OUT, "字数统计_核心")
        sub = os.path.join(d, "子目录")
        _cleanup(d, ignore_errors=True)
        os.makedirs(sub, exist_ok=True)
        doc = DocxDocument()
        doc.add_paragraph("图谱分析 2024 HPLC assay 批号 A")
        tb = doc.add_table(rows=1, cols=1)
        tb.cell(0, 0).paragraphs[0].text = "表格内文字 12"
        doc.save(os.path.join(d, "样张.docx"))
        make_text_pdf(os.path.join(d, "样张.pdf"), pages=2, lines=5)
        make_text_pdf(os.path.join(sub, "子目录样张.pdf"), pages=1, lines=5)
        r1 = core.batch_count_chars(d, recursive=False, output=os.path.join(OUT, "字数统计_不递归.xlsx"))
        assert r1["files"] == 2, r1["files"]                     # 不递归只算顶层
        r = core.batch_count_chars(d, recursive=True)
        assert r["files"] == 3, r["files"]
        word = [x for x in r["rows"] if x["kind"] == "Word"][0]
        assert word["chars"] > 0 and word["cjk"] == 11, word       # 段落 + 表格都算进来
        assert r["sum_chars"] == sum(x["chars"] for x in r["rows"])
        assert r["sum_total"] == sum(x["total"] for x in r["rows"])
        pdf_rows = [x for x in r["rows"] if x["kind"] == "PDF"]
        big = [x for x in pdf_rows if x["name"] == "样张.pdf"][0]
        assert big["pages"] == 2, big                               # PDF 页数精确
        assert sum(x["pages"] or 0 for x in pdf_rows) == 3, pdf_rows
        assert word["pages"] is not None and word["pages"] >= 1, word
        assert r["sum_pages"] == sum(x["pages"] or 0 for x in r["rows"]), r["sum_pages"]
        ws = load_workbook(r["output"]).active
        assert [c.value for c in ws[1]] == ["文件名", "文件路径", "类型", "文件页数", "文件大小(KB)",
                                            "修改日期", "字符数", "中文字", "英文词", "数字串",
                                            "合计字数", "备注"], [c.value for c in ws[1]]
        assert ws.max_row == 3 + 2, ws.max_row                     # 表头 + 3 文件 + 合计
        assert str(ws.cell(row=ws.max_row, column=1).value).startswith("合计 3 个文件")
        assert ws.cell(row=ws.max_row, column=4).value == r["sum_pages"], ws.cell(row=ws.max_row, column=4).value
        return "递归 3 个文件（Word 1 + PDF 2）；Word 含表格共 %d 字符；合计 %d 页；xlsx 带页数列与合计行" % (
            word["chars"], r["sum_pages"])

    @test("清理与统计", "Word 精确页数：调用本机 Word 重排版统计（无 Word 环境跳过）")
    def t_core_word_exact_pages():
        d = os.path.join(OUT, "Word页数_核心")
        _cleanup(d, ignore_errors=True)
        os.makedirs(d, exist_ok=True)
        doc = DocxDocument()
        for i in range(120):
            doc.add_paragraph("图谱分析方法验证段落 %d，用于撑满多页。" % i)
        p = os.path.join(d, "多页说明.docx")
        doc.save(p)
        cache = core._docx_page_count(p)
        try:
            got = core.word_exact_pages([p])
        except Exception as e:
            return "本机未装 Word 或调用失败，已按设计回退缓存页数（缓存 %s）：%s" % (cache, str(e)[:60])
        assert p in got and got[p], got
        assert got[p] >= 2, got[p]                                # 120 段至少两页
        r = core.export_file_list(d, exact_word_pages=True)
        assert r["exact_word"] is True and r["exact_note"] == "", r
        assert r["total_pages"] == got[p], (r["total_pages"], got[p])
        ws = load_workbook(r["output"]).active
        assert ws.cell(row=2, column=5).value == got[p], ws.cell(row=2, column=5).value
        assert ws.cell(row=ws.max_row, column=5).value == got[p]
        return "本机 Word 精确统计 %d 页（文档缓存值 %s）；导出表页数列与合计同步" % (got[p], cache)

    @test("清理与统计", "删除 JavaScript 与动态内容：7 类脚本入口清零、备注与内容保留")
    def t_core_js():
        src = make_js_pdf(os.path.join(OUT, "含脚本_核心.pdf"))
        out = os.path.join(OUT, "含脚本_已清理.pdf")
        st = core.remove_javascript_and_dynamic(src, out, dynamic=True, xfa=True)
        assert st["open_action"] == 1 and st["catalog_aa"] == 1 and st["names_js"] >= 1, st
        assert st["page_aa"] == 1 and st["annot_js"] == 1 and st["field_js"] == 1 and st["outline_js"] == 1, st
        assert st["dynamic"] == 1 and st["xfa"] == 1, st
        assert st["js_removed"] == 7 and st["js_left"] == 0, st
        r = PdfReader(out)
        assert core._count_js_left(r) == 0
        subs = [str(a.get_object().get("/Subtype")) for a in core._strict_get_annots(r.pages[0])]
        assert "/RichMedia" not in subs and "/Text" in subs, subs
        assert "/XFA" not in r.trailer["/Root"]["/AcroForm"]
        assert b"/JavaScript" not in open(out, "rb").read()
        assert len(r.pages) == 3
        return "脚本入口清零（打开动作/附加动作/名称树/页面/注释/表单/书签），动态注释与 XFA 已删"

    @test("清理与统计", "PDF 字数统计：中文按字、英文按词、数字按串")
    def t_core_stats_words():
        src = make_text_pdf(os.path.join(OUT, "统计样本_核心.pdf"), pages=3, lines=10)
        st = core.pdf_statistics(src)
        assert st["pages"] == 3
        assert st["chinese_chars"] == 120, st["chinese_chars"]
        assert st["english_words"] == 60, st["english_words"]
        assert st["number_units"] == 30, st["number_units"]
        assert st["word_count"] == 210, st["word_count"]
        assert abs(st["avg_words_per_page"] - 70.0) < 0.01
        assert "总字数：210" in st["report_text"]
        assert "一、字数统计" in st["report_text"] and "二、结构统计" in st["report_text"]
        st2 = core.pdf_statistics(SAMPLE_PDF)
        assert st2["pages"] == 4 and st2["word_count"] > 0
        return "3 页 10 行：中文 120 字 / 英文 60 词 / 数字 30 串 / 总字数 210；示例 PDF 4 页亦正常"

    @test("清理与统计", "PDF 结构统计：页数、字体、书签、链接、表单、脚本标记")
    def t_core_stats_structure():
        js_src = make_js_pdf(os.path.join(OUT, "含脚本_结构.pdf"))
        st = core.pdf_statistics(js_src)
        assert st["pages"] == 3 and st["bookmarks"] == 1, st
        assert st["annots"] == 3 and st["links"] == 1, st
        assert st["fields"] == 1 and st["has_js"] is True, st
        assert st["encrypted"] is False and st["pdf_version"] != ""
        assert st["page_sizes"] and "A4" in st["page_sizes"][0][0], st["page_sizes"]
        bm = os.path.join(OUT, "结构_多级书签.pdf")
        st2 = core.pdf_statistics(os.path.join(ROOT, "示例", "多级书签目录测试", "多级书签_原始.pdf"))
        assert st2["bookmarks"] >= 10 and st2["has_js"] is False, st2
        return "脚本样本：3 页/1 书签/1 链接/3 注释/1 表单域/有 JS；多级书签样本 %d 条书签" % st2["bookmarks"]

    @test("文档规范化", "PDF 版本：全部改 1.7；仅改不合规时幂等；非法版本号报错")
    def t_core_version():
        src = make_norm_pdf(os.path.join(OUT, "规范化_版本样本.pdf"))
        head = PdfReader(src).pdf_header.strip()
        assert head in ("%PDF-1.3", "%PDF-1.4"), head
        out = os.path.join(OUT, "规范化_改为1.7.pdf")
        res = core.set_pdf_version(src, out)
        assert res["changed"] is True and res["to"] == "1.7" and res["from"] != "1.7", res
        assert PdfReader(out).pdf_header.strip() == "%PDF-1.7"
        out2 = os.path.join(OUT, "规范化_已1.7再改.pdf")
        res2 = core.set_pdf_version(out, out2, only_noncompliant=True)
        assert res2["changed"] is False and res2["to"] == "1.7", res2
        assert PdfReader(out2).pdf_header.strip() == "%PDF-1.7"
        assert len(PdfReader(out2).pages) == 3
        try:
            core.set_pdf_version(src, out2, target="1.x")
            raise AssertionError("非法版本号未报错")
        except ValueError:
            pass
        return "%s → 1.7；已是 1.7 时 changed=False" % head

    @test("文档规范化", "打开视图：单页布局、默认放大率、打开首页、显示书签面板")
    def t_core_open_view():
        src = make_norm_pdf(os.path.join(OUT, "规范化_视图样本.pdf"))
        out = os.path.join(OUT, "规范化_视图.pdf")
        res = core.set_open_view(src, out, page_layout="single", zoom_default=True,
                                 first_page=True, show_bookmarks_panel=True)
        r = PdfReader(out)
        root = r.trailer["/Root"]
        assert str(root["/PageLayout"]) == "/SinglePage"
        assert str(root["/PageMode"]) == "/UseOutlines"
        act = root["/OpenAction"]
        act = act.get_object() if hasattr(act, "get_object") else act
        assert str(act[1]) == "/XYZ" and isinstance(act[4], NullObject), act
        assert act[0] == r.pages[0].indirect_reference, "打开页不是第 1 页"
        assert res["open_page"] == 1 and res["page_layout"] == "/SinglePage"
        # 关掉面板 + 连续布局 + 沿用原缩放
        out2 = os.path.join(OUT, "规范化_视图2.pdf")
        core.set_open_view(src, out2, page_layout="one_column", zoom_default=False,
                           first_page=False, show_bookmarks_panel=False)
        root2 = PdfReader(out2).trailer["/Root"]
        assert str(root2["/PageLayout"]) == "/OneColumn"
        assert "/PageMode" not in root2
        # doc_overview 能读出来
        ov = core.doc_overview(out)
        assert ov["page_layout"] == "/SinglePage" and ov["open_page"] == 1, ov
        assert ov["page_mode"] == "/UseOutlines" and ov["version"] in ("1.3", "1.7"), ov
        txt = core.format_overview(ov)
        assert "PDF 版本：" in txt and "打开页面：第 1 页" in txt
        return "布局 /SinglePage、/PageMode /UseOutlines、/OpenAction 指向第 1 页、zoom=null"

    @test("文档规范化", "元数据清理：删 /Info、XMP、附件、注释（保留链接）")
    def t_core_clean_meta():
        src = make_norm_pdf(os.path.join(OUT, "规范化_元数据样本.pdf"))
        ov = core.doc_overview(src)
        assert len(ov["info_keys"]) >= 2 and ov["has_xmp"] is True and ov["attachments"] == 1, ov
        assert ov["links"] == 2 and ov["annots"] == 3, ov
        out = os.path.join(OUT, "规范化_已清理.pdf")
        res = core.clean_document_metadata(src, out, drop_info=True, drop_xmp=True,
                                          drop_attachments=True, drop_annotations=True,
                                          keep_links=True)
        assert res["info"] >= 2 and res["xmp"] == 1 and res["attachments"] == 1, res
        assert res["annotations"] == 1, res          # 只删 1 条文字批注，链接保留
        r = PdfReader(out)
        assert not r.metadata and "/Metadata" not in r.trailer["/Root"]
        assert len(r.attachments) == 0
        subs = [str(a.get_object().get("/Subtype")) for p in r.pages for a in (p.get("/Annots") or [])]
        assert "/Text" not in subs and subs.count("/Link") == 2, subs
        assert len(r.pages) == 3
        # 不勾注释时批注保留
        out2 = os.path.join(OUT, "规范化_只清元数据.pdf")
        core.clean_document_metadata(src, out2, drop_annotations=False)
        subs2 = [str(a.get_object().get("/Subtype")) for p in PdfReader(out2).pages
                 for a in (p.get("/Annots") or [])]
        assert "/Text" in subs2, subs2
        return "删 /Info %d 项、XMP、附件 1 个、批注 1 条；2 条链接保留" % res["info"]

    @test("文档规范化", "新窗口打开：仅 GoToR/GoToE 外部动作写 /NewWindow，内部跳转不写")
    def t_core_new_window():
        src = make_newwin_pdf(os.path.join(OUT, "规范化_新窗口样本.pdf"))
        out = os.path.join(OUT, "规范化_链接新窗口.pdf")
        res = core.links_open_in_new_window(src, out)
        assert res["total"] == 2 and res["changed"] == 1 and res["actions"] == 1, res
        rr = PdfReader(out)
        for p in rr.pages:
            for a in (p.get("/Annots") or []):
                o = a.get_object()
                if str(o.get("/Subtype", "")) != "/Link":
                    continue
                act = o.get("/A")
                act = act.get_object() if hasattr(act, "get_object") else act
                if act is not None and str(act.get(NameObject("/S"), "")) == "/GoToR":
                    assert act.get("/NewWindow") == True, "GoToR 动作字典应写 NewWindow"
                else:
                    assert "/NewWindow" not in o, "内部跳转注解本体不应写 NewWindow"
        out2 = os.path.join(OUT, "规范化_书签新窗口.pdf")
        res2 = core.bookmarks_open_in_new_window(src, out2)
        assert res2["total"] == 2 and res2["changed"] == 1 and res2["actions"] == 1, res2
        nodes = core._walk_outline(PdfReader(out2))
        assert len(nodes) == 2
        for _a, d, _b, _c in nodes:
            act = d.get("/A")
            act = act.get_object() if hasattr(act, "get_object") else act
            if act is not None and str(act.get(NameObject("/S"), "")) == "/GoToR":
                assert act.get("/NewWindow") == True, "GoToR 书签动作字典应写 NewWindow"
            else:
                assert "/NewWindow" not in d, "内部书签本体不应写 NewWindow"
        return "链接 1/2（GoToR）、书签 1/2（GoToR）写入 /NewWindow true；内部跳转未写"

    @test("文档规范化", "删除所有链接和书签：链接与 /Outlines 归零，页面与批注保留")
    def t_core_drop_all():
        src = make_norm_pdf(os.path.join(OUT, "规范化_删除全部样本.pdf"))
        out = os.path.join(OUT, "规范化_无链接无书签.pdf")
        res = core.remove_all_links_and_bookmarks(src, out)
        assert res["links"] == 2 and res["bookmarks"] == 2, res
        r = PdfReader(out)
        assert "/Outlines" not in r.trailer["/Root"]
        assert len(core._walk_outline(r)) == 0
        subs = [str(a.get_object().get("/Subtype")) for p in r.pages for a in (p.get("/Annots") or [])]
        assert "/Link" not in subs and "/Text" in subs, subs
        assert len(r.pages) == 3
        return "删链接 2 条、书签 2 条；3 页与文字批注保留"

    @test("文档规范化", "删链接外部链接：只删 URI / GoToR / GoToE，内部与脚本链接保留")
    def t_core_link_strip_ext():
        src = make_link_kinds_pdf(os.path.join(OUT, "规范化_链接类型样本.pdf"))
        assert link_action_kinds(src) == ["/GoTo", "/URI", "/JavaScript", ""]
        out = os.path.join(OUT, "规范化_删外部链接.pdf")
        res = core.strip_link_external_links(src, out)
        assert res["total"] == 4 and res["removed"] == 1 and res["kept"] == 3, res
        assert link_action_kinds(out) == ["/GoTo", "/JavaScript", ""], link_action_kinds(out)
        assert len(PdfReader(out).pages) == 1
        return "4 条链接删掉 1 条 URI；GoTo / JavaScript / 无动作 3 条保留"

    @test("文档规范化", "删未知动作链接：/JavaScript 等非标准动作删除，白名单原样")
    def t_core_link_drop_unknown():
        src = os.path.join(OUT, "规范化_链接类型样本.pdf")
        if not os.path.isfile(src):
            make_link_kinds_pdf(src)
        out = os.path.join(OUT, "规范化_删未知动作链接.pdf")
        res = core.remove_unknown_action_links(src, out)
        assert res["total"] == 4 and res["removed"] == 1 and res["kept"] == 3, res
        assert link_action_kinds(out) == ["/GoTo", "/URI", ""], link_action_kinds(out)
        # 再次执行应无变化（幂等）
        out2 = os.path.join(OUT, "规范化_删未知动作链接_2.pdf")
        assert core.remove_unknown_action_links(out, out2)["removed"] == 0
        return "4 条链接删掉 1 条 /JavaScript；白名单 3 条保留，二次执行删 0"

    @test("文档规范化", "去掉链接边框：/Border 与 /BS 全部归 0，重复执行幂等")
    def t_core_link_no_border():
        src = os.path.join(OUT, "规范化_链接类型样本.pdf")
        if not os.path.isfile(src):
            make_link_kinds_pdf(src)
        out = os.path.join(OUT, "规范化_链接无边框.pdf")
        res = core.set_link_border(src, out, width=0)
        assert res["total"] == 4 and res["width"] == 0, res
        borders = []
        for page in PdfReader(out).pages:
            for ref in (page.get("/Annots") or []):
                a = ref.get_object()
                if str(a.get("/Subtype", "")) == "/Link":
                    borders.append([float(v) for v in a["/Border"]])
        assert borders == [[0.0, 0.0, 0.0]] * 4, borders
        out2 = os.path.join(OUT, "规范化_链接无边框_2.pdf")
        assert core.set_link_border(out, out2)["changed"] == 0
        return "4 条链接 /Border 全为 [0 0 0]；二次执行 changed=0"

    @test("文档规范化", "按文件名写标题：/Info /Title = 文件名去扩展名，其余属性不动")
    def t_core_title_from_name():
        src = os.path.join(OUT, "3.2.S.4.3图谱.pdf")
        if not os.path.isfile(src):
            make_link_kinds_pdf(src)
        out = os.path.join(OUT, "3.2.S.4.3图谱_标题.pdf")
        res = core.set_title_from_filename(src, out)
        assert res["new"] == "3.2.S.4.3图谱" and res["old"] == "旧标题", res
        md = PdfReader(out).metadata
        assert md.get("/Title") == "3.2.S.4.3图谱", md
        return "标题「旧标题」→「3.2.S.4.3图谱」，页数与链接保留"

    @test("文档规范化", "快速网页浏览：内置引擎直接线性化（无需外部 qpdf）")
    def t_core_linearize():
        src = make_norm_pdf(os.path.join(OUT, "规范化_线性化样本.pdf"))
        assert core._is_linearized(src) is False
        before = os.path.getsize(src)
        pages = len(PdfReader(src).pages)
        r_src = PdfReader(src)
        info_before = dict(r_src.metadata or {})
        root_src = r_src.trailer["/Root"]
        xmp_before = (root_src["/Metadata"].get_object().get_data()
                      if "/Metadata" in root_src else None)
        text_before = r_src.pages[0].extract_text()[:80]
        out = os.path.join(OUT, "规范化_线性化.pdf")

        res = core.linearize_pdf(src, out)
        assert res["ok"] is True and res["linearized"] is True, res
        assert res["tool"], res
        assert core._is_linearized(out) is True
        assert res["size"] == os.path.getsize(out)
        assert len(PdfReader(out).pages) == pages
        # 源文件必须原封不动（旧版调用 Acrobat 会原地改写）
        assert os.path.getsize(src) == before and len(PdfReader(src).pages) == pages
        # 元数据与文字不得被线性化改动（pikepdf 默认会把不规范 XMP 换成空模板）
        r_out = PdfReader(out)
        root_out = r_out.trailer["/Root"]
        xmp_after = (root_out["/Metadata"].get_object().get_data()
                     if "/Metadata" in root_out else None)
        assert dict(r_out.metadata or {}) == info_before, (r_out.metadata, info_before)
        assert xmp_after == xmp_before, (len(xmp_after or b""), len(xmp_before or b""))
        assert r_out.pages[0].extract_text()[:80] == text_before
        first = res["size"]

        # 重复执行可覆盖已存在的输出，结果稳定
        res2 = core.linearize_pdf(src, out)
        assert core._is_linearized(out) is True and abs(res2["size"] - first) <= 64, (res2, first)

        try:
            core.linearize_pdf(src, src)
            raise AssertionError("同路径未报错")
        except ValueError:
            pass
        return "引擎 %s；%d 页源 %d 字节 → %d 字节，/Info 与 XMP 原样保留，源文件未被改动，可重复覆盖" % (
            res["tool"], pages, before, first)

    @test("删除空白页", "消除空白页：全部 / 仅末尾 / 书签目标保护")
    def t_blank_pages():
        src = make_blank_pdf(os.path.join(OUT, "空白页_样本.pdf"))
        out = os.path.join(OUT, "空白页_全部删除.pdf")
        res = core.remove_blank_pages(src, out)
        assert res["total"] == 5 and res["removed"] == [2, 3, 5], res
        assert res["left"] == 2 and len(PdfReader(out).pages) == 2
        assert_output_compressed(out, "删空白页输出")
        txt = PdfReader(out).pages[0].extract_text()
        assert "HPLC assay page" in txt, txt

        out2 = os.path.join(OUT, "空白页_仅末尾.pdf")
        res2 = core.remove_blank_pages(src, out2, mode="trailing")
        assert res2["removed"] == [5] and res2["left"] == 4, res2

        # 画了线的页不算空白
        line_src = os.path.join(OUT, "空白页_有线条.pdf")
        doc = fitz.open()
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((60, 100), "page one", fontsize=12)
        pg2 = doc.new_page(width=595, height=842)
        pg2.draw_line((60, 400), (500, 400))
        doc.save(line_src)
        doc.close()
        res3 = core.remove_blank_pages(line_src, os.path.join(OUT, "空白页_有线条_结果.pdf"))
        assert res3["removed"] == [] and res3["left"] == 2, res3

        # 书签指向的空白页保留
        bm_src = os.path.join(OUT, "空白页_带书签.pdf")
        w = PdfWriter()
        for _ in range(3):
            w.add_blank_page(595, 842)
        w.add_outline_item("跳第 2 页", 1)
        with open(bm_src, "wb") as f:
            w.write(f)
        bm_out = os.path.join(OUT, "空白页_带书签_结果.pdf")
        res4 = core.remove_blank_pages(bm_src, bm_out)
        assert res4["removed"] == [1, 3] and res4["skipped"] == [2], res4
        assert len(PdfReader(bm_out).pages) == 1 and len(outline_items(bm_out)) == 1
        text = core.format_blank_report(res)
        assert "已删除 3 页" in text and "处理后页数：2" in text, text
        return "全部删除 2,3,5；仅末尾 5；有线条页保留；书签页 2 跳过"

    @test("文档检测", "批注统计 + Word 失效引用文字扫描")
    def t_detect_doc():
        src = make_detect_pdf(os.path.join(OUT, "检测_样本.pdf"))
        res = core.detect_document(src)
        assert res["pages"] == 2, res["pages"]
        assert res["annots"]["total"] == 2 and res["annots"]["by_type"].get("便签") == 2, res["annots"]
        assert res["bad_refs"]["total"] == 2, res["bad_refs"]
        assert res["bad_refs"]["by_page"] == {1: 2}, res["bad_refs"]["by_page"]
        text = core.format_detect_report(res)
        assert "便签：2 条" in text and "Word 失效引用文字：共 2 处" in text, text
        clean = core.detect_document(make_text_pdf(os.path.join(OUT, "检测_干净.pdf"), pages=1))
        assert clean["annots"]["total"] == 0 and clean["bad_refs"]["total"] == 0, clean
        assert "未发现" in core.format_detect_report(clean)
        return "批注 2 便签；失效引用 2 处（均在首页）；干净文件 0/0"

    @test("批量规范化", "整文件夹队列：层级保留 + 成功/失败/跳过统计")
    def t_batch_normalize():
        folder = os.path.join(OUT, "批量_源")
        outroot = os.path.join(OUT, "批量_输出")
        _cleanup(folder, ignore_errors=True)
        _cleanup(outroot, ignore_errors=True)
        os.makedirs(os.path.join(folder, "子目录"))
        make_text_pdf(os.path.join(folder, "a.pdf"), pages=2)
        make_blank_pdf(os.path.join(folder, "b.pdf"))
        make_text_pdf(os.path.join(folder, "子目录", "c.pdf"), pages=1)
        with open(os.path.join(folder, "坏.pdf"), "wb") as f:
            f.write(b"broken")
        with open(os.path.join(folder, "说明.txt"), "w", encoding="utf-8") as f:
            f.write("x")
        opts = {"version": "fix", "clean": {"info": True, "xmp": True, "attachments": True},
                "blank": {"mode": "all"}}
        seen = []
        res = core.batch_normalize(folder, outroot, opts, recursive=True,
                                   progress_cb=lambda i, n, nm, st: seen.append((i, n, st)))
        assert res["total"] == 4, res["total"]
        assert len(res["ok"]) == 3 and len(res["failed"]) == 1, (res["ok"], res["failed"])
        assert len(seen) == 4 and [s[2] for s in seen].count("ok") == 3, seen
        assert os.path.isfile(os.path.join(outroot, "a.pdf"))
        assert os.path.isfile(os.path.join(outroot, "子目录", "c.pdf"))
        plain = PdfReader(os.path.join(outroot, "a.pdf"))
        assert plain.pdf_header.startswith("%PDF-1.7") and dict(plain.metadata or {}) == {}, plain.metadata
        assert len(PdfReader(os.path.join(outroot, "b.pdf")).pages) == 2
        rep = core.format_batch_report(res)
        assert "成功 3，失败 1" in rep, rep
        try:
            core.batch_normalize(folder, folder, opts)
            raise AssertionError("输出=源未报错")
        except ValueError:
            pass
        return rep.replace("\n", " ")

    @test("压力与异常", "TOC 与 PDF 缺失/损坏文件报错不崩溃")
    def t_missing_files():
        for fn, args in [
            (core.read_toc_xlsx, (os.path.join(OUT, "不存在.xlsx"),)),
            (core.count_pdf_pages, (os.path.join(OUT, "不存在.pdf"),)),
            (core.add_titles, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "x.pdf"), ["A"])),
            (core.strip_bookmark_external_links, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.remove_invalid_bookmarks, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.remove_unknown_action_bookmarks, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.remove_javascript_and_dynamic, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.pdf_statistics, (os.path.join(OUT, "不存在.pdf"),)),
            (core.batch_lowercase_pdf_ext, (os.path.join(OUT, "不存在的文件夹"),)),
            (core.doc_overview, (os.path.join(OUT, "不存在.pdf"),)),
            (core.set_pdf_version, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.set_open_view, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.clean_document_metadata, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.links_open_in_new_window, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.bookmarks_open_in_new_window, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.remove_all_links_and_bookmarks, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.linearize_with_qpdf, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.remove_blank_pages, (os.path.join(OUT, "不存在.pdf"), os.path.join(OUT, "y.pdf"))),
            (core.detect_document, (os.path.join(OUT, "不存在.pdf"),)),
            (core.batch_normalize, (os.path.join(OUT, "不存在的文件夹"), os.path.join(OUT, "out"), {})),
        ]:
            try:
                fn(*args)
                raise AssertionError("未报错: %s" % fn.__name__)
            except (FileNotFoundError, NotADirectoryError, ValueError):
                pass
        try:
            core.convert_page_size(SAMPLE_PDF, os.path.join(OUT, "x.pdf"), target="B5")
            raise AssertionError("未报错")
        except ValueError:
            pass
        return "缺失文件与不支持的纸张类型均抛出清晰异常"

    @test("压力与异常", "2000 页大文档：标题+书签/目录/链接审计")
    def t_stress_2000():
        # 生成 2000 页带书签 PDF（用 pypdf 快速生成）
        src = os.path.join(OUT, "压力_2000页.pdf")
        w = PdfWriter()
        for i in range(2000):
            w.add_blank_page(595, 842)
        for i in range(2000):
            w.add_outline_item("图%04d 示例色谱图标题" % (i + 1), i)
        with open(src, "wb") as f:
            w.write(f)
        t1 = time.time()
        out_title = os.path.join(OUT, "压力_2000页_标题.pdf")
        titles = ["图%04d 示例色谱图标题（64字符压力测试版本，包含中英文混排ABC-12345）" % (i + 1) for i in range(2000)]
        core.add_titles(src, out_title, titles, size=10, left_margin=56, bottom_margin=28, wrap_length=42, align="center")
        t_title = time.time() - t1
        assert len(PdfReader(out_title).pages) == 2000 and len(outline_items(out_title)) == 2000
        assert_output_compressed(out_title, "2000 页标题输出")
        t2 = time.time()
        out_toc = os.path.join(OUT, "压力_2000页_带目录.pdf")
        k = core.bookmarks_to_toc(out_title, out_toc)
        t_toc = time.time() - t2
        t3 = time.time()
        res = core.audit_bookmarks_links(out_toc)
        t_audit = time.time() - t3
        assert res["links"]["total"] == 2000 and res["links"]["invalid_count"] == 0
        assert k >= 1
        return "2000 页标题 %.2fs；目录 %d 页 %.2fs；审计 %.2fs 链接 2000/2000 有效" % (t_title, k, t_toc, t_audit)


run_gui()
gui_files = None
# 重新取标题输出路径
title_pdf = os.path.join(OUT, "GUI_Original_标题.pdf")
run_core(title_pdf)

passed = sum(1 for r in RESULTS if r["status"] == "通过")
failed = sum(1 for r in RESULTS if r["status"] == "失败")
meta = {
    "product": "图谱添加小工具",
    "version": "v1.2",
    "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    "os": sys.platform,
    "python": sys.version.split()[0],
    "pypdf": pypdf.__version__,
    "pymupdf": fitz.__doc__.splitlines()[0] if fitz.__doc__ else "",
    "total": len(RESULTS), "passed": passed, "failed": failed,
    "results": RESULTS,
}
with io.open(os.path.join(TEST_DIR, "测试结果.json"), "w", encoding="utf-8") as f:
    json.dump(meta, f, ensure_ascii=False, indent=2)
print("\nSUMMARY: %d/%d passed, %d failed" % (passed, len(RESULTS), failed))
sys.exit(0 if failed == 0 else 1)