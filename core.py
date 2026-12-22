# -*- coding: utf-8 -*-
"""图谱添加小工具 —— 核心功能（不依赖界面，可单独调用/测试）。

包含：
    1. add_titles            批量给每页底部加图谱标题 + 书签（左对齐/居中）
    2. bookmarks_to_toc      根据书签在文首生成带链接的目录页
    3. convert_page_size     A4 与 Letter 互转（内容等比缩放、保持方向）
    4. add_page_numbers      添加连续页码（可设置起始页和格式）
"""

import io
import os
import re
import tempfile

import openpyxl
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from pypdf import PageObject, PdfReader, PdfWriter, Transformation
from pypdf.annotations import Link
from pypdf.generic import (ArrayObject, DictionaryObject, Fit, FloatObject, IndirectObject, NameObject, NullObject, NumberObject, RectangleObject)

A4 = (595.2756, 841.8898)
LETTER = (612.0, 792.0)
PAGE_SIZES = {"A4": A4, "Letter": LETTER}

# ----------------------------------------------------------------------------
# 字体
# ----------------------------------------------------------------------------
_FONT_CACHE = {}
_LOCAL_FONT_DIR = None  # 由界面/打包程序设置（exe 同级的 fonts 目录）


def set_local_font_dir(path):
    global _LOCAL_FONT_DIR
    _LOCAL_FONT_DIR = path


def _try_ttf(name, candidates, subfont_index=0):
    for path in candidates:
        if path and os.path.isfile(path):
            try:
                pdfmetrics.registerFont(TTFont(name, path, subfontIndex=subfont_index))
                return True
            except Exception:
                continue
    return False


def _win_fonts_dir():
    return os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")


def _local_candidates(fn):
    local = _LOCAL_FONT_DIR or ""
    return [os.path.join(local, fn)] if local else []


def _song_font_name():
    """宋体（中文/全角标点用）。优先系统 simsun.ttc，找不到退回标准中文 CID 字体。"""
    if "_song" in _FONT_CACHE:
        return _FONT_CACHE["_song"]
    ok = _try_ttf(
        "FigSong",
        _local_candidates("simsun.ttc")
        + [
            os.path.join(_win_fonts_dir(), "simsun.ttc"),
            "/usr/share/fonts/truetype/simsun.ttc",
            "/usr/share/fonts/truetype/arphic/uming.ttc",
            "/usr/share/fonts/arphic/uming.ttc",
        ],
    )
    if ok:
        name = "FigSong"
    else:
        name = "STSong-Light"
        if "STSong-Light" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    _FONT_CACHE["_song"] = name
    return name


def _times_font_name():
    """Times New Roman（英文/数字用）。优先系统 times.ttf，找不到退回内置 Times-Roman。"""
    if "_times" in _FONT_CACHE:
        return _FONT_CACHE["_times"]
    ok = _try_ttf(
        "FigTimes",
        _local_candidates("times.ttf")
        + [
            os.path.join(_win_fonts_dir(), "times.ttf"),
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
        ],
    )
    name = "FigTimes" if ok else "Times-Roman"
    _FONT_CACHE["_times"] = name
    return name


# 可直接用于界面/TOC.xlsx 的字体取值：
#   "宋体（中西混排）" / "宋体" / "宋体+Times New Roman" : 中文宋体 + 英文数字 Times New Roman
#   "宋体（纯宋体）" / "纯宋体"                        : 全部宋体（英文数字也宋体）
#   "Times New Roman" / "Times"                       : 全部 Times New Roman
MIXED_CN_LATIN = "宋体（中西混排）"
PURE_SONG = "宋体（纯宋体）"
PURE_TIMES = "Times New Roman"


def get_font_pair(family):
    """返回 (中文字体名, 英文字体名)。两者相同表示不做中西分排。"""
    key = (family or "").strip() or MIXED_CN_LATIN
    low = key.lower()
    if low in ("times new roman", "times", "timesnewroman", "新罗马", "tnr"):
        t = _times_font_name()
        return t, t
    if "纯" in key or low in ("simsun-pure", "simsun", "song"):
        s = _song_font_name()
        return s, s
    # 默认：宋体（含“宋体”“宋体（中西混排）”“宋体+Times New Roman”“中西混排”等写法）
    return _song_font_name(), _times_font_name()


def get_font(family):
    """兼容旧调用：返回主字体（中文字体）名。"""
    return get_font_pair(family)[0]


def describe_fonts(family):
    """返回实际生效的字体说明（用于界面提示/核对），如：中文 SimSun + 英文/数字 TimesNewRomanPSMT。"""
    cn, latin = get_font_pair(family)

    def shown(name):
        try:
            f = pdfmetrics.getFont(name)
            face = getattr(f, "face", None)
            nm = getattr(face, "name", None) if face is not None else None
            if isinstance(nm, bytes):
                nm = nm.decode("utf-8", "ignore") or None
            return nm or name
        except Exception:
            return name

    if cn == latin:
        return shown(cn)
    return "中文 %s + 英文/数字 %s" % (shown(cn), shown(latin))


def text_width(text, font_name, font_size):
    return pdfmetrics.stringWidth(text, font_name, font_size)


def _is_latin_char(ch):
    return ord(ch) < 128  # 半角字符（英文字母、数字、半角标点、空格）走 Times New Roman


def _split_runs(text):
    """把一行文字切成 [(片段, 是否西文)]，相邻同字体合并。"""
    runs = []
    for ch in text:
        lat = _is_latin_char(ch)
        if runs and runs[-1][1] == lat:
            runs[-1][0] += ch
        else:
            runs.append([ch, lat])
    return runs


def mixed_width(text, cn_font, latin_font, font_size):
    """中西混排一行的实际宽度。"""
    if not text:
        return 0.0
    if cn_font == latin_font:
        return pdfmetrics.stringWidth(text, cn_font, font_size)
    w = 0.0
    for seg, lat in _split_runs(text):
        w += pdfmetrics.stringWidth(seg, latin_font if lat else cn_font, font_size)
    return w


def draw_text(can, x, y, text, cn_font, latin_font, font_size, align="left", width_limit=None,
              bold=False):
    """在 (x, y) 基线上画一行中西混排文字。

    align='center' 时 x 为居中区域左边界、width_limit 为区域宽度；
    bold=True 时用“填充+描边”（文字渲染模式 2）模拟加粗，保持原字体字形。
    返回这一行的实际宽度。
    """
    w = mixed_width(text, cn_font, latin_font, font_size)
    if align == "center" and width_limit is not None:
        x = x + (width_limit - w) / 2.0
        if x < 0:
            x = 0

    def _emit(px, seg, fname):
        can.setFont(fname, font_size)
        if not bold:
            can.drawString(px, y, seg)
            return
        can.saveState()
        can.setLineWidth(max(0.2, font_size * 0.03))
        t = can.beginText(px, y)
        t.setFont(fname, font_size)
        t.setTextRenderMode(2)
        t.textLine(seg)
        can.drawText(t)
        can.restoreState()

    if cn_font == latin_font:
        _emit(x, text, cn_font)
        return w
    for seg, lat in _split_runs(text):
        fname = latin_font if lat else cn_font
        _emit(x, seg, fname)
        x += pdfmetrics.stringWidth(seg, fname, font_size)
    return w


def wrap_by_width(text, font_name, font_size, max_width, latin_font=None):
    """按实际字宽换行（中英文混排、含标点都适用）。latin_font 省略时不做中西分排。"""
    if not text:
        return [""]
    if latin_font is None:
        latin_font = font_name
    lines, cur = [], ""
    for ch in text:
        if ch == "\n":
            lines.append(cur)
            cur = ""
            continue
        if cur and mixed_width(cur + ch, font_name, latin_font, font_size) > max_width:
            lines.append(cur)
            cur = ch
        else:
            cur += ch
    lines.append(cur)
    return lines


def _display_size(page):
    """页面显示时的宽高（把 /Rotate 90/270 的影响算进去）。"""
    w = float(page.mediabox.width)
    h = float(page.mediabox.height)
    rot = int(page.rotation or 0) % 360
    return (h, w) if rot in (90, 270) else (w, h)


def _merge_overlay(page, overlay):
    """把与页面同尺寸的叠加层按页面 /Rotate 合并，使其在显示方向上位置/朝向正确。"""
    width = float(page.mediabox.width)
    height = float(page.mediabox.height)
    rotation = int(page.rotation or 0) % 360
    if rotation == 90:
        page.merge_transformed_page(overlay, Transformation().rotate(90).translate(width, 0))
    elif rotation == 180:
        page.merge_transformed_page(overlay, Transformation().rotate(180).translate(width, height))
    elif rotation == 270:
        page.merge_transformed_page(overlay, Transformation().rotate(-90).translate(0, height))
    else:
        page.merge_page(overlay)
    # pypdf 的 merge 会把原页面内容流解码后写成一条未压缩的明文流；
    # 不重新压缩的话，整本输出会比原文件大好几倍（v1.1 修复）。
    page.compress_content_streams()


# ----------------------------------------------------------------------------
# 1. 图谱标题 + 书签
# ----------------------------------------------------------------------------
def read_toc_xlsx(toc_path):
    """读取 TOC.xlsx。

    推荐的新格式（简化版，2 列）：
        A 列、B 列：从第 1 行起每行一条，不需要表头；TOC 行数 = 标题条数。
        标题 = A 列内容 + 空格 + B 列内容（软件不额外加“图”等字样）；
        A 为空则只取 B，B 为空则只取 A，两列都空则该行为空标题。
        字体/字号/对齐/边距/换行全部由界面设置，不从表格读取。

    兼容旧格式（B 列标题，第 2 行起；D2~I2 为字体等参数，仅用于读取标题，参数不再生效）。
    返回 dict：titles（标题列表），以及兼容字段 font/size/left_margin/bottom_margin/wrap_length/align（默认值）。
    """
    if not os.path.isfile(toc_path):
        raise FileNotFoundError("找不到标题配置表：%s" % toc_path)
    wb = openpyxl.load_workbook(toc_path, data_only=True)
    try:
        ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        while rows and all(v is None or (isinstance(v, str) and not v.strip()) for v in rows[-1]):
            rows.pop()
        if not rows:
            raise ValueError("TOC.xlsx 是空表，请填写 A 列附图编号、B 列名称")

        # 第 3 列及之后是否有数据：有则是旧版参数表，没有则是新版 2 列简表
        has_extra_cols = any(
            len(r) > 2 and any(v is not None and str(v).strip() for v in r[2:])
            for r in rows
        )
        if not has_extra_cols:
            def cell_txt(v):
                if v is None:
                    return ""
                if isinstance(v, float) and v.is_integer():
                    return str(int(v))
                return str(v).strip()

            titles = []
            for r in rows:
                a = cell_txt(r[0] if len(r) > 0 else None)
                b = cell_txt(r[1] if len(r) > 1 else None)
                if not a and not b:
                    titles.append("")
                    continue
                title = (a + " " + b).strip() if a and b else (a or b)
                titles.append(title)
            # 旧字段默认值（界面不会用它们覆盖用户选择）
            return {"font": "宋体", "size": 10.0, "left_margin": 50.0, "bottom_margin": 30.0,
                    "wrap_length": 40, "align": "left", "titles": titles, "format": "simple"}

        # ---------------- 旧格式兼容：B 列第 2 行起为标题 ----------------
        titles = []
        for r in rows[1:]:
            v = r[1] if len(r) > 1 else None
            titles.append("" if v is None else str(v).strip())
        return {"font": "宋体", "size": 10.0, "left_margin": 50.0, "bottom_margin": 30.0,
                "wrap_length": 40, "align": "left", "titles": titles, "format": "legacy"}
    finally:
        wb.close()


def count_pdf_pages(pdf_path):
    """返回 PDF 总页数（用于和 TOC 标题条数核对）。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    return len(PdfReader(pdf_path).pages)


def add_titles(pdf_path, out_path, titles, font="宋体", size=10.0, left_margin=50.0,
               bottom_margin=30.0, wrap_length=40, align="left"):
    """逐页在底部添加标题，并生成同名书签。返回页数。

    所有页面的标题先画进同一个 reportlab 叠加层文档（字体只嵌入一份），
    再逐页合并，避免上千页时每页重复嵌入字体导致文件暴涨。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    if not titles:
        raise ValueError("标题列表为空")

    reader = PdfReader(pdf_path)
    page_count = len(reader.pages)
    if page_count != len(titles):
        raise ValueError(
            "页数与标题数不一致：PDF 共 %d 页，标题有 %d 条。\n"
            "请检查 TOC.xlsx：A 列、B 列每行一条（行数需等于 PDF 页数）。"
            % (page_count, len(titles))
        )

    align = {"center": "center", "居中": "center", "居中对齐": "center",
             "right": "right", "右对齐": "right", "left": "left", "左对齐": "left"}.get(str(align), "left")
    cn_font, latin_font = get_font_pair(font)
    packet = io.BytesIO()
    can = canvas.Canvas(packet, pagesize=(595.2756, 841.8898))
    all_lines = []
    for i, src in enumerate(reader.pages):
        title = titles[i]
        if not title:
            lines = []
        elif wrap_length <= 0 or len(title) <= wrap_length:
            lines = [title]
        else:
            lines = [title[j:j + wrap_length] for j in range(0, len(title), wrap_length)]
        all_lines.append(lines)

        width = float(src.mediabox.width)
        height = float(src.mediabox.height)
        can.setPageSize((width, height))
        rotation = int(src.rotation or 0) % 360
        line_width = height if rotation in (90, 270) else width
        line_h = size * 1.2
        block_h = (len(lines) - 1) * line_h
        for n, line in enumerate(lines):
            tw = mixed_width(line, cn_font, latin_font, size)
            if align == "center":
                x = (line_width - tw) / 2.0
                if x < 0:
                    x = 0
            elif align == "right":
                x = line_width - left_margin - tw
                if x < 0:
                    x = 0
            else:
                x = left_margin
            # 多行标题整体向上排布：最后一行基线仍落在 bottom_margin，超长标题不会被裁到页外
            y = bottom_margin + block_h - n * line_h
            draw_text(can, x, y, line, cn_font, latin_font, size)
        can.showPage()
    can.save()
    packet.seek(0)
    overlay_reader = PdfReader(packet)

    writer = PdfWriter()
    for i, src in enumerate(reader.pages):
        page = writer.add_page(src)
        if all_lines[i]:
            _merge_overlay(page, overlay_reader.pages[i])
        mb = page.mediabox
        # 书签默认“承前缩放”：/XYZ（左上角，zoom=null → 保持当前缩放比例）
        fit = Fit.xyz(left=float(mb.left), top=float(mb.top), zoom=None)
        writer.add_outline_item(title=titles[i] if titles[i] else ("第 %d 页" % (i + 1)), page_number=i, fit=fit)

    _atomic_write(writer, out_path)
    return page_count

# ----------------------------------------------------------------------------
# 2. 书签转目录页
# ----------------------------------------------------------------------------
def _flatten_outline(reader):
    """把书签树摊平成 [(层级(1起), 标题, 原页码(0起))]，保持文档顺序。"""
    result = []

    def walk(items, level):
        for it in items:
            if isinstance(it, list):
                walk(it, level + 1)
            else:
                try:
                    pn = reader.get_destination_page_number(it)
                except Exception:
                    pn = None
                result.append((level, str(it.title or ""), pn))

    try:
        walk(reader.outline, 1)
    except Exception:
        pass
    return result


TOC_LEVEL_COUNT = 4  # 可按大纲级别分别设置的层级数；更深的层级沿用最后一级样式


def normalize_toc_level_styles(base_size=10.5, level_styles=None, levels=TOC_LEVEL_COUNT):
    """整理“按大纲级别”的目录样式配置，返回 {1..levels: {...}}。

    每一级可设置：
        size    字号 (pt)
        bold    是否加粗
        indent  相对左边距的缩进量 (pt)
        leading 行距 (pt)：多行换行时的基线间距，同时作为该级条目与下一条目之间的垂直步进
        dots    是否画“标题…………页码”的点线引导
    level_styles 省略时返回与原版一致的默认样式：各层同字号、逐级缩进 size*1.8、行距 size*1.9、点线开启。
    """
    try:
        base = float(base_size)
    except Exception:
        raise ValueError("字号必须是数字")
    if base <= 0:
        raise ValueError("字号必须大于 0")
    src_map = level_styles if isinstance(level_styles, dict) else {}
    out = {}
    for lv in range(1, levels + 1):
        src = src_map.get(lv, src_map.get(str(lv), {})) if src_map else {}
        if not isinstance(src, dict):
            src = {}
        try:
            sz = float(src.get("size", base))
            indent = float(src.get("indent", (lv - 1) * base * 1.8))
            leading = float(src.get("leading", sz * 1.9))
        except Exception:
            raise ValueError("第 %d 级的字号/缩进量/行距必须是数字" % lv)
        if sz <= 0:
            raise ValueError("第 %d 级字号必须大于 0" % lv)
        if indent < 0:
            raise ValueError("第 %d 级缩进量不能为负数" % lv)
        if leading <= 0:
            raise ValueError("第 %d 级行距必须大于 0" % lv)
        out[lv] = {
            "size": sz,
            "bold": bool(src.get("bold", False)),
            "indent": indent,
            "leading": leading,
            "dots": bool(src.get("dots", True)),
        }
    return out


def _toc_style_for_level(styles, level, base_size):
    """取某一级样式；超出配置的更深层级沿用最后一级，缩进按默认步进继续外推。"""
    if level in styles:
        return styles[level]
    max_lv = max(styles) if styles else 1
    last = dict(styles.get(max_lv, {"size": base_size, "bold": False,
                                    "indent": (max_lv - 1) * base_size * 1.8,
                                    "leading": base_size * 1.9, "dots": True}))
    last["indent"] = last["indent"] + (level - max_lv) * base_size * 1.8
    return last


def bookmarks_to_toc(pdf_path, out_path, heading="目  录", font="宋体", size=10.5,
                     link_style=True, link_color=(0.0, 0.0, 1.0), level_styles=None):
    """把现有书签生成目录页，插到 PDF 文首；每个条目都是可点击的超链接（/Link 注解 → 目标页）。

    link_style=True 时条目和页码显示为正蓝色（RGB 0,0,255，无下划线），False 时为普通黑色文字。
    level_styles 可按大纲级别覆盖样式（字号/加粗/缩进量/行距/点线引导），省略则全部使用默认样式。
    返回目录页数。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    entries = _flatten_outline(reader)
    if not entries:
        raise ValueError("这份 PDF 没有书签，无法生成目录（可先用“图谱加标题”生成书签）。")

    size = float(size)
    styles = normalize_toc_level_styles(size, level_styles)
    cn_font, latin_font = get_font_pair(font)
    pw, ph = _display_size(reader.pages[0])
    layout = dict(pw=pw, ph=ph, margin_x=72.0, margin_top=80.0, margin_bottom=72.0,
                  heading_size=size + 6)

    # 第一遍只排版（不写页码）得出目录页数 k；目录页码的数字宽度不影响换行，页数稳定
    k, _, _ = _render_toc(reader, entries, heading, cn_font, latin_font, size,
                          page_count_hint=None, link_style=link_style, link_color=link_color,
                          level_styles=styles, **layout)
    # 第二遍写入正确页码（= 原页码 + 1 + 目录页数）并记录可点击矩形
    k2, packet, items = _render_toc(reader, entries, heading, cn_font, latin_font, size,
                                    page_count_hint=k, link_style=link_style, link_color=link_color,
                                    level_styles=styles, **layout)
    assert k == k2
    packet.seek(0)
    toc_pages = list(PdfReader(packet).pages)

    writer = PdfWriter(clone_from=reader)
    for j, p in enumerate(toc_pages):
        writer.insert_page(p, j)

    for page_idx, rect, target in items:
        annot = Link(rect=rect, border=[0, 0, 0], target_page_index=target + k)
        annot[NameObject("/H")] = NameObject("/I")  # 鼠标悬停高亮，光标变手型
        # 超链接默认“承前缩放”：跳到目标页左上角，但保持点击前当前的缩放比例
        tgt_page = writer.pages[target + k]
        mb = tgt_page.mediabox
        annot[NameObject("/Dest")] = ArrayObject([
            tgt_page.indirect_reference, NameObject("/XYZ"),
            mb.left, mb.top, NullObject()])
        writer.add_annotation(page_number=page_idx, annotation=annot)

    _atomic_write(writer, out_path)
    return k


def _render_toc(reader, entries, heading, cn_font, latin_font, size, page_count_hint,
                pw, ph, margin_x, margin_top, margin_bottom, heading_size,
                link_style=True, link_color=(0.0, 0.0, 1.0), level_styles=None):
    """生成目录页。page_count_hint 为 None 时只排版不写页码（用于探测页数）。"""
    styles = level_styles or normalize_toc_level_styles(size)
    packet = io.BytesIO()
    can = canvas.Canvas(packet, pagesize=(pw, ph))
    can.setTitle(heading.replace(" ", ""))

    page_no = 0
    y = ph - margin_top
    draw_text(can, 0, y, heading, cn_font, latin_font, heading_size,
              align="center", width_limit=pw)
    y -= heading_size * 2.4

    items = []
    for idx, (level, title, target) in enumerate(entries):
        st = _toc_style_for_level(styles, level, size)
        next_st = _toc_style_for_level(styles, entries[idx + 1][0], size) if idx + 1 < len(entries) else st
        fsize = st["size"]
        bold = st["bold"]
        leading = st["leading"]
        x0 = margin_x + st["indent"]
        x1 = pw - margin_x
        num_text = ""
        if target is not None and target >= 0 and page_count_hint is not None:
            num_text = str(target + 1 + page_count_hint)
        num_w = mixed_width(num_text, cn_font, latin_font, fsize) if num_text else 0
        max_text_width = max(60.0, x1 - x0 - max(num_w, fsize * 2.5) - fsize * 1.2)
        lines = wrap_by_width(title, cn_font, fsize, max_text_width, latin_font=latin_font)
        need = len(lines) * leading
        if y - need < margin_bottom:
            can.showPage()
            page_no += 1
            y = ph - margin_top

        first_baseline = y
        linked = target is not None and target >= 0
        if linked and link_style:
            # 超链接外观：正蓝色（RGB 0,0,255）文字，不加下划线；描边色同步，保证加粗时也是蓝色
            can.setFillColorRGB(*link_color)
            can.setStrokeColorRGB(*link_color)
        for n, line in enumerate(lines):
            draw_text(can, x0, y - n * leading, line, cn_font, latin_font, fsize, bold=bold)
        last_baseline = y - (len(lines) - 1) * leading

        if linked:
            if num_text:
                draw_text(can, x1 - num_w, first_baseline, num_text, cn_font, latin_font, fsize, bold=bold)
                # 标题与页码之间画点线引导（目录样式：标题…………页码），可按层级关闭
                if st["dots"] and lines:
                    line_w = mixed_width(lines[0], cn_font, latin_font, fsize)
                    ls = x0 + line_w + fsize * 0.5
                    le = (x1 - num_w) - fsize * 0.45
                    step = pdfmetrics.stringWidth("…", latin_font, fsize)
                    if step > 0 and (le - ls) >= step * 2:
                        cnt = int((le - ls) / step)
                        can.setFont(latin_font, fsize)
                        can.drawString(ls, first_baseline, "…" * cnt)
            items.append((page_no, (x0 - 2, last_baseline - fsize * 0.3,
                                    x1 + 2, first_baseline + fsize * 0.95), target))
        if link_style:
            can.setFillColorRGB(0, 0, 0)
            can.setStrokeColorRGB(0, 0, 0)
        # 与下一条目之间的垂直步进取“下一条目所属级别”的行距，避免小字号深层级后接大字号一级时挤在一起
        y = last_baseline - next_st["leading"]

    can.save()
    return page_no + 1, packet, items


# ----------------------------------------------------------------------------
# 3. A4 / Letter 互转
# ----------------------------------------------------------------------------
def convert_page_size(pdf_path, out_path, target="A4"):
    """把每页等比缩放并居中到目标纸张（A4 或 Letter），保持原页面横竖方向。返回页数。

    直接在页面内容流上做变换（不再逐页新建空白页 merge），2000 页也可在数秒内完成，
    且不会复制字体导致文件变大。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    if target not in PAGE_SIZES:
        raise ValueError("不支持的目标纸张：%s" % target)
    tw, th = PAGE_SIZES[target]

    reader = PdfReader(pdf_path)
    writer = PdfWriter()
    for src in reader.pages:
        page = writer.add_page(src)
        # 把 /Rotate 落到内容里，之后统一按“显示方向”缩放
        try:
            page.transfer_rotation_to_content()
        except Exception:
            pass
        w = float(page.mediabox.width)
        h = float(page.mediabox.height)
        # 横版页面用横版目标纸
        if w > h:
            pw, ph = th, tw
        else:
            pw, ph = tw, th
        scale = min(pw / w, ph / h)
        tx = (pw - w * scale) / 2.0
        ty = (ph - h * scale) / 2.0
        page.add_transformation(Transformation().scale(scale).translate(tx, ty))
        box = RectangleObject((0, 0, pw, ph))
        page.mediabox = box
        try:
            page.cropbox = box
        except Exception:
            pass
        # add_transformation 同样会把内容流写成未压缩明文，逐页重新 Flate 压缩（v1.1 修复）
        page.compress_content_streams()

    _copy_outline(reader, writer)
    _atomic_write(writer, out_path)
    return len(reader.pages)

def _copy_outline(reader, writer):
    """把原 PDF 的书签树复制到新文档（页码索引不变时使用）。"""
    stack = {}
    for level, title, pn in _flatten_outline(reader):
        if pn is None or pn < 0 or pn >= len(reader.pages):
            continue
        parent = stack.get(level - 1) if level > 1 else None
        try:
            mb = writer.pages[pn].mediabox
            # 书签默认“承前缩放”：/XYZ（左上角，zoom=null → 保持当前缩放比例）
            fit = Fit.xyz(left=float(mb.left), top=float(mb.top), zoom=None)
            item = writer.add_outline_item(title or ("第 %d 页" % (pn + 1)), pn, parent=parent, fit=fit)
        except Exception:
            continue
        stack[level] = item
        for k in [k for k in stack if k > level]:
            del stack[k]


# ----------------------------------------------------------------------------
# 6. 书签管理
# ----------------------------------------------------------------------------
def _outline_items(writer):
    """遍历书签树，返回全部书签项字典（文档顺序）。"""
    root = writer._root_object.get(NameObject("/Outlines"))
    if root is None:
        return []
    root = root.get_object()
    items = []
    stack = []
    first = root.get(NameObject("/First"))
    if first is not None:
        stack.append(first)
    while stack:
        ref = stack.pop()
        item = ref.get_object()
        items.append(item)
        nxt = item.get(NameObject("/Next"))
        ch = item.get(NameObject("/First"))
        if nxt is not None:
            stack.append(nxt)
        if ch is not None:
            stack.append(ch)
    return items


def _outline_desc_count(item):
    n = 0
    ch = item.get(NameObject("/First"))
    while ch is not None:
        c = ch.get_object()
        n += 1 + _outline_desc_count(c)
        ch = c.get(NameObject("/Next"))
    return n


def set_bookmarks_expanded(pdf_path, out_path, expand=True, show_panel=True):
    """一键展开 / 折叠全部书签：修改每个书签节点的 /Count 正负号（正=展开，负=折叠）。
    返回书签总数。show_panel=True 时同时设置打开文档显示书签面板（/PageMode /UseOutlines）。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    writer = PdfWriter(clone_from=pdf_path)
    items = _outline_items(writer)
    if not items:
        raise ValueError("该 PDF 没有书签")
    for item in items:
        if item.get(NameObject("/First")) is None:
            continue
        n = _outline_desc_count(item)
        try:
            old = int(item.get(NameObject("/Count"), 0))
            if abs(old) > n:
                n = abs(old)
        except Exception:
            pass
        item[NameObject("/Count")] = NumberObject(n if expand else -n)
    if show_panel:
        writer._root_object[NameObject("/PageMode")] = NameObject("/UseOutlines")
    _atomic_write(writer, out_path)
    return len(items)


def _dest_inherit_zoom(arr, page_left, page_top):
    """把一条显式目标数组改为继承当前缩放（/XYZ，zoom=null），返回 (新数组, 是否改动)。"""
    arr = list(arr)
    page = arr[0]
    mode = str(arr[1]) if len(arr) > 1 else ""
    if mode == "/XYZ":
        left = arr[2] if len(arr) > 2 else page_left
        top = arr[3] if len(arr) > 3 else page_top
        old_zoom = arr[4] if len(arr) > 4 else NullObject()
        changed = not isinstance(old_zoom, NullObject) and old_zoom is not None
        return ArrayObject([page, NameObject("/XYZ"), left, top, NullObject()]), changed
    if mode in ("/FitH", "/FitBH"):
        top = arr[2] if len(arr) > 2 else NullObject()
        if isinstance(top, NullObject) or top is None:
            top = page_top
        return ArrayObject([page, NameObject("/XYZ"), page_left, top, NullObject()]), True
    if mode in ("/FitV", "/FitBV"):
        left = arr[2] if len(arr) > 2 else NullObject()
        if isinstance(left, NullObject) or left is None:
            left = page_left
        return ArrayObject([page, NameObject("/XYZ"), left, page_top, NullObject()]), True
    if mode == "/FitR":
        left = arr[2] if len(arr) > 2 else page_left
        top = arr[5] if len(arr) > 5 else page_top
        return ArrayObject([page, NameObject("/XYZ"), left, top, NullObject()]), True
    # /Fit、/FitB 等：跳到页面左上角并继承当前缩放
    return ArrayObject([page, NameObject("/XYZ"), page_left, page_top, NullObject()]), True


def _page_corner_of(writer, page_ref):
    try:
        pg = page_ref.get_object() if hasattr(page_ref, "get_object") else page_ref
        mb = pg.get("/MediaBox")
        box = mb.get_object() if hasattr(mb, "get_object") else mb
        return box[0], box[3]
    except Exception:
        return NullObject(), NullObject()


def bookmarks_inherit_zoom(pdf_path, out_path, show_panel=False):
    """一键“承前缩放”：把所有书签的跳转目标改为继承当前缩放（/XYZ 的 zoom 参数设为 null），
    保留原目标页和上下位置；/Fit 等会把目标页顶部作为位置。返回书签总数。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    writer = PdfWriter(clone_from=pdf_path)
    items = _outline_items(writer)
    if not items:
        raise ValueError("该 PDF 没有书签")
    named = {}
    try:
        named = getattr(reader, "named_destinations", {}) or {}
    except Exception:
        named = {}

    for item in items:
        holder = None
        key = None
        target = item.get(NameObject("/Dest"))
        if target is not None:
            holder, key = item, NameObject("/Dest")
            target = target.get_object() if hasattr(target, "get_object") else target
        else:
            act = item.get(NameObject("/A"))
            if act is not None:
                act = act.get_object()
                if isinstance(act, DictionaryObject) and str(act.get(NameObject("/S"), "")) == "/GoTo":
                    d = act.get(NameObject("/D"))
                    if d is not None:
                        holder, key = act, NameObject("/D")
                        target = d.get_object() if hasattr(d, "get_object") else d
        if holder is None or target is None:
            continue

        # 1) 显式目标数组
        if isinstance(target, ArrayObject) and len(target) >= 2:
            page_ref = target[0]
            left, top = _page_corner_of(writer, page_ref)
            new_arr, _ = _dest_inherit_zoom(target, left, top)
            holder[key] = new_arr
            continue

        # 2) 命名目标（字符串/名称）：解析成显式目标数组后同样改为继承缩放
        if isinstance(target, (str, NameObject)):
            raw = str(target)
            d = named.get(raw) or named.get(raw.lstrip("/"))
            if d is None:
                continue
            try:
                pn = reader.get_destination_page_number(d)
                page_ref = writer.pages[pn].indirect_reference
                if page_ref is None:
                    page_ref = writer.pages[pn]
            except Exception:
                continue
            mb = writer.pages[pn].mediabox
            top = d.top if getattr(d, "top", None) is not None else mb.top
            left = d.left if getattr(d, "left", None) is not None else mb.left
            holder[key] = ArrayObject([page_ref, NameObject("/XYZ"), left, top, NullObject()])

    if show_panel:
        writer._root_object[NameObject("/PageMode")] = NameObject("/UseOutlines")
    _atomic_write(writer, out_path)
    return len(items)


# ----------------------------------------------------------------------------
# 4. 连续页码
# ----------------------------------------------------------------------------
def add_page_numbers(pdf_path, out_path, fmt="第 {n} 页 共 {total} 页", start=1,
                     font="宋体", size=9.0, position="bottom-center", margin=24.0,
                     skip_first=False):
    """给每页加页码。position: bottom/top + -center/-right/-left。返回写入页码的页数。

    所有页码先画进同一个 reportlab 叠加层文档（字体只嵌入一份），再逐页合并，
    避免上千页时每页重复嵌入字体导致文件暴涨。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    total = start + len(reader.pages) - 1
    cn_font, latin_font = get_font_pair(font)

    packet = io.BytesIO()
    can = canvas.Canvas(packet, pagesize=(595.2756, 841.8898))
    todo = []
    written = 0
    for i, src in enumerate(reader.pages):
        if skip_first and i == 0:
            todo.append(False)
            can.setPageSize((float(src.mediabox.width), float(src.mediabox.height)))
            can.showPage()
            continue
        try:
            text = fmt.format(n=start + i, total=total)
        except Exception:
            raise ValueError("页码格式无效：%r（可用占位符：{n} 当前页，{total} 总页数）" % fmt)
        w = float(src.mediabox.width)
        h = float(src.mediabox.height)
        rot = int(src.rotation or 0) % 360
        disp_w, disp_h = (h, w) if rot in (90, 270) else (w, h)
        tw = mixed_width(text, cn_font, latin_font, size)
        if position.endswith("right"):
            x = disp_w - margin - tw
        elif position.endswith("left"):
            x = margin
        else:
            x = (disp_w - tw) / 2.0
        y = (disp_h - margin - size) if position.startswith("top") else margin

        can.setPageSize((w, h))
        draw_text(can, x, y, text, cn_font, latin_font, size)
        can.showPage()
        todo.append(True)
        written += 1
    can.save()
    packet.seek(0)
    overlay_reader = PdfReader(packet)

    writer = PdfWriter()
    for i, src in enumerate(reader.pages):
        page = writer.add_page(src)
        if todo[i]:
            _merge_overlay(page, overlay_reader.pages[i])
    _copy_outline(reader, writer)
    _atomic_write(writer, out_path)
    return written

# ----------------------------------------------------------------------------
def _atomic_write(writer, out_path):
    folder = os.path.dirname(os.path.abspath(out_path))
    if folder and not os.path.isdir(folder):
        os.makedirs(folder, exist_ok=True)
    tmp = out_path + ".tmp"
    with open(tmp, "wb") as f:
        writer.write(f)
    os.replace(tmp, out_path)


# ----------------------------------------------------------------------------
# 7. 链接管理 & 书签/链接审计
# ----------------------------------------------------------------------------
_VALID_DEST_MODES = ("/XYZ", "/Fit", "/FitH", "/FitBH", "/FitV", "/FitBV", "/FitR")


def _page_ref_maps(doc):
    """返回 (按 indirect 引用定位的页索引表, 按页面对象 id 定位的页索引表)。"""
    ref_map = {}
    id_map = {}
    for idx, page in enumerate(doc.pages):
        ref = getattr(page, "indirect_reference", None)
        if ref is not None:
            try:
                ref_map[(ref.idnum, ref.generation)] = idx
            except Exception:
                pass
        id_map[id(page)] = idx
        try:
            obj = page.get_object() if hasattr(page, "get_object") else page
            id_map[id(obj)] = idx
        except Exception:
            pass
    return ref_map, id_map


def _named_dest_lookup(named, raw):
    key = str(raw)
    for cand in (key, key.lstrip("/"), "/" + key.lstrip("/")):
        if cand in named:
            return named[cand]
    return None


def _dest_status(reader, ref_map, id_map, named, target):
    """检查一条跳转目标是否有效。返回 (是否有效, 分类 internal/invalid, 原因, 目标页索引)。"""
    n_pages = len(reader.pages)
    try:
        raw = target.get_object() if hasattr(target, "get_object") else target
    except Exception:
        return False, "invalid", "目标对象损坏", None

    if isinstance(raw, ArrayObject):
        if len(raw) == 0:
            return False, "invalid", "目标数组为空", None
        first = raw[0]
        pn = None
        try:
            if isinstance(first, IndirectObject):
                pn = ref_map.get((first.idnum, first.generation))
                if pn is None:
                    pn = id_map.get(id(first.get_object()))
            elif isinstance(first, int):
                pn = first
            else:
                obj = first.get_object() if hasattr(first, "get_object") else first
                pn = id_map.get(id(obj))
        except Exception:
            pn = None
        if pn is None or pn < 0 or pn >= n_pages:
            return False, "invalid", "目标页不存在或已超出文档页数", None
        mode = str(raw[1]) if len(raw) > 1 else ""
        if mode and mode not in _VALID_DEST_MODES:
            return False, "invalid", "跳转参数类型无效（%s）" % mode, pn
        return True, "internal", "", pn

    if isinstance(raw, (str, NameObject)):
        d = _named_dest_lookup(named, raw)
        if d is None:
            return False, "invalid", "命名目标不存在：%s" % str(raw), None
        try:
            pn = reader.get_destination_page_number(d)
        except Exception:
            pn = None
        if pn is None or pn < 0 or pn >= n_pages:
            return False, "invalid", "命名目标指向的页面不存在", None
        return True, "internal", "", pn

    if isinstance(raw, DictionaryObject):
        if "/D" in raw:
            return _dest_status(reader, ref_map, id_map, named, raw.get("/D"))
        return False, "invalid", "目标字典缺少 /D", None

    # pypdf Destination 对象
    if hasattr(raw, "page") or hasattr(raw, "top"):
        try:
            pn = reader.get_destination_page_number(raw)
        except Exception:
            pn = None
        if pn is None or pn < 0 or pn >= n_pages:
            return False, "invalid", "目标页不存在或已超出文档页数", None
        return True, "internal", "", pn

    return False, "invalid", "无法识别的跳转目标", None


def _link_status(reader, ref_map, id_map, named, annot):
    """检查一条 /Link 注解。返回 (是否有效, 分类 internal/external/other/invalid, 原因, 目标页索引)。"""
    dest = annot.get("/Dest")
    if dest is not None:
        return _dest_status(reader, ref_map, id_map, named, dest)

    act = annot.get("/A")
    if act is None:
        return False, "invalid", "缺少跳转目标（/Dest 或 /A）", None
    try:
        act = act.get_object()
    except Exception:
        return False, "invalid", "动作对象损坏", None
    if not isinstance(act, DictionaryObject):
        return False, "invalid", "动作对象不是字典", None
    s = str(act.get("/S", ""))
    if s == "/GoTo":
        d = act.get("/D")
        if d is None:
            return False, "invalid", "GoTo 动作缺少目标 /D", None
        return _dest_status(reader, ref_map, id_map, named, d)
    if s == "/URI":
        uri = act.get("/URI")
        txt = str(uri).strip() if uri is not None else ""
        if not txt:
            return False, "invalid", "外部链接地址为空", None
        return True, "external", "", None
    if s in ("/GoToR", "/GoToE"):
        d = act.get("/D")
        if d is None:
            return False, "invalid", "%s 动作缺少目标 /D" % s.lstrip("/"), None
        return True, "external", "", None
    if s == "/Launch":
        f = act.get("/F")
        if f is None or not str(f).strip():
            return False, "invalid", "Launch 动作缺少文件路径", None
        return True, "external", "", None
    if s == "/Named":
        n = act.get("/N")
        if n is None or not str(n).strip():
            return False, "invalid", "Named 动作缺少名称", None
        return True, "other", "", None
    if not s:
        return False, "invalid", "动作类型 /S 缺失", None
    return False, "invalid", "不支持或无效的动作类型：%s" % s, None


def _strict_get_annots(page):
    annots = page.get("/Annots")
    if annots is None:
        return []
    annots = annots.get_object() if hasattr(annots, "get_object") else annots
    return list(annots)


def _annot_rect_list(annot):
    try:
        r = annot.get("/Rect")
        r = r.get_object() if hasattr(r, "get_object") else r
        return [round(float(r[0]), 1), round(float(r[1]), 1), round(float(r[2]), 1), round(float(r[3]), 1)]
    except Exception:
        return []


def audit_bookmarks_links(pdf_path, report_path=None):
    """审计书签和链接是否有效；返回统计字典，report_path 不为空时同时写出文本报告。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    ref_map, id_map = _page_ref_maps(reader)
    try:
        named = getattr(reader, "named_destinations", {}) or {}
    except Exception:
        named = {}
    n_pages = len(reader.pages)

    # 书签
    bm_entries = _flatten_outline(reader)
    bm_invalid = []
    for i, (level, title, pn) in enumerate(bm_entries, 1):
        if pn is None or pn < 0 or pn >= n_pages:
            bm_invalid.append({"index": i, "level": level, "title": title,
                               "reason": "书签目标页不存在或已超出文档页数"})
    bm_total = len(bm_entries)

    # 链接
    link_total = 0
    internal = 0
    external = 0
    other = 0
    link_invalid = []
    for pn, page in enumerate(reader.pages):
        annots = _strict_get_annots(page)
        link_idx = 0
        for ref in annots:
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(annot, DictionaryObject):
                continue
            if str(annot.get("/Subtype", "")) != "/Link":
                continue
            link_idx += 1
            link_total += 1
            ok, kind, reason, target_pn = _link_status(reader, ref_map, id_map, named, annot)
            if ok:
                if kind == "internal":
                    internal += 1
                elif kind == "external":
                    external += 1
                else:
                    other += 1
            else:
                link_invalid.append({"page": pn + 1, "link_index": link_idx,
                                     "rect": _annot_rect_list(annot), "reason": reason})

    result = {
        "pdf": pdf_path,
        "pages": n_pages,
        "bookmarks": {"total": bm_total, "valid": bm_total - len(bm_invalid),
                      "invalid_count": len(bm_invalid), "invalid": bm_invalid},
        "links": {"total": link_total, "valid": link_total - len(link_invalid),
                  "internal": internal, "external": external, "other": other,
                  "invalid_count": len(link_invalid), "invalid": link_invalid},
        "ok": (len(bm_invalid) == 0 and len(link_invalid) == 0),
    }
    report = _format_audit_report(result)
    result["report_text"] = report
    if report_path:
        folder = os.path.dirname(os.path.abspath(report_path))
        if folder and not os.path.isdir(folder):
            os.makedirs(folder, exist_ok=True)
        with open(report_path, "w", encoding="utf-8-sig", newline="\n") as f:
            f.write(report)
        result["report_path"] = report_path
    return result


def _format_audit_report(r):
    lines = []
    lines.append("图谱添加小工具 · 书签 & 链接审计报告")
    lines.append("=" * 52)
    lines.append("文件：%s" % r["pdf"])
    lines.append("总页数：%d" % r["pages"])
    lines.append("")
    bm = r["bookmarks"]
    lines.append("一、书签审计")
    lines.append("  书签总数：%d    有效：%d    无效：%d" % (bm["total"], bm["valid"], bm["invalid_count"]))
    if bm["invalid"]:
        lines.append("  无效书签明细：")
        for it in bm["invalid"]:
            lines.append("    - 第 %d 条（层级 %d）：%s ｜ 原因：%s"
                         % (it["index"], it["level"], it["title"] or "（无标题）", it["reason"]))
    else:
        lines.append("  ✔ 所有书签目标页均有效。")
    lines.append("")
    lk = r["links"]
    lines.append("二、链接审计")
    lines.append("  链接总数（Link 注解）：%d" % lk["total"])
    lines.append("  有效：%d（内部跳转 %d，外部链接 %d，其它有效动作 %d）    无效：%d"
                 % (lk["valid"], lk["internal"], lk["external"], lk["other"], lk["invalid_count"]))
    if lk["invalid"]:
        lines.append("  无效链接明细：")
        for it in lk["invalid"]:
            lines.append("    - 第 %d 页 第 %d 个链接（区域 %s）：%s"
                         % (it["page"], it["link_index"], it["rect"], it["reason"]))
    else:
        lines.append("  ✔ 所有链接均有效。")
    lines.append("")
    lines.append("三、审计结论")
    if r["ok"]:
        lines.append("  ✔ 通过：未发现无效书签或无效链接。")
    else:
        lines.append("  ✘ 发现问题：无效书签 %d 条，无效链接 %d 条（可用“一键删除无效链接”清理链接）。"
                     % (bm["invalid_count"], lk["invalid_count"]))
    return "\n".join(lines) + "\n"


def _reader_link_statuses(reader):
    """在 reader 侧逐页逐条判定 /Link 注解状态，键为 (页索引, 该页第几个链接(1起))。"""
    r_ref_map, r_id_map = _page_ref_maps(reader)
    try:
        named = getattr(reader, "named_destinations", {}) or {}
    except Exception:
        named = {}
    statuses = {}
    for pn, page in enumerate(reader.pages):
        link_idx = 0
        for ref in _strict_get_annots(page):
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(annot, DictionaryObject) or str(annot.get("/Subtype", "")) != "/Link":
                continue
            link_idx += 1
            statuses[(pn, link_idx)] = _link_status(reader, r_ref_map, r_id_map, named, annot)
    return statuses, named


def links_inherit_zoom(pdf_path, out_path):
    """一键设置链接“承前缩放”：有效内部链接改为 /XYZ zoom=null，保留原目标页和位置。

    不修改链接颜色；外部链接和无效链接保持原样。返回统计字典：
    total / internal / zoom_changed / unresolved。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    statuses, named = _reader_link_statuses(reader)
    writer = PdfWriter(clone_from=pdf_path)
    total = 0
    internal = 0
    zoom_changed = 0
    unresolved = 0

    for pn, page in enumerate(writer.pages):
        link_idx = 0
        for ref in _strict_get_annots(page):
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(annot, DictionaryObject) or str(annot.get("/Subtype", "")) != "/Link":
                continue
            link_idx += 1
            total += 1
            ok, kind, reason, target_pn = statuses.get((pn, link_idx), (False, "invalid", "未找到", None))
            if not ok or kind != "internal":
                unresolved += 1
                continue

            target_page = writer.pages[target_pn]
            pref = target_page.indirect_reference
            if pref is None:
                pref = writer._add_object(target_page)
            mb = target_page.mediabox
            page_left, page_top = mb.left, mb.top

            holder = None
            key = None
            raw = None
            if "/Dest" in annot:
                holder, key = annot, NameObject("/Dest")
                raw = annot.get("/Dest")
            elif "/A" in annot:
                act = annot.get("/A")
                try:
                    act = act.get_object() if hasattr(act, "get_object") else act
                except Exception:
                    act = None
                if isinstance(act, DictionaryObject) and str(act.get("/S", "")) == "/GoTo" and "/D" in act:
                    holder, key = act, NameObject("/D")
                    raw = act.get("/D")
            if holder is None or raw is None:
                unresolved += 1
                continue
            try:
                raw = raw.get_object() if hasattr(raw, "get_object") else raw
            except Exception:
                raw = None
            while isinstance(raw, DictionaryObject) and "/D" in raw:
                raw = raw.get("/D")
                raw = raw.get_object() if hasattr(raw, "get_object") else raw

            if isinstance(raw, ArrayObject) and len(raw) >= 2:
                arr = list(raw)
                arr[0] = pref
                new_arr, changed = _dest_inherit_zoom(arr, page_left, page_top)
                holder[key] = new_arr
                internal += 1
                if changed:
                    zoom_changed += 1
                continue

            if isinstance(raw, (str, NameObject)):
                d = _named_dest_lookup(named, raw)
                left = getattr(d, "left", None) if d is not None else None
                top = getattr(d, "top", None) if d is not None else None
                if left is None:
                    left = page_left
                if top is None:
                    top = page_top
                if not hasattr(left, "write_to_stream"):
                    left = FloatObject(float(left))
                if not hasattr(top, "write_to_stream"):
                    top = FloatObject(float(top))
                holder[key] = ArrayObject([pref, NameObject("/XYZ"), left, top, NullObject()])
                internal += 1
                zoom = getattr(d, "zoom", None) if d is not None else None
                if zoom is not None and not isinstance(zoom, NullObject):
                    zoom_changed += 1
                continue

            holder[key] = ArrayObject([pref, NameObject("/XYZ"), page_left, page_top, NullObject()])
            internal += 1
            zoom_changed += 1

    _atomic_write(writer, out_path)
    return {"total": total, "internal": internal,
            "zoom_changed": zoom_changed, "unresolved": unresolved}


def links_set_color(pdf_path, out_path, color=(0, 0, 255)):
    """按 RGB（0～255 整数）设置有效链接的颜色（写入 /C），不修改跳转目标/缩放。

    返回统计字典：total / colored / unresolved / color。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    try:
        rgb = tuple(int(v) for v in color)
    except Exception:
        raise ValueError("颜色必须是 3 个 0～255 的整数：R, G, B")
    if len(rgb) != 3 or any(v < 0 or v > 255 for v in rgb):
        raise ValueError("RGB 每个值必须在 0～255 之间")

    reader = PdfReader(pdf_path)
    statuses, _named = _reader_link_statuses(reader)
    writer = PdfWriter(clone_from=pdf_path)
    total = 0
    colored = 0
    unresolved = 0
    c_arr = ArrayObject([FloatObject(rgb[0] / 255.0), FloatObject(rgb[1] / 255.0), FloatObject(rgb[2] / 255.0)])

    for pn, page in enumerate(writer.pages):
        link_idx = 0
        for ref in _strict_get_annots(page):
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(annot, DictionaryObject) or str(annot.get("/Subtype", "")) != "/Link":
                continue
            link_idx += 1
            total += 1
            ok = statuses.get((pn, link_idx), (False, "invalid", "未找到", None))[0]
            if not ok:
                unresolved += 1
                continue
            annot[NameObject("/C")] = ArrayObject(list(c_arr))
            colored += 1

    _atomic_write(writer, out_path)
    return {"total": total, "colored": colored, "unresolved": unresolved, "color": rgb}


def links_inherit_zoom_blue(pdf_path, out_path, color=(0, 0, 255)):
    """兼容旧版：同时完成“承前缩放”和链接颜色设置（默认正蓝 RGB(0,0,255)）。"""
    fd, tmp = tempfile.mkstemp(suffix=".pdf")
    os.close(fd)
    try:
        zres = links_inherit_zoom(pdf_path, tmp)
        cres = links_set_color(tmp, out_path, color=color)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    return {"total": zres["total"], "colored": cres["colored"], "internal": zres["internal"],
            "zoom_changed": zres["zoom_changed"], "unresolved": cres["unresolved"]}


def remove_invalid_links(pdf_path, out_path):
    """一键删除无效链接（/Link 注解）：目标页不存在、命名目标失效、缺少跳转目标或动作无效。

    有效链接（内部跳转、外部 URI、Launch/Named 等）保持原样。返回统计字典。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    ref_map, id_map = _page_ref_maps(reader)
    try:
        named = getattr(reader, "named_destinations", {}) or {}
    except Exception:
        named = {}

    total = 0
    keep_masks = []
    removed_items = []
    for pn, page in enumerate(reader.pages):
        annots = _strict_get_annots(page)
        if not annots:
            keep_masks.append(None)
            continue
        keep = []
        link_idx = 0
        for ref in annots:
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                keep.append(True)
                continue
            if not isinstance(annot, DictionaryObject) or str(annot.get("/Subtype", "")) != "/Link":
                keep.append(True)
                continue
            link_idx += 1
            total += 1
            ok, kind, reason, target_pn = _link_status(reader, ref_map, id_map, named, annot)
            keep.append(ok)
            if not ok:
                removed_items.append({"page": pn + 1, "link_index": link_idx,
                                      "rect": _annot_rect_list(annot), "reason": reason})
        keep_masks.append(keep if any(not x for x in keep) else None)

    writer = PdfWriter(clone_from=pdf_path)
    for pn, keep in enumerate(keep_masks):
        if keep is None:
            continue
        annots = _strict_get_annots(writer.pages[pn])
        new_arr = ArrayObject([ref for ref, k in zip(annots, keep) if k])
        writer.pages[pn][NameObject("/Annots")] = new_arr

    _atomic_write(writer, out_path)
    removed = len(removed_items)
    return {"total": total, "removed": removed, "kept": total - removed,
            "removed_items": removed_items}
