# -*- coding: utf-8 -*-
"""图谱添加小工具 —— 核心功能（不依赖界面，可单独调用/测试）。

包含：
    1. add_titles            批量给每页底部加图谱标题 + 书签（左对齐/居中）
    2. bookmarks_to_toc      根据书签在文首生成带链接的目录页
    3. convert_page_size     A4 与 Letter 互转（内容等比缩放、保持方向）
    4. add_page_numbers      添加连续页码（可设置起始页和格式）
"""

import io
import json
import os
import re
import shutil
import subprocess
import tempfile

# ----------------------------------------------------------------------------
# 重库延迟加载（启动提速）
#   openpyxl / reportlab 只在真正读 Excel、生成 PDF 时才用得到，没必要在双击
#   exe 的第一秒就把它们的 import 链（含字体、图形模块）跑一遍。
#   下面的 import 语句都写在函数体里：运行时按需执行，PyInstaller 做静态分析时
#   照样能把它们打进 exe，所以延迟加载只省启动时间，不影响功能与打包结果。
# ----------------------------------------------------------------------------
class _LazyModule(object):
    """模块代理：第一次访问属性时才真正 import 目标模块。"""

    __slots__ = ("_loader", "_mod")

    def __init__(self, loader):
        self._loader = loader
        self._mod = None

    def _target(self):
        mod = self._mod
        if mod is None:
            mod = self._loader()
            self._mod = mod
        return mod

    def __getattr__(self, item):
        return getattr(self._target(), item)


def _load_openpyxl():
    import openpyxl
    return openpyxl


def _load_pdfmetrics():
    from reportlab.pdfbase import pdfmetrics
    return pdfmetrics


def _load_canvas():
    from reportlab.pdfgen import canvas
    return canvas


openpyxl = _LazyModule(_load_openpyxl)
pdfmetrics = _LazyModule(_load_pdfmetrics)
canvas = _LazyModule(_load_canvas)


def UnicodeCIDFont(*args, **kwargs):
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont as _cls
    return _cls(*args, **kwargs)


def TTFont(*args, **kwargs):
    from reportlab.pdfbase.ttfonts import TTFont as _cls
    return _cls(*args, **kwargs)

from pypdf import PageObject, PdfReader, PdfWriter, Transformation
from pypdf.annotations import Link
from pypdf.generic import (ArrayObject, BooleanObject, DictionaryObject, Fit, FloatObject, IndirectObject, NameObject, NullObject, NumberObject, RectangleObject)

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
    _carry_view_props(reader, writer)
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
TOC_DOT_STYLES = ["点线", "虚线", "实线", "无"]          # 标题与页码之间的引导线
TOC_ALIGNS = ["左对齐", "居中", "右对齐"]                 # 目录标题 / 各级条目在版心内的横向对齐
TOC_ALIGN_MAP = {"左对齐": "left", "居中": "center", "右对齐": "right",
                 "left": "left", "center": "center", "right": "right"}
TOC_PAGE_SIZES = {"自动": None, "A4": (595.28, 841.89), "Letter": (612.0, 792.0),
                  "A3": (841.89, 1190.55), "B5": (498.9, 708.66)}
TOC_ORIENTATIONS = ["纵向", "横向"]
TOC_UNITS = {"pt": 1.0, "英寸": 72.0, "毫米": 72.0 / 25.4, "厘米": 72.0 / 2.54}
TOC_LEADING_FACTORS = ["1.2 倍（紧凑）", "1.5 倍", "1.9 倍（默认）", "2.4 倍（宽松）"]
TOC_LEADING_DEFAULT = "1.9 倍（默认）"


def toc_unit_to_pt(value, unit="pt"):
    """把“英寸/毫米/厘米/pt”输入换算成 pt。"""
    u = TOC_UNITS.get((unit or "pt").strip(), 1.0)
    return float(value) * u


def toc_pt_to_unit(value_pt, unit="pt"):
    """把 pt 换算回所选单位（界面回填用，保留 3 位小数）。"""
    u = TOC_UNITS.get((unit or "pt").strip(), 1.0)
    return round(float(value_pt) / u, 3)

# 缩放下拉：书签 / 链接 / 目录条目 / 打开视图 共用这 6 项
ZOOM_MODES = ["承前缩放", "适合页面", "适合宽度", "适合可见", "实际大小", "百分比"]
ZOOM_DEFAULT = ZOOM_MODES[0]
ZOOM_PERCENT_RANGE = (1.0, 6400.0)


def _num_or_null(v):
    """把 left/top 之类的位置值写成数字或 null。"""
    if v is None or isinstance(v, NullObject):
        return NullObject()
    try:
        return FloatObject(float(v))
    except Exception:
        return NullObject()


def zoom_dest(page_ref, mode=ZOOM_DEFAULT, percent=100.0, left=None, top=None):
    """按“缩放下拉”生成 PDF 目标数组（destination）。

    承前缩放 /XYZ left top null；适合页面 /Fit；适合宽度 /FitH top；
    适合可见 /FitBH top；实际大小 /XYZ left top 1；百分比 /XYZ left top p/100。
    left/top 传 None 表示写 null，交给阅读器自行定位。
    """
    mode = mode or ZOOM_DEFAULT
    if mode not in ZOOM_MODES:
        raise ValueError("不支持的缩放方式：%s（可选：%s）" % (mode, "、".join(ZOOM_MODES)))
    if mode == "适合页面":
        return ArrayObject([page_ref, NameObject("/Fit")])
    if mode == "适合宽度":
        return ArrayObject([page_ref, NameObject("/FitH"), _num_or_null(top)])
    if mode == "适合可见":
        return ArrayObject([page_ref, NameObject("/FitBH"), _num_or_null(top)])
    if mode == "实际大小":
        return ArrayObject([page_ref, NameObject("/XYZ"), _num_or_null(left),
                            _num_or_null(top), FloatObject(1.0)])
    if mode == "百分比":
        try:
            p = float(percent)
        except (TypeError, ValueError):
            raise ValueError("缩放百分比必须是数字")
        lo, hi = ZOOM_PERCENT_RANGE
        if not (lo <= p <= hi):
            raise ValueError("缩放百分比应在 %g～%g 之间" % (lo, hi))
        return ArrayObject([page_ref, NameObject("/XYZ"), _num_or_null(left),
                            _num_or_null(top), FloatObject(p / 100.0)])
    return ArrayObject([page_ref, NameObject("/XYZ"), _num_or_null(left),
                        _num_or_null(top), NullObject()])


def _dest_key(arr):
    """目标数组的可比较文本（用于判断是否真的改动过）。"""
    return " ".join(str(x) for x in list(arr)[1:])


def _dest_with_zoom(arr, page_left, page_top, mode=ZOOM_DEFAULT, percent=100.0):
    """把一条已有目标数组改成指定缩放方式，保留原目标页与位置；返回 (新数组, 是否改动)。"""
    arr = list(arr)
    page = arr[0]
    old = str(arr[1]) if len(arr) > 1 else ""
    left, top = page_left, page_top
    if old == "/XYZ":
        if len(arr) > 2 and not isinstance(arr[2], NullObject) and arr[2] is not None:
            left = arr[2]
        if len(arr) > 3 and not isinstance(arr[3], NullObject) and arr[3] is not None:
            top = arr[3]
    elif old in ("/FitH", "/FitBH"):
        if len(arr) > 2 and not isinstance(arr[2], NullObject) and arr[2] is not None:
            top = arr[2]
    elif old in ("/FitV", "/FitBV"):
        if len(arr) > 2 and not isinstance(arr[2], NullObject) and arr[2] is not None:
            left = arr[2]
    elif old == "/FitR":
        if len(arr) > 2 and not isinstance(arr[2], NullObject) and arr[2] is not None:
            left = arr[2]
        if len(arr) > 5 and not isinstance(arr[5], NullObject) and arr[5] is not None:
            top = arr[5]
    new_arr = zoom_dest(page, mode, percent, left, top)
    return new_arr, _dest_key(new_arr) != _dest_key(arr)



def normalize_toc_level_styles(base_size=10.5, level_styles=None, levels=TOC_LEVEL_COUNT):
    """整理“按大纲级别”的目录样式配置，返回 {1..levels: {...}}。

    每一级可设置：
        size    字号 (pt)
        bold    是否加粗
        indent  相对左边距的缩进量 (pt)
        leading 行距 (pt)：多行换行时的基线间距，同时作为该条目与下一条目之间的垂直步进
        dots    是否画“标题…………页码”的引导线
        font    该级字体（None = 用“目录样式”里的全局字体）
        color    (r, g, b) 0～1；None = 黑字（开启超链接样式且有效链接时用链接蓝）
        align    "left" / "center" / "right"：条目文字在版心（扣掉页码）内的横向对齐
        enabled 该级是否进入目录（False 时整级条目被跳过）
    """
    try:
        base = float(base_size)
    except Exception:
        raise ValueError("字号必须是数字")
    if base <= 0:
        raise ValueError("字号必须大于 0")
    src_map = level_styles if isinstance(level_styles, dict) else {}
    legal_fonts = (MIXED_CN_LATIN, PURE_SONG, PURE_TIMES)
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
        font = src.get("font") or None
        if font is not None and font not in legal_fonts:
            raise ValueError("第 %d 级的字体不受支持：%s" % (lv, font))
        color = src.get("color")
        if color is not None:
            try:
                color = tuple(min(1.0, max(0.0, float(c))) for c in color)
            except Exception:
                raise ValueError("第 %d 级的颜色必须是 3 个 0～1 之间的数" % lv)
            if len(color) != 3:
                raise ValueError("第 %d 级的颜色必须是 3 个 0～1 之间的数" % lv)
        align = src.get("align", "left")
        align = TOC_ALIGN_MAP.get(str(align or "left").strip())
        if align is None:
            raise ValueError("第 %d 级的对齐方式不受支持：%s（可选：%s）"
                             % (lv, src.get("align"), "、".join(TOC_ALIGNS)))
        out[lv] = {
            "size": sz,
            "bold": bool(src.get("bold", False)),
            "indent": indent,
            "leading": leading,
            "dots": bool(src.get("dots", True)),
            "font": font,
            "color": color,
            "align": align,
            "enabled": bool(src.get("enabled", True)),
        }
    return out


def _toc_style_for_level(styles, level, base_size):
    """取某一级样式；超出配置的更深层级沿用最后一级，缩进按默认步进继续外推。"""
    if level in styles:
        return styles[level]
    max_lv = max(styles) if styles else 1
    last = dict(styles.get(max_lv, {"size": base_size, "bold": False,
                                    "indent": (max_lv - 1) * base_size * 1.8,
                                    "leading": base_size * 1.9, "dots": True,
                                    "font": None, "color": None, "align": "left",
                                    "enabled": True}))
    last["indent"] = last["indent"] + (level - max_lv) * base_size * 1.8
    return last


def _toc_effective_entries(entries, styles, base_size):
    """按各级“启用”开关过滤条目；禁用级别整级跳过（子级不受牵连，层级缩进仍按原级别）。"""
    return [e for e in entries
            if _toc_style_for_level(styles, e[0], base_size).get("enabled", True)]


def _draw_toc_leader(can, ls, le, baseline, fsize, style, latin_font):
    """画“标题 …… 页码”之间的引导线：点线 / 虚线 / 实线 / 无。"""
    if style == "无" or le - ls <= 2:
        return
    if style == "点线":
        step = pdfmetrics.stringWidth("…", latin_font, fsize)
        if step > 0 and (le - ls) >= step * 2:
            cnt = int((le - ls) / step)
            can.setFont(latin_font, fsize)
            can.drawString(ls, baseline, "…" * cnt)
        return
    y = baseline + fsize * 0.28
    can.saveState()
    can.setLineWidth(0.6)
    if style == "虚线":
        can.setDash([2, 2], 0)
    else:
        can.setDash([], 0)
    can.line(ls, y, le, y)
    can.restoreState()


def bookmarks_to_toc(pdf_path, out_path, heading="目  录", font="宋体", size=10.5,
                     link_style=True, link_color=(0.0, 0.0, 1.0), level_styles=None,
                     zoom_mode=ZOOM_DEFAULT, percent=100.0,
                     page_size="自动", orientation="纵向",
                     margin_left=72.0, margin_right=72.0, margin_top=80.0, margin_bottom=72.0,
                     dot_style="点线", count_toc_pages=True, insert_at=1, separate=False,
                     heading_align="center"):
    """把现有书签生成目录页。默认插到 PDF 文首，每个条目是可点击的超链接（/Link → 目标页）。

    page_size     "自动"（跟随正文首页）或 A4 / Letter / A3 / B5
    orientation   "纵向" / "横向"
    margin_*      四边边距（pt）
    dot_style     "点线" / "虚线" / "实线" / "无"
    heading_align 目录标题的对齐："左对齐" / "居中" / "右对齐"（或 left/center/right）
    count_toc_pages  True = 目录页计入页码（正文页码顺延）；False = 目录页码按正文原页码显示
    insert_at     从第几页开始插（1 起）；separate=True 时忽略
    separate      True = 只输出目录文件（不含正文、不带链接），False = 插进原文
    返回生成的目录页数。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    entries = _flatten_outline(reader)
    if not entries:
        raise ValueError("这份 PDF 没有书签，无法生成目录（可先用“图谱加标题”生成书签）。")

    size = float(size)
    styles = normalize_toc_level_styles(size, level_styles)
    entries = _toc_effective_entries(entries, styles, size)
    if not entries:
        raise ValueError("所有大纲级别都被取消勾选，目录将为空；请至少启用一级。")
    if dot_style not in TOC_DOT_STYLES:
        raise ValueError("不支持的分隔符样式：%s" % dot_style)
    if orientation not in TOC_ORIENTATIONS:
        raise ValueError("不支持的页面方向：%s" % orientation)

    pw, ph = _display_size(reader.pages[0])
    if page_size and page_size != "自动":
        if page_size not in TOC_PAGE_SIZES or TOC_PAGE_SIZES[page_size] is None:
            raise ValueError("不支持的目录纸张：%s" % page_size)
        pw, ph = TOC_PAGE_SIZES[page_size]
    if orientation == "横向" and pw < ph:
        pw, ph = ph, pw
    elif orientation == "纵向" and pw > ph:
        pw, ph = ph, pw
    margins = [float(margin_left), float(margin_right), float(margin_top), float(margin_bottom)]
    if min(margins) < 0:
        raise ValueError("页边距不能为负数")
    if margins[0] + margins[1] > pw - 72 or margins[2] + margins[3] > ph - 72:
        raise ValueError("左右或上下页边距太大，目录页放不下内容，请调小边距")
    if TOC_ALIGN_MAP.get(str(heading_align or "center").strip()) is None:
        raise ValueError("目录标题的对齐方式不受支持：%s（可选：%s）"
                         % (heading_align, "、".join(TOC_ALIGNS)))

    cn_font, latin_font = get_font_pair(font)
    layout = dict(pw=pw, ph=ph, margin_left=margins[0], margin_right=margins[1],
                  margin_top=margins[2], margin_bottom=margins[3],
                  heading_size=size + 6, dot_style=dot_style, heading_align=heading_align)

    # 第一遍只排版（不写页码）得出目录页数 k；页码数字宽度不影响换行，页数稳定
    k, _, _ = _render_toc(reader, entries, heading, cn_font, latin_font, size,
                          page_count_hint=None, link_style=link_style, link_color=link_color,
                          level_styles=styles, **layout)
    offset = k if count_toc_pages else 0
    k2, packet, items = _render_toc(reader, entries, heading, cn_font, latin_font, size,
                                    page_count_hint=offset, link_style=link_style,
                                    link_color=link_color, level_styles=styles, **layout)
    assert k == k2
    packet.seek(0)
    toc_pages = list(PdfReader(packet).pages)

    if separate:
        writer = PdfWriter()
        for p in toc_pages:
            writer.add_page(p)
        _atomic_write(writer, out_path)
        return k

    try:
        pos = int(insert_at) - 1
    except (TypeError, ValueError):
        raise ValueError("插入位置必须是整数页码")
    if pos < 0:
        raise ValueError("插入位置从第 1 页起（1 = 文首）")
    writer = _clone_writer(reader, reader)
    pos = min(pos, len(writer.pages))
    for j, p in enumerate(toc_pages):
        writer.insert_page(p, pos + j)

    def shifted(t):
        """原页码 -> 插入目录后的页码：目录之前的页不动，之后整体后移 k 页。"""
        return t + k if t >= pos else t

    for page_idx, rect, target in items:
        dest_idx = shifted(target)
        annot = Link(rect=rect, border=[0, 0, 0], target_page_index=dest_idx)
        annot[NameObject("/H")] = NameObject("/I")  # 鼠标悬停高亮，光标变手型
        # 先去掉 Link() 构造时带入的占位 /Dest：pypdf≥4 在 add_annotation 里看到已有
        # /Dest 会按内部占位结构解析，对数组取值即 TypeError；加进页面后再在返回对象上写真实目标
        annot.pop(NameObject("/Dest"), None)
        added = writer.add_annotation(page_number=page_idx + pos, annotation=annot)
        tgt_page = writer.pages[dest_idx]
        mb = tgt_page.mediabox
        added[NameObject("/Dest")] = zoom_dest(
            tgt_page.indirect_reference, zoom_mode, percent, mb.left, mb.top)

    _atomic_write(writer, out_path)
    return k


def _render_toc(reader, entries, heading, cn_font, latin_font, size, page_count_hint,
                pw, ph, margin_left, margin_right, margin_top, margin_bottom, heading_size,
                link_style=True, link_color=(0.0, 0.0, 1.0), level_styles=None,
                dot_style="点线", heading_align="center"):
    """生成目录页。page_count_hint 为 None 时只排版不写页码（用于探测页数）。"""
    styles = level_styles or normalize_toc_level_styles(size)
    entries = _toc_effective_entries(entries, styles, size)
    packet = io.BytesIO()
    can = canvas.Canvas(packet, pagesize=(pw, ph))
    can.setTitle(heading.replace(" ", ""))

    font_cache = {}

    def fonts_of(st):
        name = st.get("font")
        if not name:
            return cn_font, latin_font
        if name not in font_cache:
            font_cache[name] = get_font_pair(name)
        return font_cache[name]

    page_no = 0
    y = ph - margin_top
    h_align = TOC_ALIGN_MAP.get(str(heading_align or "center").strip(), "center")
    if h_align == "left":
        draw_text(can, margin_left, y, heading, cn_font, latin_font, heading_size)
    elif h_align == "right":
        hw = mixed_width(heading, cn_font, latin_font, heading_size)
        draw_text(can, max(margin_left, pw - margin_right - hw), y, heading,
                  cn_font, latin_font, heading_size)
    else:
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
        lv_cn, lv_latin = fonts_of(st)
        x0 = margin_left + st["indent"]
        x1 = pw - margin_right
        num_text = ""
        if target is not None and target >= 0 and page_count_hint is not None:
            num_text = str(target + 1 + page_count_hint)
        num_w = mixed_width(num_text, lv_cn, lv_latin, fsize) if num_text else 0
        max_text_width = max(60.0, x1 - x0 - max(num_w, fsize * 2.5) - fsize * 1.2)
        lines = wrap_by_width(title, lv_cn, fsize, max_text_width, latin_font=lv_latin)
        need = len(lines) * leading
        if y - need < margin_bottom:
            can.showPage()
            page_no += 1
            y = ph - margin_top

        first_baseline = y
        linked = target is not None and target >= 0
        color = st.get("color")
        if color is None:
            color = link_color if (linked and link_style) else (0.0, 0.0, 0.0)
        can.setFillColorRGB(*color)
        can.setStrokeColorRGB(*color)
        align = st.get("align", "left")
        first_x, first_w = x0, 0.0
        for n, line in enumerate(lines):
            lw = mixed_width(line, lv_cn, lv_latin, fsize)
            if align == "right":
                tx = x1 - (num_w + fsize * 0.45 if num_text else 0.0) - lw
                tx = max(x0, tx)
            elif align == "center":
                room = x1 - x0 - (num_w + fsize * 0.95 if num_text else 0.0)
                tx = x0 + max(0.0, (room - lw) / 2.0)
            else:
                tx = x0
            if n == 0:
                first_x, first_w = tx, lw
            draw_text(can, tx, y - n * leading, line, lv_cn, lv_latin, fsize, bold=bold)
        last_baseline = y - (len(lines) - 1) * leading

        if linked:
            if num_text:
                draw_text(can, x1 - num_w, first_baseline, num_text, lv_cn, lv_latin, fsize, bold=bold)
                if st["dots"] and lines:
                    ls = first_x + first_w + fsize * 0.5
                    le = (x1 - num_w) - fsize * 0.45
                    _draw_toc_leader(can, ls, le, first_baseline, fsize, dot_style, lv_latin)
            items.append((page_no, (x0 - 2, last_baseline - fsize * 0.3,
                                    x1 + 2, first_baseline + fsize * 0.95), target))
        can.setFillColorRGB(0, 0, 0)
        can.setStrokeColorRGB(0, 0, 0)
        # 与下一条目之间的垂直步进取“下一条目所属级别”的行距，避免小字号深层级后接大字号一级时挤在一起
        y = last_baseline - next_st["leading"]

    can.save()
    return page_no + 1, packet, items


# ----------------------------------------------------------------------------
# 2b. 目录参数配置（保存 / 删除 / 读取）
# ----------------------------------------------------------------------------
def toc_preset_file(path=None):
    """目录参数配置文件路径；默认放在 %APPDATA%\图谱添加小工具\toc_presets.json。"""
    if path:
        return path
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    folder = os.path.join(base, "图谱添加小工具")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "toc_presets.json")


def load_toc_presets(path=None):
    """读取全部目录参数配置，返回 {配置名: 参数字典}。文件缺失或损坏时返回空。"""
    p = toc_preset_file(path)
    if not os.path.isfile(p):
        return {}
    try:
        data = json.loads(io.open(p, encoding="utf-8").read())
    except Exception:
        return {}
    return data if isinstance(data, dict) else {}


def save_toc_preset(name, data, path=None):
    """保存一套目录参数（同名覆盖）。返回保存后的全部配置。"""
    name = (name or "").strip()
    if not name:
        raise ValueError("配置名不能为空")
    if not isinstance(data, dict):
        raise ValueError("配置内容必须是字典")
    presets = load_toc_presets(path)
    presets[name] = data
    p = toc_preset_file(path)
    folder = os.path.dirname(p)
    if folder:
        os.makedirs(folder, exist_ok=True)
    with io.open(p, "w", encoding="utf-8", newline="\n") as f:
        f.write(json.dumps(presets, ensure_ascii=False, indent=2))
    return presets


def delete_toc_preset(name, path=None):
    """删除一套目录参数；返回是否真的删掉了。"""
    presets = load_toc_presets(path)
    if name not in presets:
        return False
    del presets[name]
    p = toc_preset_file(path)
    with io.open(p, "w", encoding="utf-8", newline="\n") as f:
        f.write(json.dumps(presets, ensure_ascii=False, indent=2))
    return True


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
    _carry_view_props(reader, writer)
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
        _scale_annots(page, scale, tx, ty)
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
    writer = _clone_writer(pdf_path)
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
    """兼容旧调用：等价于“承前缩放”。"""
    return _dest_with_zoom(arr, page_left, page_top, ZOOM_DEFAULT, 100.0)


def _page_corner_of(writer, page_ref):
    try:
        pg = page_ref.get_object() if hasattr(page_ref, "get_object") else page_ref
        mb = pg.get("/MediaBox")
        box = mb.get_object() if hasattr(mb, "get_object") else mb
        return box[0], box[3]
    except Exception:
        return NullObject(), NullObject()


def bookmarks_inherit_zoom(pdf_path, out_path, show_panel=False,
                           mode=ZOOM_DEFAULT, percent=100.0):
    """按指定缩放方式改写全部书签的跳转目标（默认“承前缩放”＝/XYZ 的 zoom 为 null），
    保留原目标页和上下位置；/Fit 等会把目标页顶部作为位置。返回书签总数。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    writer = _clone_writer(pdf_path)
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
            new_arr, _ = _dest_with_zoom(target, left, top, mode, percent)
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
            holder[key] = zoom_dest(page_ref, mode, percent, left, top)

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
    _carry_view_props(reader, writer)
    for i, src in enumerate(reader.pages):
        page = writer.add_page(src)
        if todo[i]:
            _merge_overlay(page, overlay_reader.pages[i])
    _copy_outline(reader, writer)
    _atomic_write(writer, out_path)
    return written

# ----------------------------------------------------------------------------
def _clone_writer(src, reader=None):
    """clone_from 克隆，并保留源文件的 PDF 版本号。

    pypdf 的 clone_from 不会复制文件头（一律写 %PDF-1.3），会把 1.7 的文件悄悄降版，
    eCTD 校验会挑这个毛病，所以这里显式写回原版本号。
    """
    writer = PdfWriter(clone_from=src)
    try:
        header = reader.pdf_header if reader is not None else PdfReader(src).pdf_header
        if header:
            writer.pdf_header = header
    except Exception:  # noqa: BLE001
        pass
    return writer


def _carry_view_props(reader, writer):
    """新建 PdfWriter 时把原文档的 /Info 与 catalog 视图键搬过去（代替逐页 add_page 重建）。"""
    try:
        if reader.metadata:
            writer.add_metadata({str(k): str(v) for k, v in reader.metadata.items()})
    except Exception:
        pass
    try:
        sroot = reader.trailer["/Root"]
        wroot = writer._root_object
        for key in ("/PageMode", "/PageLayout", "/PageLabels", "/Lang", "/ViewerPreferences"):
            if key in sroot:
                wroot[NameObject(key)] = sroot.raw_get(key)
    except Exception:
        pass


def _scale_annots(page, scale, tx, ty):
    """注释（链接等）的 /Rect、/QuadPoints 不在内容流里，须按同一矩阵缩放平移。"""
    for ref in _strict_get_annots(page):
        try:
            annot = ref.get_object() if hasattr(ref, "get_object") else ref
        except Exception:
            continue
        if not isinstance(annot, DictionaryObject):
            continue
        rect = annot.get(NameObject("/Rect"))
        if rect is not None:
            try:
                l, b, r, t = [float(v) for v in rect]
                annot[NameObject("/Rect")] = RectangleObject(
                    (l * scale + tx, b * scale + ty, r * scale + tx, t * scale + ty))
            except Exception:
                pass
        quad = annot.get(NameObject("/QuadPoints"))
        if quad is not None:
            try:
                vals = [float(v) for v in quad]
                annot[NameObject("/QuadPoints")] = ArrayObject(
                    [FloatObject(v * scale + (tx if i % 2 == 0 else ty)) for i, v in enumerate(vals)])
            except Exception:
                pass


def _atomic_write(writer, out_path):
    folder = os.path.dirname(os.path.abspath(out_path))
    if folder and not os.path.isdir(folder):
        os.makedirs(folder, exist_ok=True)
    tmp = out_path + ".tmp"
    with open(tmp, "wb") as f:
        writer.write(f)
    os.replace(tmp, out_path)


def _copy_file_atomic(src, dst):
    """原样二进制搬运（原子替换），不经过 pypdf 重新序列化。

    用于批量规范化的最后落盘：线性化等引擎产出的 PDF 结构（/Linearized 字典、
    页偏移表）一旦再被 PdfWriter(clone_from=...) 重写就会丢失，所以末尾直接
    拷贝字节流，保留引擎产物原貌。
    """
    folder = os.path.dirname(os.path.abspath(dst))
    if folder and not os.path.isdir(folder):
        os.makedirs(folder, exist_ok=True)
    tmp = dst + ".tmp"
    shutil.copyfile(src, tmp)
    os.replace(tmp, dst)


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

    # 书签：与 remove_invalid_bookmarks 同一口径（_walk_outline + _outline_target_status），
    # 不再用 _flatten_outline→get_destination_page_number：那会把外部/JS/纯标题书签误报为
    # “目标页不存在”，又把坏书签兜底回落到第 0 页当成有效。
    r_nodes = _walk_outline(reader)
    bm_invalid = []
    bm_kinds = {}
    for i, (_ref, item, _parent, level) in enumerate(r_nodes, 1):
        kind, reason, pn = _outline_target_status(reader, ref_map, id_map, named, item)
        bm_kinds[kind] = bm_kinds.get(kind, 0) + 1
        if kind == "invalid":
            bm_invalid.append({"index": i, "level": level, "title": _outline_title(item),
                               "kind": kind, "reason": reason or "书签目标无效"})
    bm_total = len(r_nodes)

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
                      "invalid_count": len(bm_invalid), "invalid": bm_invalid,
                      "by_kind": bm_kinds},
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
    if bm.get("by_kind"):
        kind_label = {"internal": "内部跳转", "external": "外部链接", "named": "命名目标",
                      "plain": "纯标题", "unknown": "未知动作", "invalid": "无效"}
        parts = ["%s %d" % (kind_label.get(k, k), v) for k, v in sorted(bm["by_kind"].items())]
        lines.append("  按类型：%s" % "，".join(parts))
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


def links_inherit_zoom(pdf_path, out_path, mode=ZOOM_DEFAULT, percent=100.0):
    """按指定缩放方式改写有效内部链接的目标（默认“承前缩放”＝/XYZ zoom=null），保留原目标页和位置。

    不修改链接颜色；外部链接和无效链接保持原样。返回统计字典：
    total / internal / zoom_changed / unresolved。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    statuses, named = _reader_link_statuses(reader)
    writer = _clone_writer(pdf_path)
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
            if ok and kind == "external":
                continue   # 外部链接本就不适用承前缩放，不算 unresolved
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
                new_arr, changed = _dest_with_zoom(arr, page_left, page_top, mode, percent)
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
                holder[key] = zoom_dest(pref, mode, percent, left, top)
                internal += 1
                zoom = getattr(d, "zoom", None) if d is not None else None
                if zoom is not None and not isinstance(zoom, NullObject):
                    zoom_changed += 1
                continue

            holder[key] = zoom_dest(pref, mode, percent, page_left, page_top)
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
    writer = _clone_writer(pdf_path)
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

    writer = _clone_writer(pdf_path)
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


# ----------------------------------------------------------------------------
# 7b. 链接整理（外部链接 / 未知动作 / 边框）与文档标题
# ----------------------------------------------------------------------------
_LINK_KNOWN_ACTIONS = ("/GoTo", "/GoToR", "/GoToE", "/Launch", "/URI", "/Named")


def _link_action_kind(annot):
    """返回 /Link 注解的动作类型（/A /S），没有动作时返回空串。"""
    act = annot.get(NameObject("/A"))
    if act is None:
        return ""
    try:
        act = act.get_object() if hasattr(act, "get_object") else act
    except Exception:
        return ""
    if not isinstance(act, DictionaryObject):
        return ""
    return str(act.get(NameObject("/S"), "") or "")


def _filter_links(pdf_path, out_path, should_drop):
    """按 should_drop(动作类型) 删除 /Link 注解，其余链接原样保留。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    total = 0
    masks = []
    removed = []
    for pn, page in enumerate(reader.pages):
        annots = _strict_get_annots(page)
        if not annots:
            masks.append(None)
            continue
        keep = []
        idx = 0
        for ref in annots:
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                keep.append(True)
                continue
            if not isinstance(annot, DictionaryObject) or str(annot.get("/Subtype", "")) != "/Link":
                keep.append(True)
                continue
            idx += 1
            total += 1
            kind = _link_action_kind(annot)
            if should_drop(kind):
                keep.append(False)
                removed.append({"page": pn + 1, "link_index": idx,
                                "kind": kind or "（无动作）"})
            else:
                keep.append(True)
        masks.append(keep if any(not k for k in keep) else None)

    writer = _clone_writer(pdf_path)
    for pn, keep in enumerate(masks):
        if keep is None:
            continue
        annots = _strict_get_annots(writer.pages[pn])
        writer.pages[pn][NameObject("/Annots")] = ArrayObject(
            [ref for ref, k in zip(annots, keep) if k])
    _atomic_write(writer, out_path)
    return {"total": total, "removed": len(removed), "kept": total - len(removed),
            "removed_items": removed}


def strip_link_external_links(pdf_path, out_path):
    """删除链接里的外部跳转（网页 / 邮箱 / 外部文件），链接文字与其它注解保留。"""
    return _filter_links(pdf_path, out_path, lambda k: k in ("/URI", "/GoToR", "/GoToE"))


def remove_unknown_action_links(pdf_path, out_path):
    """删除动作类型不在 GoTo/GoToR/GoToE/Launch/URI/Named 之内的链接。"""
    return _filter_links(pdf_path, out_path,
                         lambda k: bool(k) and k not in _LINK_KNOWN_ACTIONS)


def set_link_border(pdf_path, out_path, width=0):
    """统一链接边框：width=0 即去掉超链接边框（也清掉 /BS 线宽）。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    total = 0
    changed = 0
    for page in reader.pages:
        for ref in _strict_get_annots(page):
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(annot, DictionaryObject) or str(annot.get("/Subtype", "")) != "/Link":
                continue
            total += 1
            old = annot.get(NameObject("/Border"))
            try:
                old_w = float(old[2]) if old is not None and len(old) >= 3 else None
            except Exception:
                old_w = None
            bs = annot.get(NameObject("/BS"))
            try:
                bs = bs.get_object() if hasattr(bs, "get_object") else bs
            except Exception:
                bs = None
            bs_w = None
            if isinstance(bs, DictionaryObject):
                try:
                    bs_w = float(bs.get(NameObject("/W"), 0))
                except Exception:
                    bs_w = None
            if old_w != float(width) or (bs_w not in (None, float(width))):
                changed += 1

    writer = _clone_writer(pdf_path)
    for page in writer.pages:
        for ref in _strict_get_annots(page):
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(annot, DictionaryObject) or str(annot.get("/Subtype", "")) != "/Link":
                continue
            annot[NameObject("/Border")] = ArrayObject(
                [FloatObject(0), FloatObject(0), FloatObject(width)])
            bs = annot.get(NameObject("/BS"))
            try:
                bs = bs.get_object() if hasattr(bs, "get_object") else bs
            except Exception:
                bs = None
            if isinstance(bs, DictionaryObject):
                bs[NameObject("/W")] = FloatObject(width)
    _atomic_write(writer, out_path)
    return {"total": total, "changed": changed, "width": width}


def set_title_from_filename(pdf_path, out_path):
    """把文件名（去扩展名）写进文档属性标题 /Info /Title，其余属性不动。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    old = ""
    try:
        old = str((reader.metadata or {}).get("/Title", "") or "")
    except Exception:
        old = ""
    base = os.path.splitext(os.path.basename(pdf_path))[0]
    writer = _clone_writer(pdf_path)
    writer.add_metadata({"/Title": base})
    _atomic_write(writer, out_path)
    return {"old": old, "new": base}


# ----------------------------------------------------------------------------
# 8. 书签清理：外部链接 / 无效书签 / 未知动作书签
# ----------------------------------------------------------------------------
_OUTLINE_EXTERNAL_ACTIONS = ("/URI", "/GoToR", "/GoToE", "/Launch", "/SubmitForm", "/ImportData")
_DYNAMIC_ANNOT_SUBTYPES = ("/RichMedia", "/Movie", "/Sound", "/Screen", "/3D")


def _root_dict(doc):
    """取文档 Catalog（reader / writer 通用）。"""
    obj = getattr(doc, "_root_object", None)
    if obj is None:
        try:
            obj = doc.trailer[NameObject("/Root")]
        except Exception:
            return None
    try:
        return obj.get_object() if hasattr(obj, "get_object") else obj
    except Exception:
        return None


def _outline_root_dict(doc):
    cat = _root_dict(doc)
    if cat is None:
        return None
    ref = cat.get(NameObject("/Outlines"))
    if ref is None:
        return None
    try:
        return ref.get_object() if hasattr(ref, "get_object") else ref
    except Exception:
        return None


def _walk_outline(doc):
    """按文档顺序返回 [(item_ref, item_dict, parent_dict, level)]。"""
    nodes = []
    root = _outline_root_dict(doc)
    if root is None:
        return nodes

    def walk(parent, level):
        ref = parent.get(NameObject("/First"))
        while ref is not None:
            try:
                d = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                return
            if not isinstance(d, DictionaryObject):
                return
            nodes.append((ref, d, parent, level))
            if d.get(NameObject("/First")) is not None:
                walk(d, level + 1)
            ref = d.get(NameObject("/Next"))

    walk(root, 1)
    return nodes


def _outline_title(item):
    try:
        return str(item.get(NameObject("/Title"), "") or "")
    except Exception:
        return ""


def _outline_action_type(item):
    """返回该书签动作的 /S 值（无动作为空串）。"""
    act = item.get(NameObject("/A"))
    if act is None:
        return ""
    try:
        act = act.get_object() if hasattr(act, "get_object") else act
    except Exception:
        return ""
    if not isinstance(act, DictionaryObject):
        return ""
    return str(act.get(NameObject("/S"), "") or "")


def _outline_target_status(reader, ref_map, id_map, named, item):
    """判定书签目标。返回 (kind, reason, page_index)。

    kind：internal（有效内部跳转）/ external（外部链接）/ named（命名动作）/
          unknown（未知或不支持的动作）/ invalid（失效）/ plain（无跳转目标）
    """
    dest = item.get(NameObject("/Dest"))
    if dest is not None:
        ok, _kind, reason, pn = _dest_status(reader, ref_map, id_map, named, dest)
        return ("internal" if ok else "invalid"), ("" if ok else reason), pn

    act = item.get(NameObject("/A"))
    if act is None:
        return "plain", "没有跳转目标（纯标题书签）", None
    try:
        act = act.get_object() if hasattr(act, "get_object") else act
    except Exception:
        return "invalid", "动作对象损坏", None
    if not isinstance(act, DictionaryObject):
        return "invalid", "动作对象不是字典", None
    s = str(act.get(NameObject("/S"), "") or "")
    if not s:
        return "unknown", "动作类型 /S 缺失", None
    if s == "/GoTo":
        d = act.get(NameObject("/D"))
        if d is None:
            return "invalid", "GoTo 动作缺少目标 /D", None
        ok, _kind, reason, pn = _dest_status(reader, ref_map, id_map, named, d)
        return ("internal" if ok else "invalid"), ("" if ok else reason), pn
    if s in _OUTLINE_EXTERNAL_ACTIONS:
        return "external", "", None
    if s == "/Named":
        return "named", "", None
    return "unknown", "不支持的动作类型：%s" % s, None


def _outline_remove(item, parent):
    """把书签节点从书签树中摘掉。

    若该节点还有子书签，子书签整体**上提**到它的位置（父指针改指向原父节点），
    避免删掉一个父书签时把它下面仍然有效的子书签一起弄丢。
    """
    prev = item.get(NameObject("/Prev"))
    nxt = item.get(NameObject("/Next"))
    first = item.get(NameObject("/First"))
    last = item.get(NameObject("/Last"))

    if first is None:
        if prev is None:
            if nxt is None:
                parent.pop(NameObject("/First"), None)
            else:
                parent[NameObject("/First")] = nxt
        else:
            p = prev.get_object()
            if nxt is None:
                p.pop(NameObject("/Next"), None)
            else:
                p[NameObject("/Next")] = nxt

        if nxt is None:
            if prev is None:
                parent.pop(NameObject("/Last"), None)
            else:
                parent[NameObject("/Last")] = prev
        else:
            n = nxt.get_object()
            if prev is None:
                n.pop(NameObject("/Prev"), None)
            else:
                n[NameObject("/Prev")] = prev
        return

    # 有子书签：整条子链上提
    c_first = first.get_object()
    c_last = last.get_object() if last is not None else c_first
    if prev is None:
        parent[NameObject("/First")] = first
        c_first.pop(NameObject("/Prev"), None)
    else:
        prev.get_object()[NameObject("/Next")] = first
        c_first[NameObject("/Prev")] = prev
    if nxt is None:
        parent[NameObject("/Last")] = last if last is not None else first
        c_last.pop(NameObject("/Next"), None)
    else:
        nxt.get_object()[NameObject("/Prev")] = last if last is not None else first
        c_last[NameObject("/Next")] = nxt

    p_ref = getattr(parent, "indirect_reference", None)
    if p_ref is not None:
        cur = first
        while cur is not None:
            d = cur.get_object() if hasattr(cur, "get_object") else cur
            if not isinstance(d, DictionaryObject):
                break
            d[NameObject("/Parent")] = p_ref
            cur = d.get(NameObject("/Next"))


def _outline_recount(doc):
    """按当前树结构重算 /Count（正=展开，负=折叠），避免删项后书签面板显示错乱。"""
    root = _outline_root_dict(doc)
    if root is None:
        return

    def descendants(parent):
        n = 0
        ref = parent.get(NameObject("/First"))
        while ref is not None:
            try:
                d = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                break
            n += 1 + descendants(d)
            ref = d.get(NameObject("/Next"))
        return n

    for _ref, item, _parent, _level in reversed(_walk_outline(doc)):
        if item.get(NameObject("/First")) is None:
            if NameObject("/Count") in item:
                try:
                    del item[NameObject("/Count")]
                except Exception:
                    pass
            continue
        n = descendants(item)
        try:
            old = int(item.get(NameObject("/Count"), n))
        except Exception:
            old = n
        item[NameObject("/Count")] = NumberObject(-n if old < 0 else n)

    n = descendants(root)
    try:
        old = int(root.get(NameObject("/Count"), n))
    except Exception:
        old = n
    root[NameObject("/Count")] = NumberObject(-n if old < 0 else n)


def _bookmark_cleanup(pdf_path, out_path, mode, include_plain=True):
    """书签清理通用实现。mode: external（去外部链接）/ invalid（删无效）/ unknown（删未知动作）。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    ref_map, id_map = _page_ref_maps(reader)
    try:
        named = getattr(reader, "named_destinations", {}) or {}
    except Exception:
        named = {}

    r_nodes = _walk_outline(reader)
    if not r_nodes:
        raise ValueError("该 PDF 没有书签")

    statuses = []
    for _ref, item, _parent, level in r_nodes:
        kind, reason, pn = _outline_target_status(reader, ref_map, id_map, named, item)
        statuses.append({"kind": kind, "reason": reason, "page": pn,
                         "title": _outline_title(item), "level": level,
                         "action": _outline_action_type(item)})

    writer = _clone_writer(pdf_path)
    w_nodes = _walk_outline(writer)
    if len(w_nodes) != len(r_nodes):
        raise ValueError("书签结构解析不一致，请用 Acrobat / 福昕等工具另存后再试")

    total = len(statuses)
    hits = []          # 命中的书签（用于报告）
    hit_index = []     # 命中的节点下标（与 hits 一一对应）
    mark_delete = []   # 需要删除的节点下标
    for i, st in enumerate(statuses):
        if mode == "external" and st["kind"] == "external":
            hits.append(st)
            hit_index.append(i)
        elif mode == "invalid" and (st["kind"] == "invalid" or (include_plain and st["kind"] == "plain")):
            hits.append(st)
            hit_index.append(i)
            mark_delete.append(i)
        elif mode == "unknown" and st["kind"] == "unknown":
            hits.append(st)
            hit_index.append(i)
            mark_delete.append(i)

    if mode == "external":
        for i in hit_index:
            _ref, item, _parent, _level = w_nodes[i]
            if NameObject("/A") in item:
                try:
                    del item[NameObject("/A")]
                except Exception:
                    pass
        removed = len(hits)
    elif mark_delete:
        # 倒序删除，保证相邻节点的 /Prev /Next 始终指向有效对象
        for i in sorted(set(mark_delete), reverse=True):
            _ref, item, parent, _level = w_nodes[i]
            _outline_remove(item, parent)
        _outline_recount(writer)
        removed = len(mark_delete)
    else:
        removed = 0

    _atomic_write(writer, out_path)
    kept = total - removed
    plain_count = sum(1 for st in statuses if st["kind"] == "plain")
    return {"total": total, "removed": removed, "kept": kept,
            "items": hits, "plain_count": plain_count, "mode": mode}


def strip_bookmark_external_links(pdf_path, out_path):
    """一键删除书签外部链接：去掉书签上的 /URI、/GoToR、/GoToE、/Launch 等外部动作。

    书签标题保留（变成只显示文字的标签，点击不再打开网页或外部文件）。
    """
    return _bookmark_cleanup(pdf_path, out_path, "external")


def remove_invalid_bookmarks(pdf_path, out_path, include_plain=False):
    """一键删除无效书签：目标页不存在/越界、命名目标失效、动作损坏的书签。

    include_plain=True 时，只有标题、完全没有跳转目标的书签也一并删除。
    """
    return _bookmark_cleanup(pdf_path, out_path, "invalid", include_plain=include_plain)


def remove_unknown_action_bookmarks(pdf_path, out_path):
    """一键删除未知动作书签：/S 不是 GoTo/URI/GoToR/GoToE/Launch/Named 的书签（如 JavaScript 等）。"""
    return _bookmark_cleanup(pdf_path, out_path, "unknown")


# ----------------------------------------------------------------------------
# 9. 删除 JavaScript 与动态内容
# ----------------------------------------------------------------------------
def _count_name_tree(node):
    """统计名称树（/Names /JavaScript）里的条目数。"""
    try:
        node = node.get_object() if hasattr(node, "get_object") else node
    except Exception:
        return 1
    n = 0
    if isinstance(node, DictionaryObject):
        arr = node.get(NameObject("/Names"))
        if arr is not None:
            arr = arr.get_object() if hasattr(arr, "get_object") else arr
            try:
                n += max(1, len(arr) // 2)
            except Exception:
                n += 1
        kids = node.get(NameObject("/Kids"))
        if kids is not None:
            kids = kids.get_object() if hasattr(kids, "get_object") else kids
            try:
                for k in kids:
                    n += _count_name_tree(k)
            except Exception:
                pass
    return n


def _clean_form_fields(fields, stats, launch=False, depth=0):
    if depth > 20 or fields is None:
        return
    arr = fields.get_object() if hasattr(fields, "get_object") else fields
    try:
        items = list(arr)
    except Exception:
        return
    for ref in items:
        try:
            f = ref.get_object() if hasattr(ref, "get_object") else ref
        except Exception:
            continue
        if not isinstance(f, DictionaryObject):
            continue
        if NameObject("/AA") in f:
            try:
                del f[NameObject("/AA")]
                stats["field_js"] += 1
            except Exception:
                pass
        act = f.get(NameObject("/A"))
        if act is not None:
            try:
                act_obj = act.get_object() if hasattr(act, "get_object") else act
            except Exception:
                act_obj = None
            if isinstance(act_obj, DictionaryObject):
                s = str(act_obj.get(NameObject("/S"), "") or "")
                if s == "/JavaScript":
                    try:
                        del f[NameObject("/A")]
                        stats["field_js"] += 1
                    except Exception:
                        pass
                elif launch and s == "/Launch":
                    try:
                        del f[NameObject("/A")]
                        stats["launch"] += 1
                    except Exception:
                        pass
        _clean_form_fields(f.get(NameObject("/Kids")), stats, launch, depth + 1)


def _count_js_left(reader):
    """统计清理后仍残留的 JavaScript 入口数量。"""
    left = 0
    cat = _root_dict(reader)
    if cat is None:
        return 0

    def is_js(obj):
        try:
            obj = obj.get_object() if hasattr(obj, "get_object") else obj
        except Exception:
            return False
        return isinstance(obj, DictionaryObject) and str(obj.get(NameObject("/S"), "")) == "/JavaScript"

    def aa_has_js(node):
        """附加动作 /AA 内是否真有 JavaScript 动作（空 /AA 不计）。"""
        if node is None:
            return False
        try:
            node = node.get_object() if hasattr(node, "get_object") else node
        except Exception:
            return False
        if not isinstance(node, DictionaryObject):
            return False
        for k in node:
            try:
                if is_js(node.get(k)):
                    return True
            except Exception:
                continue
        return False

    if is_js(cat.get(NameObject("/OpenAction"))):
        left += 1
    if aa_has_js(cat.get(NameObject("/AA"))):
        left += 1
    names = cat.get(NameObject("/Names"))
    if names is not None:
        try:
            names = names.get_object()
            if isinstance(names, DictionaryObject) and NameObject("/JavaScript") in names:
                left += _count_name_tree(names.get(NameObject("/JavaScript")))
        except Exception:
            pass
    for page in reader.pages:
        if aa_has_js(page.get(NameObject("/AA"))):
            left += 1
        for ref in _strict_get_annots(page):
            try:
                a = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(a, DictionaryObject):
                continue
            if aa_has_js(a.get(NameObject("/AA"))):
                left += 1
            if is_js(a.get(NameObject("/A"))):
                left += 1
    return left


def remove_javascript_and_dynamic(pdf_path, out_path, dynamic=True, xfa=False, launch=False):
    """删除 PDF 里的 JavaScript 与动态内容，输出干净的副本。

    dynamic=True 删除 RichMedia / Movie / Sound / Screen / 3D 等动态注释；
    xfa=True 删除 AcroForm 的 XFA 包（动态表单）；
    launch=True 同时删除 /Launch（可启动外部程序）动作。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    writer = _clone_writer(pdf_path)
    cat = writer._root_object
    stats = {"open_action": 0, "catalog_aa": 0, "names_js": 0, "page_aa": 0,
             "annot_js": 0, "field_js": 0, "outline_js": 0, "dynamic": 0,
             "xfa": 0, "launch": 0}

    def action_kind(node):
        if node is None:
            return ""
        try:
            node = node.get_object() if hasattr(node, "get_object") else node
        except Exception:
            return ""
        if isinstance(node, DictionaryObject):
            return str(node.get(NameObject("/S"), "") or "")
        return ""

    # 1) 文档级打开动作 /OpenAction
    if action_kind(cat.get(NameObject("/OpenAction"))) == "/JavaScript":
        cat.pop(NameObject("/OpenAction"), None)
        stats["open_action"] += 1

    # 2) 文档级附加动作 /AA
    if NameObject("/AA") in cat:
        cat.pop(NameObject("/AA"), None)
        stats["catalog_aa"] += 1

    # 3) 名称树 /Names /JavaScript
    names_ref = cat.get(NameObject("/Names"))
    if names_ref is not None:
        try:
            names = names_ref.get_object() if hasattr(names_ref, "get_object") else names_ref
        except Exception:
            names = None
        if isinstance(names, DictionaryObject) and NameObject("/JavaScript") in names:
            stats["names_js"] += max(1, _count_name_tree(names.get(NameObject("/JavaScript"))))
            names.pop(NameObject("/JavaScript"), None)
            if len(names) == 0:
                cat.pop(NameObject("/Names"), None)

    # 4) 每一页：/AA、注释里的 JS、动态内容
    for page in writer.pages:
        if NameObject("/AA") in page:
            page.pop(NameObject("/AA"), None)
            stats["page_aa"] += 1
        annots_ref = page.get(NameObject("/Annots"))
        if annots_ref is None:
            continue
        try:
            annots = annots_ref.get_object() if hasattr(annots_ref, "get_object") else annots_ref
            annots = list(annots)
        except Exception:
            continue
        keep = []
        changed = False
        for ref in annots:
            try:
                a = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                keep.append(ref)
                continue
            if not isinstance(a, DictionaryObject):
                keep.append(ref)
                continue
            subtype = str(a.get(NameObject("/Subtype"), "") or "")
            if dynamic and subtype in _DYNAMIC_ANNOT_SUBTYPES:
                stats["dynamic"] += 1
                changed = True
                continue
            if NameObject("/AA") in a:
                a.pop(NameObject("/AA"), None)
                stats["annot_js"] += 1
                changed = True
            kind = action_kind(a.get(NameObject("/A")))
            if kind == "/JavaScript":
                a.pop(NameObject("/A"), None)
                stats["annot_js"] += 1
                changed = True
            elif launch and kind == "/Launch":
                a.pop(NameObject("/A"), None)
                stats["launch"] += 1
                changed = True
            keep.append(ref)
        if changed:
            if keep:
                page[NameObject("/Annots")] = ArrayObject(keep)
            else:
                page.pop(NameObject("/Annots"), None)

    # 5) 表单域（含 XFA）
    acro = cat.get(NameObject("/AcroForm"))
    if acro is not None:
        try:
            af = acro.get_object() if hasattr(acro, "get_object") else acro
        except Exception:
            af = None
        if isinstance(af, DictionaryObject):
            if NameObject("/AA") in af:
                af.pop(NameObject("/AA"), None)
                stats["field_js"] += 1
            if xfa and NameObject("/XFA") in af:
                af.pop(NameObject("/XFA"), None)
                stats["xfa"] += 1
            _clean_form_fields(af.get(NameObject("/Fields")), stats, launch=launch)

    # 6) 书签上的 JS / Launch 动作
    for _ref, item, _parent, _level in _walk_outline(writer):
        kind = _outline_action_type(item)
        if kind == "/JavaScript":
            item.pop(NameObject("/A"), None)
            stats["outline_js"] += 1
        elif launch and kind == "/Launch":
            item.pop(NameObject("/A"), None)
            stats["launch"] += 1

    _atomic_write(writer, out_path)
    stats["js_removed"] = (stats["open_action"] + stats["catalog_aa"] + stats["names_js"]
                           + stats["page_aa"] + stats["annot_js"] + stats["field_js"]
                           + stats["outline_js"])
    stats["js_left"] = _count_js_left(PdfReader(out_path))
    return stats


# ----------------------------------------------------------------------------
# 10. 文件后缀批量规范化（.PDF / .Pdf → .pdf）
# ----------------------------------------------------------------------------
def batch_lowercase_pdf_ext(folder, recursive=False, dry_run=False):
    """把文件夹里扩展名为 .PDF / .Pdf 等大写写法的文件改名为小写 .pdf（内容不改动）。"""
    if not os.path.isdir(folder):
        raise FileNotFoundError("找不到文件夹：%s" % folder)
    renamed, skipped, scanned = [], [], 0

    def iter_files():
        if recursive:
            for base, _dirs, files in os.walk(folder):
                for name in files:
                    yield os.path.join(base, name)
        else:
            for name in os.listdir(folder):
                p = os.path.join(folder, name)
                if os.path.isfile(p):
                    yield p

    for p in iter_files():
        name = os.path.basename(p)
        stem, ext = os.path.splitext(name)
        if ext.lower() != ".pdf":
            continue
        scanned += 1
        if ext == ".pdf":
            continue
        new_path = os.path.join(os.path.dirname(p), stem + ".pdf")
        if os.path.normcase(new_path) != os.path.normcase(p) and os.path.exists(new_path):
            skipped.append({"path": p, "reason": "已存在同名 .pdf，未覆盖"})
            continue
        if dry_run:
            renamed.append({"src": p, "dst": new_path})
            continue
        try:
            os.rename(p, new_path)
            renamed.append({"src": p, "dst": new_path})
        except OSError as e:
            skipped.append({"path": p, "reason": "重命名失败：%s" % e})
    return {"folder": folder, "scanned": scanned, "renamed": renamed,
            "skipped": skipped, "dry_run": dry_run}


_ECTD_BAD_CHARS = re.compile(r"[^A-Za-z0-9\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff_-]")


def ectd_clean_name(filename, lower_only=False):
    """按电子申报命名规范整理单个文件名（含扩展名），只算新名字，不碰磁盘。

    合规模式：汉字 / 英文字母 / 阿拉伯数字 / 中划线 / 下划线 之外的字符一律换成“-”，
    首尾的“-”去掉，文件名与扩展名统一转小写（.PDF → .pdf）。
    小写模式：只把文件名与扩展名转小写，字符不动。
    """
    stem, ext = os.path.splitext(filename)
    if lower_only:
        new_stem, new_ext = stem.lower(), ext.lower()
    else:
        new_stem = _ECTD_BAD_CHARS.sub("-", stem).strip("-")
        new_stem = re.sub(r"-{2,}", "-", new_stem).strip("-").lower()   # 连续分隔符并成一个
        new_ext = ext.lower()
        new_stem = new_stem or "file"
    return new_stem + new_ext, new_stem, new_ext


def _write_rename_report(folder, rows):
    """把重命名结果写成 重命名结果_时间戳.xlsx，返回文件路径。"""
    import datetime
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    path = os.path.join(folder, "重命名结果_%s.xlsx" % stamp)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "重命名结果"
    headers = ["重命名结果", "原文件名", "新文件名", "原路径", "新路径"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append([r["result"], r["old_name"], r["new_name"], r["old_path"], r["new_path"]])
    widths = [14, 42, 42, 60, 60]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    wb.save(path)
    return path


def _pdf_page_count(path):
    """读 PDF 页数；加密/损坏/需密码时返回 None。"""
    from pypdf import PdfReader
    try:
        return len(PdfReader(path).pages)
    except Exception:
        return None


def _docx_page_count(path):
    """从 docProps/app.xml 读 Word 保存时写入的页数（可能缺失）；读不到返回 None。"""
    import zipfile
    from xml.etree import ElementTree as ET
    try:
        with zipfile.ZipFile(path) as z:
            if "docProps/app.xml" not in z.namelist():
                return None
            root = ET.fromstring(z.read("docProps/app.xml"))
        for el in root.iter():
            if el.tag.endswith("Pages") and (el.text or "").strip().isdigit():
                n = int(el.text.strip())
                return n if n > 0 else None
        return None
    except Exception:
        return None


_WORD_PAGES_PS = r'''
$ErrorActionPreference = 'SilentlyContinue'
$list = Get-Content -LiteralPath "{LIST}" -Encoding UTF8
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
try { $app.Options.ConfirmConversions = $false } catch {}
$i = 0
foreach ($f in $list) {
  if ([string]::IsNullOrWhiteSpace($f)) { continue }
  $i++
  $doc = $null
  try {
    $doc = $app.Documents.Open($f, $false, $true, $false)
    $doc.Repaginate()
    $p = [int]$doc.ComputeStatistics(2)
    [Console]::Out.WriteLine("PAGES`t$i`t$p")
  } catch {
    [Console]::Out.WriteLine("ERR`t$i")
  }
  if ($doc -ne $null) { try { $doc.Close(0) } catch {} }
}
try { $app.Quit() } catch {}
'''


def _powershell_exe():
    exe = shutil.which("powershell")
    if exe:
        return exe
    for cand in (os.path.join(os.environ.get("SystemRoot", r"C:\Windows"),
                              r"System32\WindowsPowerShell\v1.0\powershell.exe"),
                 os.path.join(os.environ.get("SystemRoot", r"C:\Windows"),
                              r"SysWOW64\WindowsPowerShell\v1.0\powershell.exe")):
        if os.path.exists(cand):
            return cand
    return ""


def word_exact_pages(paths, timeout=900):
    """用本机 Word（COM，经 PowerShell）精确统计各文档页数，含旧版 .doc。

    实际是逐份打开→重排版→ComputeStatistics(2)，所以拿到的是真实分页，而不是
    文档里保存的缓存页数。返回 {路径: 页数 或 None}；本机没有 Word / 无 PowerShell 时
    抛 RuntimeError，由调用方回退到缓存页数。
    """
    paths = [os.path.abspath(p) for p in paths]
    if not paths:
        return {}
    ps = _powershell_exe()
    if not ps:
        raise RuntimeError("本机没有找到 PowerShell，无法调用 Word 统计页数")
    tmpdir = tempfile.mkdtemp(prefix="wordpages_")
    list_file = os.path.join(tmpdir, "list.txt")
    script_file = os.path.join(tmpdir, "pages.ps1")
    with open(list_file, "w", encoding="utf-8") as f:
        f.write("\n".join(paths))
    with open(script_file, "w", encoding="utf-8-sig") as f:
        f.write(_WORD_PAGES_PS.replace("{LIST}", list_file))
    try:
        proc = subprocess.run([ps, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                               "-File", script_file],
                              capture_output=True, timeout=timeout,
                              creationflags=(0x08000000 if os.name == "nt" else 0))
    except FileNotFoundError:
        raise RuntimeError("PowerShell 无法启动")
    except subprocess.TimeoutExpired:
        raise RuntimeError("调用 Word 统计页数超时（%d 秒），可关掉 Word 后重试" % timeout)
    out = (proc.stdout or b"").decode("utf-8", "replace")
    if "PAGES" not in out and "ERR" not in out:
        err = (proc.stderr or b"").decode("utf-8", "replace").strip()
        raise RuntimeError("调用 Word 失败，本机可能没装 Microsoft Word：%s" % (err[:200] or "无输出"))
    result = {p: None for p in paths}
    for line in out.splitlines():
        parts = line.strip().split("\t")
        if len(parts) >= 3 and parts[0] == "PAGES" and parts[1].isdigit() and parts[2].isdigit():
            idx = int(parts[1]) - 1
            if 0 <= idx < len(paths):
                result[paths[idx]] = int(parts[2])
    return result


def export_file_list(folder, recursive=True, output="", progress_cb=None, exact_word_pages=False):
    """把文件夹（含子文件夹）里所有文件导出成一张「文件信息列表」xlsx。

    表里既有改名用的「修改后的文件名」，也有报价用的「文件页数」（PDF 精确读页数，
    Word 读 docProps/app.xml 里保存的页数），末尾一行合计。exact_word_pages=True 时
    先调本机 Word 精确统计 Word 页数（含 .doc），失败自动回退缓存值。
    返回 {"folder","output","files","rows","total_pages","total_size_kb",
          "page_read_failed","exact_word","exact_note"}。
    """
    if not os.path.isdir(folder):
        raise FileNotFoundError("找不到文件夹：%s" % folder)
    paths = []
    if recursive:
        for base, _dirs, files in os.walk(folder):
            for name in files:
                if not name.startswith("~$") and not name.startswith("文件信息列表_"):
                    paths.append(os.path.join(base, name))
    else:
        for name in os.listdir(folder):
            p = os.path.join(folder, name)
            if os.path.isfile(p) and not name.startswith("~$") and not name.startswith("文件信息列表_"):
                paths.append(p)
    paths.sort()
    import datetime
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    rows = []
    total = len(paths)
    for i, p in enumerate(paths, 1):
        name = os.path.basename(p)
        stem, ext = os.path.splitext(name)
        try:
            st = os.stat(p)
            size_kb = round(st.st_size / 1024.0, 2)
            mtime = datetime.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            size_kb, mtime = 0.0, ""
        low = ext.lower()
        pages = None
        if low == ".pdf":
            pages = _pdf_page_count(p)
        elif low == ".docx":
            pages = _docx_page_count(p)
        rows.append({"no": i, "stem": stem, "ext": ext, "size_kb": size_kb,
                     "mtime": mtime, "path": p, "pages": pages})
        if progress_cb:
            try:
                progress_cb(i, total, p)
            except Exception:
                pass
    if not output:
        output = os.path.join(folder, "文件信息列表_%s.xlsx"
                              % datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
    exact_word, exact_note = False, ""
    if exact_word_pages:
        word_paths = [r["path"] for r in rows if r["ext"].lower() in (".docx", ".doc")]
        if word_paths:
            if progress_cb:
                try:
                    progress_cb(total, total, "正在调用本机 Word 精确统计页数…")
                except Exception:
                    pass
            try:
                exact = word_exact_pages(word_paths)
                for r in rows:
                    if r["path"] in exact and exact[r["path"]]:
                        r["pages"] = exact[r["path"]]
                        r["exact"] = True
                exact_word = True
            except Exception as e:
                exact_note = str(e)
    total_pages = sum(r["pages"] for r in rows if r["pages"])
    total_size = round(sum(r["size_kb"] for r in rows), 2)
    page_failed = sum(1 for r in rows if r["ext"].lower() == ".pdf" and r["pages"] is None)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "文件信息列表"
    headers = ["序号", "文件名（不带扩展名）", "修改后的文件名（不带扩展名）",
               "扩展名", "文件页数", "文件大小(KB)", "修改日期", "文件路径"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # 需要用户填写的那一列表头标红，跟 iReg 小工具一致
    ws.cell(row=1, column=3).font = Font(bold=True, color="FF0000")
    for r in rows:
        ws.append([r["no"], r["stem"], "", r["ext"],
                   r["pages"] if r["pages"] is not None else "", r["size_kb"], r["mtime"], r["path"]])
    last = ws.max_row + 1
    ws.cell(row=last, column=1, value="合计")
    ws.cell(row=last, column=2, value="%d 个文件" % len(rows))
    ws.cell(row=last, column=5, value=total_pages)
    ws.cell(row=last, column=6, value=total_size)
    for c in ws[last]:
        c.font = Font(bold=True)
        c.fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    widths = [6, 44, 30, 8, 10, 13, 20, 70]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    wb.save(output)
    return {"folder": folder, "output": output, "files": len(rows), "rows": rows,
            "total_pages": total_pages, "total_size_kb": total_size,
            "page_read_failed": page_failed,
            "exact_word": exact_word, "exact_note": exact_note}


_WIN_BAD_NAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def rename_by_list(list_path, dry_run=False):
    """按「文件信息列表」xlsx 里填写的「修改后的文件名」批量重命名（扩展名保持不变）。

    只处理填写了且与原名不同的行；遇到非法文件名、重名、文件不存在一律跳过并写明原因。
    返回 {"list_file","scanned","renamed","skipped","unchanged","report","dry_run"}。
    """
    if not os.path.isfile(list_path):
        raise FileNotFoundError("找不到文件列表：%s" % list_path)
    wb = openpyxl.load_workbook(list_path)
    ws = wb.active
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]

    def col_of(prefix):
        for idx, h in enumerate(header):
            if h.startswith(prefix):
                return idx
        return -1

    i_stem = col_of("文件名（不带扩展名）")
    i_new = col_of("修改后的文件名")
    i_ext = col_of("扩展名")
    i_path = col_of("文件路径")
    if min(i_stem, i_new, i_path) < 0:
        raise ValueError("文件列表格式不对：缺少「文件名（不带扩展名）」「修改后的文件名」「文件路径」列。请先用本工具重新生成列表。")

    scanned = 0
    renamed, skipped, rows = [], [], []
    unchanged = 0
    planned = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None:
            continue
        old_stem = row[i_stem]
        old_path = row[i_path]
        if not old_path:
            continue
        scanned += 1
        old_path = str(old_path).strip()
        old_name = os.path.basename(old_path)
        raw_new = row[i_new]
        new_stem = "" if raw_new is None else str(raw_new).strip()
        if not new_stem:
            unchanged += 1
            continue
        if new_stem == str(old_stem or "").strip():
            unchanged += 1
            continue
        ext = os.path.splitext(old_name)[1]
        if i_ext >= 0 and row[i_ext]:
            ext = str(row[i_ext]).strip()
            if ext and not ext.startswith("."):
                ext = "." + ext
        if _WIN_BAD_NAME.search(new_stem) or new_stem.rstrip(" .") != new_stem:
            skipped.append({"path": old_path, "reason": "新文件名含 Windows 不允许的字符或结尾是点/空格"})
            rows.append({"result": "重命名失败：新文件名不合法", "old_name": old_name,
                         "new_name": new_stem + ext, "old_path": old_path,
                         "new_path": os.path.join(os.path.dirname(old_path), new_stem + ext)})
            continue
        if not os.path.exists(old_path):
            skipped.append({"path": old_path, "reason": "原文件不存在（可能已改名或已移动）"})
            rows.append({"result": "重命名失败：原文件不存在", "old_name": old_name,
                         "new_name": new_stem + ext, "old_path": old_path,
                         "new_path": os.path.join(os.path.dirname(old_path), new_stem + ext)})
            continue
        new_path = os.path.join(os.path.dirname(old_path), new_stem + ext)
        key = os.path.normcase(new_path)
        if os.path.exists(new_path) and os.path.normcase(old_path) != key:
            skipped.append({"path": old_path, "reason": "目标文件已存在，未覆盖"})
            rows.append({"result": "重命名失败：已存在同名文件", "old_name": old_name,
                         "new_name": new_stem + ext, "old_path": old_path, "new_path": new_path})
            continue
        if key in planned:
            skipped.append({"path": old_path, "reason": "与本批另一个文件重名"})
            rows.append({"result": "重命名失败：与本批其他文件重名", "old_name": old_name,
                         "new_name": new_stem + ext, "old_path": old_path, "new_path": new_path})
            continue
        planned.add(key)
        if dry_run:
            renamed.append({"src": old_path, "dst": new_path})
            rows.append({"result": "将重命名（预览）", "old_name": old_name,
                         "new_name": new_stem + ext, "old_path": old_path, "new_path": new_path})
            continue
        try:
            os.rename(old_path, new_path)
            renamed.append({"src": old_path, "dst": new_path})
            rows.append({"result": "重命名成功", "old_name": old_name,
                         "new_name": new_stem + ext, "old_path": old_path, "new_path": new_path})
        except OSError as e:
            skipped.append({"path": old_path, "reason": "重命名失败：%s" % e})
            rows.append({"result": "重命名失败：%s" % e, "old_name": old_name,
                         "new_name": new_stem + ext, "old_path": old_path, "new_path": new_path})

    report = ""
    if rows and not dry_run:
        try:
            report = _write_rename_report(os.path.dirname(os.path.abspath(list_path)), rows)
        except Exception:
            report = ""
    return {"list_file": list_path, "scanned": scanned, "renamed": renamed, "skipped": skipped,
            "unchanged": unchanged, "report": report, "dry_run": dry_run}


def batch_ectd_rename(folder, recursive=True, dry_run=False, lower_only=False):
    """按电子申报命名规范批量重命名文件（只改文件名，不动文件内容）。

    返回 {"folder","scanned","renamed","skipped","unchanged","report","dry_run"}；
    report 是生成的 重命名结果_*.xlsx 路径（预览模式不生成）。
    """
    if not os.path.isdir(folder):
        raise FileNotFoundError("找不到文件夹：%s" % folder)
    scanned = 0
    renamed, skipped = [], []
    unchanged = 0
    rows = []
    planned = set()          # 本批已占用的目标路径（按 Windows 口径忽略大小写）

    def iter_files():
        if recursive:
            for base, _dirs, files in os.walk(folder):
                for name in files:
                    yield os.path.join(base, name)
        else:
            for name in os.listdir(folder):
                p = os.path.join(folder, name)
                if os.path.isfile(p):
                    yield p

    for p in sorted(iter_files()):
        name = os.path.basename(p)
        if name.startswith("~$") or name.startswith("重命名结果_"):
            continue
        scanned += 1
        new_name, _stem, _ext = ectd_clean_name(name, lower_only=lower_only)
        d = os.path.dirname(p)
        new_path = os.path.join(d, new_name)
        if new_name == name:
            unchanged += 1
            rows.append({"result": "无需重命名", "old_name": name, "new_name": name,
                         "old_path": p, "new_path": p})
            continue
        key = os.path.normcase(new_path)
        if os.path.exists(new_path) and os.path.normcase(p) != key:
            skipped.append({"path": p, "reason": "已存在同名文件，未覆盖"})
            rows.append({"result": "重命名失败：已存在同名文件", "old_name": name,
                         "new_name": new_name, "old_path": p, "new_path": new_path})
            continue
        if key in planned:
            skipped.append({"path": p, "reason": "与本批另一个文件重名"})
            rows.append({"result": "重命名失败：与本批其他文件重名", "old_name": name,
                         "new_name": new_name, "old_path": p, "new_path": new_path})
            continue
        planned.add(key)
        if dry_run:
            renamed.append({"src": p, "dst": new_path})
            rows.append({"result": "将重命名（预览）", "old_name": name, "new_name": new_name,
                         "old_path": p, "new_path": new_path})
            continue
        try:
            os.rename(p, new_path)
            renamed.append({"src": p, "dst": new_path})
            rows.append({"result": "重命名成功", "old_name": name, "new_name": new_name,
                         "old_path": p, "new_path": new_path})
        except OSError as e:
            skipped.append({"path": p, "reason": "重命名失败：%s" % e})
            rows.append({"result": "重命名失败：%s" % e, "old_name": name, "new_name": new_name,
                         "old_path": p, "new_path": new_path})

    report = ""
    if rows and not dry_run:
        try:
            report = _write_rename_report(folder, rows)
        except Exception:
            report = ""
    return {"folder": folder, "scanned": scanned, "renamed": renamed, "skipped": skipped,
            "unchanged": unchanged, "report": report, "dry_run": dry_run}


def batch_add_affix(folder, prefix="", suffix="", recursive=True, dry_run=False):
    """给文件名批量加前缀 / 后缀（加在扩展名之前，扩展名与大小写原样不动）。

    返回与 batch_ectd_rename 相同结构；前缀和后缀都为空时报错。
    """
    prefix = (prefix or "").strip()
    suffix = (suffix or "").strip()
    if not prefix and not suffix:
        raise ValueError("请至少填写前缀或后缀")
    if not os.path.isdir(folder):
        raise FileNotFoundError("找不到文件夹：%s" % folder)
    scanned = 0
    renamed, skipped, rows = [], [], []
    planned = set()

    def iter_files():
        if recursive:
            for base, _dirs, files in os.walk(folder):
                for name in files:
                    yield os.path.join(base, name)
        else:
            for name in os.listdir(folder):
                p = os.path.join(folder, name)
                if os.path.isfile(p):
                    yield p

    for p in sorted(iter_files()):
        name = os.path.basename(p)
        if name.startswith("~$") or name.startswith("重命名结果_"):
            continue
        scanned += 1
        stem, ext = os.path.splitext(name)
        new_name = prefix + stem + suffix + ext
        new_path = os.path.join(os.path.dirname(p), new_name)
        key = os.path.normcase(new_path)
        if os.path.exists(new_path) and os.path.normcase(p) != key:
            skipped.append({"path": p, "reason": "已存在同名文件，未覆盖"})
            rows.append({"result": "重命名失败：已存在同名文件", "old_name": name,
                         "new_name": new_name, "old_path": p, "new_path": new_path})
            continue
        if key in planned:
            skipped.append({"path": p, "reason": "与本批另一个文件重名"})
            rows.append({"result": "重命名失败：与本批其他文件重名", "old_name": name,
                         "new_name": new_name, "old_path": p, "new_path": new_path})
            continue
        planned.add(key)
        if dry_run:
            renamed.append({"src": p, "dst": new_path})
            rows.append({"result": "将重命名（预览）", "old_name": name, "new_name": new_name,
                         "old_path": p, "new_path": new_path})
            continue
        try:
            os.rename(p, new_path)
            renamed.append({"src": p, "dst": new_path})
            rows.append({"result": "重命名成功", "old_name": name, "new_name": new_name,
                         "old_path": p, "new_path": new_path})
        except OSError as e:
            skipped.append({"path": p, "reason": "重命名失败：%s" % e})
            rows.append({"result": "重命名失败：%s" % e, "old_name": name, "new_name": new_name,
                         "old_path": p, "new_path": new_path})

    report = ""
    if rows and not dry_run:
        try:
            report = _write_rename_report(folder, rows)
        except Exception:
            report = ""
    return {"folder": folder, "scanned": scanned, "renamed": renamed, "skipped": skipped,
            "unchanged": 0, "report": report, "dry_run": dry_run}


def _docx_text(path):
    """取出 .docx 的正文文字：所有段落 + 所有表格单元格（含嵌套表格）。"""
    from docx import Document
    doc = Document(path)
    parts = [p.text for p in doc.paragraphs]

    def walk_tables(tables, depth=0):
        if depth > 5:
            return
        for tb in tables:
            for row in tb.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        parts.append(p.text)
                    walk_tables(cell.tables, depth + 1)

    walk_tables(doc.tables)
    return "\n".join(parts)


def count_text_metrics(text):
    """按软件统一口径统计一段文字：字符数（不含空白）、中文字、英文词、数字串、合计字数。"""
    text = text or ""
    chars = len(re.sub(r"\s", "", text))
    cjk = len(_CJK_RE.findall(text))
    words = len(_WORD_RE.findall(text))
    nums = len(_NUM_RE.findall(text))
    return {"chars": chars, "cjk": cjk, "words": words, "nums": nums,
            "total": cjk + words + nums}


def batch_count_chars(folder, recursive=True, output="", progress_cb=None, exact_word_pages=False):
    """统计文件夹（含子文件夹）里所有 .docx / .pdf 的字符数与页数，汇总成一张 xlsx。

    progress_cb(index, total, path) 用于界面进度；exact_word_pages=True 时先调本机 Word
    精确统计 Word 页数。返回 {"folder","output","files","rows","sum_chars","sum_total",
    "sum_size_kb","sum_pages","failed","exact_word","exact_note"}。
    """
    if not os.path.isdir(folder):
        raise FileNotFoundError("找不到文件夹：%s" % folder)
    paths = []
    exts = (".docx", ".pdf")
    if recursive:
        for base, _dirs, files in os.walk(folder):
            for name in files:
                if name.lower().endswith(exts) and not name.startswith("~$"):
                    paths.append(os.path.join(base, name))
    else:
        for name in os.listdir(folder):
            p = os.path.join(folder, name)
            if os.path.isfile(p) and name.lower().endswith(exts) and not name.startswith("~$"):
                paths.append(p)
    paths.sort()
    rows, failed = [], []
    sum_chars = sum_total = 0.0
    sum_size = 0.0
    for i, p in enumerate(paths):
        kind = "Word" if p.lower().endswith(".docx") else "PDF"
        note = ""
        metrics = {"chars": 0, "cjk": 0, "words": 0, "nums": 0, "total": 0}
        try:
            if kind == "Word":
                text = _docx_text(p)
            else:
                text = "\n".join(_extract_all_text(p, PdfReader(p)))
            metrics = count_text_metrics(text)
        except Exception as e:
            note = "读取失败：%s" % e
            failed.append({"path": p, "reason": note})
        try:
            st = os.stat(p)
            size_kb = round(st.st_size / 1024.0, 2)
            mtime = __import__("datetime").datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            size_kb, mtime = 0.0, ""
        sum_size += size_kb
        sum_chars += metrics["chars"]
        sum_total += metrics["total"]
        rows.append({"name": os.path.basename(p), "path": p, "kind": kind, "size_kb": size_kb,
                     "mtime": mtime, "chars": metrics["chars"], "cjk": metrics["cjk"],
                     "words": metrics["words"], "nums": metrics["nums"],
                     "total": metrics["total"], "note": note,
                     "pages": (_pdf_page_count(p) if kind == "PDF" else _docx_page_count(p))})
        if progress_cb:
            try:
                progress_cb(i + 1, len(paths), p)
            except Exception:
                pass

    if not output:
        import datetime
        output = os.path.join(folder, "文件字数统计_%s.xlsx" % datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
    exact_word, exact_note = False, ""
    if exact_word_pages:
        word_paths = [r["path"] for r in rows if r["kind"] == "Word"]
        if word_paths:
            if progress_cb:
                try:
                    progress_cb(len(rows), len(rows), "正在调用本机 Word 精确统计页数…")
                except Exception:
                    pass
            try:
                exact = word_exact_pages(word_paths)
                for r in rows:
                    if r["path"] in exact and exact[r["path"]]:
                        r["pages"] = exact[r["path"]]
                exact_word = True
            except Exception as e:
                exact_note = str(e)
    sum_pages = sum(r["pages"] for r in rows if r["pages"])
    if rows:
        from openpyxl.styles import Font, Alignment, PatternFill
        from openpyxl.utils import get_column_letter
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "文件字数统计"
        headers = ["文件名", "文件路径", "类型", "文件页数", "文件大小(KB)", "修改日期",
                   "字符数", "中文字", "英文词", "数字串", "合计字数", "备注"]
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            c.alignment = Alignment(horizontal="center", vertical="center")
        for r in rows:
            ws.append([r["name"], r["path"], r["kind"],
                       r["pages"] if r["pages"] is not None else "", r["size_kb"], r["mtime"],
                       r["chars"], r["cjk"], r["words"], r["nums"], r["total"], r["note"]])
        ws.append(["合计 %d 个文件" % len(rows), "", "", sum_pages, round(sum_size, 2), "",
                   int(sum_chars), "", "", "", int(sum_total), ""])
        for c in ws[ws.max_row]:
            c.font = Font(bold=True)
        widths = [46, 62, 8, 10, 13, 20, 10, 10, 10, 10, 10, 28]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        wb.save(output)

    return {"folder": folder, "output": output if rows else "", "files": len(rows), "rows": rows,
            "sum_chars": int(sum_chars), "sum_total": int(sum_total),
            "sum_size_kb": round(sum_size, 2), "sum_pages": sum_pages, "failed": failed,
            "exact_word": exact_word, "exact_note": exact_note}


# ----------------------------------------------------------------------------
# 11. PDF 统计（字数 / 结构）
# ----------------------------------------------------------------------------
_CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
_WORD_RE = re.compile(r"[A-Za-z]+(?:['\u2019\-][A-Za-z]+)*")
_NUM_RE = re.compile(r"\d+(?:[.,:/]\d+)*")


def _extract_all_text(pdf_path, reader, progress_cb=None):
    """逐页取文字：优先用 PyMuPDF 加速（若环境里有），否则退回 pypdf。"""
    texts = []
    fitz_doc = None
    try:
        import pymupdf as _fitz  # 可选加速，未安装时走 pypdf
        fitz_doc = _fitz.open(pdf_path)
    except Exception:
        fitz_doc = None
    n = len(reader.pages)
    try:
        for i in range(n):
            t = ""
            if fitz_doc is not None:
                try:
                    t = fitz_doc[i].get_text("text")
                except Exception:
                    t = ""
            if not t:
                try:
                    t = reader.pages[i].extract_text() or ""
                except Exception:
                    t = ""
            texts.append(t)
            if progress_cb:
                progress_cb(i + 1, n)
    finally:
        if fitz_doc is not None:
            try:
                fitz_doc.close()
            except Exception:
                pass
    return texts


def _page_size_label(width, height):
    w, h = round(float(width), 1), round(float(height), 1)
    for name, (pw, ph) in PAGE_SIZES.items():
        if (abs(w - pw) < 2 and abs(h - ph) < 2) or (abs(h - pw) < 2 and abs(w - ph) < 2):
            return "%s（%g×%g pt）" % (name, w, h)
    if abs(w - 595) < 3 and abs(h - 420) < 3:
        return "A5（%g×%g pt）" % (w, h)
    return "%g×%g pt" % (w, h)


def _collect_images(xobj_dict, counter, img_ids, stack=None, depth=0):
    """递归统计 XObject 资源里的图片（含 Form XObject 内嵌，可多层嵌套）。

    口径：images = 逐页展开资源后的图片引用次数——页面 /XObject 里每个 /Image 计 1 次，
    每个 /Form 每出现 1 次就把它的内部图片各计 1 次（同一 Form 被多页引用、或同页多个
    资源名指向同一 Form，分别计数）；unique_images 按图片对象身份去重。
    stack 只记录「当前展开路径」上的 Form（进入加、退出删），既挡循环引用，又不挡正常复用。
    """
    if depth > 8 or not isinstance(xobj_dict, DictionaryObject):
        return
    if stack is None:
        stack = set()
    for key in xobj_dict:
        try:
            ref = xobj_dict.raw_get(key)
            obj = ref.get_object() if hasattr(ref, "get_object") else ref
        except Exception:
            continue
        if not isinstance(obj, DictionaryObject):
            continue
        subtype = str(obj.get(NameObject("/Subtype"), ""))
        if subtype == "/Image":
            counter[0] += 1
            _idnum = getattr(ref, "idnum", None)
            if _idnum is not None:   # 同一图片对象换资源名仍是同一张
                img_ids.add((_idnum, getattr(ref, "generation", None)))
            else:
                img_ids.add(("direct", id(obj)))
        elif subtype == "/Form":
            _idnum = getattr(ref, "idnum", None)
            rid = ((_idnum, getattr(ref, "generation", None)) if _idnum is not None
                   else ("direct", id(obj)))
            if rid in stack:         # 仅挡当前路径上的循环引用
                continue
            try:
                res_obj = obj.get(NameObject("/Resources"))
                res_obj = res_obj.get_object() if hasattr(res_obj, "get_object") else res_obj
                sub = res_obj.get(NameObject("/XObject")) if isinstance(res_obj, DictionaryObject) else None
                sub = sub.get_object() if hasattr(sub, "get_object") else sub
            except Exception:
                sub = None
            stack.add(rid)
            _collect_images(sub, counter, img_ids, stack, depth + 1)
            stack.discard(rid)


def pdf_statistics(pdf_path, progress_cb=None):
    """统计 PDF 的字数与结构信息（页数、图片、字体、书签、链接、注释、表单、JS 等）。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    # 文件头里的版本号（如 %PDF-1.7）
    version = ""
    try:
        with open(pdf_path, "rb") as f:
            head = f.read(16).decode("latin-1", "ignore")
        m = re.search(r"%PDF-(\d\.\d)", head)
        if m:
            version = m.group(1)
    except Exception:
        pass

    reader = PdfReader(pdf_path)
    n_pages = len(reader.pages)
    texts = _extract_all_text(pdf_path, reader, progress_cb=progress_cb)
    raw = "\n".join(texts)

    cn = len(_CJK_RE.findall(raw))
    words = len(_WORD_RE.findall(raw))
    nums = len(_NUM_RE.findall(raw))
    letters = len(re.findall(r"[A-Za-z]", raw))
    digits = len(re.findall(r"\d", raw))
    total_chars = len(raw)
    nonspace_chars = len(re.sub(r"\s", "", raw))
    per_page_words = []
    for t in texts:
        per_page_words.append(len(_CJK_RE.findall(t)) + len(_WORD_RE.findall(t)) + len(_NUM_RE.findall(t)))

    # 页面尺寸分布
    sizes = {}
    for page in reader.pages:
        try:
            mb = page.mediabox
            label = _page_size_label(mb.width, mb.height)
        except Exception:
            label = "未知"
        sizes[label] = sizes.get(label, 0) + 1

    # 图片 / 字体 / 注释 / 链接 / 表单
    img_total = 0
    img_ids = set()
    fonts = set()
    annot_total = 0
    link_total = 0
    field_total = 0

    def count_fields(fields, depth=0):
        nonlocal field_total
        if fields is None or depth > 20:
            return
        try:
            arr = fields.get_object() if hasattr(fields, "get_object") else fields
            items = list(arr)
        except Exception:
            return
        for ref in items:
            try:
                f = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if isinstance(f, DictionaryObject):
                field_total += 1
                count_fields(f.get(NameObject("/Kids")), depth + 1)

    for page in reader.pages:
        try:
            res = page.get(NameObject("/Resources"))
            res = res.get_object() if hasattr(res, "get_object") else res
        except Exception:
            res = None
        if isinstance(res, DictionaryObject):
            xo = res.get(NameObject("/XObject"))
            try:
                xo = xo.get_object() if hasattr(xo, "get_object") else xo
            except Exception:
                xo = None
            if isinstance(xo, DictionaryObject):
                _cnt = [img_total]
                _collect_images(xo, _cnt, img_ids)   # 含 Form XObject 内嵌图片
                img_total = _cnt[0]
            fo = res.get(NameObject("/Font"))
            try:
                fo = fo.get_object() if hasattr(fo, "get_object") else fo
            except Exception:
                fo = None
            if isinstance(fo, DictionaryObject):
                for key in fo:
                    try:
                        fobj = fo.raw_get(key)
                        fobj = fobj.get_object() if hasattr(fobj, "get_object") else fobj
                        name = str(fobj.get(NameObject("/BaseFont"), "") or "")
                    except Exception:
                        continue
                    if name:
                        fonts.add(name.lstrip("/"))
        annots = _strict_get_annots(page)
        annot_total += len(annots)
        for ref in annots:
            try:
                a = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if isinstance(a, DictionaryObject) and str(a.get(NameObject("/Subtype"), "")) == "/Link":
                link_total += 1

    cat = _root_dict(reader)
    acro = cat.get(NameObject("/AcroForm")) if cat is not None else None
    if acro is not None:
        try:
            af = acro.get_object() if hasattr(acro, "get_object") else acro
            if isinstance(af, DictionaryObject):
                count_fields(af.get(NameObject("/Fields")))
        except Exception:
            pass

    has_js = _count_js_left(reader) > 0
    try:
        bookmarks = len(_flatten_outline(reader))
    except Exception:
        bookmarks = 0

    stats = {
        "pdf": pdf_path,
        "file_size": os.path.getsize(pdf_path),
        "pdf_version": version or "未知",
        "encrypted": bool(getattr(reader, "is_encrypted", False)),
        "pages": n_pages,
        "page_sizes": sorted(sizes.items(), key=lambda kv: -kv[1]),
        "word_count": cn + words + nums,
        "chinese_chars": cn,
        "english_words": words,
        "number_units": nums,
        "latin_letters": letters,
        "digit_chars": digits,
        "total_chars": total_chars,
        "nonspace_chars": nonspace_chars,
        "avg_words_per_page": (cn + words + nums) / float(n_pages) if n_pages else 0.0,
        "max_page_words": max(per_page_words) if per_page_words else 0,
        "min_page_text_pages": sum(1 for x in per_page_words if x == 0),
        "images": img_total,
        "unique_images": len(img_ids),
        "fonts": sorted(fonts),
        "bookmarks": bookmarks,
        "links": link_total,
        "annots": annot_total,
        "fields": field_total,
        "has_js": has_js,
    }
    stats["report_text"] = format_statistics_report(stats)
    return stats


def format_statistics_report(st):
    def hsize(n):
        if n >= 1024 * 1024:
            return "%.1f MB" % (n / 1024.0 / 1024.0)
        if n >= 1024:
            return "%.1f KB" % (n / 1024.0)
        return "%d B" % n

    lines = []
    lines.append("图谱添加小工具 · PDF 统计报告")
    lines.append("=" * 52)
    lines.append("文件：%s" % st["pdf"])
    lines.append("页数：%d" % st["pages"])
    lines.append("文件大小：%s" % hsize(st["file_size"]))
    lines.append("PDF 版本：%s" % st["pdf_version"])
    lines.append("加密：%s" % ("是（可能限制复制/统计）" if st["encrypted"] else "否"))
    if st["page_sizes"]:
        lines.append("页面尺寸：" + "；".join("%s %d 页" % (label, cnt) for label, cnt in st["page_sizes"][:6]))
    lines.append("")
    lines.append("一、字数统计（Word 口径：中文按字、英文按词、数字按串）")
    lines.append("  总字数：%d" % st["word_count"])
    lines.append("  中文字符：%d" % st["chinese_chars"])
    lines.append("  英文单词：%d" % st["english_words"])
    lines.append("  数字串：%d" % st["number_units"])
    lines.append("  平均每页字数：%.1f" % st["avg_words_per_page"])
    lines.append("  单页最多字数：%d    无文字页：%d 页" % (st["max_page_words"], st["min_page_text_pages"]))
    lines.append("  字母字符：%d    数字字符：%d" % (st["latin_letters"], st["digit_chars"]))
    lines.append("  总字符数（含空格）：%d    不含空格：%d" % (st["total_chars"], st["nonspace_chars"]))
    lines.append("")
    lines.append("二、结构统计")
    lines.append("  图片：%d 处（去重 %d 张）" % (st["images"], st["unique_images"]))
    lines.append("  字体：%d 种%s" % (len(st["fonts"]), ("——" + "、".join(st["fonts"][:8]) + ("…" if len(st["fonts"]) > 8 else "")) if st["fonts"] else ""))
    lines.append("  书签：%d 条" % st["bookmarks"])
    lines.append("  链接注解：%d 条" % st["links"])
    lines.append("  注释总数：%d 条" % st["annots"])
    lines.append("  表单域：%d 个" % st["fields"])
    lines.append("  JavaScript：%s" % ("有（可用“一键删除 JavaScript”清理）" if st["has_js"] else "无"))
    return "\n".join(lines) + "\n"

# ----------------------------------------------------------------------------
# 12. 文档规范化：PDF 版本 / 打开视图 / 快速网页浏览
# ----------------------------------------------------------------------------
LAYOUT_CHOICES = {
    "single": ("单页", "/SinglePage"),
    "one_column": ("连续滚动", "/OneColumn"),
    "two_left": ("双栏（奇数页在左）", "/TwoColumnLeft"),
    "two_right": ("双栏（奇数页在右）", "/TwoColumnRight"),
}


def _is_linearized(pdf_path):
    """粗判文件是否线性化（快速网页浏览）：文件头 4KB 内是否有 /Linearized 标记。"""
    try:
        with open(pdf_path, "rb") as f:
            head = f.read(4096)
    except OSError:
        return False
    return b"/Linearized" in head


def _open_action_page_index(reader):
    """返回 /OpenAction 指向的页索引（0 起），判断不了返回 None。"""
    try:
        act = reader.trailer["/Root"].get("/OpenAction")
    except Exception:
        return None
    if act is None:
        return None
    act = act.get_object() if hasattr(act, "get_object") else act
    if isinstance(act, ArrayObject) and len(act) >= 1:
        ref = act[0]
        try:
            for i, page in enumerate(reader.pages):
                if page.indirect_reference == ref:
                    return i
        except Exception:
            return None
    return None


def doc_overview(pdf_path):
    """读取“文档规范化”相关现状（版本、打开视图、元数据、附件、注释、链接、书签）。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    root = reader.trailer["/Root"]
    ver = (reader.pdf_header or "").replace("%PDF-", "").strip()
    try:
        meta = reader.metadata
    except Exception:
        meta = None
    info_keys = list(meta.keys()) if meta else []
    try:
        attachments = sum(len(v) for v in (reader.attachments or {}).values())
    except Exception:
        attachments = 0
    annots = links = 0
    for page in reader.pages:
        for ref in _strict_get_annots(page):
            try:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
            except Exception:
                continue
            if not isinstance(annot, DictionaryObject):
                continue
            annots += 1
            if str(annot.get("/Subtype", "")) == "/Link":
                links += 1
    op = _open_action_page_index(reader)
    return {
        "version": ver or "未知",
        "linearized": _is_linearized(pdf_path),
        "page_layout": str(root.get("/PageLayout", "") or "") or "未设置",
        "page_mode": str(root.get("/PageMode", "") or "") or "未设置",
        "open_page": (op + 1) if op is not None else None,
        "info_keys": info_keys,
        "has_xmp": "/Metadata" in root,
        "attachments": attachments,
        "annots": annots,
        "links": links,
        "bookmarks": len(_walk_outline(reader)),
    }


def format_overview(ov):
    """把 doc_overview 的结果排成紧凑三行，供界面显示。"""
    lines = ["PDF 版本：%s%s　·　快速网页浏览：%s　·　页面布局：%s　·　导览标签：%s"
             % (ov["version"], "（已是 1.7）" if ov["version"] == "1.7" else "",
                "是" if ov["linearized"] else "否", ov["page_layout"], ov["page_mode"]),
             "打开页面：%s　·　文档说明：%s　·　文档标签(XMP)：%s"
             % ("第 %d 页" % ov["open_page"] if ov["open_page"] else "未指定",
                "%d 项（%s）" % (len(ov["info_keys"]), "、".join(ov["info_keys"][:6]))
                if ov["info_keys"] else "无",
                "有" if ov["has_xmp"] else "无"),
             "文档附件：%d 个　·　注释：%d 条（其中链接 %d 条）　·　书签：%d 条"
             % (ov["attachments"], ov["annots"], ov["links"], ov["bookmarks"])]
    return "\n".join(lines)


def set_pdf_version(pdf_path, out_path, target="1.7", only_noncompliant=False):
    """把 PDF 版本号写成 target（默认 1.7）。only_noncompliant=True 时已是目标版本则原样输出。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    target = str(target).strip().lstrip("vV").replace("PDF-", "")
    if not re.fullmatch(r"\d\.\d", target):
        raise ValueError("版本号应形如 1.7，收到：%s" % target)
    reader = PdfReader(pdf_path)
    cur = (reader.pdf_header or "").replace("%PDF-", "").strip() or "未知"
    changed = not (only_noncompliant and cur == target)
    writer = _clone_writer(pdf_path)
    writer.pdf_header = "%PDF-" + (target if changed else cur)
    _atomic_write(writer, out_path)
    return {"from": cur, "to": (target if changed else cur), "changed": changed, "target": target}


def set_open_view(pdf_path, out_path, page_layout="single", zoom_default=True,
                  first_page=True, show_bookmarks_panel=True,
                  zoom_mode=None, percent=100.0):
    """设置打开文档时的视图：页面布局、放大率、打开页、是否显示书签面板。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    writer = _clone_writer(pdf_path)
    root = writer._root_object
    res = {"page_layout": None, "page_mode": None, "open_page": None, "zoom": None}

    if page_layout:
        name = LAYOUT_CHOICES.get(page_layout, ("", "/SinglePage"))[1]
        root[NameObject("/PageLayout")] = NameObject(name)
        res["page_layout"] = name
    if show_bookmarks_panel:
        root[NameObject("/PageMode")] = NameObject("/UseOutlines")
        res["page_mode"] = "/UseOutlines"
    elif str(root.get(NameObject("/PageMode"), "")) == "/UseOutlines":
        root.pop(NameObject("/PageMode"), None)   # 取消勾选时清掉旧的“打开即显示书签面板”

    # 旧 /OpenAction 的缩放（数组第 5 项），zoom_default=False 时沿用
    old_zoom = None
    try:
        old = reader.trailer["/Root"].get("/OpenAction")
        old = old.get_object() if hasattr(old, "get_object") else old
        if isinstance(old, ArrayObject) and len(old) >= 5:
            z = old[4].get_object() if hasattr(old[4], "get_object") else old[4]
            if isinstance(z, NumberObject) and float(z) > 0:
                old_zoom = z
    except Exception:
        old_zoom = None

    if first_page or zoom_default or zoom_mode:
        idx = 0
        if not first_page:
            idx = _open_action_page_index(reader)
            idx = 0 if idx is None else idx
        idx = max(0, min(idx, len(writer.pages) - 1))
        if zoom_mode:
            root[NameObject("/OpenAction")] = zoom_dest(
                writer.pages[idx].indirect_reference, zoom_mode, percent)
            res["zoom"] = zoom_mode if zoom_mode != "百分比" else ("百分比 %g%%" % float(percent))
        else:
            zobj = NullObject() if zoom_default else (old_zoom if old_zoom is not None else NullObject())
            root[NameObject("/OpenAction")] = ArrayObject([
                writer.pages[idx].indirect_reference, NameObject("/XYZ"),
                NullObject(), NullObject(), zobj])
            res["zoom"] = "默认" if zoom_default else ("沿用" if old_zoom is not None else "默认")
        res["open_page"] = idx + 1
    _atomic_write(writer, out_path)
    return res


def _metadata_fingerprint(pdf_path):
    """取 /Info 说明、XMP 原始字节与页数，用于核对“线性化不改动元数据”。"""
    import pikepdf
    with pikepdf.open(pdf_path) as pdf:
        xmp = None
        if "/Metadata" in pdf.Root:
            try:
                xmp = bytes(pdf.Root.Metadata.read_bytes())
            except Exception:                         # noqa: BLE001
                xmp = b"<unreadable>"
        info = {}
        if pdf.docinfo:
            for key, val in pdf.docinfo.items():
                info[str(key)] = str(val)
        return {"xmp": xmp, "info": info, "pages": len(pdf.pages)}


def _linearize_with_pikepdf(pdf_path, out_path):
    """用内置的 pikepdf（QPDF 的 Python 绑定）做线性化，不需要本机装任何外部程序。

    fix_metadata_version=False 是关键：pikepdf 默认会按 PDF 版本“修正”XMP，
    遇到不规范的 XMP 会整段换成空模板，等于销毁元数据。关掉后 /Info 与 XMP
    原样带过，并在写完后用指纹核对一遍，防止静默改坏文档属性。
    """
    import pikepdf
    before = _metadata_fingerprint(pdf_path)
    pdf = pikepdf.open(pdf_path)
    try:
        pdf.save(out_path, linearize=True,
                 object_stream_mode=pikepdf.ObjectStreamMode.preserve,
                 fix_metadata_version=False)
    finally:
        pdf.close()
    after = _metadata_fingerprint(out_path)
    if after != before:
        diff = [k for k in ("pages", "info", "xmp") if after[k] != before[k]]
        raise RuntimeError("线性化后元数据发生变化（%s），已放弃该输出" % "、".join(diff))
    return "pikepdf（QPDF %s）" % pikepdf.__libqpdf_version__


def _linearize_with_qpdf_cli(pdf_path, out_path, timeout=600):
    """本机若已有 qpdf 命令行，则直接调用它（比内置引擎更“原味”）。"""
    exe = shutil.which("qpdf")
    if not exe:
        raise RuntimeError("本机没有 qpdf 命令")
    proc = subprocess.run([exe, "--linearize", "--object-streams=preserve", pdf_path, out_path],
                          capture_output=True, timeout=timeout)
    if proc.returncode != 0:
        msg = (proc.stderr or b"").decode("utf-8", "replace").strip()
        raise RuntimeError("qpdf 退出码 %d：%s" % (proc.returncode, msg[:300]))
    return "qpdf 命令行"


def linearize_pdf(pdf_path, out_path, timeout=600):
    """生成真正的“快速网页浏览（线性化）”PDF，不依赖 qpdf 等外部程序。

    依次尝试：内置 pikepdf 引擎 → 本机 qpdf 命令行。两者都不可用时抛出
    RuntimeError 说明原因与替代做法；成功时返回实际生效的引擎与文件大小。
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    if os.path.normcase(os.path.abspath(pdf_path)) == os.path.normcase(os.path.abspath(out_path)):
        raise ValueError("输出文件不能与源文件相同")

    errors = []
    engines = (("内置 pikepdf 引擎", lambda: _linearize_with_pikepdf(pdf_path, out_path)),
               ("qpdf 命令行", lambda: _linearize_with_qpdf_cli(pdf_path, out_path, timeout)))
    for name, run in engines:
        try:
            tool = run()
        except Exception as exc:                      # noqa: BLE001 - 逐级降级
            errors.append("%s：%s" % (name, str(exc).strip()[:120] or exc.__class__.__name__))
            continue
        if _is_linearized(out_path):
            return {"ok": True, "linearized": True, "tool": tool,
                    "size": os.path.getsize(out_path)}
        errors.append("%s：输出未被识别为线性化 PDF" % name)
        try:
            os.remove(out_path)
        except OSError:
            pass

    raise RuntimeError(
        "生成“快速网页浏览（线性化）”PDF 失败：\n- " + "\n- ".join(errors) + "\n"
        "程序已内置 pikepdf（QPDF）引擎，解压即用版正常情况下不需要另装软件；"
        "出现此提示通常是直接跑源码且未安装依赖，执行 pip install pikepdf 即可。\n"
        "手工替代：用 Acrobat Pro 打开文件，在“首选项 → 文档 → 保存设置”里勾选"
        "“保存时优化快速 Web 查看”，再执行“文件 → 另存为”。")


# 旧名称保留，避免已有脚本调用失效
linearize_with_qpdf = linearize_pdf


# ----------------------------------------------------------------------------
# 13. 元数据 / 附件 / 注释清理
# ----------------------------------------------------------------------------
def _annot_subtype(annot):
    try:
        return str(annot.get("/Subtype", ""))
    except Exception:
        return ""


def clean_document_metadata(pdf_path, out_path, drop_info=True, drop_xmp=True,
                            drop_attachments=True, drop_annotations=False,
                            keep_links=True):
    """清理文档说明(/Info)、文档标签(XMP /Metadata)、文档附件、PDF 注释。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    root = reader.trailer["/Root"]
    try:
        meta = reader.metadata
    except Exception:
        meta = None
    info_keys = list(meta.keys()) if meta else []
    try:
        att_names = sorted((reader.attachments or {}).keys())
    except Exception:
        att_names = []
    has_xmp = "/Metadata" in root

    removed = {"info": 0, "xmp": 0, "attachments": 0, "annotations": 0, "file_attachment_annots": 0}
    writer = _clone_writer(pdf_path)
    wroot = writer._root_object

    if drop_info and info_keys:
        writer._info = None
        removed["info"] = len(info_keys)
    if drop_xmp and "/Metadata" in wroot:
        wroot.pop(NameObject("/Metadata"), None)
        removed["xmp"] = 1

    if drop_attachments:
        names = wroot.get("/Names")
        names = names.get_object() if hasattr(names, "get_object") else names
        if isinstance(names, DictionaryObject) and "/EmbeddedFiles" in names:
            names.pop(NameObject("/EmbeddedFiles"), None)
            removed["attachments"] = len(att_names)
            if not names:  # 名称树空了就整块删掉
                wroot.pop(NameObject("/Names"), None)
        wroot.pop(NameObject("/AF"), None)
        for page in writer.pages:
            page.pop(NameObject("/AF"), None)
            annots = _strict_get_annots(page)
            if not annots:
                continue
            keep = []
            for ref in annots:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
                if _annot_subtype(annot) == "/FileAttachment":
                    removed["file_attachment_annots"] += 1
                    removed["attachments"] += 1
                else:
                    keep.append(ref)
            page[NameObject("/Annots")] = ArrayObject(keep)

    if drop_annotations:
        for page in writer.pages:
            annots = _strict_get_annots(page)
            if not annots:
                continue
            keep = []
            for ref in annots:
                annot = ref.get_object() if hasattr(ref, "get_object") else ref
                if keep_links and _annot_subtype(annot) == "/Link":
                    keep.append(ref)
                else:
                    removed["annotations"] += 1
            if keep:
                page[NameObject("/Annots")] = ArrayObject(keep)
            else:
                page.pop(NameObject("/Annots"), None)

    _atomic_write(writer, out_path)
    res = dict(removed)
    res["info_keys"] = info_keys
    res["attach_names"] = att_names
    res["changed"] = sum(v for k, v in removed.items())
    return res


def format_clean_report(res):
    """把 clean_document_metadata 的结果排成文字。"""
    lines = ["已清理："]
    lines.append("  文档说明 /Info：%s" % ("删除 %d 项（%s）" % (res["info"], "、".join(res["info_keys"][:8]))
                                          if res["info"] else "无"))
    lines.append("  文档标签 XMP：%s" % ("已删除" if res["xmp"] else "无"))
    att = res["attachments"]
    lines.append("  文档附件：%s" % ("删除 %d 个%s" % (att, ("（含注释型附件 %d 个）" % res["file_attachment_annots"]
                                                        if res["file_attachment_annots"] else "")) if att else "无"))
    lines.append("  PDF 注释：%s" % ("删除 %d 条" % res["annotations"] if res["annotations"] else "未处理"))
    if not res["changed"]:
        lines.append("  （没有可清理的内容，输出文件与原文件结构一致）")
    return "\n".join(lines)


# ----------------------------------------------------------------------------
# 14. 打开方式：链接 / 书签在新窗口打开
# ----------------------------------------------------------------------------
def _set_action_new_window(act):
    """给“外部目标文档”的动作字典打上 /NewWindow true，返回是否改动。

    仅 /GoToR、/GoToE 有 /NewWindow 语义；同文档的 /GoTo 会被阅读器忽略，返回 False。
    """
    if act is None:
        return False
    act = act.get_object() if hasattr(act, "get_object") else act
    if not isinstance(act, DictionaryObject):
        return False
    if str(act.get(NameObject("/S"), "") or "") not in ("/GoToR", "/GoToE"):
        return False
    act[NameObject("/NewWindow")] = BooleanObject(True)
    return True


def links_open_in_new_window(pdf_path, out_path):
    """把所有外部 /Link 链接设为“在新窗口中打开”（Acrobat / 福昕生效）。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    writer = _clone_writer(pdf_path)
    total = changed = actions = 0
    for page in writer.pages:
        for ref in _strict_get_annots(page):
            annot = ref.get_object() if hasattr(ref, "get_object") else ref
            if _annot_subtype(annot) != "/Link":
                continue
            total += 1
            if _set_action_new_window(annot.get("/A")):
                actions += 1
                changed += 1
    _atomic_write(writer, out_path)
    return {"total": total, "changed": changed, "actions": actions}


def bookmarks_open_in_new_window(pdf_path, out_path):
    """把外部目标书签设为“在新窗口中打开”。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    writer = _clone_writer(pdf_path)
    total = changed = actions = 0
    for _ref, item, _parent, _level in _walk_outline(writer):
        total += 1
        if _set_action_new_window(item.get("/A")):
            actions += 1
            changed += 1
    _atomic_write(writer, out_path)
    return {"total": total, "changed": changed, "actions": actions}


# ----------------------------------------------------------------------------
# 15. 删除所有链接和书签（危险操作，界面需二次确认）
# ----------------------------------------------------------------------------
def remove_all_links_and_bookmarks(pdf_path, out_path):
    """删除全部 /Link 链接注解和全部书签（/Outlines 整块移除），其它注释保留。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    links = sum(1 for page in reader.pages for ref in _strict_get_annots(page)
                if _annot_subtype(ref.get_object() if hasattr(ref, "get_object") else ref) == "/Link")
    bms = len(_walk_outline(reader))

    writer = _clone_writer(pdf_path)
    removed_links = 0
    for page in writer.pages:
        annots = _strict_get_annots(page)
        if not annots:
            continue
        keep = []
        for ref in annots:
            annot = ref.get_object() if hasattr(ref, "get_object") else ref
            if _annot_subtype(annot) == "/Link":
                removed_links += 1
            else:
                keep.append(ref)
        if keep:
            page[NameObject("/Annots")] = ArrayObject(keep)
        else:
            page.pop(NameObject("/Annots"), None)

    wroot = writer._root_object
    if "/Outlines" in wroot:
        wroot.pop(NameObject("/Outlines"), None)
    if "/PageMode" in wroot and str(wroot["/PageMode"]) == "/UseOutlines":
        wroot.pop(NameObject("/PageMode"), None)
    _atomic_write(writer, out_path)
    return {"links": removed_links, "bookmarks": bms, "links_before": links}

# ---------------------------------------------------------------------------
# 14. 页面整理：删除空白页
# ---------------------------------------------------------------------------
# 判定为“空白页”的条件（全部满足）：无文字、无注释/链接、无图像与表单对象、
# 内容流里的可见绘制操作不超过 draw_limit 个（q/Q/cm/W/n 这类不落墨的除外）。
_DRAW_OPS = frozenset((
    b"S", b"s", b"f", b"F", b"f*", b"B", b"B*", b"b", b"b*",
    b"l", b"m", b"c", b"v", b"y", b"sh", b"Do", b"BI", b"d0", b"d1",
))
_TOKEN = re.compile(rb"[A-Za-z*']+")


def _count_draw_ops(data):
    if not data:
        return 0
    return sum(1 for t in _TOKEN.findall(data) if t in _DRAW_OPS)


def _page_content_bytes(page):
    try:
        data = page.get_contents()
    except Exception:
        return b""
    if data is None:
        return b""
    try:
        return data.get_data() or b""
    except Exception:
        return b""


def _page_has_image_or_form(page):
    try:
        res = page.get("/Resources")
        res = res.get_object() if hasattr(res, "get_object") else res
        if not res:
            return False
        xo = res.get("/XObject")
        xo = xo.get_object() if hasattr(xo, "get_object") else xo
        if not xo:
            return False
        for key in xo.keys():
            obj = xo[key]
            obj = obj.get_object() if hasattr(obj, "get_object") else obj
            sub = str(obj.get("/Subtype", ""))
            if sub in ("/Image", "/Form"):
                return True
    except Exception:
        return True                    # 读不出资源就当作有内容，宁可不删
    return False


def _page_blank_reason(page, draw_limit=0):
    """返回 (是否空白, 原因)。draw_limit 为允许的可见绘制操作数；默认 0，
    即只要有 1 个落墨操作（矩形/线/渐变/内联图等）就不算空白页。"""
    try:
        txt = page.extract_text() or ""
    except Exception:
        txt = ""
    if txt.strip():
        return False, "有文字"
    if _strict_get_annots(page):
        return False, "有注释或链接"
    if _page_has_image_or_form(page):
        return False, "有图像或表单对象"
    data = _page_content_bytes(page)
    if not data.strip():
        return True, "内容流为空"
    if _count_draw_ops(data) > draw_limit:
        return False, "有矢量绘制"
    return True, "仅占位操作"


def _bookmark_target_pages(reader):
    """所有书签跳转到的页索引集合（删除空白页时保守跳过这些页）。"""
    idxs = set()
    try:
        root_outline = reader.trailer["/Root"].get("/Outlines")
        root_outline = root_outline.get_object() if hasattr(root_outline, "get_object") else root_outline
        if not root_outline:
            return idxs
        ref_map, id_map = _page_ref_maps(reader)
        stack = [root_outline]
        seen = 0
        while stack and seen < 20000:
            node = stack.pop()
            seen += 1
            node = node.get_object() if hasattr(node, "get_object") else node
            if not isinstance(node, DictionaryObject):
                continue
            dest = node.get("/Dest")
            if dest is None:
                act = node.get("/A")
                act = act.get_object() if hasattr(act, "get_object") else act
                if isinstance(act, DictionaryObject):
                    dest = act.get("/D")
            if dest is not None:
                try:
                    d = dest.get_object() if hasattr(dest, "get_object") else dest
                    if isinstance(d, (ArrayObject, list)) and d:
                        first = d[0].get_object() if hasattr(d[0], "get_object") else d[0]
                        ref = d[0] if hasattr(d[0], "indirect_reference") else None
                        if ref is not None:
                            key = (ref.idnum, ref.generation)
                            if key in ref_map:
                                idxs.add(ref_map[key])
                        elif id(first) in id_map:
                            idxs.add(id_map[id(first)])
                except Exception:
                    pass
            for key in ("/First", "/Next"):
                nxt = node.get(key)
                if nxt is not None:
                    stack.append(nxt)
    except Exception:
        return idxs
    return idxs


def remove_blank_pages(pdf_path, out_path, mode="all", keep_bookmark_targets=True,
                       draw_limit=0):
    """删除空白页。mode='all' 删全部空白页；mode='trailing' 只删末尾连续的空白页。
    有书签跳转的空白页默认保留（避免书签变悬空），计入 skipped。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    total = len(reader.pages)
    protect = _bookmark_target_pages(reader) if keep_bookmark_targets else set()

    blank = []
    detail = []
    for i, page in enumerate(reader.pages):
        ok, why = _page_blank_reason(page, draw_limit)
        if ok:
            blank.append(i)
            detail.append({"page": i + 1, "reason": why})

    if mode == "trailing":
        tail = []
        for i in range(total - 1, -1, -1):
            if i in blank:
                tail.append(i)
            else:
                break
        blank = sorted(tail)

    skipped = [i + 1 for i in blank if i in protect]
    todo = [i for i in blank if i not in protect]

    if not todo:
        _atomic_write(_clone_writer(pdf_path), out_path)
        return {"total": total, "removed": [], "skipped": skipped, "left": total,
                "blank_found": len(blank), "mode": mode}

    writer = _clone_writer(pdf_path)
    for i in sorted(todo, reverse=True):
        writer.remove_page(i)
    _atomic_write(writer, out_path)
    return {"total": total, "removed": [i + 1 for i in sorted(todo)],
            "skipped": skipped, "left": total - len(todo),
            "blank_found": len(blank), "mode": mode, "detail": detail}


def format_blank_report(res):
    lines = []
    lines.append("原页数：%d　空白页：%d" % (res["total"], res.get("blank_found", 0)))
    if res["removed"]:
        lines.append("已删除 %d 页：%s" % (len(res["removed"]), _page_list_text(res["removed"])))
    else:
        lines.append("未删除任何页")
    if res.get("skipped"):
        lines.append("保留 %d 页（有书签跳转）：%s" % (len(res["skipped"]), _page_list_text(res["skipped"])))
    lines.append("处理后页数：%d" % res["left"])
    return "\n".join(lines)


def _page_list_text(pages, limit=30):
    txt = "、".join(str(p) for p in pages[:limit])
    if len(pages) > limit:
        txt += "…（共 %d 页）" % len(pages)
    return txt


# ---------------------------------------------------------------------------
# 15. 文档检测：批注统计 + Word 失效引用文本
# ---------------------------------------------------------------------------
_BAD_REF_PATTERNS = (
    "错误！未找到引用源",
    "错误!未找到引用源",
    "错误！ 未找到引用源",
    "错误! 未找到引用源",
    "Error! Reference source not found",
    "Error! Bookmark not defined",
    "错误！未找到目录项",
)


def _annot_type_label(sub):
    names = {
        "/Text": "便签", "/Highlight": "高亮", "/Underline": "下划线", "/Squiggly": "波浪线",
        "/StrikeOut": "删除线", "/FreeText": "文本框", "/Ink": "手绘", "/Square": "方框",
        "/Circle": "圆圈", "/Line": "直线", "/Polygon": "多边形", "/PolyLine": "折线",
        "/Stamp": "图章", "/Caret": "插入符", "/FileAttachment": "文件附件",
        "/Sound": "声音", "/Link": "超链接", "/Widget": "表单域", "/Popup": "弹出注",
        "/Redact": "密文标记", "/PrinterMark": "印刷标记", "/TrapNet": "陷印",
    }
    return names.get(sub, sub.lstrip("/") or "未知")


def detect_document(pdf_path):
    """只读检测：批注（注释）统计 + Word 失效引用提示文字扫描。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError("找不到 PDF：%s" % pdf_path)
    reader = PdfReader(pdf_path)
    annot_by_type = {}
    annot_pages = {}
    link_count = 0
    popup_count = 0
    for i, page in enumerate(reader.pages):
        annots = _strict_get_annots(page)
        for ref in annots or []:
            annot = ref.get_object() if hasattr(ref, "get_object") else ref
            sub = _annot_subtype(annot)
            if sub == "/Link":
                link_count += 1
                continue
            if sub == "/Popup":            # 便签的伴生弹出注，不单独计
                popup_count += 1
                continue
            label = _annot_type_label(sub)
            annot_by_type[label] = annot_by_type.get(label, 0) + 1
            annot_pages.setdefault(label, []).append(i + 1)

    bad_hits = []
    bad_pages = {}
    for i, page in enumerate(reader.pages):
        try:
            txt = page.extract_text() or ""
        except Exception:
            txt = ""
        if not txt:
            continue
        flat = re.sub(r"\s+", " ", txt)
        for pat in _BAD_REF_PATTERNS:
            key = re.sub(r"\s+", " ", pat)
            if key in flat:
                n = flat.count(key)
                bad_pages[i + 1] = bad_pages.get(i + 1, 0) + n
                if len(bad_hits) < 20:
                    pos = flat.find(key)
                    snippet = flat[max(0, pos - 30): pos + len(key) + 30].strip()
                    bad_hits.append({"page": i + 1, "text": snippet, "pattern": pat})

    return {
        "path": pdf_path,
        "pages": len(reader.pages),
        "annots": {"total": sum(annot_by_type.values()),
                   "by_type": annot_by_type, "pages": annot_pages,
                   "popup": popup_count},
        "links": link_count,
        "bad_refs": {"total": sum(bad_pages.values()),
                     "by_page": bad_pages, "samples": bad_hits},
    }


def format_detect_report(res):
    lines = []
    lines.append("文件：%s" % os.path.basename(res["path"]))
    lines.append("页数：%d" % res["pages"])
    lines.append("")
    a = res["annots"]
    lines.append("批注：共 %d 条（超链接 %d 条、弹出注 %d 条不计入）"
                 % (a["total"], res.get("links", 0), a.get("popup", 0)))
    if a["by_type"]:
        for label in sorted(a["by_type"], key=lambda k: -a["by_type"][k]):
            pages = a["pages"].get(label, [])
            pg = "页 %s" % _page_list_text(sorted(set(pages)), limit=20)
            lines.append("  %s：%d 条　%s" % (label, a["by_type"][label], pg))
    else:
        lines.append("  无批注")
    lines.append("")
    b = res["bad_refs"]
    if b["total"]:
        lines.append("Word 失效引用文字：共 %d 处，分布在 %d 页" % (b["total"], len(b["by_page"])))
        for p in sorted(b["by_page"]):
            lines.append("  第 %d 页：%d 处" % (p, b["by_page"][p]))
        if b["samples"]:
            lines.append("  样例：")
            for s in b["samples"][:6]:
                lines.append("    第 %d 页　…%s…" % (s["page"], s["text"]))
    else:
        lines.append("Word 失效引用文字：未发现（已查“错误！未找到引用源 / Error! Reference source not found”等）")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# 16. 整文件夹批量规范化（队列式）
# ---------------------------------------------------------------------------
def _normalize_one(src, dst, opts, tmpdir):
    """对单个 PDF 按 opts 串行执行：版本 → 视图 → 清理 → 删空白页 → 线性化，最后原样写到 dst。

    线性化必须放在最后一步：其后不能再有任何改写页面的操作，末尾也不经过
    pypdf 重写，否则 /Linearized 结构与页偏移表会丢失。
    """
    steps_done = []
    cur = src
    tmp_i = 0

    def _next_tmp():
        nonlocal tmp_i
        tmp_i += 1
        return os.path.join(tmpdir, "n%03d_%s.pdf" % (tmp_i, os.getpid()))

    def _stage(func, *a, **kw):
        nonlocal cur
        nxt = _next_tmp()
        func(cur, nxt, *a, **kw)
        cur = nxt

    ver = opts.get("version")
    if ver:
        nxt = _next_tmp()
        r = set_pdf_version(cur, nxt, target="1.7", only_noncompliant=(ver == "fix"))
        cur = nxt
        steps_done.append("版本→1.7" if r["changed"] else "版本已合规")

    view = opts.get("view")
    if view:
        _stage(set_open_view,
               page_layout=view.get("layout", "single"),
               zoom_default=view.get("zoom_default", True),
               first_page=view.get("first_page", True),
               show_bookmarks_panel=view.get("panel", True),
               zoom_mode=view.get("zoom_mode"), percent=view.get("percent", 100.0))
        steps_done.append("视图")

    clean = opts.get("clean")
    if clean:
        _stage(clean_document_metadata,
               drop_info=clean.get("info", True), drop_xmp=clean.get("xmp", True),
               drop_attachments=clean.get("attachments", True),
               drop_annotations=clean.get("annotations", False), keep_links=True)
        steps_done.append("元数据清理")

    blank = opts.get("blank")
    if blank:
        _stage(remove_blank_pages, mode=blank.get("mode", "all"))
        steps_done.append("删空白页")

    if opts.get("linearize"):
        _stage(linearize_pdf)
        steps_done.append("线性化")

    # 末尾原样字节落盘，不再用 PdfWriter 重写（保留线性化等引擎产物原貌）。
    if os.path.abspath(cur) != os.path.abspath(dst):
        _copy_file_atomic(cur, dst)
    return steps_done


def batch_normalize(folder, out_root, opts, recursive=True, progress_cb=None):
    """把 folder 里（含子文件夹）所有 PDF 按 opts 规范化，输出到 out_root 并保留相对层级。
    progress_cb(done, total, name, state) 由调用方负责切回主线程。"""
    import shutil
    import tempfile

    if not os.path.isdir(folder):
        raise NotADirectoryError("找不到文件夹：%s" % folder)
    if os.path.abspath(folder) == os.path.abspath(out_root):
        raise ValueError("输出目录不能和源文件夹相同，请另选一个目录")

    files = []
    if recursive:
        for root, _dirs, names in os.walk(folder):
            for n in sorted(names):
                if n.lower().endswith(".pdf"):
                    files.append(os.path.join(root, n))
    else:
        for n in sorted(os.listdir(folder)):
            p = os.path.join(folder, n)
            if os.path.isfile(p) and n.lower().endswith(".pdf"):
                files.append(p)

    res = {"folder": folder, "out_root": out_root, "total": len(files),
           "ok": [], "failed": [], "skipped": [], "steps": {}}
    if not files:
        return res

    tmpdir = tempfile.mkdtemp(prefix="norm_batch_")
    try:
        for i, src in enumerate(files, 1):
            rel = os.path.relpath(src, folder)
            dst = os.path.join(out_root, rel)
            if os.path.abspath(src) == os.path.abspath(dst):
                res["skipped"].append({"file": rel, "reason": "输出与源相同"})
                if progress_cb:
                    progress_cb(i, len(files), rel, "skip")
                continue
            try:
                steps = _normalize_one(src, dst, opts, tmpdir)
                res["ok"].append({"file": rel, "out": dst, "steps": steps})
                if progress_cb:
                    progress_cb(i, len(files), rel, "ok")
            except Exception as e:                      # noqa: BLE001
                res["failed"].append({"file": rel, "error": "%s: %s" % (type(e).__name__, e)})
                if progress_cb:
                    progress_cb(i, len(files), rel, "fail")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return res


def format_batch_report(res):
    lines = []
    lines.append("源文件夹：%s" % res["folder"])
    lines.append("输出目录：%s" % res["out_root"])
    lines.append("共 %d 个 PDF：成功 %d，失败 %d，跳过 %d"
                 % (res["total"], len(res["ok"]), len(res["failed"]), len(res["skipped"])))
    if res["failed"]:
        lines.append("")
        lines.append("失败明细：")
        for f in res["failed"][:30]:
            lines.append("  %s　%s" % (f["file"], f["error"]))
        if len(res["failed"]) > 30:
            lines.append("  …（共 %d 个失败）" % len(res["failed"]))
    return "\n".join(lines)
