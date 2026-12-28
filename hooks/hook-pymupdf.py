# -*- mode: python ; coding: utf-8 -*-
"""自定义 pymupdf hook（覆盖 _pyinstaller_hooks_contrib 里那份）。

官方 hook 做的是 collect_data_files('pymupdf')，会把 pymupdf/layout/resources/onnx
下的 40 MB+ ONNX 版面分析模型、以及 mupdf-devel 的 .lib/.h 一起打进 exe。
本工具只用 pymupdf 的 open / load_page / get_pixmap / get_text / Matrix / Rect，
不做版面分析，所以这里只收原生库与扩展模块（_mupdf.pyd、mupdfcpp64.dll、_tgif.pyd 等）。
"""

from PyInstaller.utils.hooks import collect_dynamic_libs

binaries = [
    (src, dst) for (src, dst) in collect_dynamic_libs('pymupdf')
    if 'layout' not in dst.replace('\\', '/') and 'mupdf-devel' not in dst.replace('\\', '/')
]
datas = []
