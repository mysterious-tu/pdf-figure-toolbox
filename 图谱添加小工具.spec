# -*- mode: python ; coding: utf-8 -*-
# 打包配置（v1.2 定稿）：不再用 collect_all("pymupdf")，只收 pymupdf 的核心 pyd/dll
# 背景：collect_all 把 pymupdf/layout 的 49.5 MB ONNX 模型、onnxruntime(44 MB)、numpy、PIL 一起拖进来，
#      而这些只服务“版面分析”，本工具只用到 open / get_pixmap / get_text / Matrix / Rect。
# 定稿口径（2026-12-26）：排除 layout 模型与 onnxruntime，**保留 numpy**。
#      实测两版都 95/95 通过，保留 numpy 只多 10.36 MB（58.80 MB）、启动无差别（7.47 s vs 7.42 s），
#      换来依赖链完整，以后加图像数组类功能不用重新打包。

import os
import docx as _docx
from PyInstaller.utils.hooks import collect_dynamic_libs

# 只收 pymupdf 目录下的扩展模块与原生库（_mupdf.pyd、mupdfcpp64.dll、_tgif.pyd 等），不含 layout 数据
_pm_libs = collect_dynamic_libs("pymupdf")

_docx_tpl = os.path.join(os.path.dirname(_docx.__file__), "templates")

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=_pm_libs,
    datas=[(_docx_tpl, 'docx/templates')],
    hiddenimports=['tkinter', 'tkinter.ttk', 'tkinter.filedialog', 'tkinter.messagebox', 'tkinter.font',
                   'pikepdf', 'pikepdf._core', 'pikepdf.models', 'lxml.etree',
                   'reportlab.pdfgen.canvas', 'reportlab.pdfbase.pdfmetrics',
                   'reportlab.pdfbase.cidfonts', 'reportlab.pdfbase.ttfonts', 'reportlab.lib.pagesizes',
                   'openpyxl', 'openpyxl.styles', 'openpyxl.utils', 'openpyxl.workbook',
                   'docx', 'docx.oxml', 'docx.oxml.ns', 'docx.document', 'docx.shared', 'docx.table',
                   # pymupdf 的核心模块（layout 为延迟导入，不在此列）
                   'pymupdf', 'pymupdf.mupdf', 'pymupdf._mupdf', 'pymupdf.utils',
                   'pymupdf.table', 'pymupdf._extra', 'pymupdf._features', 'pymupdf._tgif'],
    # 用本地 hook 覆盖官方 hook-pymupdf（官方那份会把 layout 的 ONNX 模型全收进来）
    hookspath=['hooks'],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['fitz', 'PyQt5', 'PySide2',
              # 只服务版面分析的整条依赖链，本工具用不到
              'pymupdf.layout', 'onnxruntime',
              # 注意：PIL 不能排——reportlab/lib/utils.py 里 import PIL.Image，排掉会让“生成 PDF”报 ModuleNotFoundError
              'matplotlib', 'pandas', 'scipy', 'IPython', 'pytest', 'notebook'],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='图谱添加小工具_v1.2',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
