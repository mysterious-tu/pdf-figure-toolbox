# 图谱添加小工具 v1.1

面向制药注册 / 分析同事的**本机离线 PDF 处理小工具**：把合并好的图谱 PDF 批量加上标题与书签、把书签转成可点击目录、管理书签与链接、转换 A4 / Letter 纸张、添加连续页码。

- 纯 Python + Tkinter 桌面程序，不依赖 Adobe Acrobat
- 所有处理均在本机完成，**不联网、不上传文件**
- 默认不修改原文件，处理结果另存为新 PDF

> 新手请先看 [图文教程 TUTORIAL.md](TUTORIAL.md)，按步骤演示五个页签的完整用法。

## v1.1 更新（2026-12-22）

- **修复输出 PDF 体积暴涨**：v1.0 给 PDF 加标题 / 页码或做 A4·Letter 转换后，页面内容流被 pypdf 以未压缩明文写出，文件会膨胀数倍（实测 1978 页图谱：232.7 MB → 1997.7 MB）。
- v1.1 在每页合并 / 变换后立即重新做 Flate 压缩，同一份图谱加标题后输出 **232.1 MB**，页数、书签与版式不变。
- 升级后旧版导出的膨胀 PDF 也可重新导出一次得到正常体积，或联系获取无损重压方式。

## 功能页签

| 页签 | 能做什么 |
| --- | --- |
| **图谱加标题** | 选择图谱 PDF 和两列 `TOC.xlsx`，在每页底部写入标题并生成同名书签。支持左 / 中 / 右对齐、字号、左右及底部间距、每行字数自动换行、中西混排字体；书签默认“承前缩放”。 |
| **书签转目录** | 读取 PDF 现有书签，在文首插入带超链接的目录页。标题与页码均可点击，多级书签自动缩进并带点线引导；可在页面内直接设置 1～4 级大纲的字号、加粗、缩进量、行距和点线开关；目录标题可手动修改（如 `Table of Contents`、`List of Figures`）。 |
| **书签 & 链接** | 书签：一键承前缩放、一键全部展开 / 全部折叠、打开文档自动显示书签面板。链接：仅承前缩放（不改颜色）、按 RGB 设置链接颜色（实时色块预览）、一键删除无效链接、审计书签和链接并导出 TXT 报告。 |
| **A4 / Letter 转换** | 页面等比缩放并居中到 A4 或 Letter，不裁剪不变形；横版页面自动保持横版；原有书签保留。 |
| **连续页码** | 设置起始页码、页码格式（如 `第 {n} 页 共 {total} 页`）、字号、位置（上 / 下 × 左 / 中 / 右）、边距，可跳过封面。 |

## 界面截图

| 图谱加标题 | 书签转目录 |
| --- | --- |
| ![图谱加标题](screenshots/01_图谱加标题.png) | ![书签转目录](screenshots/02_书签转目录.png) |

| 书签 & 链接 | A4 / Letter 转换 | 连续页码 |
| --- | --- | --- |
| ![书签与链接](screenshots/03_书签与链接.png) | ![A4 / Letter 转换](screenshots/04_A4_Letter转换.png) | ![连续页码](screenshots/05_连续页码.png) |

## 运行条件

### 直接运行 exe（Windows）

- Windows 10 / 11，64 位
- 无需安装 Python、Office、Acrobat，无需联网
- 建议系统安装“宋体（SimSun）”与“Times New Roman”；缺失时会自动回退到替代字体，并在状态栏显示实际使用的字体名
- 对输入 PDF / XLSX 有读取权限，对输出目录有写入权限

exe 可发布到 GitHub 仓库的 **Releases** 页面供下载（单文件，约 30～40 MB）。

### 从源码运行

- Python 3.9 及以上（开发与测试环境：Python 3.12）
- Tkinter（Windows 官方 Python 安装包自带）
- 依赖见 `requirements.txt`：

```bash
pip install -r requirements.txt
python app.py
```

### 重新打包 exe

```bat
build.bat
```

或手动执行：

```bash
pip install pyinstaller
pyinstaller --noconfirm --clean 图谱添加小工具.spec
```

打包结果位于 `dist\图谱添加小工具_v1.1.exe`。

## 图谱加标题的 TOC.xlsx 规则

`TOC.xlsx` 只需两列、**不需要表头**，从第 1 行起直接填写数据：

| A 列 | B 列 |
| --- | --- |
| 图1 | 对照品色谱图 |
| 图2 | 供试品溶液色谱图 |
| 图3 | 空白辅料色谱图 |

- 标题 = A 列内容 + 空格 + B 列内容，软件不额外补充“图”等字样
- A 为空只取 B，B 为空只取 A
- **TOC 行数必须等于 PDF 页数**；选择文件后界面会自动核对并提示多了或少了多少条，数量不一致时阻止生成
- 字体、字号、对齐方式、左右及底部间距、每行字数均在软件界面中设置

## 示例文件

`examples/` 中为构造的合成示例，可用于快速体验：

- `Original.pdf` + `TOC.xlsx`：4 页模拟图谱与对应标题表
- `多级书签_原始.pdf`：带多级书签的 PDF，用于体验“书签转目录”
- `坏链接测试.pdf`：包含有效 / 无效链接的 PDF，用于体验“书签 & 链接”审计与清理

## 目录结构

```text
.
├─ app.py                    # Tkinter 界面
├─ core.py                   # 核心处理逻辑（不依赖界面，可单独调用）
├─ requirements.txt          # pypdf / reportlab / openpyxl
├─ 图谱添加小工具.spec        # PyInstaller 打包配置
├─ build.bat                 # Windows 一键打包脚本
├─ screenshots/              # 界面截图与效果图
├─ examples/                 # 合成示例文件
├─ TUTORIAL.md               # 手把手图文教程
├─ LICENSE
└─ README.md
```

## 已知限制

- PDF 目录链接为 PDF 标准链接注解，Adobe Acrobat、Foxit、Edge / Chrome 等桌面阅读器支持较好；个别手机预览器或微信内置预览可能不响应点击
- 字体使用系统已安装字体；若系统缺少宋体或 Times New Roman，会自动回退并在状态栏提示实际字体名
- 仅处理本机文件，不提供云同步、OCR 或扫描件文字识别

## 测试环境

- Windows 10 专业版 22H2（10.0.19045，64 位）
- Python 3.12.13
- pypdf 7.4.2、PyMuPDF 1.28.7（测试渲染用）

## 许可证

本项目基于 [MIT License](LICENSE) 开源。使用的第三方库包括 `pypdf`、`reportlab`、`openpyxl`、`PyInstaller` 等，其许可证归各自项目所有。