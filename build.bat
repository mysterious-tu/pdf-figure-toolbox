@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo [1/3] 安装依赖...
python -m pip install --upgrade pip >nul
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo 依赖安装失败：请确认已安装 Python 3.9 及以上，并勾选 "Add python.exe to PATH"。
    pause
    exit /b 1
)

echo [2/3] 开始打包...
python -m PyInstaller --noconfirm --clean 图谱添加小工具.spec
if errorlevel 1 (
    echo 打包失败，请把上面的报错信息发给开发人员。
    pause
    exit /b 1
)

echo [3/3] 完成！exe 位置：%~dp0dist\图谱添加小工具_v1.2.exe
echo 双击 图谱添加小工具_v1.2.exe 即可打开窗口，不需要安装 Acrobat。
pause

