@echo off
cd /d "%~dp0"
echo 正在开始打包 情况说明生成器 V1.7 ...

python --version
if %errorlevel% neq 0 (
    echo 错误：未找到 Python 环境
    pause
    exit /b 1
)

if exist "dist\情况说明生成器V1.7.exe" del /f /q "dist\情况说明生成器V1.7.exe"
if exist "build\情况说明生成器V1.7" rmdir /s /q "build\情况说明生成器V1.7"

pyinstaller --noconfirm --onefile --windowed ^
  --icon "config/logo.ico" ^
  --name "情况说明生成器V1.7" ^
  --hidden-import PIL ^
  --hidden-import PIL.Image ^
  --hidden-import PIL.ImageDraw ^
  --hidden-import PIL.ImageTk ^
  --hidden-import PIL._tkinter_finder ^
  --hidden-import tkinter ^
  --hidden-import tkinter.ttk ^
  --hidden-import win32api ^
  --hidden-import win32print ^
  --hidden-import win32com.client ^
  --hidden-import pythoncom ^
  --hidden-import docx ^
  --hidden-import docx.shared ^
  --collect-all PIL ^
  --collect-all docx ^
  --version-file file_version_info_v1.7.txt ^
  "情况说明生成器V1.7.py"

if %errorlevel% equ 0 (
    echo.
    echo ========================================
    echo 打包成功：dist\情况说明生成器V1.7.exe
    echo ========================================
) else (
    echo.
    echo 打包失败，请检查上方错误信息。
)
pause