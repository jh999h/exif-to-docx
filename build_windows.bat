@echo off
rem 锁定代码页：cmd 被别的程序拉起时可能继承 UTF-8 代码页，
rem 那样 GBK 中文会显示成乱码。
chcp 936 >nul
rem ===================================================================
rem  打包脚本：生成 dist\exif_to_docx.exe（单文件，ExifTool 已内置）
rem
rem  用法：
rem      build_windows.bat             打包单文件版（默认）
rem      build_windows.bat onedir      打包成文件夹版（启动快、文件多）
rem
rem  注意：本文件必须保存成 GBK/ANSI 编码。存成 UTF-8 时 cmd 会按 GBK
rem  逐字节解析，中文提示会串行、命令被截断（曾导致打包直接失败）。
rem ===================================================================
setlocal enabledelayedexpansion
cd /d "%~dp0"

set "ONEDIR="
if /i "%~1"=="onedir" set "ONEDIR=1"

echo [1/4] 安装依赖...
python -m pip install --disable-pip-version-check --quiet -r requirements.txt pyinstaller
if errorlevel 1 goto :failed

echo [2/4] 准备图标...
if not exist "assets\icon.ico" (
    python tools\make_icon.py
    if errorlevel 1 goto :failed
)

echo [3/4] 打包（第一次会比较慢，请耐心等待）...
if defined ONEDIR (
    set "EXIF_BUILD_ONEFILE=0"
    set "EXIF_RUNTIME_TMPDIR="
    set "TARGET=dist\exif_to_docx\exif_to_docx.exe"
) else (
    rem 单文件版默认解压到 exe 所在目录，规避“%TEMP% 建不了目录”的环境。
    set "EXIF_BUILD_ONEFILE=1"
    set "EXIF_RUNTIME_TMPDIR=."
    set "TARGET=dist\exif_to_docx.exe"
)
python -m PyInstaller --noconfirm --clean build.spec
if errorlevel 1 goto :failed
if not exist "!TARGET!" goto :missing

rem ExifTool 已经由 build.spec 从 vendor\exiftool\ 打进包里，这里不用再复制。

echo [4/4] 自检打包结果...
set "SELFTEST_LOG=%LOCALAPPDATA%\exif_to_docx\selftest_log.txt"
rem 留旧的别覆盖：改名而不是删除，万一要看上一轮的结果还在
if exist "!SELFTEST_LOG!" move /y "!SELFTEST_LOG!" "!SELFTEST_LOG!.old" >nul 2>&1
set "EXIF_SELFTEST_SILENT=1"
start "" /wait "!TARGET!" --selftest
set "SELFTEST_CODE=!errorlevel!"
set "EXIF_SELFTEST_SILENT="
if exist "!SELFTEST_LOG!" type "!SELFTEST_LOG!"
if not "!SELFTEST_CODE!"=="0" goto :selftest_failed

echo.
echo 打包完成：!TARGET!
echo 提示：ExifTool 已经打进包里，不用再单独放 exiftool.exe 和 exiftool_files。
goto :eof

:selftest_failed
echo.
echo 打包失败：程序没有通过自检（退出码 !SELFTEST_CODE!）。
echo 请把上面的自检输出发给开发者。
exit /b 1

:missing
echo 打包失败：没有找到 !TARGET!
goto :failed

:failed
echo.
echo 打包过程出错，请把上面的信息发给开发者。
exit /b 1