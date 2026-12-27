# -*- mode: python ; coding: utf-8 -*-
r"""PyInstaller 打包配置（项目里唯一的一份）。

**默认构建单文件**：``dist/exif_to_docx.exe`` —— 拿到的就是一个文件，
ExifTool 也已经打进去了（见下面 ``vendor/exiftool`` 那一段）。
想要旧的 onedir 目录版：设 ``EXIF_BUILD_ONEFILE=0`` 再打包。

单文件版运行时默认解压到系统临时目录（``%TEMP%``，即 PyInstaller 的默认行为
``runtime_tmpdir=None``），退出时自动删除；不再解压到 exe 旁边，所以 exe 可以放在
任意位置（包括只读盘、``C:\Program Files\``）。想指定别处可用环境变量
``EXIF_RUNTIME_TMPDIR``（``"."`` 表示 exe 所在目录）。

为什么不再用 ``collect_submodules("PyQt6")``：那会把 QtQuick、QtQml、
QtPdf、QtMultimedia、QtDesigner 等全部塞进包里（原来的 exe 有 107MB），
PyInstaller 自带的 PyQt6 钩子只会收集真正用到的模块（约 62MB）。
"""

import os
import re
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files

try:  # 版本差异时退化成普通 list，PyInstaller 照样能遍历
    from PyInstaller.building.datastruct import TOC
except ImportError:  # pragma: no cover
    TOC = list

# 默认单文件。要回到 onedir 目录版就设 EXIF_BUILD_ONEFILE=0。
onefile = os.environ.get("EXIF_BUILD_ONEFILE", "1").lower() not in {"0", "false", "no", "off"}
# 解压位置：默认 None = 系统临时目录（%TEMP%）。可用 EXIF_RUNTIME_TMPDIR 覆盖，
# 例如 "." 表示启动时的当前目录（双击运行时即 exe 所在目录）。
runtime_tmpdir = os.environ.get("EXIF_RUNTIME_TMPDIR") or None
icon = "assets/icon.ico" if Path("assets/icon.ico").is_file() else None
version = "assets/version_info.txt" if Path("assets/version_info.txt").is_file() else None

# 项目里没有用到的库，排除后体积更小、启动更快。
excludes = [
    "tkinter", "matplotlib", "numpy", "pandas", "scipy", "IPython",
    "pytest", "setuptools", "pip", "wheel",
    "PyQt6.QtQml", "PyQt6.QtQuick", "PyQt6.QtQuick3D", "PyQt6.QtQuickWidgets",
    "PyQt6.QtWebEngineCore", "PyQt6.QtWebEngineWidgets", "PyQt6.QtWebChannel",
    # ⚠️ PyQt6.QtMultimedia **不能**排除：格式拨盘的"咔哒"声用 QSoundEffect，
    # 它需要 Qt6Multimedia.dll 和 plugins/multimedia/ffmpegmediaplugin.dll。
    # 只排除 QtMultimediaWidgets（视频显示控件），那个确实用不到。
    "PyQt6.QtMultimediaWidgets", "PyQt6.QtDesigner",
    "PyQt6.QtSql", "PyQt6.QtTest", "PyQt6.QtBluetooth", "PyQt6.QtNfc",
    "PyQt6.QtPositioning", "PyQt6.QtSerialPort", "PyQt6.QtRemoteObjects",
    "PyQt6.QtSensors", "PyQt6.QtSpatialAudio", "PyQt6.QtTextToSpeech",
    "PyQt6.QtWebSockets", "PyQt6.QtHelp",

    # 这台机器的 Python 环境里装了 ultralytics（连带 torch / torchvision / opencv）。
    # PyInstaller 的 hook-torch / hook-cv2 / hook-ultralytics 会调用 collect_submodules()，
    # 那是**真的去 import 这些包**枚举子模块，于是整棵依赖树都被走一遍 ——
    # 构建白慢几分钟，包里还会漏进一个 torchvision 的 dist-info。
    # 项目一行都没用到它们，直接排掉。
    "torch", "torchvision", "torchaudio", "ultralytics", "cv2", "opencv",
]

# assets/icon.ico 必须随包分发：exe 文件在资源管理器里的图标由下面的 icon=
# 写入 EXE 资源，但**运行时的窗口/任务栏图标**要靠 Qt 读取这个文件再
# setWindowIcon()，所以它得在解包目录里存在。
#
# multimedia 插件同理，而且更隐蔽：Qt 的插件是**运行时按需加载**的，
# 静态分析看不到，PyInstaller 自带的钩子也不会主动收集。
# 少了的后果是 QSoundEffect 静默失效 —— 打包版里拨盘不响，但不报错。
datas = [
    ("assets/icon.ico", "assets"),
    *collect_data_files("PyQt6", includes=["Qt6/plugins/multimedia/*"]),
]

# 拨盘音效：用户拿 iPhone 录的真实 D5300 转盘声，用 ffmpeg 裁成两声（见 dial_sound.py）。
# 找不到时源码会回退到程序合成，但打包版必须把它们带上，否则就听不到真声了。
for _wav in ("assets/dial_detent.wav", "assets/dial_pass.wav"):
    if Path(_wav).is_file():
        datas.append((_wav, "assets"))

# ---- ExifTool 随包分发 ------------------------------------------------------
# 以前要用户自己把 exiftool.exe + exiftool_files\（44 MB 的 Perl 运行时）放到 exe
# 旁边，少了就读不到快门数、RAW / HEIC 的内嵌预览也拿不到。现在直接打进包里，
# 分发时真的只有一个 exe。
#
# 运行时 PyInstaller 会把它们解压到 sys._MEIPASS，而
# process_utils.search_directories() 里**已经显式列了 _MEIPASS**，所以
# find_exiftool() 找得到；exiftool_files\ 与 exiftool.exe 的相对位置也原样保留，
# ExifTool 自己会去旁边找它的 Perl 库。
#
# 源文件放 vendor/exiftool/，**不是** dist/ —— dist 是产物目录，
# 拿它当源的话，哪天清理 dist 就把源一起清掉了。
_exiftool_src = Path("vendor/exiftool")
if (_exiftool_src / "exiftool.exe").is_file():
    datas.append((str(_exiftool_src / "exiftool.exe"), "."))
if (_exiftool_src / "exiftool_files").is_dir():
    datas.append((str(_exiftool_src / "exiftool_files"), "exiftool_files"))

a = Analysis(
    ["exif_to_docx.py"],
    pathex=["."],
    binaries=[],
    datas=datas,
    hiddenimports=["PyQt6.QtMultimedia"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
)

# ---- 摘掉 PyInstaller 误收集的 ExifTool 运行时 DLL ---------------------------
# PyInstaller 看到 datas 里有个 exiftool.exe，就顺手分析了它的依赖，把
# perl532.dll / libgcc_s_seh-1.dll / libstdc++-6.dll / libwinpthread-1.dll 也收进了
# _MEIPASS 根目录（重名的还加了哈希后缀，如 libgcc_s_seh-1-7579db3c….dll）。
#
# 后果非常隐蔽：perl.exe 其实在 exiftool_files\ 里，**旁边就有正确的那一份**，
# 但根目录那份会被抢先加载，而由它推导出的 Perl 库路径是错的 —— 于是 @INC
# 变成空的，连核心模块 strict.pm 都找不到，ExifTool 以 255 退出：
#
#     Can't locate strict.pm in @INC (...) (@INC contains:)
#
# ExifTool 是我们读 MakerNote（快门数）和 RAW/HEIC 内嵌预览的唯一途径，
# 它一死这些字段就全部静默消失。实测三步对照：干净目录跑得好好的，
# 往里放一份 perl532.dll 立刻报错，移走又好了。
#
# 所以把根目录这几份摘掉 —— exiftool_files\ 里那份原封不动，Perl 用它自己的。
_EXIFTOOL_RUNTIME_DLLS = {
    "perl532.dll", "libgcc_s_seh-1.dll", "libstdc++-6.dll",
    "libwinpthread-1.dll", "liblzma-5__.dll",
}


def _is_exiftool_runtime_dll(entry) -> bool:
    dest = str(entry[0]).replace("/", "\\")
    # ⚠️ 只摘**根目录**里的那几份。exiftool_files\ 下的必须原封不动 ——
    # 那是 Perl 自己要用的，误删过一次，launcher 立刻报
    # "Could not find ...\exiftool_files\perl5*.dll"。
    # 所以不能用 Path(dest).name 判断（那会把目录信息丢掉）。
    if "\\" in dest:
        return False
    base = re.sub(r"-[0-9a-f]{16,}(?=\.dll$)", "", dest.lower())
    return base in _EXIFTOOL_RUNTIME_DLLS


_kept = [entry for entry in a.binaries if not _is_exiftool_runtime_dll(entry)]
_removed = len(a.binaries) - len(_kept)
if _removed:
    print(f"[build.spec] 摘掉 {_removed} 个被误收集的 ExifTool 运行时 DLL"
          f"（exiftool_files\\ 里已有正确的一份）")
a.binaries = TOC(_kept)

pyz = PYZ(a.pure)

if onefile:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        [],
        name="exif_to_docx",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
        disable_windowed_traceback=False,
        runtime_tmpdir=runtime_tmpdir,
        icon=icon,
        version=version,
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="exif_to_docx",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
        disable_windowed_traceback=False,
        icon=icon,
        version=version,
    )
    collect = COLLECT(
        exe,
        a.binaries,
        a.datas,
        strip=False,
        upx=False,
        name="exif_to_docx",
    )
