# SPDX-License-Identifier: GPL-2.0-or-later
"""Windows 进程与外部工具（ExifTool / FFmpeg）的共享辅助函数。

原来 ``exif_core.py`` 和 ``ffmpeg_thumbnail.py`` 各有一份
``hidden_process_options`` / ``find_exiftool``，现在统一放在这里，
避免两处实现逐渐走样。
"""

from __future__ import annotations

import ctypes
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import uuid
from pathlib import Path

EXIFTOOL_NAMES = ("exiftool", "exiftool.exe")
FFMPEG_NAMES = ("ffmpeg", "ffmpeg.exe")

APP_NAME = "EXIF 照片信息整理器"
APP_VERSION = "2.8.8"

# 程序需要搜索工具的位置：源码目录、打包后的可执行文件目录、PyInstaller 解包目录。
#
# exiftool 的 "vendor/exiftool" 是**源文件目录**（打包时由 build.spec 收进单文件包）。
# 2026-10-10 之前 ExifTool 放在 dist\ 里，而 dist 是产物目录 —— 那次清理 dist 之后
# 源码运行和测试就找不到 ExifTool 了，HEIC 用例直接摔在 ExifRead 的解析断言上。
# 现在 vendor 优先，dist 保留只是为了兼容老布局。
_LOCAL_SUBDIRECTORIES = {
    "exiftool": ("", "exiftool", os.path.join("vendor", "exiftool"), "dist",
                 os.path.join("exiftool", "bin")),
    "ffmpeg": ("", "ffmpeg", os.path.join("ffmpeg", "bin"), "bin"),
}


def hidden_process_options() -> dict[str, object]:
    """在 Windows 中启动后台工具时隐藏控制台窗口。"""
    if os.name != "nt":
        return {}
    startupinfo = subprocess.STARTUPINFO()
    startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    startupinfo.wShowWindow = subprocess.SW_HIDE
    return {
        "startupinfo": startupinfo,
        "creationflags": subprocess.CREATE_NO_WINDOW | subprocess.CREATE_NEW_PROCESS_GROUP,
    }


def search_directories() -> list[Path]:
    """返回查找 exiftool.exe / ffmpeg.exe 时应检查的目录（按优先级）。"""
    directories: list[Path] = []
    for candidate in (
        Path(__file__).resolve().parent,
        Path(sys.executable).resolve().parent,
        Path(getattr(sys, "_MEIPASS", "") or ""),
        Path.cwd(),
    ):
        if candidate and candidate not in directories:
            directories.append(candidate)
    return directories


def find_tool(names: tuple[str, ...], kind: str) -> str | None:
    """依次从程序同目录、常见子目录、PATH 查找外部工具。

    顺序很重要：**先找随程序分发的那份**。ExifTool / FFmpeg 是我们主动调用
    的外部程序，而 ``PATH`` 里可能有同名文件；先查 PATH 等于把执行权交给
    一个来路不明的同名程序（CWE-426）。
    """
    subdirectories = _LOCAL_SUBDIRECTORIES.get(kind, ("",))
    for directory in search_directories():
        for subdirectory in subdirectories:
            for name in names:
                candidate = directory / subdirectory / name if subdirectory else directory / name
                if candidate.is_file():
                    return str(candidate)
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    return None


def find_exiftool() -> str | None:
    """查找 ExifTool：用于读取 MakerNote（快门数）和 RAW/HEIC 内嵌预览图。"""
    return find_tool(EXIFTOOL_NAMES, "exiftool")


def find_ffmpeg() -> str | None:
    """查找 FFmpeg：用于快速生成缩略图。"""
    return find_tool(FFMPEG_NAMES, "ffmpeg")


def app_icon_path() -> Path | None:
    """定位程序图标 ``assets/icon.ico``，找不到就返回 None。

    源码运行时在项目目录下；打包后由 ``build.spec`` 的 ``datas`` 带进解包目录
    （``sys._MEIPASS/assets/``），所以两边都能命中。

    注意这跟"exe 文件在资源管理器里显示的图标"是两码事：那个是 EXE 资源，
    由 PyInstaller 的 ``icon=`` 参数写入；这里管的是**运行时的窗口/任务栏图标**，
    必须由 Qt 自己 ``setWindowIcon``，否则任务栏和窗口左上角是空白的。
    """
    for directory in search_directories():
        candidate = directory / "assets" / "icon.ico"
        if candidate.is_file():
            return candidate
    return None


def run_capture(
    arguments: list[object],
    *,
    timeout: float = 60,
    cwd: Path | None = None,
    text: bool = True,
) -> subprocess.CompletedProcess | None:
    """运行外部命令并捕获输出，失败时返回 None 而不是抛异常。

    关键点：显式使用 UTF-8 解码。中文 Windows 的默认编码是 GBK，
    ExifTool/FFmpeg 输出的都是 UTF-8，用默认编码解码会在读取线程里
    抛 ``UnicodeDecodeError``，既丢错误信息又刷一屏 traceback。
    """
    try:
        return subprocess.run(
            [str(argument) for argument in arguments],
            cwd=str(cwd) if cwd else None,
            capture_output=True,
            check=False,
            timeout=timeout,
            encoding="utf-8" if text else None,
            errors="replace" if text else None,
            **hidden_process_options(),
        )
    except (OSError, subprocess.SubprocessError, ValueError):
        return None


def create_temp_dir(prefix: str) -> Path:
    """创建一次性工作目录（存放缩略图、ExifTool 参数文件等）。

    这里刻意不使用 ``tempfile.mkdtemp``：从 Python 3.13 开始，它会给新目录
    设置 ``0o700`` 的受限权限，在受限令牌（沙箱、部分企业安全策略）下
    连创建者自己都无法往里写文件。自己 ``mkdir`` 出来的目录会正常继承
    系统临时目录的权限，用完删掉即可。
    """
    candidates = [Path(tempfile.gettempdir()), Path.home() / ".exif_report_cache"]
    for base in candidates:
        try:
            base.mkdir(parents=True, exist_ok=True)
        except OSError:
            continue
        for _ in range(5):
            directory = base / f"{prefix}{uuid.uuid4().hex}"
            try:
                directory.mkdir()
            except FileExistsError:
                continue
            except OSError:
                break
            return directory
    raise OSError("无法创建临时目录，请检查磁盘空间和权限。")


def human_size(num_bytes: int) -> str:
    """把字节数格式化成便于阅读的大小文本。"""
    if num_bytes <= 0:
        return ""
    units = ("B", "KB", "MB", "GB", "TB")
    size = float(num_bytes)
    for unit in units:
        if size < 1024 or unit == units[-1]:
            if unit == "B":
                return f"{int(size)} {unit}"
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} TB"


def safe_print(*args: object, **kwargs: object) -> None:
    """打印到控制台；没有控制台（打包成窗口程序）时安静地跳过。

    PyInstaller 的 ``console=False`` 构建里 ``sys.stdout`` 是 ``None``，
    直接 ``print`` 会抛 ``AttributeError``，把本来成功的流程变成“崩溃”。
    """
    stream = kwargs.pop("file", None) or sys.stdout
    if stream is None:
        return
    try:
        print(*args, file=stream, **kwargs)  # type: ignore[arg-type]
    except (OSError, ValueError, AttributeError):
        pass


def log_directory() -> Path:
    """日志目录：优先 ``%LOCALAPPDATA%\\exif_to_docx``，不可写时退回临时目录。"""
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA")
    candidates = [Path(base) / "exif_to_docx"] if base else []
    candidates.append(Path(tempfile.gettempdir()))
    for directory in candidates:
        try:
            directory.mkdir(parents=True, exist_ok=True)
        except OSError:
            continue
        return directory
    return Path(tempfile.gettempdir())


# 崩溃报告保留份数；超出的按时间删最旧的
CRASH_KEEP = 20


def crash_report_directory() -> Path:
    """崩溃报告目录。

    单独开一个目录、每次崩溃一个文件，是抄 Minecraft 的 ``crash-reports/``：
    全追加到同一个文件的话，崩几次之后就分不清哪段是哪次的了。
    """
    return log_directory() / "crash-reports"


def _prune_crash_reports(directory: Path) -> None:
    """只留最近 CRASH_KEEP 份崩溃报告。"""
    try:
        reports = sorted(directory.glob("crash-*.txt"),
                         key=lambda item: item.stat().st_mtime, reverse=True)
        for stale in reports[CRASH_KEEP:]:
            try:
                stale.unlink()
            except OSError:
                continue
    except OSError:
        pass


# ---------------------------------------------------------------- 环境快照
#
# 抄 Minecraft 崩溃报告开头的 "Details"：先写清楚"这是跑在什么机器上"，
# 省得事后一问一答（"你什么系统？""几核？""内存多大？"）。
#
# ⚠️ 但清单**刻意比 MC 短得多**：MC 那份要写显卡型号、显存、内存插槽频率 ——
# 因为它吃 GPU 和内存带宽；本程序的瓶颈**只有磁盘 I/O**（见 README 第十九节），
# 写显卡纯属占地方。这里只留"真会影响本程序行为"的几项。

def _cpu_name() -> str:
    """CPU 型号字符串（注册表里的 ``ProcessorNameString``，比 platform.processor() 准）。"""
    if os.name != "nt":
        return platform.processor() or ""
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"HARDWARE\DESCRIPTION\System\CentralProcessor\0",
        ) as key:
            name, _ = winreg.QueryValueEx(key, "ProcessorNameString")
        # 注册表里这个值常带一串尾随空格（定长字段），压成单个空格
        return " ".join(str(name).split())
    except Exception:                            # noqa: BLE001
        return platform.processor() or ""


def _physical_core_count() -> int:
    """物理核心数；取不到返回 0。

    用 ``GetLogicalProcessorInformationEx(RelationProcessorCore=0)`` 数记录条数 ——
    每条"处理器核心"关系就是一颗物理核。``os.cpu_count()`` 给的是**逻辑线程数**，
    两者一起看才知道有没有超线程（8 核 16 线程那种）。
    """
    if os.name != "nt":
        return 0
    try:
        kernel32 = ctypes.windll.kernel32
        kernel32.GetLogicalProcessorInformationEx.restype = ctypes.c_int
        kernel32.GetLogicalProcessorInformationEx.argtypes = [
            ctypes.c_int, ctypes.c_void_p, ctypes.POINTER(ctypes.c_ulong),
        ]
        length = ctypes.c_ulong(0)
        kernel32.GetLogicalProcessorInformationEx(0, None, ctypes.byref(length))  # 只为拿大小
        if not length.value:
            return 0
        buffer = ctypes.create_string_buffer(length.value)
        if not kernel32.GetLogicalProcessorInformationEx(0, buffer, ctypes.byref(length)):
            return 0
        count = 0
        offset = 0
        while offset + 8 <= length.value:
            # 每条记录的头两个 DWORD 是 Relationship 和 Size
            size = ctypes.c_ulong.from_buffer(buffer, offset + 4).value
            if size == 0:
                break
            count += 1
            offset += size
        return count
    except Exception:                            # noqa: BLE001
        return 0


def _memory_text() -> str:
    """``共 31.18 GB（可用 11.65 GB）``；读不到返回空串。"""
    try:
        from perf_stats import system_memory_mb      # 延迟导入，避免循环依赖

        available, total = system_memory_mb()
    except Exception:                            # noqa: BLE001
        return ""
    if total <= 0:
        return ""
    return (f"共 {human_size(int(total * 1024 * 1024))}"
            f"（可用 {human_size(int(available * 1024 * 1024))}）")


def _environment_items() -> list[tuple[str, str]]:
    """``(名字, 值)`` 列表。取不到的项**直接省略**，不写"未知"占位。"""
    items: list[tuple[str, str]] = [
        ("程序", f"{APP_NAME} {APP_VERSION}（"
                 f"{'打包运行' if getattr(sys, 'frozen', False) else '源码运行'}）"),
        ("Python", f"{platform.python_version()}（{platform.machine()}）"),
        ("操作系统", platform.platform()),
    ]

    cpu = _cpu_name()
    logical = os.cpu_count() or 0
    physical = _physical_core_count()
    if cpu:
        if physical and logical and physical != logical:
            items.append(("CPU", f"{cpu}（{physical} 核 {logical} 线程）"))
        elif logical:
            items.append(("CPU", f"{cpu}（{logical} 逻辑处理器）"))
        else:
            items.append(("CPU", cpu))

    memory = _memory_text()
    if memory:
        items.append(("内存", memory))
    return items


def describe_environment() -> list[str]:
    """环境快照（多行，MC 的 "Details" 那种味道）—— 崩溃报告开头用它。"""
    return ["环境："] + [f"  {name}：{value}" for name, value in _environment_items()]


def environment_line() -> str:
    """一行版环境描述 —— 启动日志打一行就够，别把日志刷成半屏。"""
    return " · ".join(f"{name} {value}" for name, value in _environment_items())


def write_crash_log(context: str = "") -> Path | None:
    """把当前异常的完整堆栈写入**独立文件**，方便用户反馈问题。

    文件名形如 ``crash-reports/crash-2026-10-08_22.30.00.txt``。
    时间里的冒号换成点 —— Windows 文件名不允许含 ``:``。
    写入前会过一遍 :func:`run_log.redact`，免得命令行里的凭证被一并记下来。

    报告开头附一份**环境快照**（抄 MC 的 Details）：崩溃时最需要它，
    也省得事后一问一答。
    """
    import time
    import traceback

    from run_log import redact

    text = traceback.format_exc()
    stamp = f"{APP_NAME} {APP_VERSION}\n{'-' * 60}\n"
    stamp += "\n".join(describe_environment()) + "\n" + "-" * 60 + "\n\n"
    if context:
        stamp += f"{redact(context)}\n"
    stamp += text + "\n"

    directory = crash_report_directory()
    try:
        directory.mkdir(parents=True, exist_ok=True)
        target = directory / f"crash-{time.strftime('%Y-%m-%d_%H.%M.%S')}.txt"
        target.write_text(stamp, encoding="utf-8")
        _prune_crash_reports(directory)
    except OSError:
        return None
    safe_print(stamp, file=sys.stderr or sys.stdout)
    return target


_QT_APPLICATION = None


def show_message_box(title: str, text: str) -> None:
    """打包成窗口程序、又没有控制台时，用弹窗把结果/错误告诉用户。"""
    global _QT_APPLICATION
    try:
        from PyQt6.QtWidgets import QApplication, QMessageBox

        _QT_APPLICATION = QApplication.instance() or QApplication([])
        box = QMessageBox()
        box.setWindowTitle(title)
        box.setText(text)
        box.exec()
    except Exception:  # noqa: BLE001 - 弹窗失败不能再抛异常
        pass
