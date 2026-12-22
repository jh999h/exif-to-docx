# SPDX-License-Identifier: GPL-2.0-or-later
"""运行性能统计：分段耗时、峰值内存、来源盘类型。

**为什么需要这个模块**：2026-10-10 在 Surface Pro 3（i3-4020Y 双核 1.5GHz /
4GB 内存 / 64GB SSD）上跑 928 张照片用了 12 分 32 秒，但 ``latest.log`` 里只有
"每张照片一行"的进度行，看不出时间花在哪一段、也没记内存 —— 只能靠推理。

这个模块把"下次必然要问的问题"一次记全：

* 读取信息 / 生成缩略图 / 写入报告 三段各花了多久；
* ExifTool 批量读取用了几块、命中了几张，ExifRead 逐张回退了几张；
* 照片来源在什么盘上（可移动磁盘、网络驱动器是慢盘的头号嫌疑）；
* 峰值工作集内存与系统可用内存 —— 4GB 机器上这是硬约束。

统计只在**报告完成时**输出，不参与业务逻辑；所有函数在非 Windows 或调用失败
时都返回空值/0，绝不抛异常影响主流程（与 ``run_log`` 的失败策略一致）。
"""

from __future__ import annotations

import ctypes
import os
from dataclasses import dataclass
from pathlib import Path

from process_utils import human_size

# GetDriveTypeW 的返回值。
DRIVE_TYPES: dict[int, str] = {
    0: "未知类型",
    1: "无效路径",
    2: "可移动磁盘",
    3: "本地磁盘",
    4: "网络驱动器",
    5: "光驱",
    6: "内存盘",
}


class _PROCESS_MEMORY_COUNTERS(ctypes.Structure):
    """``GetProcessMemoryInfo`` 的输出结构（Windows 原生定义）。"""

    _fields_ = [
        ("cb", ctypes.c_ulong),
        ("PageFaultCount", ctypes.c_ulong),
        ("PeakWorkingSetSize", ctypes.c_size_t),
        ("WorkingSetSize", ctypes.c_size_t),
        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
        ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
        ("PagefileUsage", ctypes.c_size_t),
        ("PeakPagefileUsage", ctypes.c_size_t),
    ]


class _MEMORYSTATUSEX(ctypes.Structure):
    """``GlobalMemoryStatusEx`` 的输出结构。"""

    _fields_ = [
        ("dwLength", ctypes.c_ulong),
        ("dwMemoryLoad", ctypes.c_ulong),
        ("ullTotalPhys", ctypes.c_ulonglong),
        ("ullAvailPhys", ctypes.c_ulonglong),
        ("ullTotalPageFile", ctypes.c_ulonglong),
        ("ullAvailPageFile", ctypes.c_ulonglong),
        ("ullTotalVirtual", ctypes.c_ulonglong),
        ("ullAvailVirtual", ctypes.c_ulonglong),
        ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
    ]


def drive_kind(path: Path | str) -> str:
    """返回路径所在盘的类型名（如"本地磁盘"）；取不到时返回空串。"""
    if os.name != "nt":
        return ""
    try:
        anchor = Path(path).anchor
        if not anchor:
            return ""
        kind = ctypes.windll.kernel32.GetDriveTypeW(str(anchor))
        return DRIVE_TYPES.get(int(kind), "")
    except Exception:  # noqa: BLE001 - 统计信息绝不影响主流程
        return ""


# ---------------------------------------------------------------- 物理盘探测
#
# GetDriveTypeW 只分"可移动磁盘 / 本地磁盘 / 网络驱动器 / 光驱"这么几类，而
# **USB 硬盘盒里的机械盘会被报成 DRIVE_FIXED（本地磁盘）** —— 2026-10-10 那次
# "一直没看出是这块盘在拖累"就栽在这：日志写着"来源 H:\（本地磁盘）"，
# 看着跟内置 SSD 一模一样。要标出"USB 外接"必须去问设备本体。
#
# 做法：打开**卷句柄**（`\\.\H:`）发 ``IOCTL_STORAGE_QUERY_PROPERTY``。
# 2026-10-12 在本机实测（**普通权限，非管理员**）：
#   * 卷句柄用 ``dwDesiredAccess=0``（只查属性）能打开，用 GENERIC_READ 反而被拒；
#   * ``BusType`` 与设备型号（VendorId + ProductId）都能读到；
#   * ``seek-penalty``（判断机械盘 / SSD）在 NVMe 上能读，**USB 桥接的盘读不到**
#     —— 所以介质判断是"能读就用，读不到退回型号"，型号本身已足够认出是哪块盘。
#
# ⚠️ 输出缓冲区要**给足**：``STORAGE_DEVICE_DESCRIPTOR`` 末尾是变长数组，
# 只给结构体的 ``sizeof`` 会被写越界（实测直接 ACCESS_VIOLATION 0xC0000005）。

_BUS_TYPE_NAMES: dict[int, str] = {
    0: "未知总线", 1: "SCSI", 2: "ATAPI", 3: "ATA", 4: "IEEE1394", 5: "SSA",
    6: "光纤通道", 7: "USB", 8: "RAID", 9: "iSCSI", 10: "SAS", 11: "SATA",
    12: "SD", 13: "MMC", 14: "虚拟", 15: "虚拟文件", 16: "存储空间",
    17: "NVMe", 18: "SCM", 19: "UFS",
}

_IOCTL_STORAGE_QUERY_PROPERTY = 0x0002D1400
_PROPERTY_STANDARD_QUERY = 0
_STORAGE_DEVICE_PROPERTY = 0
_STORAGE_DEVICE_SEEK_PENALTY_PROPERTY = 7
_FILE_SHARE_READ_WRITE = 0x00000003
_OPEN_EXISTING = 3
_DEVICE_DESCRIPTOR_BUFFER = 1024        # 够放下型号/序列号那些变长字段


class _STORAGE_PROPERTY_QUERY(ctypes.Structure):
    _fields_ = [("PropertyId", ctypes.c_int),
                ("QueryType", ctypes.c_int),
                ("AdditionalParameters", ctypes.c_byte * 4)]


class _STORAGE_DEVICE_DESCRIPTOR(ctypes.Structure):
    _fields_ = [("Version", ctypes.c_ulong),
                ("Size", ctypes.c_ulong),
                ("DeviceType", ctypes.c_byte),
                ("DeviceTypeModifier", ctypes.c_byte),
                ("RemovableMedia", ctypes.c_byte),
                ("CommandQueueing", ctypes.c_byte),
                ("VendorIdOffset", ctypes.c_ulong),
                ("ProductIdOffset", ctypes.c_ulong),
                ("ProductRevisionOffset", ctypes.c_ulong),
                ("SerialNumberOffset", ctypes.c_ulong),
                ("BusType", ctypes.c_int),
                ("RawPropertiesLength", ctypes.c_ulong),
                ("RawDeviceProperties", ctypes.c_byte * 1)]


class _DEVICE_SEEK_PENALTY_DESCRIPTOR(ctypes.Structure):
    _fields_ = [("Version", ctypes.c_ulong),
                ("Size", ctypes.c_ulong),
                ("IncursSeekPenalty", ctypes.c_byte)]


def _open_volume(anchor: str) -> int | None:
    """打开卷句柄；失败返回 ``None``。

    ``dwDesiredAccess=0`` 是刻意的：只查属性不需要读权限，而 GENERIC_READ
    在普通权限下会被系统直接拒掉（实测 C: / F: 都打不开）。

    ⚠️ **只接受 ``X:\\`` 这种盘符形式**。``anchor`` 来自用户输入的路径，而
    ``Path(r"\\\\.\\PhysicalDrive0").anchor`` 会原样返回设备路径 —— 实测那样能
    直接打开物理盘（虽然 ``dwDesiredAccess=0`` 只能查属性、造不成破坏）。
    没必要为任何非盘符的东西开设备句柄，这里按白名单挡掉。
    """
    if os.name != "nt":
        return None
    drive = anchor.rstrip("\\")
    if len(drive) != 2 or drive[1] != ":" or not drive[0].isalpha():
        return None
    try:
        kernel32 = ctypes.windll.kernel32
        kernel32.CreateFileW.restype = ctypes.c_void_p
        kernel32.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_ulong, ctypes.c_ulong,
                                         ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong,
                                         ctypes.c_void_p]
        handle = kernel32.CreateFileW("\\\\.\\" + drive, 0,
                                      _FILE_SHARE_READ_WRITE, None, _OPEN_EXISTING, 0, None)
    except Exception:  # noqa: BLE001 - 统计信息绝不影响主流程
        return None
    if not handle or handle == ctypes.c_void_p(-1).value:
        return None
    return handle


def _query_property(handle: int, property_id: int, out_buffer, out_size: int) -> bool:
    """发一次 ``IOCTL_STORAGE_QUERY_PROPERTY``；成功返回 True。"""
    try:
        kernel32 = ctypes.windll.kernel32
        kernel32.DeviceIoControl.restype = ctypes.c_int
        kernel32.DeviceIoControl.argtypes = [ctypes.c_void_p, ctypes.c_ulong,
                                             ctypes.c_void_p, ctypes.c_ulong,
                                             ctypes.c_void_p, ctypes.c_ulong,
                                             ctypes.POINTER(ctypes.c_ulong), ctypes.c_void_p]
        query = _STORAGE_PROPERTY_QUERY()
        query.PropertyId = property_id
        query.QueryType = _PROPERTY_STANDARD_QUERY
        returned = ctypes.c_ulong(0)
        ok = kernel32.DeviceIoControl(handle, _IOCTL_STORAGE_QUERY_PROPERTY,
                                      ctypes.byref(query), ctypes.sizeof(query),
                                      out_buffer, out_size, ctypes.byref(returned), None)
        return bool(ok)
    except Exception:  # noqa: BLE001
        return False


def _close_volume(handle: int) -> None:
    try:
        ctypes.windll.kernel32.CloseHandle(ctypes.c_void_p(handle))
    except Exception:  # noqa: BLE001
        pass


def _ascii_at(raw: bytes, offset: int) -> str:
    """按字节偏移读一段 ASCII —— ``STORAGE_DEVICE_DESCRIPTOR`` 的字符串字段用法。"""
    if not offset or offset >= len(raw):
        return ""
    end = raw.find(b"\x00", offset)
    if end < 0:
        end = len(raw)
    return raw[offset:end].decode("ascii", "replace").strip()


def _seek_penalty(handle: int) -> bool | None:
    """``True`` = 机械盘（有寻道代价），``False`` = 固态盘，``None`` = 读不到。

    ⚠️ ``Version`` / ``Size`` 必须**由调用者预填**，全零缓冲区会被驱动直接拒掉
    （实测不填就是"查询失败"，填了 NVMe 立刻能读出 SSD）。
    USB 桥接的硬盘盒多半不报告这项，所以返回值允许是 ``None``。
    """
    try:
        descriptor = _DEVICE_SEEK_PENALTY_DESCRIPTOR()
        descriptor.Version = ctypes.sizeof(_DEVICE_SEEK_PENALTY_DESCRIPTOR)
        descriptor.Size = descriptor.Version
        if not _query_property(handle, _STORAGE_DEVICE_SEEK_PENALTY_PROPERTY,
                               ctypes.byref(descriptor), descriptor.Version):
            return None
        return bool(descriptor.IncursSeekPenalty)
    except Exception:  # noqa: BLE001
        return None


def probe_volume(path: Path | str) -> tuple[str, str, str]:
    """探测来源盘，返回 ``(总线名, 介质名, 型号)``；任何一项读不到就是空串。

    * **总线**：``BusType`` → "USB" / "NVMe" / "SATA" …（"USB 外接"就靠它）；
    * **介质**："机械盘" / "固态盘"（``seek-penalty``）—— USB 桥接的盘常读不到；
    * **型号**：``VendorId + ProductId``，如 ``WDC WD5000AAKX-001CA0`` ——
      介质读不到时靠它认盘（一眼看出是哪块老机械盘）。

    这个函数**永远不会抛异常**：统计信息只是诊断，不许影响报告生成。
    """
    if os.name != "nt":
        return ("", "", "")
    try:
        anchor = Path(path).anchor
    except Exception:  # noqa: BLE001
        return ("", "", "")
    if not anchor:
        return ("", "", "")

    handle = _open_volume(anchor)
    if handle is None:
        return ("", "", "")
    try:
        bus = model = ""
        buffer = ctypes.create_string_buffer(_DEVICE_DESCRIPTOR_BUFFER)
        if _query_property(handle, _STORAGE_DEVICE_PROPERTY, buffer, len(buffer)):
            descriptor = ctypes.cast(buffer,
                                     ctypes.POINTER(_STORAGE_DEVICE_DESCRIPTOR)).contents
            bus = _BUS_TYPE_NAMES.get(descriptor.BusType, "")
            # VendorId / ProductId 是定长字段，**直接拼接**才是完整型号
            # （本机实测：'WDC WD50' + '00AAKX-001CA0' = 'WDC WD5000AAKX-001CA0'）
            model = (_ascii_at(buffer.raw, descriptor.VendorIdOffset)
                     + _ascii_at(buffer.raw, descriptor.ProductIdOffset)).strip()
        penalty = _seek_penalty(handle)
        media = "" if penalty is None else ("机械盘" if penalty else "固态盘")
        return (bus, media, model)
    finally:
        _close_volume(handle)


def compose_drive_description(anchor: str, kind: str, bus: str, media: str,
                              model: str) -> str:
    """把已知信息拼成 ``H:\\（USB 外接 · 机械盘）`` 这样的描述。

    抽成**纯函数**是为了能测：真实的总线/介质/型号取决于这台机器插了什么盘，
    而组合规则本身应该在任何机器上都一样。
    """
    label = kind
    if bus == "USB" and kind != "可移动磁盘":
        # ⚠️ 这就是当初那个盲区：USB 硬盘盒被 GetDriveTypeW 报成"本地磁盘"，
        # 日志里跟内置 SSD 长得一模一样。这里换成"USB 外接"。
        # U 盘本身就叫"可移动磁盘"，那名字更准，不用换。
        label = "USB 外接"
    if not label:
        label = bus
    # 有介质结论就不塞型号了（日志行别太长）；介质读不到才退回型号
    parts = [part for part in (label, media or model) if part]
    if not parts:
        return anchor
    return f"{anchor}（{' · '.join(parts)}）"


def describe_drive(path: Path | str) -> str:
    """把来源路径描述成 ``F:\\（本地磁盘 · 固态盘）`` 这样的短文本。

    网络驱动器会被单独点出来：UNC 路径（``\\\\server\\share``）在资源管理器里
    看着像本地目录，但读取速度可能差一个数量级。USB 外接盘同样会被点出来 ——
    那正是 2026-10-10 那次性能排查真正缺的一条信息。
    """
    try:
        anchor = Path(path).anchor
    except Exception:  # noqa: BLE001
        return ""
    if not anchor:
        return ""
    bus, media, model = probe_volume(path)
    return compose_drive_description(anchor, drive_kind(path), bus, media, model)


def memory_usage_mb() -> tuple[float, float]:
    """返回 ``(当前工作集 MB, 峰值工作集 MB)``；取不到时返回 ``(0.0, 0.0)``。"""
    if os.name != "nt":
        return (0.0, 0.0)
    try:
        counters = _PROCESS_MEMORY_COUNTERS()
        counters.cb = ctypes.sizeof(counters)
        process = ctypes.windll.kernel32.GetCurrentProcess()
        # Windows 7 起在 kernel32 里叫 K32GetProcessMemoryInfo；老接口在 psapi 里。
        for module, name in (("kernel32", "K32GetProcessMemoryInfo"),
                             ("psapi", "GetProcessMemoryInfo")):
            try:
                function = getattr(getattr(ctypes.windll, module), name)
            except Exception:  # noqa: BLE001 - 这个 DLL/符号不存在就试下一个
                continue
            function.restype = ctypes.c_int
            function.argtypes = [ctypes.c_void_p,
                                 ctypes.POINTER(_PROCESS_MEMORY_COUNTERS),
                                 ctypes.c_uint]
            if function(process, ctypes.byref(counters), counters.cb):
                return (counters.WorkingSetSize / 1048576.0,
                        counters.PeakWorkingSetSize / 1048576.0)
    except Exception:  # noqa: BLE001
        pass
    return (0.0, 0.0)


def system_memory_mb() -> tuple[float, float]:
    """返回 ``(系统可用物理内存 MB, 物理内存总量 MB)``；取不到时返回 ``(0.0, 0.0)``。"""
    if os.name != "nt":
        return (0.0, 0.0)
    try:
        status = _MEMORYSTATUSEX()
        status.dwLength = ctypes.sizeof(status)
        if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
            return (status.ullAvailPhys / 1048576.0, status.ullTotalPhys / 1048576.0)
    except Exception:  # noqa: BLE001
        pass
    return (0.0, 0.0)


@dataclass
class RunStats:
    """一次报告生成的分段统计；各字段由 :mod:`exif_core` 在流程中填充。"""

    source: str = ""            # 来源描述，如 "F:\（本地磁盘）"
    drive: str = ""             # 盘类型名，如 "本地磁盘"
    photos: int = 0             # 照片张数
    bytes_total: int = 0        # 照片总字节数
    workers: int = 0            # 缩略图并发线程数
    cached_photos: int = 0      # 增量模式命中缓存的张数（0 = 没开增量）

    read_seconds: float = 0.0
    exiftool_chunks: int = 0    # ExifTool 调了几块
    exiftool_hits: int = 0      # 其中直接命中的张数
    exiftool_seconds: float = 0.0
    fallback_photos: int = 0    # 回退到 ExifRead 的张数
    fallback_seconds: float = 0.0

    thumbnail_seconds: float = 0.0
    thumbnails_made: int = 0

    write_seconds: float = 0.0
    total_seconds: float = 0.0
    peak_memory_mb: float = 0.0
    available_memory_mb: float = 0.0
    total_memory_mb: float = 0.0

    def fill_memory(self) -> None:
        """记录当前进程峰值内存与系统可用内存（在报告写完后调用）。"""
        _, peak = memory_usage_mb()
        available, total = system_memory_mb()
        self.peak_memory_mb = peak
        self.available_memory_mb = available
        self.total_memory_mb = total


def format_stats(stats: RunStats) -> list[str]:
    """把统计渲染成若干行文本（不含时间戳/级别，由调用方交给 logger）。"""
    head = f"运行统计：{stats.photos} 张 / {human_size(stats.bytes_total)}"
    if stats.source:
        head += f"，来源 {stats.source}"
    if stats.workers:
        head += f"，缩略图并发 {stats.workers} 线程"
    if stats.cached_photos:
        head += f"，增量命中 {stats.cached_photos} 张"
    lines = [head]

    detail = (f"ExifTool {stats.exiftool_chunks} 块命中 {stats.exiftool_hits} 张"
              f" {stats.exiftool_seconds:.1f} 秒")
    if stats.fallback_photos or stats.fallback_seconds:
        detail += (f"；ExifRead 回退 {stats.fallback_photos} 张"
                   f" {stats.fallback_seconds:.1f} 秒")
    lines.append(f"  读取信息：{stats.read_seconds:.1f} 秒（{detail}）")

    if stats.thumbnails_made or stats.thumbnail_seconds:
        lines.append(f"  生成缩略图：{stats.thumbnail_seconds:.1f} 秒"
                     f"（{stats.thumbnails_made} 张）")
    else:
        lines.append("  生成缩略图：未启用")

    lines.append(f"  写入报告：{stats.write_seconds:.1f} 秒")

    tail = f"  合计：{stats.total_seconds:.1f} 秒"
    if stats.peak_memory_mb:
        tail += f"，峰值内存 {stats.peak_memory_mb:.0f} MB"
    if stats.total_memory_mb:
        tail += (f"，系统可用 {stats.available_memory_mb:.0f} MB"
                 f" / 共 {stats.total_memory_mb:.0f} MB")
    lines.append(tail)
    return lines


def format_stats_text(stats: RunStats) -> str:
    """``format_stats`` 的单字符串版本，便于直接写进日志区或剪贴板。"""
    return "\n".join(format_stats(stats))
