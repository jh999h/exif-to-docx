# SPDX-License-Identifier: GPL-3.0-or-later
"""照片 EXIF 读取与 Word 报告生成。

本模块同时为 Excel/CSV/JSON 报告提供共享的“准备数据”流程：

1. :func:`prepare_photos` 扫描照片 -> 批量读取 EXIF -> 生成缩略图；
2. 各格式的写出函数只负责排版，不再重复读取。

性能上最重要的一点：EXIF 采用 **一次 ExifTool 进程读取一批照片**
（``-@ 参数文件``），而不是每张照片启动一次。实测 6 张照片从 0.81 秒
降到 0.14 秒，照片越多差距越大。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field as dataclass_field
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from typing import Callable, Iterator, Sequence

import exifread
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from docx.table import _Cell

from ffmpeg_thumbnail import (
    cleanup_thumbnails,
    generate_thumbnail,
    image_aspect_ratio,
    is_docx_compatible_image,
)
from geo import DEFAULT_MAP_PROVIDER, map_link, map_provider_label
from perf_stats import RunStats, describe_drive, drive_kind
from process_utils import create_temp_dir, find_exiftool, human_size, run_capture
from run_log import get_logger

logger = get_logger(__name__)

# 支持的照片格式；目录模式下只扫描这些扩展名。
SUPPORTED_EXTENSIONS = {
    ".jpg", ".jpeg", ".tif", ".tiff", ".png", ".webp", ".heic", ".heif",
    ".nef", ".nrw", ".cr2", ".cr3", ".arw", ".raf", ".orf", ".rw2",
    ".dng", ".pef", ".srw",
}
GENERIC_PLACEHOLDERS = {"", "none", "unknown", "n/a", "未找到", "-"}

# ---------------------------------------------------------------- 字段定义

FIELD_ORDER: tuple[str, ...] = (
    "thumbnail", "name", "folder", "date", "shutter", "make", "camera", "lens",
    "focal", "focal35", "aperture", "exposure", "iso", "dimensions",
    "filesize", "latitude", "longitude", "map",
)
FIELD_LABELS: dict[str, str] = {
    "thumbnail": "缩略图",
    "name": "照片名称",
    "folder": "所在文件夹",
    "date": "拍摄日期",
    "shutter": "快门数",
    "make": "厂商",
    "camera": "相机名称",
    "lens": "镜头名称",
    "focal": "焦距",
    "focal35": "等效焦距",
    "aperture": "光圈",
    "exposure": "曝光时间",
    "iso": "ISO",
    "dimensions": "尺寸",
    "filesize": "文件大小",
    "latitude": "GPS 纬度",
    "longitude": "GPS 经度",
    "map": "地图",
}
# 每列在 Word/Excel 里的相对宽度权重，最终会按可用宽度等比缩放。
FIELD_WIDTHS: dict[str, float] = {
    "thumbnail": 2.3, "name": 1.7, "folder": 1.8, "date": 1.3, "shutter": 0.8,
    "make": 1.0, "camera": 1.4, "lens": 1.9, "focal": 0.9, "focal35": 0.9, "aperture": 0.7,
    "exposure": 0.9, "iso": 0.6, "dimensions": 1.0, "filesize": 0.8,
    "latitude": 1.0, "longitude": 1.0, "map": 0.8,
}
DEFAULT_FIELDS: tuple[str, ...] = (
    "thumbnail", "name", "date", "shutter", "make", "camera", "lens", "focal",
    "latitude", "longitude", "map",
)
FIELD_ALIASES: dict[str, str] = {
    "all": "all", "全部": "all", "*": "all",
    "default": "default", "默认": "default",
    "文件名": "name", "照片名": "name", "name": "name", "filename": "name",
    "文件夹": "folder", "路径": "folder", "folder": "folder", "path": "folder",
    "日期": "date", "拍摄时间": "date", "date": "date", "time": "date",
    "快门": "shutter", "shutter": "shutter", "shuttercount": "shutter",
    "厂商": "make", "品牌": "make", "制造商": "make",
    "make": "make", "manufacturer": "make", "brand": "make",
    "相机": "camera", "机型": "camera", "camera": "camera", "model": "camera",
    "镜头": "lens", "lens": "lens",
    "焦距": "focal", "focal": "focal",
    "等效焦距": "focal35", "focal35": "focal35", "35mm": "focal35",
    "光圈": "aperture", "aperture": "aperture", "fnumber": "aperture",
    "曝光": "exposure", "快门速度": "exposure", "exposure": "exposure",
    "iso": "iso", "感光度": "iso",
    "尺寸": "dimensions", "分辨率": "dimensions", "dimensions": "dimensions",
    "大小": "filesize", "文件大小": "filesize", "filesize": "filesize",
    "纬度": "latitude", "gps纬度": "latitude", "latitude": "latitude", "lat": "latitude",
    "经度": "longitude", "gps经度": "longitude", "longitude": "longitude", "lon": "longitude",
    "地图": "map", "map": "map", "位置": "map",
}
for _key, _label in FIELD_LABELS.items():
    FIELD_ALIASES.setdefault(_label, _key)

# ExifTool 只输出这些标签，避免整份 MakerNote 撑爆内存。
EXIFTOOL_TAGS: tuple[str, ...] = (
    "Error", "Make", "Model", "LensModel", "Lens", "LensInfo", "LensID", "LensType",
    "DateTimeOriginal", "CreateDate", "DateTimeDigitized", "ModifyDate",
    "GPSLatitude", "GPSLongitude",
    "FocalLength", "FocalLengthIn35mmFormat", "FNumber", "Aperture",
    "ExposureTime", "ShutterSpeed", "ISO",
    "ShutterCount", "ImageCount", "ExposureCount", "MechanicalShutterCount",
    "ShutterReleases", "TotalShutterReleases", "Actuations",
    "ImageSize", "ExifImageWidth", "ExifImageHeight",
    "Artist", "Copyright", "Software",
)
SHUTTER_TAGS: tuple[str, ...] = (
    "ShutterCount", "ImageCount", "ExposureCount", "MechanicalShutterCount",
    "ShutterReleases", "TotalShutterReleases", "Actuations",
)
DATE_TAGS: tuple[str, ...] = (
    "DateTimeOriginal", "CreateDate", "DateTimeDigitized", "ModifyDate",
)

STAGE_READ = "读取信息"
STAGE_THUMBNAIL = "生成缩略图"
STAGE_WRITE = "写入报告"

PhotoFields = dict[str, str]
ProgressCallback = Callable[[str, int, int, Path, PhotoFields], None]
CancelCallback = Callable[[], bool]

EXIFTOOL_CHUNK_SIZE = 150


class ReportCancelled(Exception):
    """用户在生成过程中取消任务。"""


# ---------------------------------------------------------------- 取值格式化


# XML（docx / xlsx）不允许的控制字符，只保留 \t \n \r。
# 真实相机不会写这些，但损坏或被编辑过的文件可能带；一旦进了表格，
# python-docx 会抛 ValueError、openpyxl 会抛 IllegalCharacterError，
# 结果不是“这张照片降级”，而是**整份报告生成失败**。
ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# 双向文本控制符与零宽字符。这些字符**肉眼不可见**，却能让同一段文字显示成
# 完全不同的样子：文件名 "photo\u202egnp.exe" 在 Word / Excel / 编辑器里会渲染成
# "photoexe.png"（RLO 让其后的文字反向显示）。EXIF 里出现它们必然是文件被构造或
# 损坏过，没有任何正当用途，一律删除。
# **保留** U+200C / U+200D（ZWNJ / ZWJ）—— emoji 序列和部分语言的正常文本需要它们。
INVISIBLE_DIRECTION_CHARS = re.compile(r"[\u200b\u202a-\u202e\u2060\u2066-\u2069\ufeff]")


def clean_text(value: object) -> str:
    """剔除控制字符（XML 非法的 + 不可见的双向/零宽字符），其余原样保留。

    与 :func:`non_empty` 的区别：**不** strip、**不**判断占位值 —— 用于文件名、
    路径这类"内容本身就是有效数据，只是可能被塞了脏字符"的地方。
    """
    text = str(value)
    if ILLEGAL_XML_CHARS.search(text):
        text = ILLEGAL_XML_CHARS.sub("\ufffd", text)
    if INVISIBLE_DIRECTION_CHARS.search(text):
        text = INVISIBLE_DIRECTION_CHARS.sub("", text)
    return text


def non_empty(value: object) -> str:
    """把 EXIF 值统一转成文本，过滤占位值，并剔除控制字符。"""
    if value is None:
        return ""
    text = str(value).strip()
    if isinstance(value, float) and value == int(value):
        text = str(int(value))
    if ILLEGAL_XML_CHARS.search(text):
        text = ILLEGAL_XML_CHARS.sub("\ufffd", text)
    if INVISIBLE_DIRECTION_CHARS.search(text):
        # 这些是零宽的，直接删掉而不是换成 �，免得报告里凭空多个占位符
        text = INVISIBLE_DIRECTION_CHARS.sub("", text)
    return "" if text.lower() in GENERIC_PLACEHOLDERS else text


def split_rational(value: object) -> float | None:
    """解析 EXIF 里的“分数”写法：``1/250``、``28 10``、``2.8``、``0.004``。"""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = non_empty(value)
    if not text:
        return None
    text = text.strip().replace(",", ".")
    match = re.fullmatch(r"([-+]?\d+(?:\.\d+)?)\s*/\s*([-+]?\d+(?:\.\d+)?)", text)
    if match:
        denominator = float(match.group(2))
        return float(match.group(1)) / denominator if denominator else None
    match = re.fullmatch(r"([-+]?\d+(?:\.\d+)?)\s+([-+]?\d+(?:\.\d+)?)", text)
    if match:
        denominator = float(match.group(2))
        return float(match.group(1)) / denominator if denominator else None
    match = re.fullmatch(r"([-+]?\d*\.?\d+)", text)
    if match:
        return float(match.group(1))
    return None


def format_date(value: object) -> str:
    """把 ``2023:05:12 10:23:45`` 规范成 ``2023-05-12 10:23:45``。"""
    text = non_empty(value)
    if not text:
        return ""
    match = re.match(r"^(\d{4})[:\-](\d{2})[:\-](\d{2})[T ]?(\d{2}:\d{2}:\d{2})?", text)
    if not match:
        return text
    date_part = f"{match.group(1)}-{match.group(2)}-{match.group(3)}"
    return f"{date_part} {match.group(4)}" if match.group(4) else date_part


def date_sort_key(value: str) -> tuple[int, str]:
    """排序用：没有日期的排在最后。"""
    text = non_empty(value)
    return (0, text) if text else (1, "")


def format_aperture(value: object) -> str:
    number = split_rational(value)
    if number is None or number <= 0:
        return non_empty(value)
    return f"f/{number:g}"


def format_exposure(value: object) -> str:
    seconds = split_rational(value)
    if seconds is None or seconds <= 0:
        return non_empty(value)
    if seconds >= 1:
        return f"{seconds:g} s"
    # 四舍五入取整（不用 round()：它是银行家舍入，0.4 s 的倒数 2.5 会变成 1/2 s）
    return f"1/{max(1, int(1 / seconds + 0.5))} s"


def parse_focal_value(value: object) -> str:
    """把各种焦距写法（``24.0 mm``、``24 - 70 mm``、分数、数组）转成 ``24-70mm``。"""
    if value is None:
        return ""
    if isinstance(value, (list, tuple)):
        numbers = [split_rational(item) for item in value]
        numbers = [number for number in numbers if number]
        return _format_focal_numbers(numbers)
    text = non_empty(value)
    if not text:
        return ""
    # ExifRead 把 RATIONAL 输出成 "[24, 1]"（分子, 分母），LensInfo 则是
    # "[24, 1, 70, 1, 28, 10, 28, 10]"（四个分数）。必须两两相除：否则 24/1
    # 会被当成“24 到 1mm”的焦段，报告里出现 24-1mm 这种假范围。
    bracket = re.fullmatch(r"\s*\[\s*([^\]]*)\]\s*", text)
    if bracket:
        raw = [float(item) for item in re.findall(r"\d+(?:\.\d+)?", bracket.group(1))]
        if len(raw) >= 2 and len(raw) % 2 == 0:
            raw = [raw[index] / raw[index + 1] if raw[index + 1] else raw[index]
                   for index in range(0, len(raw), 2)]
        return _format_focal_numbers(raw) if raw else text
    numbers = [float(item) for item in re.findall(r"\d+(?:\.\d+)?", text)]
    if not numbers:
        return text
    return _format_focal_numbers(numbers)


def _format_focal_numbers(numbers: Sequence[float]) -> str:
    if not numbers:
        return ""
    if len(numbers) >= 2 and numbers[0] != numbers[1]:
        return f"{numbers[0]:g}-{numbers[1]:g}mm"
    return f"{numbers[0]:g}mm"


def format_decimal(value: object, hemisphere: object = "") -> str:
    """把十进制坐标转成文本，并按 N/S/E/W 修正正负号。"""
    number = split_rational(value)
    if number is None:
        text = non_empty(value)
        match = re.search(r"([-+]?\d+(?:\.\d+)?)", text)
        if not match:
            return ""
        number = float(match.group(1))
    marker = non_empty(hemisphere).upper()[:1]
    if marker in {"S", "W"}:
        number = -abs(number)
    elif marker in {"N", "E"}:
        number = abs(number)
    return f"{number:.6f}"


def coordinate_from_text(value: object, hemisphere: object = "") -> str:
    """解析 ExifTool 的 ``39.907222 N`` 或 ExifRead 的度分秒列表。"""
    if isinstance(value, (list, tuple)):
        try:
            parts = [float(item) for item in value]
        except (TypeError, ValueError):
            return ""
        if len(parts) >= 3:
            decimal = parts[0] + parts[1] / 60 + parts[2] / 3600
        elif len(parts) == 2:
            decimal = parts[0] + parts[1] / 60
        elif len(parts) == 1:
            decimal = parts[0]
        else:
            return ""
        marker = non_empty(hemisphere).upper()[:1]
        if marker in {"S", "W"}:
            decimal = -abs(decimal)
        return f"{decimal:.6f}"
    text = non_empty(value)
    if not text:
        return ""
    marker = non_empty(hemisphere).upper()[:1]
    if not marker:
        match = re.search(r"([NSEW])\s*$", text.upper())
        if match:
            marker = match.group(1)
    number = split_rational(re.sub(r"[NSEWnsew\"'°]", " ", text).strip()) if not re.match(
        r"^[-+]?\d+(\.\d+)?$", text.strip()
    ) else split_rational(text)
    if number is None:
        match = re.search(r"([-+]?\d+(?:\.\d+)?)", text)
        if not match:
            return ""
        number = float(match.group(1))
    if marker in {"S", "W"}:
        number = -abs(number)
    return f"{number:.6f}"


def format_dimensions(tags: dict[str, object]) -> str:
    size_text = non_empty(tags.get("ImageSize"))
    if size_text:
        return size_text.replace("x", "×").replace(" ", "")
    width, height = non_empty(tags.get("ExifImageWidth")), non_empty(tags.get("ExifImageHeight"))
    if width and height:
        return f"{width}×{height}"
    return ""


# EXIF 的 Make 常写成公司全称（"NIKON CORPORATION"），报告里统一成品牌名。
# 表里没有的厂商只做温和清理、不猜大小写，免得把 "DJI" 写成 "Dji"。
MAKE_ALIASES: dict[str, str] = {
    "nikon": "Nikon", "nikon corporation": "Nikon",
    "canon": "Canon", "canon inc": "Canon",
    "sony": "Sony", "sony corporation": "Sony",
    "fujifilm": "Fujifilm", "fujifilm corporation": "Fujifilm",
    "olympus": "Olympus", "olympus corporation": "Olympus",
    "olympus imaging corp": "Olympus", "om digital solutions": "OM System",
    "panasonic": "Panasonic", "panasonic corporation": "Panasonic",
    "pentax": "Pentax", "pentax corporation": "Pentax",
    "ricoh": "Ricoh", "ricoh imaging company, ltd": "Ricoh",
    "leica": "Leica", "leica camera ag": "Leica",
    "hasselblad": "Hasselblad", "sigma": "Sigma", "tamron": "Tamron",
    "casio": "Casio", "casio computer co.,ltd": "Casio",
    "kodak": "Kodak", "eastman kodak company": "Kodak",
    "phase one": "Phase One", "phase one a/s": "Phase One",
    "dji": "DJI", "gopro": "GoPro", "insta360": "Insta360",
    "blackmagic design": "Blackmagic Design",
    "apple": "Apple",
    "samsung": "Samsung", "samsung electronics": "Samsung",
    "huawei": "Huawei", "xiaomi": "Xiaomi", "oppo": "OPPO", "vivo": "vivo",
    "oneplus": "OnePlus", "honor": "HONOR", "google": "Google",
    "motorola": "Motorola", "nothing": "Nothing", "fairphone": "Fairphone",
    "zte": "ZTE", "meizu": "Meizu", "lenovo": "Lenovo", "asus": "ASUS",
    "microsoft": "Microsoft", "lg electronics": "LG", "amazon": "Amazon",
}
# 兜底清理用的公司后缀。**长的必须排在短的之前**：format_make 命中第一个就停，
# 短后缀排在前面会把 "Acme Imaging Corp." 截成 "Acme Imaging"。
# 测试 test_make_suffixes_longest_first 盯着“长度非递增”这个不变量。
MAKE_SUFFIXES: tuple[str, ...] = (
    " imaging corporation",   # 20
    " optical co., ltd.",     # 18
    " imaging corp.",         # 14
    " company, ltd.",         # 14
    " company ltd.",          # 13
    " corporation",           # 12
    " co., ltd.",             # 10
    " co.,ltd.",              # 9
    " co. ltd.",              # 9
    " company",               # 8
    " co.,ltd",               # 8
    " corp.",                 # 6
    " corp",                  # 5
    " inc.",                  # 5
    " ltd.",                  # 5
    " gmbh",                  # 5
    " s.a.",                  # 5
    " inc",                   # 4
    " ltd",                   # 4
    " a/s",                   # 4
    " ag",                    # 3
)


def format_make(make: object) -> str:
    """把 EXIF 的 Make 规范成好认的厂商名：``NIKON CORPORATION`` → ``Nikon``。

    查表命中就返回品牌名；查不到的只去掉公司后缀，不改写大小写——宁可
    不美化，也不能把 ``DJI`` 猜成 ``Dji``。取不到 Make 时返回空字符串，
    由上层决定怎么显示。
    """
    text = non_empty(make)
    if not text:
        return ""
    key = text.strip().rstrip(".").lower()
    if key in MAKE_ALIASES:
        return MAKE_ALIASES[key]
    cleaned = text.strip()
    lowered = cleaned.lower()
    for suffix in MAKE_SUFFIXES:
        if lowered.endswith(suffix):
            trimmed = cleaned[: len(cleaned) - len(suffix)].strip(" ,")
            if trimmed:
                cleaned = trimmed
            break
    return cleaned


def format_camera(make: object, model: object) -> str:
    """合并厂商和机型；机型已含厂商名时不重复。"""
    make_text, model_text = format_make(make), non_empty(model)
    if not model_text:
        return make_text
    if not make_text:
        return model_text
    first_word = make_text.split()[0].lower()
    if first_word and first_word in model_text.lower():
        return model_text
    return f"{make_text} {model_text}"


def resolve_fields(specification: object) -> tuple[str, ...]:
    """把 ``"all"`` / ``"缩略图,ISO"`` / 列表解析成字段键元组。"""
    if specification is None:
        return DEFAULT_FIELDS
    if isinstance(specification, str):
        items = [item.strip() for item in re.split(r"[,，;；\s]+", specification) if item.strip()]
    else:
        items = [str(item).strip() for item in specification]
    if not items:
        return DEFAULT_FIELDS
    if any(item.lower() in {"all", "全部", "*"} for item in items):
        return FIELD_ORDER
    if any(item.lower() in {"default", "默认"} for item in items):
        return DEFAULT_FIELDS
    resolved: list[str] = []
    for item in items:
        key = FIELD_ALIASES.get(item) or FIELD_ALIASES.get(item.lower())
        if key and key not in {"all", "default"} and key not in resolved:
            resolved.append(key)
    return tuple(resolved) or DEFAULT_FIELDS


def field_label(key: str) -> str:
    return FIELD_LABELS.get(key, key)


# ---------------------------------------------------------------- 报告参数


@dataclass
class ReportOptions:
    """报告生成参数，GUI 和命令行共用。"""

    fields: Sequence[str] = DEFAULT_FIELDS
    thumbnails: bool = True
    thumbnail_box: tuple[int, int] = (640, 480)
    thumbnail_quality: int = 82
    orientation: str = "landscape"
    sort_by: str = "name"
    recursive: bool = True
    group_by_date: bool = False
    workers: int = 0
    exiftool_timeout: float = 120
    # 增量模式：跳过"大小和修改时间都没变"的照片，复用上次读到的字段与缩略图。
    # ⚠️ 它不影响报告内容 —— 报告仍然包含全部照片，只是省掉重复读取。
    incremental: bool = False
    # “地图”列用哪家地图：amap（高德，默认，国内直连）/ baidu / osm
    map_provider: str = DEFAULT_MAP_PROVIDER

    def effective_fields(self) -> tuple[str, ...]:
        """关闭缩略图时自动去掉缩略图列，避免整列“无预览”。"""
        fields = [field for field in self.fields if field in FIELD_LABELS]
        if not self.thumbnails:
            fields = [field for field in fields if field != "thumbnail"]
        return tuple(fields) or tuple(field for field in DEFAULT_FIELDS if field != "thumbnail")

    def effective_workers(self, count: int) -> int:
        if self.workers > 0:
            return max(1, min(self.workers, count))
        return max(1, min(8, os.cpu_count() or 4, count))


@dataclass
class ReportResult:
    output_path: Path
    total: int
    succeeded: int
    failed: list[tuple[Path, str]] = dataclass_field(default_factory=list)
    elapsed: float = 0.0
    stats: RunStats | None = None

    @property
    def failure_count(self) -> int:
        return len(self.failed)


@dataclass
class PreparedPhotos:
    """读取完成的照片数据；``close()`` 负责清理临时缩略图目录。"""

    photos: list[Path]
    fields: dict[Path, PhotoFields]
    thumbnails: dict[Path, str | None]
    cache_dir: Path
    stats: RunStats = dataclass_field(default_factory=RunStats)

    def close(self) -> None:
        cleanup_thumbnails(self.cache_dir)

    def __enter__(self) -> "PreparedPhotos":
        return self

    def __exit__(self, *_exc_info: object) -> None:
        self.close()

    @property
    def failed(self) -> list[tuple[Path, str]]:
        return [(path, self.fields.get(path, {}).get("error", "")) for path in self.photos
                if self.fields.get(path, {}).get("error")]


# ---------------------------------------------------------------- EXIF 读取


def _normalize_path(path: Path) -> str:
    """把路径统一成绝对形式，用于和 ExifTool 回传的键比对。

    ExifTool 的 ``SourceFile`` 永远是绝对路径，所以这里也必须绝对化：以前只做
    ``normpath``，命令行传相对路径（``python exif_to_docx.py photos``）时键就成了
    ``photos\\img.jpg``，和 ``f:\\...\\photos\\img.jpg`` 对不上，整批结果被当成
    “没读到”而逐张回退 ExifRead —— 批量加速、MakerNote、RAW 内嵌预览全部失效。
    """
    try:
        absolute = Path(path).resolve()
    except OSError:  # 路径异常时退回不解析链接的形式
        absolute = Path(os.path.abspath(str(path)))
    return os.path.normcase(os.path.normpath(str(absolute)))


def _path_key(path_text: str) -> str:
    """轻量规范化：只折叠大小写与分隔符，**不解析**路径。

    :func:`_normalize_path` 会对路径做一次 ``resolve()``（Windows 上是
    ``GetFinalPathNameByHandle``，一次系统调用）。ExifTool 往返的两端 —— 传进去的
    参数和回传的 ``SourceFile`` —— 都已经是绝对路径，再解析一遍纯属浪费。
    """
    return os.path.normcase(os.path.normpath(path_text))


def _absolute_paths(photos: Sequence[Path]) -> dict[Path, str]:
    """一次算好每张照片的绝对路径字符串（ExifTool 参数与查表共用）。

    以前这张表被算了三遍：``lookup``（而且算完从没用过）、循环里查表、ExifTool
    的参数列表。慢盘上每张照片两次多余的 ``resolve()``，几百张时很可观。
    """
    absolute: dict[Path, str] = {}
    for photo in photos:
        try:
            absolute[photo] = str(Path(photo).resolve())
        except OSError:  # 路径异常时退回不解析链接的形式
            absolute[photo] = os.path.abspath(str(photo))
    return absolute


def extract_with_exiftool_chunk(
    photos: Sequence[Path],
    timeout: float = 120,
    absolute: Sequence[str] | None = None,
) -> dict[str, PhotoFields]:
    """一次 ExifTool 调用读取一批照片，返回 ``规范化路径 -> 字段``。

    ``absolute`` 是与 ``photos`` 一一对应的**已解析**绝对路径；传了就能省掉本函数
    内部的每张 ``resolve()``（调用方通常已经算过一次，见 :func:`_absolute_paths`）。
    """
    exiftool = find_exiftool()
    if not exiftool:
        return {}
    if absolute is None:
        absolute = [str(Path(photo).resolve()) for photo in photos]
    temp_dir = create_temp_dir("exif_args_")
    try:
        argument_file = temp_dir / "args.txt"
        arguments = ["-j", "-c", "%.6f", "-charset", "filename=UTF8"]
        arguments += [f"-{tag}" for tag in EXIFTOOL_TAGS]
        arguments += list(absolute)
        argument_file.write_text("\n".join(arguments) + "\n", encoding="utf-8")
        result = run_capture(
            [exiftool, "-@", str(argument_file)],
            timeout=timeout,
            cwd=Path(photos[0]).parent if photos else None,
        )
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)
    if result is None or result.returncode != 0 or not result.stdout:
        # 以前这里直接 ``return {}``，于是"ExifTool 根本没起来""返回码非零""输出为空"
        # 三种情况在日志里长得一模一样，一张都读不到却毫无线索 —— 打包版里
        # ExifTool 明明被找到了却全部回退 ExifRead，就是被这一点坑住的。
        # 失败必须留下证据。
        if result is None:
            logger.warning(
                "ExifTool 没能启动（子进程创建失败或被安全软件拦截），本批 %d 张全部回退 ExifRead",
                len(photos),
            )
        else:
            logger.warning(
                "ExifTool 返回不可用结果：returncode=%s，stdout=%d 字节，stderr=%s",
                result.returncode,
                len(result.stdout or ""),
                (result.stderr or "").strip()[:400] or "(空)",
            )
        return {}
    try:
        records = json.loads(result.stdout)
    except (json.JSONDecodeError, TypeError):
        return {}
    if not isinstance(records, list):
        return {}
    mapping: dict[str, PhotoFields] = {}
    for record in records:
        if not isinstance(record, dict):
            continue
        source = record.get("SourceFile")
        if not source:
            continue
        mapping[_path_key(str(source))] = photo_fields_from_tags(record)
    return mapping


def photo_fields_from_tags(tags: dict[str, object]) -> PhotoFields:
    """把 ExifTool 的 JSON 记录转换成统一的字段字典。"""
    problem = non_empty(tags.get("Error"))
    if problem:
        return empty_fields(f"读取失败：{problem}")
    shutter = next((non_empty(tags.get(key)) for key in SHUTTER_TAGS if non_empty(tags.get(key))), "")
    capture_date = next((non_empty(tags.get(key)) for key in DATE_TAGS if non_empty(tags.get(key))), "")

    lens = next((non_empty(tags.get(key)) for key in ("LensModel", "LensName", "Lens") if non_empty(tags.get(key))), "")
    if not lens:
        lens_id = non_empty(tags.get("LensID"))
        lens = lens_id if lens_id and not is_numeric_value(lens_id) else ""

    latitude = coordinate_from_text(tags.get("GPSLatitude"))
    longitude = coordinate_from_text(tags.get("GPSLongitude"))

    focal = parse_focal_value(tags.get("FocalLength"))
    if not focal:
        focal = parse_focal_value(tags.get("LensInfo"))
    if not focal:
        focal = parse_focal_value(tags.get("Lens"))

    fields: PhotoFields = {
        "date": format_date(capture_date),
        "shutter": shutter,
        "make": format_make(tags.get("Make")),
        "camera": format_camera(tags.get("Make"), tags.get("Model")),
        "lens": lens,
        "focal": focal,
        "focal35": parse_focal_value(tags.get("FocalLengthIn35mmFormat")),
        "aperture": format_aperture(tags.get("FNumber") or tags.get("Aperture")),
        "exposure": format_exposure(tags.get("ExposureTime") or tags.get("ShutterSpeed")),
        "iso": non_empty(tags.get("ISO")),
        "dimensions": format_dimensions(tags),
        "latitude": latitude,
        "longitude": longitude,
        "software": non_empty(tags.get("Software")),
        "artist": non_empty(tags.get("Artist")),
        "copyright": non_empty(tags.get("Copyright")),
    }
    # 可识别的图像至少会给出 ImageSize；一个字段都没有说明 ExifTool 读不了这个文件。
    if not any(fields.values()):
        return empty_fields("读取失败：无法识别的图像文件")
    return fields


def is_numeric_value(value: str) -> bool:
    """Nikon LensID 有时只有数字编码，不能当作镜头型号显示。"""
    text = value.strip()
    return bool(text) and text.replace(".", "", 1).replace("-", "", 1).isdigit()


def extract_with_exifread(photo_path: Path) -> PhotoFields:
    """没有 ExifTool 时用 ExifRead 读取标准 EXIF 和部分 MakerNote。"""
    with photo_path.open("rb") as photo_file:
        tags = exifread.process_file(photo_file, details=True)

    capture_date = next((non_empty(tags.get(key)) for key in (
        "EXIF DateTimeOriginal", "EXIF DateTimeDigitized",
        "Image DateTime", "Image DateTimeOriginal",
    ) if non_empty(tags.get(key))), "")
    shutter = next((value for tag_name, tag_value in tags.items()
                    if any(marker in tag_name.lower() for marker in (
                        "shuttercount", "shutter count", "imagecount", "image count",
                        "shutterreleases", "shutter releases", "totalshutterreleases", "actuations"))
                    and (value := non_empty(tag_value))), "")

    latitude_tag = tags.get("GPS GPSLatitude")
    longitude_tag = tags.get("GPS GPSLongitude")
    latitude = coordinate_from_text(_values(latitude_tag), tags.get("GPS GPSLatitudeRef")) if latitude_tag is not None else ""
    longitude = coordinate_from_text(_values(longitude_tag), tags.get("GPS GPSLongitudeRef")) if longitude_tag is not None else ""

    focal = extract_focal_length(tags)
    aperture = format_aperture(tags.get("EXIF FNumber"))
    exposure = format_exposure(tags.get("EXIF ExposureTime"))
    dimensions = ""
    width, height = non_empty(tags.get("EXIF ExifImageWidth")), non_empty(tags.get("EXIF ExifImageLength"))
    if width and height:
        dimensions = f"{width}×{height}"

    return {
        "date": format_date(capture_date),
        "shutter": shutter,
        "make": format_make(tags.get("Image Make")),
        "camera": format_camera(tags.get("Image Make"), tags.get("Image Model")),
        "lens": format_nikon_lens(tags),
        "focal": focal,
        "focal35": parse_focal_value(tags.get("EXIF FocalLengthIn35mmFilm")),
        "aperture": aperture,
        "exposure": exposure,
        "iso": non_empty(tags.get("EXIF ISOSpeedRatings")),
        "dimensions": dimensions,
        "latitude": latitude,
        "longitude": longitude,
        "software": non_empty(tags.get("Image Software")),
        "artist": non_empty(tags.get("Image Artist")),
        "copyright": non_empty(tags.get("Image Copyright")),
    }


def _values(tag: object) -> object:
    """ExifRead 的 IFD 标签把值放在 ``values`` 属性里。"""
    return getattr(tag, "values", tag)


def extract_focal_length(tags: dict[object, object]) -> str:
    """优先通用焦距字段，回退到镜头信息/尼康 MakerNote。"""
    for keys in (
        ("FocalLength", "LensFocalLength", "Focal Length", "FocalLengthIn35mmFilm", "FocalLength35mm"),
        ("LensInfo", "LensMinMaxFocalMaxAperture", "MakerNote LensMinMaxFocalMaxAperture"),
    ):
        for tag_name, value in tags.items():
            normalized = str(tag_name).strip().lower()
            if not any(normalized == key.lower() or normalized.endswith(f" {key.lower()}") for key in keys):
                continue
            text = parse_focal_value(value)
            if text:
                return text
    return ""


def format_nikon_lens(tags: dict[object, object]) -> str:
    """Nikon 部分照片没有 LensModel，只能从 MakerNote 焦段和光圈推导。"""
    for tag_name, tag_value in tags.items():
        if any(marker in str(tag_name).lower() for marker in ("lensmodel", "lens name")):
            value = non_empty(tag_value)
            if value:
                return value
    lens_type = non_empty(tags.get("MakerNote LensType", ""))
    focal_data = tags.get("MakerNote LensMinMaxFocalMaxAperture")
    if focal_data:
        values = str(focal_data).strip("[]").split(",")
        if len(values) >= 4:
            try:
                focal = _format_focal_numbers([float(values[0]), float(values[1])])
                min_aperture, max_aperture = float(values[2]), float(values[3])
                aperture = (f" f/{min_aperture:g}" if min_aperture == max_aperture
                            else f" f/{min_aperture:g}-{max_aperture:g}")
                return f"Nikon LensType {lens_type}: {focal}{aperture}"
            except (ValueError, ZeroDivisionError):
                pass
    return lens_type


def empty_fields(error: str = "") -> PhotoFields:
    fields = {key: "" for key in FIELD_LABELS if key not in {"thumbnail", "map"}}
    if error:
        fields["error"] = error
    return fields


def read_photo_fields(photo_path: Path) -> PhotoFields:
    """读取单张照片；失败时把原因写进 ``error`` 字段而不是抛异常。"""
    try:
        mapping = extract_with_exiftool_chunk([photo_path])
        fields = mapping.get(_normalize_path(photo_path))
        if fields:
            fields["filesize"] = human_size(_file_size(photo_path))
            return fields
        fields = extract_with_exifread(photo_path)
        fields["filesize"] = human_size(_file_size(photo_path))
        return fields
    except (OSError, ValueError) as error:
        return empty_fields(f"读取失败：{error}")


def _file_size(photo_path: Path) -> int:
    try:
        return photo_path.stat().st_size
    except OSError:
        return 0


def _unreadable_reason(photo_path: Path) -> str:
    """ExifRead 什么都没读到时，判断到底是“没有 EXIF”还是“文件坏了”。"""
    try:
        from PIL import Image

        with Image.open(photo_path) as image:
            image.verify()
    except Exception:  # noqa: BLE001 - Pillow 的异常类型不稳定
        return "无法识别的图像文件"
    return ""


def collect_fields(
    photos: Sequence[Path],
    options: ReportOptions,
    progress: ProgressCallback | None = None,
    should_cancel: CancelCallback | None = None,
    stats: RunStats | None = None,
) -> dict[Path, PhotoFields]:
    """批量读取所有照片的 EXIF，缺失的再逐张回退到 ExifRead。

    传入 ``stats`` 会把该段的耗时与命中数记进去（见 :mod:`perf_stats`）。
    """
    results: dict[Path, PhotoFields] = {}
    total = len(photos)
    absolute = _absolute_paths(photos)

    exiftool_started = time.monotonic()
    for start in range(0, total, EXIFTOOL_CHUNK_SIZE):
        if should_cancel and should_cancel():
            raise ReportCancelled()
        chunk = list(photos[start:start + EXIFTOOL_CHUNK_SIZE])
        timeout = max(options.exiftool_timeout, 10.0 + 2.0 * len(chunk))
        mapping = extract_with_exiftool_chunk(
            chunk, timeout=timeout, absolute=[absolute[photo] for photo in chunk]
        )
        if stats is not None:
            stats.exiftool_chunks += 1
        for photo in chunk:
            fields = mapping.get(_path_key(absolute[photo]))
            if fields is not None:
                size = _file_size(photo)
                fields["filesize"] = human_size(size)
                results[photo] = fields
                if stats is not None:
                    stats.exiftool_hits += 1
                    stats.bytes_total += size
            # 逐张上报，界面的进度条和日志才是每张照片一行。
            if progress:
                progress(STAGE_READ, len(results), total, photo, results.get(photo, {}))
    if stats is not None:
        stats.exiftool_seconds += time.monotonic() - exiftool_started

    fallback_started = time.monotonic()
    for photo in photos:
        if photo in results:
            continue
        if should_cancel and should_cancel():
            raise ReportCancelled()
        if stats is not None:
            stats.fallback_photos += 1
        try:
            fields = extract_with_exifread(photo)
            size = _file_size(photo)
            fields["filesize"] = human_size(size)
            if not any(value for key, value in fields.items() if key not in {"filesize", "error"}):
                reason = _unreadable_reason(photo)
                if reason:
                    fields = empty_fields(f"读取失败：{reason}")
            results[photo] = fields
            if stats is not None:
                stats.bytes_total += size
        except (OSError, ValueError) as error:
            results[photo] = empty_fields(f"读取失败：{error}")
        if progress:
            progress(STAGE_READ, len(results), total, photo, results[photo])
    if stats is not None:
        stats.fallback_seconds += time.monotonic() - fallback_started
    return results


# ---------------------------------------------------------------- 照片整理


def _is_link_directory(path: Path) -> bool:
    """目录本身是符号链接或 Windows junction 时返回 True。

    两者都会让递归扫描绕回上层目录。``Path.glob("**/*")`` 的
    ``recurse_symlinks=False`` 只认符号链接、**不认 junction**，
    实测会一路 ``loop/loop/loop/...`` 把同一批照片重复扫到路径长度上限。
    """
    if path.is_symlink():
        return True
    checker = getattr(path, "is_junction", None)
    return bool(checker and checker())


def _iter_photo_paths(root: Path, recursive: bool) -> Iterator[Path]:
    """遍历目录下的照片，不进入符号链接 / junction。

    这里用 ``os.scandir`` 而不是 ``os.walk`` + ``Path.is_file()``：``DirEntry`` 的
    类型信息在枚举目录时就一并拿到了，不必为每个文件再多做一次 ``stat``。慢盘上
    每张照片省一次系统调用 —— Surface Pro 3 实测单次文件系统调用约 0.1 秒。
    """
    pending = [root]
    index = 0
    while index < len(pending):
        current = pending[index]
        index += 1
        try:
            entries = list(os.scandir(current))
        except OSError:  # 权限不足等：跳过该目录，与 os.walk 的默认行为一致
            continue
        for entry in entries:
            try:
                if entry.is_dir(follow_symlinks=False):
                    if recursive:
                        child = Path(entry.path)
                        if not _is_link_directory(child):
                            pending.append(child)
                    continue
                # 指向目录的符号链接 / junction：既不递归、也不算照片。
                if entry.is_symlink() and not entry.is_file():
                    continue
            except OSError:
                continue
            if Path(entry.name).suffix.lower() in SUPPORTED_EXTENSIONS:
                yield Path(entry.path)


def find_photos(input_path: Path, recursive: bool = True) -> list[Path]:
    """输入既可以是一张照片，也可以是需要扫描的文件夹。"""
    if isinstance(input_path, (list, tuple, set)):
        raise TypeError("find_photos 需要照片或文件夹路径；已有照片列表时请用 photos= 参数传入。")
    input_path = Path(input_path)
    if input_path.is_file():
        if input_path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            raise ValueError(f"不支持的照片格式：{input_path.suffix or '无扩展名'}")
        return [input_path]
    if input_path.is_dir():
        return sorted(_iter_photo_paths(input_path, recursive))
    raise FileNotFoundError(f"输入路径不存在：{input_path}")


def sort_photos(
    photos: Sequence[Path],
    fields: dict[Path, PhotoFields],
    sort_by: str = "name",
) -> list[Path]:
    """按文件名 / 拍摄时间 / 相机排序。"""
    key = (sort_by or "name").lower()
    if key in {"date", "时间", "拍摄时间"}:
        return sorted(photos, key=lambda photo: (
            date_sort_key(fields.get(photo, {}).get("date", "")),
            photo.name.lower(),
        ), reverse=False)
    if key in {"camera", "相机"}:
        return sorted(photos, key=lambda photo: (
            fields.get(photo, {}).get("camera", "").lower(),
            date_sort_key(fields.get(photo, {}).get("date", "")),
            photo.name.lower(),
        ))
    if key in {"none", "path", "原始"}:
        return list(photos)
    return sorted(photos, key=lambda photo: (photo.name.lower(), str(photo).lower()))


# ---------------------------------------------------------------- 增量缓存


def cache_directory() -> Path:
    """增量缓存的根目录：``%LOCALAPPDATA%\\exif_to_docx\\cache``。

    ⚠️ ``log_directory()`` 返回的是 ``...\\exif_to_docx``（**不含** ``logs``），
    所以这里直接 ``/ "cache"``。曾经写成 ``parent / "cache"``，缓存就跑到了
    ``%LOCALAPPDATA%\\cache`` —— 那是 Qt 自己的着色器缓存目录（实测里面有
    ``qtshadercache-*``），等于往别人家塞了个 index.json。
    """
    from process_utils import log_directory

    try:
        return log_directory() / "cache"
    except Exception:                            # noqa: BLE001
        return Path.home() / ".exif_report_cache"


class ReportCache:
    """增量模式的缓存：记住每张照片的 EXIF 字段和缩略图。

    ⚠️ **引入状态就要负责失效**：以 (路径, 大小, 修改时间) 为准，任何一项变了
    就重读。照片改名 = 新条目（旧条目会在 :meth:`commit` 时连同缩略图一起清掉）。
    缓存只影响"读多少"，**不影响报告内容** —— 报告永远包含全部照片。

    缩略图文件名里带上了尺寸和质量（``{hash}-{w}x{h}q{quality}.jpg``），
    所以用 ``--thumbnail-size`` / ``--quality`` 换了参数不会拿到旧图；
    不同参数的缩略图可以同时留在磁盘上。
    """

    VERSION = 1

    def __init__(self, directory: Path, thumbnail_box: tuple[int, int] = (640, 480),
                 thumbnail_quality: int = 82) -> None:
        self.directory = directory
        self.thumbs = directory / "thumbs"
        self.thumbnail_box = tuple(thumbnail_box)
        self.thumbnail_quality = int(thumbnail_quality)
        self._items: dict[str, dict] = {}
        self._fresh: set[str] = set()
        self._load()

    @classmethod
    def open(cls, options: ReportOptions) -> ReportCache | None:
        """按选项打开缓存；没开增量、或目录不可用时返回 ``None``（功能照常，只是不省时间）。"""
        if not options.incremental:
            return None
        try:
            directory = cache_directory()
            directory.mkdir(parents=True, exist_ok=True)
            return cls(directory, options.thumbnail_box, options.thumbnail_quality)
        except OSError:
            return None

    # ---------------------------------------------------------------- 内部
    def _load(self) -> None:
        try:
            data = json.loads((self.directory / "index.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return
        if isinstance(data, dict) and data.get("version") == self.VERSION:
            items = data.get("items")
            if isinstance(items, dict):
                self._items = items

    @staticmethod
    def _key(photo: Path) -> str:
        try:
            return str(photo.resolve())
        except OSError:
            return str(photo)

    @staticmethod
    def _hash(key: str) -> str:
        return hashlib.sha1(key.encode("utf-8")).hexdigest()[:20]

    def _thumb_name(self, key: str) -> str:
        width, height = self.thumbnail_box
        return f"{self._hash(key)}-{width}x{height}q{self.thumbnail_quality}.jpg"

    # ---------------------------------------------------------------- 读写
    def load(self, photo: Path) -> tuple[PhotoFields, Path | None] | None:
        """命中返回 ``(字段, 缩略图路径)``；未命中/已失效返回 ``None``。"""
        key = self._key(photo)
        record = self._items.get(key)
        if not isinstance(record, dict):
            return None
        try:
            stat = photo.stat()
        except OSError:
            return None
        if stat.st_size != record.get("size") or int(stat.st_mtime) != record.get("mtime"):
            return None
        fields = record.get("fields")
        if not isinstance(fields, dict):
            return None
        thumb = self.thumbs / self._thumb_name(key)
        # 文件不存在或内容不是 Word 认得的图片（损坏/被改坏）都当作没有，交给后面重新生成
        if not thumb.is_file() or not is_docx_compatible_image(thumb):
            thumb = None
        return ({str(name): str(value) for name, value in fields.items()}, thumb)

    def store(self, photo: Path, fields: PhotoFields, thumbnail: Path | str | None) -> None:
        try:
            stat = photo.stat()
        except OSError:
            return
        key = self._key(photo)
        previous = self._items.get(key)
        thumb_name = previous.get("thumb") if isinstance(previous, dict) else None
        if thumbnail is not None:
            try:
                self.thumbs.mkdir(parents=True, exist_ok=True)
                thumb_name = self._thumb_name(key)
                target = self.thumbs / thumb_name
                source = Path(thumbnail)
                if source.resolve() != target.resolve():
                    # 先写临时文件再替换，写到一半被打断也不会留下坏图
                    temp = target.with_name(target.name + ".tmp")
                    shutil.copy2(source, temp)
                    os.replace(temp, target)
            except (OSError, ValueError):
                pass
        if thumb_name and not (self.thumbs / str(thumb_name)).is_file():
            thumb_name = None
        self._items[key] = {
            "size": stat.st_size,
            "mtime": int(stat.st_mtime),
            "fields": {name: value for name, value in fields.items() if isinstance(value, str)},
            "thumb": thumb_name,
        }
        self._fresh.add(key)

    def commit(self) -> None:
        """写回索引，并清掉孤儿缩略图（照片已删、或索引里没有任何条目引用的文件）。"""
        alive: dict[str, dict] = {}
        for key, record in self._items.items():
            if key not in self._fresh:
                try:
                    if not Path(key).is_file():
                        continue
                except OSError:
                    pass
            alive[key] = record
        self._items = alive

        # 对账：索引引用的文件、以及任何现存照片按当前/其它参数命名规则生成的缩略图都保留；
        # 其余（照片没了、旧版遗留、上次写了一半的 .tmp）一律删掉。
        keep: set[str] = set()
        prefixes = {self._hash(key) for key in alive}
        for record in alive.values():
            thumb_name = record.get("thumb") if isinstance(record, dict) else None
            if thumb_name:
                keep.add(str(thumb_name))
        referenced = set(keep)
        try:
            candidates = list(self.thumbs.glob("*.jpg")) if self.thumbs.is_dir() else []
            for candidate in candidates:
                name = candidate.name
                if name in referenced:
                    continue
                prefix = name.split("-", 1)[0]
                if prefix in prefixes and "q" in name:
                    continue                       # 同一张照片、别的参数生成的缩略图，留着
                candidate.unlink(missing_ok=True)
            for leftover in self.thumbs.glob("*.tmp") if self.thumbs.is_dir() else []:
                leftover.unlink(missing_ok=True)
        except OSError:
            pass

        try:
            payload = {"version": self.VERSION, "items": self._items}
            (self.directory / "index.json").write_text(
                json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass


def prepare_photos(
    source: Path,
    options: ReportOptions,
    photos: Sequence[Path] | None = None,
    progress: ProgressCallback | None = None,
    should_cancel: CancelCallback | None = None,
    need_thumbnails: bool | None = None,
) -> PreparedPhotos:
    """扫描 + 读取 EXIF + 生成缩略图，返回可交给任意写出函数的数据。

    ``need_thumbnails`` 用于告诉本函数“这份报告到底要不要图片”：

    * 显式传 ``False``（CSV/JSON 这类不含图片的格式）→ 绝不生成缩略图；
    * 不传时自动判断：只有 **同时** 打开“生成缩略图”开关、并且报告字段里
      确实有“缩略图”这一列时才生成，避免白跑一遍缩略图。

    以前只看“生成缩略图”开关，用户只要在字段里取消勾选“缩略图”，程序仍会把
    每张照片都解码一遍又不写进报告 —— 几百张照片时这是明显的浪费。
    """
    photo_list = list(photos) if photos is not None else find_photos(source, options.recursive)
    if not photo_list:
        raise ValueError("未找到支持的照片文件。")

    stats = RunStats()
    stats.photos = len(photo_list)
    stats.source = describe_drive(source)
    stats.drive = drive_kind(source)

    # 增量：先看哪些照片能直接复用上次的结果（只看大小和修改时间，不动内容）
    cache = ReportCache.open(options)
    cached: dict[Path, tuple[PhotoFields, Path | None]] = {}
    if cache is not None:
        for photo in photo_list:
            hit = cache.load(photo)
            if hit is not None:
                cached[photo] = hit
        stats.cached_photos = len(cached)
        if cached:
            get_logger("core").info(
                "增量：%d 张命中缓存，%d 张需要重读", len(cached), len(photo_list) - len(cached))
    pending = [photo for photo in photo_list if photo not in cached]

    read_started = time.monotonic()
    fields: dict[Path, PhotoFields] = {}
    if pending:
        fields = collect_fields(pending, options, progress=progress,
                                should_cancel=should_cancel, stats=stats)
    for photo, (cached_fields, _cached_thumb) in cached.items():
        fields[photo] = cached_fields
        # 字节数平时是在 collect_fields 里累加的；跳过的那批得在这里补上，
        # 否则统计行会变成"6 张 / ，来源…"（空的总大小）。
        try:
            stats.bytes_total += photo.stat().st_size
        except OSError:
            pass
    stats.read_seconds = time.monotonic() - read_started
    ordered = sort_photos(photo_list, fields, options.sort_by)

    if need_thumbnails is None:
        need_thumbnails = options.thumbnails and "thumbnail" in options.fields
    cache_dir = create_temp_dir("exif_thumbs_")
    thumbnails: dict[Path, str | None] = {photo: None for photo in ordered}
    if need_thumbnails:
        # 命中缓存的直接用缓存里的 jpg，剩下的才真去解码
        for photo, (_cached_fields, cached_thumb) in cached.items():
            if cached_thumb is not None:
                thumbnails[photo] = str(cached_thumb)
        missing = [photo for photo in ordered if thumbnails.get(photo) is None]
        thumbnails_started = time.monotonic()
        try:
            _build_thumbnails(missing, fields, cache_dir, options, thumbnails,
                              progress, should_cancel,
                              completed_offset=len(ordered) - len(missing))
        except BaseException:
            cleanup_thumbnails(cache_dir)
            raise
        stats.thumbnail_seconds = time.monotonic() - thumbnails_started
        stats.thumbnails_made = sum(1 for value in thumbnails.values() if value)
        stats.workers = options.effective_workers(len(ordered))

    # 增量：所有照片都回写 —— 命中但缺缩略图/缩略图损坏的，这次重新生成后要补回缓存
    if cache is not None:
        for photo in photo_list:
            cache.store(photo, fields.get(photo, {}), thumbnails.get(photo))
        cache.commit()

    return PreparedPhotos(ordered, fields, thumbnails, cache_dir, stats)


def _build_thumbnails(
    photos: Sequence[Path],
    fields: dict[Path, PhotoFields],
    cache_dir: Path,
    options: ReportOptions,
    thumbnails: dict[Path, str | None],
    progress: ProgressCallback | None,
    should_cancel: CancelCallback | None,
    completed_offset: int = 0,
) -> None:
    """并发生成缩略图。

    ``completed_offset`` 是"增量模式下已经命中缓存、不用重做"的张数 ——
    进度条要按**全部照片**算，不能只报这轮实际做了几张，否则看着像总数变少了。
    """
    total = len(photos) + completed_offset
    completed = 0
    with ThreadPoolExecutor(max_workers=options.effective_workers(total)) as executor:
        futures = {
            executor.submit(
                generate_thumbnail, photo, cache_dir, options.thumbnail_box, options.thumbnail_quality
            ): photo
            for photo in photos
        }
        for future in as_completed(futures):
            photo = futures[future]
            try:
                thumbnails[photo] = future.result()
            except (OSError, ValueError):
                thumbnails[photo] = None
            completed += 1
            if progress:
                progress(STAGE_THUMBNAIL, completed_offset + completed, total,
                         photo, fields.get(photo, {}))
            if should_cancel and should_cancel():
                for pending in futures:
                    pending.cancel()
                raise ReportCancelled()


# ---------------------------------------------------------------- Word 帮助函数


def to_inches(value: Cm | Inches | int) -> float:
    return float(value.inches) if hasattr(value, "inches") else float(value)


def set_document_fonts(document: Document, name: str = "Microsoft YaHei", size: float = 9.0) -> None:
    """设置全局字体，并补上 ``w:eastAsia``，否则中文会回落到主题字体。"""
    style = document.styles["Normal"]
    style.font.name = name
    style.font.size = Pt(size)
    rpr = style.element.get_or_add_rPr()
    fonts = rpr.get_or_add_rFonts()
    for attribute in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(attribute), name)


def setup_page(document: Document, orientation: str = "landscape") -> float:
    """设置 A4 纸张、页边距和方向，返回正文可用宽度（英寸）。"""
    section = document.sections[0]
    long_side, short_side = Cm(29.7), Cm(21.0)
    landscape = (orientation or "landscape").lower() != "portrait"
    section.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = (long_side, short_side) if landscape else (short_side, long_side)
    margin = Cm(1.5)
    for attribute in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, attribute, margin)
    return to_inches(section.page_width) - 2 * to_inches(margin)


# Word 表格的排版参数。
# 以前 18 列全开时只按 FIELD_WIDTHS 权重分，ISO 列只剩 436 twips，
# 扣掉默认内边距后放不下「800」，Word 就把 18mm / 800 从中间断开了。
TABLE_CELL_MARGIN_TWIPS = 45          # 单元格左右内边距（Word 默认是 108）
TABLE_CELL_PADDING_IN = 0.03          # 量宽用的安全余量（字体度量误差）
TABLE_CONTENT_PAD_IN = 2 * TABLE_CELL_MARGIN_TWIPS / 1440 + TABLE_CELL_PADDING_IN
TABLE_FONT_SIZE_PT = 9.0              # 单元格默认字号（与 Normal 样式一致）
TABLE_MIN_FONT_SIZE_PT = 7.0          # 列再多也不降到这个字号以下
THUMBNAIL_MIN_WIDTH_IN = 0.9          # 缩略图列至少留这么宽
FOLDER_MIN_CAP_IN = 0.95              # 文件夹路径只要求这么宽，再长就让它换行
_MEASURE_FONT_SCALE = 8


@lru_cache(maxsize=32)
def _measure_font(size_pt: float, bold: bool):
    """载入微软雅黑用来量文字宽度；找不到 Pillow 或字体时返回 None。"""
    try:
        from PIL import ImageFont
    except Exception:                            # noqa: BLE001
        return None
    windir = os.environ.get("WINDIR") or r"C:\Windows"
    filename = "msyhbd.ttc" if bold else "msyh.ttc"
    path = Path(windir) / "Fonts" / filename
    if not path.is_file():
        return None
    try:
        pixel_size = int(round(size_pt * 4 / 3 * _MEASURE_FONT_SCALE))
        return ImageFont.truetype(str(path), pixel_size)
    except Exception:                            # noqa: BLE001
        return None


def text_width_pt(text: str, size_pt: float, bold: bool = False) -> float:
    """估算文字在 Word 里占的宽度（pt）。

    列宽要按**真实字体**来分，不能按字符个数估——``18mm`` 就是差那么一点。
    量不了字体时按字符宽度兜底（中文 1em，其他 0.58em）。
    """
    if not text:
        return 0.0
    font = _measure_font(size_pt, bold)
    if font is not None:
        return float(font.getlength(text)) / _MEASURE_FONT_SCALE * 0.75
    wide = sum(1 for char in text if ord(char) > 0x2E7F)
    return (wide + (len(text) - wide) * 0.58) * size_pt


def _column_min_widths(
    fields: Sequence[str],
    rows: Sequence[Sequence[str]] | None,
    font_size: float,
) -> list[float]:
    """每列至少要留的宽度（含内边距）：表头整行放得下 + 最长的不可断词放得下。"""
    minimum: list[float] = []
    for index, field in enumerate(fields):
        header = text_width_pt(FIELD_LABELS.get(field, field), font_size, bold=True) / 72
        need = header
        if field == "thumbnail":
            need = max(need, THUMBNAIL_MIN_WIDTH_IN)
        elif rows:
            for row in rows:
                text = str(row[index]) if index < len(row) else ""
                if not text.strip():
                    continue
                if field == "folder":
                    # 路径太长，允许在反斜杠处折行；这里只保证单个目录名不被打碎
                    chunks = [part for part in re.split(r"[\\/]+", text) if part]
                    if not chunks:
                        continue
                    longest = min(
                        max(text_width_pt(part, font_size) / 72 for part in chunks),
                        FOLDER_MIN_CAP_IN,
                    )
                else:
                    tokens = text.split()
                    if not tokens:
                        continue
                    longest = max(text_width_pt(token, font_size) / 72 for token in tokens)
                if longest > need:
                    need = longest
        minimum.append(need + TABLE_CONTENT_PAD_IN)
    return minimum


def column_widths(
    fields: Sequence[str],
    usable_inches: float,
    rows: Sequence[Sequence[str]] | None = None,
    font_size: float = TABLE_FONT_SIZE_PT,
) -> list[float]:
    """按内容分配列宽：先保证每列最长的「不可断词」放得下，再把富余按权重分掉。

    结果按整 twip 取整并把余数摊平，各列宽度之和正好等于可用宽度
    （多出的 1 twip 也会让表格在渲染时溢出页面）。
    """
    minimum = _column_min_widths(fields, rows, font_size)
    total_min = sum(minimum) or 1.0
    weights = [FIELD_WIDTHS.get(field, 1.0) for field in fields]
    total_weight = sum(weights) or 1.0
    if total_min >= usable_inches:
        # 放不下：按比例压缩（调用方 fit_table_layout 会先试着降字号）
        widths = [value * usable_inches / total_min for value in minimum]
    else:
        extra = usable_inches - total_min
        widths = [value + extra * weight / total_weight for value, weight in zip(minimum, weights)]
    total_twips = int(round(usable_inches * 1440))
    twips = [int(round(width * 1440)) for width in widths]
    order = sorted(range(len(twips)), key=lambda index: -widths[index])
    difference = total_twips - sum(twips)
    for step in range(abs(difference)):
        twips[order[step % len(order)]] += 1 if difference > 0 else -1
    return [value / 1440 for value in twips]


def fit_table_layout(
    fields: Sequence[str],
    usable_inches: float,
    rows: Sequence[Sequence[str]] | None = None,
) -> tuple[list[float], float]:
    """返回 ``(列宽, 字号)``：列太多放不下时把表格字号一档档降下来，而不是把字切断。"""
    size = TABLE_FONT_SIZE_PT
    while True:
        minimum = _column_min_widths(fields, rows, size)
        if sum(minimum) <= usable_inches or size <= TABLE_MIN_FONT_SIZE_PT:
            return column_widths(fields, usable_inches, rows=rows, font_size=size), size
        size = round(size - 0.5, 1)


def set_table_cell_margins(
    table,
    side_twips: int = TABLE_CELL_MARGIN_TWIPS,
    vertical_twips: int = 0,
) -> None:
    """把单元格内边距压小：Word 默认左右各 108 twips，18 列的表里光边距就吃掉一大截。"""
    properties = table._tbl.tblPr
    existing = properties.find(qn("w:tblCellMar"))
    if existing is not None:
        properties.remove(existing)
    margins = OxmlElement("w:tblCellMar")
    for edge, value in (("top", vertical_twips), ("left", side_twips),
                        ("bottom", vertical_twips), ("right", side_twips)):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:w"), str(value))
        element.set(qn("w:type"), "dxa")
        margins.append(element)
    look = properties.find(qn("w:tblLook"))
    if look is not None:
        look.addprevious(margins)
    else:
        properties.append(margins)


def shade_cell(cell, color: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), color)
    properties.append(shading)


def repeat_header_row(row) -> None:
    properties = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    properties.append(header)


def fix_table_layout(table, widths: Sequence[float]) -> None:
    """固定表格布局并写入列宽。

    两点很关键，否则 Word/LibreOffice 会按内容重新排布、把表格撑出页面：

    * ``w:tblW`` 必须写成明确宽度（``dxa``），只写 ``auto`` 时阅读器会忽略 gridCol；
    * ``w:tblLayout`` 只能有一个，而且位置要在 ``w:tblW`` 之后、``w:tblLook`` 之前
      —— 所以用 python-docx 的 ``autofit = False``，不要自己 append。
    """
    set_table_cell_margins(table)
    table.autofit = False
    properties = table._tbl.tblPr
    total_twips = str(int(round(sum(widths) * 1440)))
    width_element = properties.find(qn("w:tblW"))
    if width_element is None:
        width_element = OxmlElement("w:tblW")
        properties.append(width_element)
    width_element.set(qn("w:type"), "dxa")
    width_element.set(qn("w:w"), total_twips)
    for column, width in zip(table.columns, widths):
        column.width = Inches(width)
    # 按真实的 w:tc 逐个设置：跨列合并的单元格（例如按日期分组那一行）
    # 必须拿到它横跨的所有列宽之和，否则阅读器会重新分配列宽、把表格撑出页面。
    for row in table.rows:
        index = 0
        for element in row._tr.tc_lst:
            span = element.grid_span or 1
            width = sum(widths[index:index + span]) or widths[-1]
            _Cell(element, table).width = Inches(width)
            index += span


def add_hyperlink(paragraph, url: str, text: str, color: str = "2563EB",
                  font_size: float | None = None) -> None:
    """python-docx 没有公开的超链接 API，这里直接写 w:hyperlink 元素。"""
    relationship_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relationship_id)
    run = OxmlElement("w:r")
    properties = OxmlElement("w:rPr")
    run_color = OxmlElement("w:color")
    run_color.set(qn("w:val"), color)
    properties.append(run_color)
    if font_size:
        for tag in ("w:sz", "w:szCs"):
            size_element = OxmlElement(tag)
            size_element.set(qn("w:val"), str(int(round(font_size * 2))))
            properties.append(size_element)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    properties.append(underline)
    run.append(properties)
    text_element = OxmlElement("w:t")
    text_element.text = text
    run.append(text_element)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_thumbnail(cell, thumbnail_path: str | None, max_side_inches: float = 1.7,
                  font_size: float | None = None) -> None:
    """按原图比例插入缩略图：只给一个方向，避免被拉伸成 4:3。

    ``max_side_inches`` 必须不超过所在列的宽度（扣除单元格内边距），
    否则阅读器为了放下图片会把整张表格撑出页面。

    插入失败时降级成“无预览”：一张坏图不应该毁掉整份报告。
    """
    paragraph = cell.paragraphs[0]
    paragraph.alignment = 1  # 居中
    placeholder = None
    if thumbnail_path:
        try:
            aspect = image_aspect_ratio(thumbnail_path) or 4 / 3
            run = paragraph.add_run()
            if aspect >= 1:
                run.add_picture(thumbnail_path, width=Inches(max_side_inches))
            else:
                run.add_picture(thumbnail_path, height=Inches(max_side_inches))
            return
        except Exception:  # noqa: BLE001 - python-docx 可能抛各种图片异常
            for existing in list(paragraph.runs):
                existing._element.getparent().remove(existing._element)
            placeholder = "图片无法插入"
    run = paragraph.add_run(placeholder or "无预览")
    run.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)
    if font_size:
        run.font.size = Pt(font_size)


def _apply_table_font_size(table, size_pt: float) -> None:
    """把表格里的文字（表头、正文、分组行、占位符）统一成选定字号。"""
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(size_pt)


def cell_value(prepared: PreparedPhotos, photo: Path, field: str, map_provider: str = DEFAULT_MAP_PROVIDER) -> str:
    """取某一列的显示文本。"""
    fields = prepared.fields.get(photo, {})
    if field == "name":
        # 文件名同样要清理：攻击者可以把 RLO 这类不可见字符藏进文件名，
        # 让报告里显示成完全不同的名字（photo\u202egnp.exe 看着像 photoexe.png）。
        return clean_text(photo.name)
    if field == "folder":
        return clean_text(str(photo.parent))
    if field == "map":
        if not (fields.get("latitude") and fields.get("longitude")):
            return ""
        return map_provider_label(map_provider)
    if field == "date":
        return fields.get("date") or "未找到"
    text = fields.get(field, "")
    return text or "未找到"


def day_count(prepared: PreparedPhotos, day: str) -> int:
    """统计某一天（``YYYY-MM-DD``）有多少张照片，用于分组标题。"""
    return sum(1 for photo in prepared.photos
               if (prepared.fields.get(photo, {}).get("date") or "")[:10] == day)


def summary_line(prepared: PreparedPhotos) -> str:
    """顶部的一句话统计：相机分布和失败数量。"""
    counters: dict[str, int] = {}
    for photo in prepared.photos:
        camera = prepared.fields.get(photo, {}).get("camera") or "未知相机"
        counters[camera] = counters.get(camera, 0) + 1
    top = sorted(counters.items(), key=lambda item: (-item[1], item[0]))[:5]
    parts = [f"{name} × {count}" for name, count in top]
    if len(counters) > len(top):
        parts.append(f"其他 {len(counters) - len(top)} 种")
    text = "相机分布：" + "，".join(parts) if parts else ""
    failures = prepared.failed
    if failures:
        text = (text + "；" if text else "") + f"读取失败 {len(failures)} 张"
    return text


def _display_rows(
    prepared: PreparedPhotos,
    fields: Sequence[str],
    map_provider: str = DEFAULT_MAP_PROVIDER,
) -> list[list[str]]:
    """预先算出每格要显示的文本：既用来量列宽，也直接填进表格。"""
    rows: list[list[str]] = []
    for photo in prepared.photos:
        record = prepared.fields.get(photo, {})
        row: list[str] = []
        for field in fields:
            if field == "thumbnail":
                row.append("")
            elif field == "map":
                link = map_link(record.get("latitude", ""), record.get("longitude", ""), map_provider)
                row.append(map_provider_label(map_provider) if link else "")
            else:
                row.append(cell_value(prepared, photo, field, map_provider))
        rows.append(row)
    return rows


# ---------------------------------------------------------------- 各种报告


def create_report(
    source: Path,
    output_path: Path,
    options: ReportOptions | None = None,
    *,
    progress: ProgressCallback | None = None,
    should_cancel: CancelCallback | None = None,
    photos: Sequence[Path] | None = None,
) -> ReportResult:
    """生成 Word 报告：所有照片共用一张表，一行一张照片。"""
    options = options or ReportOptions()
    started = time.monotonic()
    prepared = prepare_photos(source, options, photos=photos, progress=progress, should_cancel=should_cancel)
    try:
        fields = options.effective_fields()
        document = Document()
        set_document_fonts(document)
        usable_width = setup_page(document, options.orientation)

        document.add_heading("照片信息报告", level=1)
        document.add_paragraph(f"报告生成时间：{datetime.now().astimezone().isoformat(timespec='seconds')}")
        document.add_paragraph(f"照片数量：{len(prepared.photos)}")
        summary = summary_line(prepared)
        if summary:
            document.add_paragraph(summary)

        field_rows = _display_rows(prepared, fields, options.map_provider)
        headers = [field_label(field) for field in fields]
        # 列宽按**真实内容**分：先保证 18mm / 800 / 未找到 这类词不被拆开，
        # 18 列全开还放不下时自动把表格字号降半档，而不是把字切断。
        widths, table_font_size = fit_table_layout(fields, usable_width, field_rows)
        # 缩略图要留出单元格内边距，超宽会把整张表撑出页面。
        if "thumbnail" in fields:
            thumbnail_budget = max(
                0.6,
                min(1.7, widths[fields.index("thumbnail")] - TABLE_CONTENT_PAD_IN - 0.01),
            )
        else:
            thumbnail_budget = 1.7
        table = document.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        header_cells = table.rows[0].cells
        for cell, header in zip(header_cells, headers):
            cell.text = header
            shade_cell(cell, "2563EB")
            for paragraph in cell.paragraphs:
                paragraph.alignment = 1
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        repeat_header_row(table.rows[0])

        previous_day = ""
        for row_index, photo in enumerate(prepared.photos):
            if should_cancel and should_cancel():
                raise ReportCancelled()
            day = (prepared.fields.get(photo, {}).get("date") or "")[:10]
            if options.group_by_date and day and day != previous_day:
                group_row = table.add_row().cells
                merged = group_row[0].merge(group_row[-1])
                merged.text = f"{day}（{day_count(prepared, day)} 张）"
                shade_cell(merged, "E8EEFC")
                for run in merged.paragraphs[0].runs:
                    run.font.bold = True
                previous_day = day

            cells = table.add_row().cells
            row_texts = field_rows[row_index]
            for column_index, (cell, field) in enumerate(zip(cells, fields)):
                if field == "thumbnail":
                    add_thumbnail(cell, prepared.thumbnails.get(photo), thumbnail_budget,
                                  font_size=table_font_size)
                    continue
                if field == "map":
                    link = map_link(
                        prepared.fields.get(photo, {}).get("latitude", ""),
                        prepared.fields.get(photo, {}).get("longitude", ""),
                        options.map_provider,
                    )
                    if link:
                        add_hyperlink(cell.paragraphs[0], link, map_provider_label(options.map_provider),
                                      font_size=table_font_size)
                    else:
                        cell.text = ""
                    continue
                cell.text = row_texts[column_index]

        fix_table_layout(table, widths)
        _apply_table_font_size(table, table_font_size)
        if progress:
            progress(STAGE_WRITE, len(prepared.photos), len(prepared.photos),
                     prepared.photos[-1], prepared.fields.get(prepared.photos[-1], {}))
        output_path.parent.mkdir(parents=True, exist_ok=True)
        document.save(output_path)
        failures = prepared.failed
        elapsed = time.monotonic() - started
        return ReportResult(output_path, len(prepared.photos), len(prepared.photos) - len(failures),
                            failures, elapsed, prepared.stats)
    finally:
        prepared.close()


def build_report(
    source: Path,
    output_path: Path,
    options: ReportOptions | None = None,
    *,
    progress: ProgressCallback | None = None,
    should_cancel: CancelCallback | None = None,
    photos: Sequence[Path] | None = None,
) -> ReportResult:
    """按输出后缀选择报告格式：docx / xlsx / pdf / csv / json。"""
    started = time.monotonic()
    suffix = output_path.suffix.lower()
    if suffix == ".docx":
        result = create_report(source, output_path, options, progress=progress,
                               should_cancel=should_cancel, photos=photos)
    elif suffix == ".xlsx":
        from xlsx_report import create_xlsx_report
        result = create_xlsx_report(source, output_path, options, progress=progress,
                                    should_cancel=should_cancel, photos=photos)
    elif suffix == ".pdf":
        from pdf_report import create_pdf_report
        result = create_pdf_report(source, output_path, options, progress=progress,
                                   should_cancel=should_cancel, photos=photos)
    elif suffix in {".csv", ".json"}:
        from data_report import create_data_report
        result = create_data_report(source, output_path, options, progress=progress,
                                    should_cancel=should_cancel, photos=photos)
    else:
        raise ValueError("输出文件必须是 .docx、.xlsx、.pdf、.csv 或 .json。")

    # 分段统计在这里收口，五种输出格式共用：写入耗时 = 总时长 - 已单独计时的两段。
    stats = result.stats or RunStats()
    stats.total_seconds = time.monotonic() - started
    stats.write_seconds = max(
        0.0, stats.total_seconds - stats.read_seconds - stats.thumbnail_seconds)
    stats.fill_memory()
    result.stats = stats
    result.elapsed = stats.total_seconds
    return result
