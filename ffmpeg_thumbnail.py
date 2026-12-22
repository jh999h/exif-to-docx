# SPDX-License-Identifier: GPL-3.0-or-later
"""缩略图生成：优先 ExifTool 内嵌预览（RAW/HEIC），其次 FFmpeg，最后 Pillow。

设计要点：

* 每张缩略图都用唯一文件名（含 uuid）。原实现只用 ``{文件名}_thumb.png``，
  子目录里的同名照片会互相覆盖，报告里出现“串图”。
* 输出 JPEG 而不是 PNG：照片类图像用 PNG 会让 Word/Excel 报告体积膨胀近十倍。
* **不做手工旋转**。FFmpeg 从 4.0 起默认就会应用 EXIF 方向（``-autorotate`` 默认开启），
  再叠加 ``transpose`` 滤镜会把竖构图照片转两次（实测 240x480 变成 640x320），
  所以这里只做缩放。Pillow 分支仍然显式调用 ``ImageOps.exif_transpose``。
"""

from __future__ import annotations

import shutil
import uuid
from io import BytesIO
from pathlib import Path
from typing import Iterable

from PIL import Image, ImageOps

from process_utils import create_temp_dir, find_exiftool, find_ffmpeg, run_capture

# 这些格式优先用相机写入的内嵌 JPEG 预览，直接解码原始数据容易得到全黑图像。
RAW_PREVIEW_EXTENSIONS = {
    ".nef", ".nrw", ".cr2", ".cr3", ".arw", ".raf", ".orf", ".rw2",
    ".dng", ".pef", ".srw",
}

# HEIC / HEIF **不是**原始格式，而是标准图像容器：装了 pillow-heif 就能正确解码。
# 它之前被错放进上面那份"只信内嵌预览"的名单，结果是——只要 ExifTool 取不到
# 内嵌预览（很常见），缩略图就直接返回 None，永远走不到 FFmpeg / Pillow 那一步，
# 于是 HEIC 照片在报告里永远显示"无预览"。
HEIF_EXTENSIONS = {".heic", ".heif"}
PREVIEW_TAGS = ("PreviewImage", "JpgFromRaw", "OtherImage", "ThumbnailImage")

_heif_registered = False

# 读图/解码失败都只意味着“这张没有缩略图”，不能冒泡把整份报告打挂。
# 除了 OSError/ValueError，还要接住 Pillow 对超大像素图片抛的 DecompressionBombError
# （它继承自 Exception，不是 OSError）。
_IMAGE_ERRORS = (OSError, ValueError, Image.DecompressionBombError)

# python-docx 判断图片格式时**不看**文件后缀，而是按下面这些头部特征匹配
# （见 docx/image/__init__.py 的 SIGNATURES）。JPEG 要求第 6 个字节开始是
# "JFIF" 或 "Exif"；FFmpeg 对没有 JFIF 段的输入（多数相机直出 JPEG）会先写
# 一段 "Lavc62.8.100" 注释块，于是被判定为“无法识别的图片”。
DOCX_IMAGE_SIGNATURES: tuple[tuple[int, bytes], ...] = (
    (0, b"\x89PNG\r\n\x1a\n"),
    (6, b"JFIF"),
    (6, b"Exif"),
    (0, b"GIF87a"),
    (0, b"GIF89a"),
    (0, b"MM\x00*"),
    (0, b"II*\x00"),
    (0, b"BM"),
)


def register_heif_support() -> bool:
    """如果安装了 pillow-heif，就注册 HEIC/HEIF 解码器。"""
    global _heif_registered
    if _heif_registered:
        return True
    try:
        import pillow_heif  # type: ignore

        pillow_heif.register_heif_opener()
    except Exception:
        return False
    _heif_registered = True
    return True


def is_docx_compatible_image(path: str | Path) -> bool:
    """这个文件的头部是否是 python-docx 认得的图片格式。"""
    try:
        with open(path, "rb") as handle:
            head = handle.read(32)
    except OSError:
        return False
    return any(head[offset:offset + len(signature)] == signature
               for offset, signature in DOCX_IMAGE_SIGNATURES)


def ensure_docx_compatible(
    path: Path,
    size: tuple[int, int] = (640, 480),
    quality: int = 82,
) -> str | None:
    """确保缩略图能被 Word 报告使用，必要时用 Pillow 重新编码一次。

    这是被真实相机照片暴露出来的问题：FFmpeg 产出的 JPEG 缺少 JFIF 段时，
    python-docx 会抛 ``UnrecognizedImageError``，整份报告都生成不出来。
    Pillow 写出的 JPEG 一定带 JFIF，所以用它兜底。
    """
    if is_docx_compatible_image(path):
        return str(path)
    try:
        # HEIC 缩略图要在这里被重新编码成 JPEG；如果调用方没先走过 Pillow 那条路，
        # HEIF 解码器就还没注册，Image.open 会直接失败。这里补一次（幂等、很便宜）。
        register_heif_support()
        with Image.open(path) as image:
            image.load()
            saved = _save_thumbnail(image, path, size, quality)
    except _IMAGE_ERRORS:
        path.unlink(missing_ok=True)
        return None
    return str(saved) if saved is not None else None


def thumbnail_path(output_dir: Path, photo_path: Path) -> Path:
    """为单张照片生成唯一的缩略图路径，避免同名文件互相覆盖。"""
    return output_dir / f"{photo_path.stem}_{uuid.uuid4().hex}_thumb.jpg"


def _save_thumbnail(image: Image.Image, output_path: Path, size: tuple[int, int], quality: int) -> Path | None:
    """按原始比例缩放并保存为 JPEG；不补边、不拉伸。"""
    try:
        corrected = ImageOps.exif_transpose(image)
        thumbnail = ImageOps.contain(corrected.convert("RGB"), size)
        thumbnail.save(output_path, format="JPEG", quality=quality, progressive=True)
    except _IMAGE_ERRORS:
        output_path.unlink(missing_ok=True)
        return None
    return output_path


def generate_raw_preview_with_exiftool(
    photo_path: Path,
    output_dir: Path,
    size: tuple[int, int] = (640, 480),
    quality: int = 82,
) -> str | None:
    """用 ExifTool 提取相机已经生成好的内嵌预览图（RAW/HEIC）。

    文件名通过 ``-@ 参数文件`` 传给 ExifTool，而不是直接写在命令行里：
    中文文件名 + ``-charset filename=UTF8`` 在 Windows 命令行上会被系统编码
    转换一次，ExifTool 就找不到文件了（实测“File not found”）；参数文件方式
    对任何 Unicode 文件名都可靠。
    """
    if photo_path.suffix.lower() not in RAW_PREVIEW_EXTENSIONS | HEIF_EXTENSIONS:
        return None
    exiftool = find_exiftool()
    if not exiftool:
        return None

    temp_dir = create_temp_dir("exif_preview_")
    try:
        argument_file = temp_dir / "args.txt"
        for tag_name in PREVIEW_TAGS:
            argument_file.write_text(
                "\n".join(["-b", f"-{tag_name}", "-charset", "filename=UTF8",
                           str(photo_path.resolve())]) + "\n",
                encoding="utf-8",
            )
            result = run_capture([exiftool, "-@", str(argument_file)], timeout=60, text=False)
            if result is None or result.returncode != 0 or not result.stdout:
                continue
            output_path = thumbnail_path(output_dir, photo_path)
            try:
                with Image.open(BytesIO(result.stdout)) as image:
                    image.load()
                    saved = _save_thumbnail(image, output_path, size, quality)
            except _IMAGE_ERRORS:
                output_path.unlink(missing_ok=True)
                continue
            if saved is not None:
                return ensure_docx_compatible(saved, size, quality)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)
    return None


def get_exif_orientation(photo_path: Path) -> int:
    """读取 EXIF 方向标记，缺失时返回 1。"""
    try:
        with Image.open(photo_path) as image:
            return int(image.getexif().get(274, 1))
    except _IMAGE_ERRORS + (TypeError,):
        return 1


def generate_thumbnail_with_ffmpeg(
    photo_path: Path,
    output_dir: Path,
    size: tuple[int, int] = (640, 480),
    quality: int = 82,
) -> str | None:
    """用 FFmpeg 生成缩略图。方向交给 FFmpeg 的 autorotate，这里只缩放。"""
    ffmpeg = find_ffmpeg()
    if not ffmpeg:
        return None

    width, height = size
    output_path = thumbnail_path(output_dir, photo_path)
    # -q:v 2~5 之间画质足够；2 约等于 JPEG 质量 90。
    quality_scale = max(2, min(31, round(31 - quality / 100 * 29)))
    command: list[object] = [
        ffmpeg, "-y", "-nostdin", "-loglevel", "error",
        "-i", photo_path,
        "-frames:v", "1",
        "-vf", f"scale={width}:{height}:force_original_aspect_ratio=decrease",
        "-q:v", str(quality_scale),
        output_path,
    ]
    result = run_capture(command, timeout=60, text=True)
    if result is None or result.returncode != 0:
        output_path.unlink(missing_ok=True)
        return None
    if not output_path.exists():
        return None
    # FFmpeg 的 JPEG 头部不一定满足 python-docx 的识别规则，这里兜一层。
    return ensure_docx_compatible(output_path, size, quality)


def generate_thumbnail_with_pillow(
    photo_path: Path,
    output_dir: Path,
    size: tuple[int, int] = (640, 480),
    quality: int = 82,
) -> str | None:
    """没有 FFmpeg 时的兜底方案；HEIC 需要可选依赖 pillow-heif。"""
    register_heif_support()
    output_path = thumbnail_path(output_dir, photo_path)
    try:
        with Image.open(photo_path) as image:
            image.load()
            saved = _save_thumbnail(image, output_path, size, quality)
    except _IMAGE_ERRORS:
        output_path.unlink(missing_ok=True)
        return None
    return str(saved) if saved is not None else None


def generate_thumbnail(
    photo_path: Path,
    output_dir: Path,
    size: tuple[int, int] = (640, 480),
    quality: int = 82,
) -> str | None:
    """生成缩略图，返回文件路径；无法生成时返回 None。"""
    output_dir.mkdir(parents=True, exist_ok=True)
    preview = generate_raw_preview_with_exiftool(photo_path, output_dir, size, quality)
    if preview:
        return preview
    suffix = photo_path.suffix.lower()
    if suffix in RAW_PREVIEW_EXTENSIONS:
        # 原始格式不要交给通用解码器：失败时容易得到“全黑”的假预览。
        return None
    if suffix in HEIF_EXTENSIONS:
        # HEIC/HEIF 走 Pillow（pillow-heif）：FFmpeg 能不能解它取决于编译选项，
        # 而 pillow-heif 只要装了就能稳定解码；没装时这里返回 None（无预览）。
        return generate_thumbnail_with_pillow(photo_path, output_dir, size, quality)
    return (
        generate_thumbnail_with_ffmpeg(photo_path, output_dir, size, quality)
        or generate_thumbnail_with_pillow(photo_path, output_dir, size, quality)
    )


def image_aspect_ratio(path: str | Path) -> float | None:
    """返回图片的宽高比（宽/高），用于在报告里保持比例。"""
    try:
        with Image.open(path) as image:
            width, height = image.size
    except _IMAGE_ERRORS:
        return None
    return (width / height) if height else None


def cleanup_thumbnails(directory: Path, suffixes: Iterable[str] = (".jpg", ".png")) -> None:
    """尽力清理缩略图目录，绝不因为清理失败影响已经生成的报告。"""
    try:
        for suffix in suffixes:
            for leftover in directory.glob(f"*_thumb{suffix}"):
                leftover.unlink(missing_ok=True)
        directory.rmdir()
    except OSError:
        pass
