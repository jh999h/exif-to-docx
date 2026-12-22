"""exif to docx 的自动化测试。

运行方式（项目根目录）::

    python -m unittest discover -s tests -v

测试会自己在临时目录里生成示例照片，不需要联网，也不会改动项目里的文件。
缺少 ExifTool / FFmpeg 时会自动跳过依赖它们的用例。
"""

from __future__ import annotations

import csv
import io
import json
import os
import re
import shutil
import subprocess
import sys
import unittest
import zipfile
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from PIL import Image  # noqa: E402

import exif_core  # noqa: E402
import perf_stats  # noqa: E402
import process_utils  # noqa: E402
from exif_core import (  # noqa: E402
    ReportOptions,
    build_report,
    extract_with_exiftool_chunk,
    format_aperture,
    format_camera,
    format_date,
    format_exposure,
    format_make,
    parse_focal_value,
    coordinate_from_text,
    read_photo_fields,
    resolve_fields,
    split_rational,
)
import ffmpeg_thumbnail  # noqa: E402
from ffmpeg_thumbnail import generate_thumbnail  # noqa: E402
from process_utils import create_temp_dir, find_exiftool  # noqa: E402


def write_photo(path: Path, size: tuple[int, int] = (1200, 800), color: tuple[int, int, int] = (30, 90, 160),
                date: str = "2023:05:12 10:23:45", orientation: int = 1,
                gps: bool = False, camera: str = "NIKON Z 6") -> Path:
    """生成一张带 EXIF 的示例照片。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    image = Image.new("RGB", size, color)
    exif = Image.Exif()
    exif[36867] = date
    exif[271] = "NIKON CORPORATION"
    exif[272] = camera
    exif[42036] = "NIKKOR Z 24-70mm f/2.8 S"
    exif[37386] = (24, 1)
    exif[33437] = (28, 10)
    exif[33434] = (1, 250)
    exif[34855] = 400
    exif[274] = orientation
    if gps:
        exif[34853] = {1: "N", 2: (39.0, 54.0, 26.0), 3: "E", 4: (116.0, 23.0, 29.0)}
    image.save(path, exif=exif, quality=90)
    return path


def strip_jfif_segment(path: Path) -> Path:
    """删除 JPEG 的 JFIF(APP0) 段，模拟相机直出的照片。

    真实相机的 JPEG 往往没有 APP0 JFIF 段，FFmpeg 给这类输入生成的缩略图会以
    "Lavc..." 注释块开头，python-docx 便认不出来（曾经导致整份报告生成失败）。
    """
    data = path.read_bytes()
    index = 2
    while index < len(data) - 4 and data[index] == 0xFF:
        marker = data[index + 1]
        length = int.from_bytes(data[index + 2:index + 4], "big")
        if marker == 0xE0:
            path.write_bytes(data[:index] + data[index + 2 + length:])
            break
        index += 2 + length
    return path


class FixtureMixin:
    """提供一套可复用的示例照片目录。"""

    @classmethod
    def setUpClass(cls) -> None:
        cls.workdir = create_temp_dir("exif_test_")
        cls.photos = cls.workdir / "photos"
        cls.photos.mkdir(parents=True, exist_ok=True)
        cls.landscape = write_photo(cls.photos / "IMG_0001.jpg", (1200, 800), (200, 40, 40),
                                    date="2023:05:12 10:23:45", gps=True)
        cls.portrait = write_photo(cls.photos / "IMG_0002.jpg", (800, 1200), (40, 200, 40),
                                   date="2023:05:10 08:00:00")
        cls.third = write_photo(cls.photos / "IMG_0003.jpg", (1600, 900), (40, 40, 200),
                                date="2023:05:11 09:30:00", camera="Canon EOS R5")
        # 子目录里的同名照片：验证缩略图不会互相覆盖
        cls.duplicate = write_photo(cls.photos / "album" / "IMG_0001.jpg", (900, 900), (250, 250, 10))
        # 相机风格照片（没有 JFIF 段）：验证缩略图仍然能被 Word 识别
        cls.camera_like = strip_jfif_segment(
            write_photo(cls.photos / "zz_camera_like.jpg", (1500, 1000), (10, 10, 10),
                        date="2023:05:12 11:00:00")
        )
        # 中文文件名：用户实际会遇到，ExifTool 传参方式出错时会读不到
        cls.cjk_named = write_photo(cls.photos / "中文_照片.jpg", (1400, 900), (120, 60, 200),
                                    date="2023:05:12 12:00:00")
        cls.broken = cls.photos / "坏文件.jpg"
        cls.broken.write_bytes(b"this is not an image")

    @classmethod
    def tearDownClass(cls) -> None:
        shutil.rmtree(cls.workdir, ignore_errors=True)


def docx_parts(path: Path) -> tuple[str, str, list[str], list[tuple[int, int]]]:
    """返回 (document.xml, styles.xml, 媒体文件名, 媒体尺寸)。"""
    with zipfile.ZipFile(path) as archive:
        document = archive.read("word/document.xml").decode("utf-8")
        styles = archive.read("word/styles.xml").decode("utf-8")
        media = sorted((name for name in archive.namelist() if name.startswith("word/media/")),
                       key=lambda name: int(re.search(r"(\d+)", Path(name).stem).group(1)))
        sizes = []
        for name in media:
            with archive.open(name) as handle:
                sizes.append(Image.open(handle).size)
    return document, styles, media, sizes


class FormattingTests(unittest.TestCase):
    """纯函数：数值格式化。"""

    def test_date_normalisation(self):
        self.assertEqual(format_date("2023:05:12 10:23:45"), "2023-05-12 10:23:45")
        self.assertEqual(format_date("2023:05:12"), "2023-05-12")
        self.assertEqual(format_date(""), "")

    def test_rational_parsing(self):
        self.assertAlmostEqual(split_rational("1/250"), 0.004)
        self.assertAlmostEqual(split_rational("28 10"), 2.8)  # Pillow 写出的“分子 分母”
        self.assertAlmostEqual(split_rational(2.8), 2.8)
        self.assertIsNone(split_rational("abc"))

    def test_aperture_and_exposure(self):
        self.assertEqual(format_aperture("28 10"), "f/2.8")
        self.assertEqual(format_aperture(2.8), "f/2.8")
        self.assertEqual(format_exposure("1/250"), "1/250 s")
        self.assertEqual(format_exposure(0.004), "1/250 s")
        self.assertEqual(format_exposure("2"), "2 s")
        # 0.4 s 的倒数正好是 2.5：四舍五入应得 1/3 s，而不是银行家舍入的 1/2 s
        self.assertEqual(format_exposure(0.4), "1/3 s")
        self.assertEqual(format_exposure("0.4"), "1/3 s")

    def test_focal_length(self):
        self.assertEqual(parse_focal_value("24.0 mm"), "24mm")
        self.assertEqual(parse_focal_value("24 - 70 mm"), "24-70mm")
        self.assertEqual(parse_focal_value([24, 70, 2.8, 2.8]), "24-70mm")
        self.assertEqual(parse_focal_value("24 24"), "24mm")

    def test_focal_rational_from_exifread(self):
        """回归：ExifRead 把焦距输出成 "[24, 1]"，不能当成“24 到 1mm”。"""
        self.assertEqual(parse_focal_value("[24, 1]"), "24mm")
        self.assertEqual(parse_focal_value("[70, 1]"), "70mm")
        # LensInfo 是四个分数：24/1、70/1、28/10、28/10
        self.assertEqual(parse_focal_value("[24, 1, 70, 1, 28, 10, 28, 10]"), "24-70mm")
        # 分母为 0 时不能炸
        self.assertEqual(parse_focal_value("[0, 0]"), "0mm")

    def test_coordinates(self):
        self.assertEqual(coordinate_from_text("39.907222 N"), "39.907222")
        self.assertEqual(coordinate_from_text("116.391389 W"), "-116.391389")
        self.assertEqual(coordinate_from_text([39, 54, 26]), "39.907222")

    def test_make_normalisation(self):
        """EXIF 的 Make 往往是公司全称，报告里要变成好认的品牌名。"""
        self.assertEqual(format_make("NIKON CORPORATION"), "Nikon")
        self.assertEqual(format_make("Canon"), "Canon")
        self.assertEqual(format_make("Apple"), "Apple")      # 手机照片
        self.assertEqual(format_make("OLYMPUS IMAGING CORP."), "Olympus")
        self.assertEqual(format_make("RICOH IMAGING COMPANY, LTD."), "Ricoh")

    def test_make_suffixes_longest_first(self):
        """回归：后缀表必须“长的在前”，否则 ``imaging corp.`` 会先被 ``corp.`` 截断。"""
        lengths = [len(suffix) for suffix in exif_core.MAKE_SUFFIXES]
        self.assertEqual(lengths, sorted(lengths, reverse=True),
                         "MAKE_SUFFIXES 必须按长度降序排列，format_make 命中第一个就停")

    def test_make_strips_long_company_suffixes_completely(self):
        """回归：查不到别名的厂商也要把长后缀整个去掉，不能只剩半截。"""
        self.assertEqual(format_make("Acme Imaging Corp."), "Acme")
        self.assertEqual(format_make("Bar Imaging Corporation"), "Bar")
        self.assertEqual(format_make("Foo Optical Co., Ltd."), "Foo")
        self.assertEqual(format_make("Baz Company, Ltd."), "Baz")

    def test_make_never_guesses_case(self):
        """拿不准的厂商宁可原样保留，也不能把 "DJI" 猜成 "Dji"。"""
        self.assertEqual(format_make("DJI"), "DJI")
        self.assertEqual(format_make("SomeUnknown Brand Inc."), "SomeUnknown Brand")
        self.assertEqual(format_make("  "), "")
        self.assertEqual(format_make("unknown"), "")

    def test_camera_name_uses_clean_make(self):
        self.assertEqual(format_camera("NIKON CORPORATION", "Z 6"), "Nikon Z 6")
        # 机型里已经带厂商名时不再重复
        self.assertEqual(format_camera("Canon", "Canon EOS R5"), "Canon EOS R5")

    def test_csv_safe_prefixes(self):
        """回归（CWE-1236）：Excel 会把 = + @ 开头的内容当公式执行。"""
        from data_report import csv_safe

        self.assertEqual(csv_safe("=1+1"), "'=1+1")
        self.assertEqual(csv_safe("=cmd|'/c calc'!A1"), "'=cmd|'/c calc'!A1")
        self.assertEqual(csv_safe("+1"), "'+1")
        self.assertEqual(csv_safe("@SUM(A1)"), "'@SUM(A1)")
        # 负数是正常数据（西经/南纬），绝不能加引号
        self.assertEqual(csv_safe("-151.200000"), "-151.200000")
        self.assertEqual(csv_safe("-33.866667"), "-33.866667")
        # 但“不像数字的负号开头”仍然要挡
        self.assertEqual(csv_safe("-2+3"), "'-2+3")
        self.assertEqual(csv_safe("普通照片.jpg"), "普通照片.jpg")

    def test_control_characters_cleaned(self):
        """回归：EXIF 里的控制字符会让 python-docx / openpyxl 整份报告失败。"""
        self.assertEqual(exif_core.non_empty("Nik\x0bon\x0cX"), "Nik\ufffdon\ufffdX")
        self.assertEqual(exif_core.non_empty("\x00"), "\ufffd")
        # \t \n \r 是 XML 允许的，必须保留
        self.assertEqual(exif_core.non_empty("a\tb"), "a\tb")

    def test_invisible_direction_chars_cleaned(self):
        """回归：双向/零宽字符会把文字伪装成另一个样子（显示欺骗）。

        "photo\\u202egnp.exe" 在 Word / Excel / 编辑器里会渲染成 "photoexe.png"，
        肉眼分辨不出。这些字符在 EXIF 里没有任何正当用途。
        """
        self.assertEqual(exif_core.non_empty("photo\u202egnp.exe"), "photognp.exe")
        self.assertEqual(exif_core.non_empty("Zero\u200bWidth"), "ZeroWidth")
        self.assertEqual(exif_core.non_empty("Iso\u2066late\u2069"), "Isolate")
        self.assertEqual(exif_core.non_empty("\ufeffBOM"), "BOM")
        # ZWJ / ZWNJ 是 emoji 序列和部分语言正常文本需要的，必须保留
        self.assertEqual(exif_core.non_empty("family\u200d"), "family\u200d")
        self.assertEqual(exif_core.non_empty("a\u200cb"), "a\u200cb")

    def test_clean_text_keeps_legitimate_content(self):
        """clean_text 与 non_empty 的分工：前者不清占位值、不 strip。"""
        self.assertEqual(exif_core.clean_text("unknown"), "unknown")
        self.assertEqual(exif_core.clean_text("  spaced  "), "  spaced  ")
        self.assertEqual(exif_core.clean_text("photo\u202egnp.exe"), "photognp.exe")

    def test_field_resolution(self):
        self.assertIn("iso", resolve_fields("文件名,ISO"))
        self.assertEqual(resolve_fields("厂商"), ("make",))
        self.assertEqual(resolve_fields("品牌"), ("make",))
        self.assertEqual(resolve_fields("manufacturer"), ("make",))
        self.assertEqual(resolve_fields("all"), exif_core.FIELD_ORDER)
        self.assertEqual(resolve_fields("默认"), exif_core.DEFAULT_FIELDS)
        self.assertEqual(resolve_fields("不存在的字段"), exif_core.DEFAULT_FIELDS)


class SanitizationTests(FixtureMixin, unittest.TestCase):
    """回归：不可见字符不能进报告 —— 它们能把文件名伪装成另一个样子。"""

    def test_file_name_direction_override_cleaned(self):
        """cell_value 是四种格式的唯一取数入口，文件名 / 路径同样要清理。"""
        evil = self.workdir / "photo\u202egnp.exe.jpg"
        evil.write_bytes(self.landscape.read_bytes())
        prepared = exif_core.prepare_photos(evil, ReportOptions(fields=("name", "folder")))
        try:
            self.assertEqual(exif_core.cell_value(prepared, evil, "name"), "photognp.exe.jpg")
            self.assertNotIn("\u202e", exif_core.cell_value(prepared, evil, "folder"))
        finally:
            prepared.close()


class ThumbnailTests(FixtureMixin, unittest.TestCase):
    """缩略图：唯一文件名 + 方向正确。"""

    def test_unique_names_for_same_stem(self):
        cache = create_temp_dir("exif_test_thumbs_")
        try:
            first = generate_thumbnail(self.photos / "IMG_0001.jpg", cache)
            second = generate_thumbnail(self.photos / "album" / "IMG_0001.jpg", cache)
            self.assertIsNotNone(first)
            self.assertIsNotNone(second)
            if first and second:
                self.assertNotEqual(first, second)
                self.assertNotEqual(Path(first).read_bytes(), Path(second).read_bytes())
        finally:
            shutil.rmtree(cache, ignore_errors=True)

    def test_decompression_bomb_is_treated_as_no_thumbnail(self):
        """回归：超大像素图片（Pillow 抛 DecompressionBombError）只该让这张没有缩略图，
        不能让异常冒泡把整份报告打挂。"""
        cache = create_temp_dir("exif_test_bomb_")
        try:
            with mock.patch.object(Image, "MAX_IMAGE_PIXELS", 100):
                result = ffmpeg_thumbnail.generate_thumbnail_with_pillow(self.landscape, cache)
            self.assertIsNone(result)
            self.assertEqual(list(cache.glob("*_thumb.jpg")), [], "失败时不该留下半成品缩略图")
        finally:
            shutil.rmtree(cache, ignore_errors=True)

    def test_portrait_orientation_not_double_rotated(self):
        """EXIF 方向 6 的照片，缩略图必须是竖的（曾经被 FFmpeg 转两次）。"""
        cache = create_temp_dir("exif_test_orient_")
        try:
            rotated = write_photo(cache / "rotated.jpg", (400, 200), orientation=6)
            thumbnail = generate_thumbnail(rotated, cache)
            self.assertIsNotNone(thumbnail)
            if thumbnail:
                with Image.open(thumbnail) as image:
                    width, height = image.size
                self.assertGreater(height, width, "方向 6 的照片应该被转成竖构图")
        finally:
            shutil.rmtree(cache, ignore_errors=True)


class DocxReportTests(FixtureMixin, unittest.TestCase):

    def build(self, name: str = "report.docx", **option_kwargs) -> Path:
        target = self.workdir / name
        build_report(self.photos, target, ReportOptions(**option_kwargs))
        return target

    def test_images_keep_aspect_ratio(self):
        target = self.build("aspect.docx")
        document, _, media, sizes = docx_parts(target)
        extents = [(int(cx), int(cy)) for cx, cy in
                   re.findall(r'<wp:extent cx="(\d+)" cy="(\d+)"', document)]
        self.assertEqual(len(extents), len(media))
        self.assertGreater(len(media), 0)
        for cx, cy in extents:
            placed = cx / cy
            self.assertTrue(
                any(abs(placed - width / height) < 0.02 for width, height in sizes),
                f"放置比例 {placed:.3f} 与任何图片原始比例都不匹配（图片被拉伸了）",
            )
        # 竖构图那张不能被压成 4:3
        self.assertTrue(any(height > width for width, height in sizes))

    def test_duplicate_photo_names_do_not_share_image(self):
        target = self.build("duplicate.docx")
        _, _, media, _ = docx_parts(target)
        with zipfile.ZipFile(target) as archive:
            blobs = [archive.read(name) for name in media]
        self.assertEqual(len(blobs), 6, "同名照片应该各自嵌入一张图")
        self.assertEqual(len(set(blobs)), 6, "同名照片被同一张缩略图覆盖了")

    def test_preview_extraction_passes_paths_via_argument_file(self):
        """回归：中文文件名必须用 ``-@`` 参数文件传给 ExifTool。

        直接把文件名写在命令行上时，Windows 会先用系统编码转换一次参数，
        加上 ``-charset filename=UTF8`` 后 ExifTool 会报“File not found”，
        中文名照片（例如 Lightroom 导出的 …-已增强-降噪.dng）就拿不到缩略图。
        """
        if not find_exiftool():
            self.skipTest("未安装 ExifTool")
        seen: list[str] = []
        original = ffmpeg_thumbnail.run_capture

        def spy(arguments, **kwargs):
            items = [str(item) for item in arguments]
            if len(items) > 2 and items[1] == "-@":
                seen.append(Path(items[2]).read_text(encoding="utf-8"))
            return None

        cache = create_temp_dir("preview_args_")
        try:
            ffmpeg_thumbnail.run_capture = spy
            fake_raw = cache / "中文 照片.nef"
            fake_raw.write_bytes(b"not really a raw file")
            ffmpeg_thumbnail.generate_raw_preview_with_exiftool(fake_raw, cache)
        finally:
            ffmpeg_thumbnail.run_capture = original
            shutil.rmtree(cache, ignore_errors=True)

        self.assertTrue(seen, "缩略图预览必须通过 -@ 参数文件调用 ExifTool")
        for content in seen:
            self.assertIn("filename=UTF8", content)
            self.assertIn(str(fake_raw.resolve()), content)

    def test_thumbnails_are_recognised_by_word(self):
        """回归：FFmpeg 产出的 JPEG 缺少 JFIF 段时，python-docx 会拒绝整份报告。"""
        from docx.image.image import Image as DocxImage

        prepared = exif_core.prepare_photos(self.photos, ReportOptions())
        try:
            checked = 0
            for thumbnail in prepared.thumbnails.values():
                if not thumbnail:
                    continue
                DocxImage.from_file(str(thumbnail))  # 不合法会抛 UnrecognizedImageError
                checked += 1
            self.assertGreaterEqual(checked, 5)
        finally:
            prepared.close()

    def test_table_layout_and_font(self):
        target = self.build("layout.docx")
        document, styles, _, _ = docx_parts(target)
        self.assertIn('<w:tblLayout w:type="fixed"', document)
        self.assertIn("<w:tblHeader", document, "表头需要在每页重复")
        self.assertIn('<w:rFonts w:ascii="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:eastAsia="Microsoft YaHei"',
                      styles)
        self.assertIn('w:sz w:val="18"', styles)  # 9pt

    def test_field_selection(self):
        target = self.build("fields.docx", fields=("name", "iso"))
        document, _, _, _ = docx_parts(target)
        self.assertIn("照片名称", document)
        self.assertIn("ISO", document)
        self.assertNotIn("快门数", document)

    def test_make_column(self):
        """文档里能单独插入厂商列：Nikon、Apple……（与“相机名称”列并存）。"""
        target = self.build("make.docx", fields=("name", "make", "camera"))
        document, _, _, _ = docx_parts(target)
        self.assertIn("厂商", document)
        self.assertIn("Nikon", document)      # 写入的是 NIKON CORPORATION
        self.assertIn("NIKON Z 6", document)  # 相机名称列保持原样

    def test_thumbnails_can_be_disabled(self):
        target = self.build("no_thumbs.docx", thumbnails=False)
        _, _, media, _ = docx_parts(target)
        self.assertEqual(media, [])
        document, _, _, _ = docx_parts(target)
        self.assertNotIn("缩略图", document)

    def test_rows_follow_date_order(self):
        target = self.build("sorted.docx", sort_by="date")
        document, _, _, _ = docx_parts(target)
        names = re.findall(r"IMG_000\d\.jpg", document)
        self.assertEqual(names[:3], ["IMG_0002.jpg", "IMG_0003.jpg", "IMG_0001.jpg"])

    def test_group_by_date(self):
        target = self.build("grouped.docx", group_by_date=True)
        document, _, _, _ = docx_parts(target)
        self.assertIn("2023-05-12", document)
        self.assertRegex(document, r"2023-05-1\d（1 张）")

    def test_map_hyperlink_present(self):
        target = self.build("map.docx", fields=("name", "latitude", "longitude", "map"))
        with zipfile.ZipFile(target) as archive:
            relationships = archive.read("word/_rels/document.xml.rels").decode("utf-8")
        # 默认用高德：国内可直连，并且链接里是换算成 GCJ-02 的坐标
        self.assertIn("uri.amap.com", relationships)

    def test_map_provider_can_be_switched(self):
        target = self.build("map_osm.docx", fields=("name", "map"), map_provider="osm")
        with zipfile.ZipFile(target) as archive:
            relationships = archive.read("word/_rels/document.xml.rels").decode("utf-8")
        self.assertIn("openstreetmap.org", relationships)

    def test_table_width_stays_inside_page(self):
        """表格总宽必须等于列宽之和、且不超过正文可用宽度，否则渲染时会溢出页面。"""
        target = self.build("widths.docx", group_by_date=True)
        document, _, _, _ = docx_parts(target)
        grid = [int(value) for value in re.findall(r'<w:gridCol w:w="(\d+)"', document)]
        self.assertTrue(grid)
        table_width = re.search(r'<w:tblW w:type="dxa" w:w="(\d+)"', document)
        self.assertIsNotNone(table_width, "表格宽度必须写成明确的 dxa 值")
        self.assertLessEqual(abs(int(table_width.group(1)) - sum(grid)), 2)

        page = re.search(r'<w:pgSz w:w="(\d+)"', document)
        margins = re.search(r'<w:pgMar[^/]*/>', document).group(0)
        left = int(re.search(r'w:left="(\d+)"', margins).group(1))
        right = int(re.search(r'w:right="(\d+)"', margins).group(1))
        usable = int(page.group(1)) - left - right
        self.assertLessEqual(sum(grid), usable, "列宽总和超过了正文宽度")

        # 只能有一个 tblLayout，而且合并的分组行要拿到全部列宽之和
        self.assertEqual(document.count("tblLayout"), 1)
        self.assertIn(f'<w:tcW w:type="dxa" w:w="{sum(grid)}"', document)

        # 图片不能比它所在的列更宽（否则阅读器会把表格撑开）
        thumbnail_width = grid[0] * 635  # twip -> EMU
        for cx, _ in re.findall(r'<wp:extent cx="(\d+)" cy="(\d+)"', document):
            self.assertLessEqual(int(cx), thumbnail_width)

    def test_unreadable_file_is_reported(self):
        target = self.workdir / "failed.docx"
        result = build_report(self.photos, target, ReportOptions())
        self.assertEqual(result.total, 7)
        self.assertEqual([path.name for path, _ in result.failed], ["坏文件.jpg"])
        self.assertIn("无法识别", result.failed[0][1])

    def test_dense_table_keeps_values_and_headers_whole(self):
        """18 列全开时：短值（24mm、400、日期…）和表头都不该被 Word 从中间折断。

        以前只按权重分列宽，ISO 列只剩 436 twips，扣掉默认内边距后
        「800」被断成「80 / 0」、「18mm」被断成「18m / m」。
        现在列宽按真实字体的「不可断词」来量、内边距压到 45 twips，
        放不下时自动降表格字号，而不是把字切断。
        """
        target = self.build("dense.docx", fields=resolve_fields("all"))
        document, _, media, _ = docx_parts(target)
        self.assertTrue(media, "缩略图应该嵌进 docx")
        self.assertEqual(document.count("<w:drawing>"), len(media))
        self.assertIn("<w:tblCellMar>", document)
        self.assertIn('w:left w:w="45"', document)
        sizes = {int(value) for value in re.findall(r'<w:sz w:val="(\d+)"', document)}
        self.assertEqual(len(sizes), 1, f"表格字号应统一，实际 {sizes}")
        size_pt = sizes.pop() / 2
        self.assertGreaterEqual(size_pt, 7.0)
        self.assertLessEqual(size_pt, 9.0)

        grid = [int(value) for value in re.findall(r'<w:gridCol w:w="(\d+)"', document)]
        content_pt = [(value - 2 * exif_core.TABLE_CELL_MARGIN_TWIPS) / 1440 * 72 for value in grid]
        fields = resolve_fields("all")
        for index, field in enumerate(fields):
            header_pt = exif_core.text_width_pt(exif_core.field_label(field), size_pt, bold=True)
            self.assertGreaterEqual(content_pt[index] + 0.01, header_pt,
                                    f"表头「{exif_core.field_label(field)}」会被折断")
        for field, token in (("focal", "24mm"), ("iso", "400"), ("aperture", "f/2.8"),
                             ("date", "2023-05-12"), ("dimensions", "1200×800")):
            index = fields.index(field)
            self.assertGreaterEqual(
                content_pt[index] + 0.01, exif_core.text_width_pt(token, size_pt),
                f"「{token}」在「{exif_core.field_label(field)}」列会被折断",
            )

    def test_default_table_keeps_normal_font_size(self):
        """列不多时不乱降字号：默认字段的表格保持 9pt。"""
        target = self.build("default_font.docx")
        document, _, _, _ = docx_parts(target)
        sizes = {int(value) for value in re.findall(r'<w:sz w:val="(\d+)"', document)}
        self.assertEqual(sizes, {18}, "只有列太挤时才降字号；默认列应保持 9pt")


class OtherFormatsTests(FixtureMixin, unittest.TestCase):

    def test_xlsx_structure(self):
        target = self.workdir / "report.xlsx"
        result = build_report(self.photos, target, ReportOptions())
        self.assertEqual(result.failed[0][0].name, "坏文件.jpg")
        from openpyxl import load_workbook

        workbook = load_workbook(target)
        sheet = workbook["照片信息"]
        self.assertEqual(sheet["A6"].value, "缩略图")
        self.assertEqual(sheet["B6"].value, "照片名称")
        self.assertEqual(sheet["A1"].value, "照片信息报告")
        self.assertEqual(len(sheet._images), 6)
        self.assertIn("汇总", workbook.sheetnames)
        self.assertTrue(sheet.freeze_panes.startswith("A7"))

    def test_xlsx_summary_counts_make(self):
        """汇总表要按厂商统计张数。"""
        target = self.workdir / "make_summary.xlsx"
        build_report(self.photos, target, ReportOptions())
        from openpyxl import load_workbook

        workbook = load_workbook(target)
        values = [cell.value for cell in workbook["汇总"]["A"]]
        self.assertIn("按厂商", values)
        self.assertIn("Nikon", values)

    def test_csv_report_escapes_formulas(self):
        """回归：恶意文件名/EXIF 不能让导出的 CSV 变成公式（CWE-1236）。"""
        evil = write_photo(self.workdir / "=1+1.jpg", (200, 150), camera="=1+1")
        target = self.workdir / "formula.csv"
        build_report(evil, target, ReportOptions(fields=("name", "camera")))
        rows = list(csv.reader(io.StringIO(target.read_text(encoding="utf-8-sig"))))
        self.assertEqual(rows[1][0], "'=1+1.jpg")
        # 危险字符只在**开头**才需要处理：这里的 = 夹在中间，不该被改写
        self.assertEqual(rows[1][1], "Nikon =1+1")

    def test_csv_report_escapes_exif_formulas(self):
        """回归：EXIF 字段自己以 = 开头时同样要被转义。"""
        evil = self.workdir / "exif_formula.jpg"
        image = Image.new("RGB", (200, 150), (10, 20, 30))
        exif = Image.Exif()
        exif[36867] = "2023:05:12 10:23:45"
        exif[271] = "=cmd|'/c calc'!A1"      # Make 直接以 = 开头，且没有机型
        image.save(evil, exif=exif)
        target = self.workdir / "exif_formula.csv"
        build_report(evil, target, ReportOptions(fields=("name", "make", "camera")))
        rows = list(csv.reader(io.StringIO(target.read_text(encoding="utf-8-sig"))))
        self.assertEqual(rows[1][1], "'=cmd|'/c calc'!A1", "厂商列没有被转义")
        self.assertEqual(rows[1][2], "'=cmd|'/c calc'!A1", "相机名称列没有被转义")

    def test_xlsx_report_has_no_formulas(self):
        """回归：xlsx 里以 = 开头的字段必须存成字符串，否则 Excel 会执行。"""
        evil = write_photo(self.workdir / "=1+1.jpg", (200, 150), camera="=1+1")
        target = self.workdir / "formula.xlsx"
        build_report(evil, target, ReportOptions())
        from openpyxl import load_workbook

        for sheet in load_workbook(target).worksheets:
            formulas = [cell.coordinate for row in sheet.iter_rows() for cell in row
                        if cell.data_type == "f"]
            self.assertEqual(formulas, [], f"{sheet.title} 里出现了公式单元格：{formulas}")

    def test_csv_default_fields_have_single_map_column(self):
        """回归：默认字段已含“地图”列，CSV 不能再追加一列同内容的“高德地图”。"""
        target = self.workdir / "csv_default_map.csv"
        build_report(self.photos, target, ReportOptions())
        rows = list(csv.reader(io.StringIO(target.read_text(encoding="utf-8-sig"))))
        header = rows[0]
        self.assertEqual(header.count("地图"), 1, f"地图列重复了：{header}")
        self.assertNotIn("高德地图", header)
        for row in rows[1:]:
            self.assertEqual(len(row), len(header), "每行的列数必须和表头一致")
        map_column = header.index("地图")
        links = [row[map_column] for row in rows[1:] if row[map_column]]
        self.assertTrue(links, "带 GPS 的照片应该在“地图”列里有链接")
        for link in links:
            self.assertTrue(link.startswith("https://uri.amap.com/marker"), link)

    def test_csv_appends_map_link_when_map_column_not_selected(self):
        """没选“地图”列时，仍然额外附上地图链接列（表头用地图服务商的名字）。"""
        target = self.workdir / "csv_no_map_field.csv"
        build_report(self.photos, target, ReportOptions(fields=("name", "iso"), map_provider="osm"))
        rows = list(csv.reader(io.StringIO(target.read_text(encoding="utf-8-sig"))))
        self.assertEqual(rows[0], ["照片名称", "ISO", "OpenStreetMap", "读取错误"])
        for row in rows[1:]:
            self.assertEqual(len(row), len(rows[0]))
        links = [row[2] for row in rows[1:] if row[2]]
        self.assertTrue(links, "带 GPS 的照片应该在地图链接列里有链接")
        for link in links:
            self.assertTrue(link.startswith("https://www.openstreetmap.org/"), link)

    def test_csv_export(self):
        target = self.workdir / "report.csv"
        build_report(self.photos, target, ReportOptions(fields=("name", "iso", "latitude")))
        text = target.read_text(encoding="utf-8-sig")
        lines = text.strip().splitlines()
        self.assertEqual(len(lines), 8)  # 表头 + 7 张（含坏文件）
        self.assertIn("照片名称", lines[0])
        self.assertIn("ISO", lines[0])
        self.assertIn("IMG_0001.jpg", text)
        self.assertTrue(target.read_bytes().startswith(b"\xef\xbb\xbf"), "CSV 需要带 BOM 才能在 Excel 里正常显示中文")
        # 没选“地图”列时表头 = 所选字段 + 地图链接列 + 读取错误列
        header = next(csv.reader(io.StringIO(lines[0])))
        self.assertEqual(header[-2:], ["高德地图", "读取错误"])

    def test_json_export(self):
        target = self.workdir / "report.json"
        build_report(self.photos, target, ReportOptions())
        payload = json.loads(target.read_text(encoding="utf-8"))
        self.assertEqual(payload["photo_count"], 7)
        self.assertEqual(payload["failed_count"], 1)
        entries = [item for item in payload["photos"] if item["file_name"] == "IMG_0001.jpg"]
        self.assertEqual(len(entries), 2, "同名照片应该各占一行")
        entry = next(item for item in entries if item["map_url"])
        self.assertEqual(entry["camera"], "NIKON Z 6")
        # EXIF 里写的是 "NIKON CORPORATION"，导出时要规范成品牌名
        self.assertEqual(entry["make"], "Nikon")
        self.assertTrue(entry["map_url"].startswith("https://uri.amap.com/marker"))
        # 报告里的经纬度仍然是 EXIF 原值（WGS-84）；链接里才是换算后的 GCJ-02
        self.assertAlmostEqual(float(entry["gps_latitude"]), 39.907222, places=5)


class PdfReportTests(FixtureMixin, unittest.TestCase):
    """PDF 报告：中文渲染、分页表头。"""

    def test_pdf_export(self):
        """能生成 PDF，中文表头和照片名都在。"""
        target = self.workdir / "report.pdf"
        result = build_report(self.photos, target, ReportOptions())
        self.assertEqual(result.total, 7)
        self.assertTrue(target.is_file())
        self.assertGreater(target.stat().st_size, 2000, "PDF 体积异常")
        try:
            import pymupdf
        except ImportError:
            self.skipTest("未安装 pymupdf，跳过 PDF 内容校验")
        with pymupdf.open(target) as document:
            text = "".join(page.get_text() for page in document)
        self.assertIn("照片信息报告", text, "中文标题没渲染出来（字体回退失败？）")
        self.assertIn("照片名称", text)
        self.assertIn("IMG_0001.jpg", text)

    def test_pdf_repeats_header_when_paginated(self):
        """回归：翻页后每页都必须有表头（表格 repeatRows=1）。"""
        target = self.workdir / "many.pdf"
        build_report(self.photos, target, ReportOptions(fields=("name", "date", "camera")),
                     photos=[self.landscape] * 60)
        try:
            import pymupdf
        except ImportError:
            self.skipTest("未安装 pymupdf")
        with pymupdf.open(target) as document:
            self.assertGreater(document.page_count, 1, "60 行应该会翻页")
            for index in range(document.page_count):
                self.assertIn("照片名称", document[index].get_text(),
                              f"第 {index + 1} 页缺少表头")


class HeifThumbnailTests(FixtureMixin, unittest.TestCase):
    """HEIC / HEIF 缩略图。

    回归背景：HEIC 曾被错放进 ``RAW_PREVIEW_EXTENSIONS``（那份"只信相机内嵌预览"
    的名单），于是只要 ExifTool 取不到内嵌预览，``generate_thumbnail`` 就直接返回
    None —— 永远走不到 Pillow，报告里恒显示"无预览"。装了 pillow-heif 也没用。
    """

    def setUp(self):
        super().setUp()
        try:
            import pillow_heif  # noqa: F401
        except ImportError:
            self.skipTest("未安装 pillow-heif")

    def _make_heic(self, name: str = "sample.heic") -> Path:
        target = self.workdir / name
        with Image.open(self.landscape) as source:
            source.convert("RGB").save(target, format="HEIF", quality=80)
        return target

    def test_heif_is_not_in_raw_list(self):
        import ffmpeg_thumbnail

        overlap = ffmpeg_thumbnail.HEIF_EXTENSIONS & ffmpeg_thumbnail.RAW_PREVIEW_EXTENSIONS
        self.assertFalse(overlap, f"HEIC/HEIF 不该出现在 RAW 名单里：{overlap}")

    def test_heic_thumbnail_is_generated(self):
        import ffmpeg_thumbnail

        heic = self._make_heic()
        result = ffmpeg_thumbnail.generate_thumbnail(heic, self.workdir / "thumbs")
        self.assertIsNotNone(result, "HEIC 应该能生成缩略图（不要被当成 RAW 直接放弃）")
        self.assertTrue(Path(result).is_file())
        self.assertGreater(Path(result).stat().st_size, 500)

    def test_heic_thumbnail_embedded_in_docx(self):
        heic = self._make_heic("report.heic")
        target = self.workdir / "heic_report.docx"
        build_report(heic, target, ReportOptions(fields=("name", "thumbnail")))
        self.assertTrue(target.is_file())
        with zipfile.ZipFile(target) as archive:
            media = [n for n in archive.namelist() if n.startswith("word/media/")]
        self.assertTrue(media, "报告里应该嵌入 HEIC 的缩略图")


class PipelineTests(FixtureMixin, unittest.TestCase):

    def test_temp_thumbnail_directory_is_cleaned(self):
        prepared = exif_core.prepare_photos(self.photos, ReportOptions())
        cache = prepared.cache_dir
        self.assertTrue(cache.exists())
        self.assertTrue(any(cache.iterdir()))
        prepared.close()
        self.assertFalse(cache.exists(), "缩略图临时目录必须被清理")

    def test_cancellation_stops_and_cleans(self):
        with self.assertRaises(exif_core.ReportCancelled):
            build_report(self.photos, self.workdir / "cancelled.docx", ReportOptions(),
                         should_cancel=lambda: True)
        leftovers = [path for path in Path(self.workdir).glob("exif_thumbs_*")]
        self.assertEqual(leftovers, [])

    def _count_thumbnail_calls(self, action):
        """统计一次操作里到底生成了多少张缩略图。"""
        calls: list[str] = []
        original = exif_core.generate_thumbnail
        exif_core.generate_thumbnail = lambda *args, **kwargs: (calls.append(str(args[0])), None)[1]
        try:
            action()
        finally:
            exif_core.generate_thumbnail = original
        return calls

    def test_no_thumbnail_work_when_column_not_selected(self):
        """回归：字段里没有“缩略图”列时，不该再白跑一遍缩略图。"""
        calls = self._count_thumbnail_calls(
            lambda: exif_core.prepare_photos(self.photos, ReportOptions(
                fields=("name", "date", "camera"), thumbnails=True)).close()
        )
        self.assertEqual(calls, [], "没选缩略图列却仍在生成缩略图")

    def test_thumbnail_work_happens_when_column_selected(self):
        """反过来也要成立：选了缩略图列就正常生成。"""
        calls = self._count_thumbnail_calls(
            lambda: exif_core.prepare_photos(self.photos, ReportOptions()).close()
        )
        self.assertGreater(len(calls), 0)

    def test_csv_and_json_never_build_thumbnails(self):
        """CSV/JSON 里没有图片，生成缩略图纯属浪费（大目录能省掉大部分时间）。"""
        for suffix in (".csv", ".json"):
            calls = self._count_thumbnail_calls(
                lambda suffix=suffix: build_report(self.photos, self.workdir / f"noimg{suffix}",
                                                   ReportOptions())
            )
            self.assertEqual(calls, [], f"{suffix} 报告不该生成缩略图")

    def test_thumbnails_switch_off_skips_work(self):
        calls = self._count_thumbnail_calls(
            lambda: exif_core.prepare_photos(self.photos, ReportOptions(thumbnails=False)).close()
        )
        self.assertEqual(calls, [])

    def test_batch_extraction_maps_every_file(self):
        if not find_exiftool():
            self.skipTest("未安装 ExifTool")
        mapping = extract_with_exiftool_chunk([self.landscape, self.portrait, self.third])
        normalized = {exif_core._normalize_path(path) for path in (self.landscape, self.portrait, self.third)}
        self.assertTrue(normalized.issubset(set(mapping)), f"缺失记录：{normalized - set(mapping)}")
        fields = mapping[exif_core._normalize_path(self.landscape)]
        self.assertEqual(fields["camera"], "NIKON Z 6")
        self.assertEqual(fields["date"], "2023-05-12 10:23:45")
        self.assertEqual(fields["aperture"], "f/2.8")
        self.assertEqual(fields["focal"], "24mm")

    def test_single_file_read(self):
        fields = read_photo_fields(self.landscape)
        self.assertEqual(fields["camera"], "NIKON Z 6")
        self.assertEqual(fields["make"], "Nikon")
        self.assertEqual(fields["latitude"], "39.907222")
        self.assertTrue(fields["filesize"].endswith("KB") or fields["filesize"].endswith("MB"))

    def test_unsupported_extension_rejected(self):
        with self.assertRaises(ValueError):
            exif_core.find_photos(ROOT / "requirements.txt")

    def test_non_recursive_scan(self):
        recursive = exif_core.find_photos(self.photos, recursive=True)
        flat = exif_core.find_photos(self.photos, recursive=False)
        self.assertGreater(len(recursive), len(flat))

    def test_normalize_path_is_absolute(self):
        """回归：键必须绝对化。

        以前只做 normpath，命令行传相对路径时键与 ExifTool 回传的绝对路径对不上，
        整批 ExifTool 结果被当成“没读到”丢弃、逐张回退 ExifRead
        （批量加速和 MakerNote 失效，焦距还会变成 24-1mm）。
        """
        relative = Path("photos") / "IMG_0001.jpg"
        normalized = exif_core._normalize_path(relative)
        self.assertTrue(os.path.isabs(normalized), f"键应为绝对路径，实际是 {normalized}")
        self.assertEqual(normalized, exif_core._normalize_path(Path.cwd() / relative))

    def test_find_photos_skips_junction_loops(self):
        """回归：目录 junction 会让递归扫描把同一批照片重复扫到路径长度上限。"""
        root = create_temp_dir("exif_junction_")
        try:
            (root / "sub").mkdir()
            write_photo(root / "a.jpg", (60, 60))
            write_photo(root / "sub" / "b.jpg", (60, 60))
            made = subprocess.run(["cmd", "/c", "mklink", "/J", str(root / "loop"), str(root)],
                                  capture_output=True)
            if made.returncode != 0:
                self.skipTest("无法创建目录 junction")
            found = exif_core.find_photos(root, recursive=True)
            self.assertEqual(len(found), 2,
                             f"应只扫到 2 张，实际 {len(found)}：{[p.name for p in found]}")
            self.assertFalse([p for p in found if "loop" in str(p).lower()])
        finally:
            shutil.rmtree(root, ignore_errors=True)

    def test_local_tool_wins_over_path(self):
        """回归（CWE-426）：工具应优先用随程序分发的那份，而不是 PATH 里的同名程序。"""
        from unittest import mock

        cache = create_temp_dir("exif_tool_")
        try:
            fake = cache / "exiftool.exe"
            fake.write_bytes(b"not really exiftool")
            with mock.patch.object(process_utils, "search_directories", lambda: [cache]), \
                    mock.patch.object(process_utils.shutil, "which",
                                      lambda name: r"C:\somewhere\exiftool.exe"):
                found = process_utils.find_tool(("exiftool", "exiftool.exe"), "exiftool")
            self.assertEqual(found, str(fake), "PATH 里的同名程序不该优先于程序自带的")
        finally:
            shutil.rmtree(cache, ignore_errors=True)


class RunStatsTests(FixtureMixin, unittest.TestCase):
    """运行统计：分段耗时、来源盘类型、峰值内存（见 perf_stats.py）。

    这些数字是排查“老机器上到底慢在哪一段”的唯一依据 —— Surface Pro 3 上 928 张
    照片跑了 12 分半，而旧日志里只有“每张照片一行”，什么都看不出来。
    """

    def test_report_fills_stats(self):
        result = build_report(self.photos, self.workdir / "stats.docx", ReportOptions())
        stats = result.stats
        self.assertIsNotNone(stats, "build_report 必须把运行统计带回来")
        self.assertEqual(stats.photos, 7)
        self.assertGreater(stats.bytes_total, 0, "总字节数应当被累加")
        self.assertGreater(stats.read_seconds, 0.0)
        self.assertGreater(stats.total_seconds, 0.0)
        self.assertGreater(stats.exiftool_chunks, 0)

    def test_stage_seconds_add_up_to_total(self):
        """三段耗时相加应当正好等于总时长（写入段是倒推出来的）。"""
        result = build_report(self.photos, self.workdir / "stats_add.docx", ReportOptions())
        stats = result.stats
        parts = stats.read_seconds + stats.thumbnail_seconds + stats.write_seconds
        self.assertAlmostEqual(parts, stats.total_seconds, places=6)

    def test_thumbnail_stage_reported_as_disabled(self):
        """CSV/JSON 不生成缩略图，统计里不该出现缩略图耗时。"""
        result = build_report(self.photos, self.workdir / "stats.csv", ReportOptions())
        stats = result.stats
        self.assertEqual(stats.thumbnail_seconds, 0.0)
        self.assertEqual(stats.thumbnails_made, 0)
        self.assertIn("生成缩略图：未启用", perf_stats.format_stats_text(stats))

    def test_stats_text_covers_every_stage(self):
        stats = perf_stats.RunStats(
            photos=3, bytes_total=3 * 1024 * 1024, source="F:\\（本地磁盘）", workers=4,
            read_seconds=1.5, exiftool_chunks=1, exiftool_hits=2, exiftool_seconds=1.0,
            fallback_photos=1, fallback_seconds=0.5, thumbnail_seconds=2.5,
            thumbnails_made=3, write_seconds=0.5, total_seconds=4.5,
            peak_memory_mb=321.0, available_memory_mb=1024.0, total_memory_mb=4095.0,
        )
        text = perf_stats.format_stats_text(stats)
        for keyword in ("运行统计：3 张", "F:\\（本地磁盘）", "本地磁盘",
                        "缩略图并发 4 线程", "读取信息：1.5 秒",
                        "ExifTool 1 块命中 2 张 1.0 秒",
                        "ExifRead 回退 1 张 0.5 秒",
                        "生成缩略图：2.5 秒（3 张）", "写入报告：0.5 秒",
                        "合计：4.5 秒", "峰值内存 321 MB",
                        "系统可用 1024 MB / 共 4095 MB"):
            self.assertIn(keyword, text)

    def test_memory_helpers_never_raise(self):
        """取不到信息时必须返回空值，绝不能因为统计而让报告生成失败。"""
        self.assertIsInstance(perf_stats.drive_kind(self.photos), str)
        self.assertIsInstance(perf_stats.describe_drive(self.photos), str)
        current, peak = perf_stats.memory_usage_mb()
        self.assertGreaterEqual(current, 0.0)
        self.assertGreaterEqual(peak, 0.0)
        available, total = perf_stats.system_memory_mb()
        self.assertGreaterEqual(available, 0.0)
        self.assertGreaterEqual(total, 0.0)
        stats = perf_stats.RunStats()
        stats.fill_memory()
        self.assertGreaterEqual(stats.peak_memory_mb, 0.0)

    def test_compose_drive_description(self):
        """组合规则抽成了纯函数，所以能脱离真实硬件来测。"""
        self.assertEqual(
            perf_stats.compose_drive_description("H:\\", "本地磁盘", "USB", "机械盘", ""),
            "H:\\（USB 外接 · 机械盘）")
        # USB 桥接读不到介质（seek-penalty 不报告）→ 退回型号；
        # 这正是本机那块老盘的情况（见 perf_stats 里"物理盘探测"那一段的实测记录）
        self.assertEqual(
            perf_stats.compose_drive_description("H:\\", "本地磁盘", "USB", "",
                                                 "WDC WD5000AAKX-001CA0"),
            "H:\\（USB 外接 · WDC WD5000AAKX-001CA0）")
        # 内置盘：保留"本地磁盘"这个老叫法，只补一个介质结论
        self.assertEqual(
            perf_stats.compose_drive_description("F:\\", "本地磁盘", "NVMe", "固态盘", ""),
            "F:\\（本地磁盘 · 固态盘）")
        # U 盘本来就报"可移动磁盘"，那名字比"USB 外接"更准，不该被换掉
        self.assertEqual(
            perf_stats.compose_drive_description("E:\\", "可移动磁盘", "USB", "固态盘", ""),
            "E:\\（可移动磁盘 · 固态盘）")
        self.assertEqual(
            perf_stats.compose_drive_description("\\\\srv\\share\\", "网络驱动器", "", "", ""),
            "\\\\srv\\share\\（网络驱动器）")
        # 什么都不知道时，至少给出盘符本身
        self.assertEqual(perf_stats.compose_drive_description("Z:\\", "", "", "", ""), "Z:\\")

    def test_drive_description_marks_usb(self):
        """关键回归：**USB 硬盘盒不能被写成"本地磁盘"** —— 那正是当初的盲区。

        （2026-10-10 那次排查就栽在这：日志写"来源 H:\\（本地磁盘）"，
        看着跟内置 SSD 一模一样，谁也没想到是外接机械盘在拖后腿。）
        """
        text = perf_stats.describe_drive(self.photos)
        self.assertTrue(text.startswith(self.photos.anchor), text)

        bus, media, model = perf_stats.probe_volume(self.photos)
        if bus:
            self.assertIn(bus, set(perf_stats._BUS_TYPE_NAMES.values()))
        if media:
            self.assertIn(media, ("机械盘", "固态盘"))
        self.assertIsInstance(model, str)
        if bus == "USB":
            self.assertIn("USB 外接", text)

    def test_probe_volume_never_raises(self):
        """探测失败必须安静返回空串三元组（统计信息绝不影响主流程）。"""
        for path in ("Z:\\nope\\x.jpg", "\\\\srv\\share\\x.jpg", "photos", "", "C:\\"):
            result = perf_stats.probe_volume(path)
            self.assertEqual(len(result), 3)
            for value in result:
                self.assertIsInstance(value, str)

    def test_scan_ignores_directories_named_like_photos(self):
        """扫描不该把目录当成照片（改成 os.scandir 后仍要保住这个语义）。"""
        nested = self.workdir / "scan" / "sub"
        nested.mkdir(parents=True, exist_ok=True)
        (self.workdir / "scan" / "看起来像照片.jpg").mkdir(exist_ok=True)
        write_photo(nested / "real.jpg", (600, 400))
        (nested / "note.txt").write_text("x", encoding="utf-8")

        deep = [path.name for path in exif_core.find_photos(self.workdir / "scan")]
        self.assertEqual(deep, ["real.jpg"])
        flat = [path.name for path in exif_core.find_photos(self.workdir / "scan", recursive=False)]
        self.assertEqual(flat, [])


class IncrementalCacheTests(FixtureMixin, unittest.TestCase):
    """增量模式：缓存只省时间，**报告内容必须一模一样**。

    这是本项目唯一带持久状态的功能，所以三条底线都得守住：
    第二次跑命中、改了文件必须重读、缓存目录不可用时不能崩。
    """

    def _run(self, name: str, *, incremental: bool = True, **kwargs):
        # 每个测试用一个**独立**缓存目录：同一个类共享 workdir，共用缓存会互相污染
        cache_dir = self.workdir / "cache" / self._testMethodName
        options = ReportOptions(incremental=incremental, **kwargs)
        with unittest.mock.patch("exif_core.cache_directory", return_value=cache_dir):
            return build_report(self.photos, self.workdir / name, options)

    def test_second_run_hits_cache_and_keeps_every_row(self):
        first = self._run("first.xlsx")
        self.assertEqual(first.stats.cached_photos, 0, "第一次没有可命中的")
        second = self._run("second.xlsx")
        self.assertEqual(second.stats.cached_photos, first.total,
                         "第二次应当全部命中缓存")
        self.assertEqual(second.total, first.total, "报告仍含全部照片")
        self.assertEqual(second.succeeded, first.succeeded,
                         "命中缓存不能改变「成功了几张」")

    def test_a_changed_photo_is_reread(self):
        self._run("base.xlsx")
        photo = self.landscape
        future = photo.stat().st_mtime + 120
        os.utime(photo, (future, future))          # 只动时间，内容不变
        again = self._run("changed.xlsx")
        self.assertEqual(again.stats.cached_photos, again.total - 1,
                         "只有被改过的那一张该重读")

    def test_changed_thumbnail_options_do_not_reuse_old_thumbnails(self):
        cache_dir = self.workdir / "cache" / self._testMethodName
        self._run("small.xlsx")
        small = {p.name for p in (cache_dir / "thumbs").glob("*.jpg")}
        self.assertTrue(small and all("-640x480q82.jpg" in n for n in small))
        self._run("large.xlsx", thumbnail_box=(1280, 960), thumbnail_quality=90)
        large = {p.name for p in (cache_dir / "thumbs").glob("*.jpg")}
        new_files = large - small
        self.assertEqual(len(new_files), len(small),
                         "缩略图参数变了，每张都要按新尺寸重新生成")
        self.assertTrue(all("-1280x960q90.jpg" in n for n in new_files))
        self.assertTrue(small <= large, "旧参数的缩略图仍保留，切回去不用重算")

    def test_orphan_thumbnails_are_removed_on_commit(self):
        cache_dir = self.workdir / "cache" / self._testMethodName
        self._run("base.xlsx")
        thumbs = cache_dir / "thumbs"
        orphan = thumbs / ("0" * 20 + "-640x480q82.jpg")
        orphan.write_bytes(b"orphan")
        half = thumbs / "whatever.tmp"
        half.write_bytes(b"tmp")
        photo = self.landscape
        photo_backup = self.workdir / "landscape_backup.jpg"
        shutil.copy2(photo, photo_backup)
        photo.unlink()
        try:
            self._run("after_delete.xlsx")
        finally:
            shutil.copy2(photo_backup, photo)
        self.assertFalse(orphan.exists(), "没人引用的孤儿缩略图要被清掉")
        self.assertFalse(half.exists())
        remaining = {p.name for p in thumbs.glob("*.jpg")}
        self.assertEqual(len(remaining), 5, "被删照片的缩略图随条目一起清掉，其余保留")

    def test_corrupted_or_missing_cached_thumbnail_is_regenerated_and_rewritten(self):
        cache_dir = self.workdir / "cache" / self._testMethodName
        self._run("base.xlsx")
        thumbs = cache_dir / "thumbs"
        files = sorted(thumbs.glob("*.jpg"))
        files[0].write_bytes(b"not a jpeg")       # 内容损坏
        files[1].unlink()                         # 文件丢失
        result = self._run("repair.xlsx")
        self.assertEqual(result.total, 7)
        self.assertEqual(len(list(thumbs.glob("*.jpg"))), 6, "两张都要补回缓存")
        for path in thumbs.glob("*.jpg"):
            with open(path, "rb") as handle:
                head = handle.read(8)
            self.assertTrue(head.startswith(b"\xff\xd8") or head.startswith(b"\x89PNG"),
                            f"{path.name} 不是有效图片")
        # 修好之后再跑，缩略图全部命中，不用重新生成
        again = self._run("again.xlsx")
        self.assertEqual(again.stats.cached_photos, again.total)

    def test_cache_directory_lives_under_the_app_folder(self):
        """缓存必须落在 ``exif_to_docx\\cache``，**不能**直接放在 ``%LOCALAPPDATA%\\cache``。

        那是 Qt 自己的着色器缓存目录（实测里面有 ``qtshadercache-*``），
        曾经因为把 ``log_directory()`` 当成 ``...\\logs`` 而算错父级，
        往别人家塞了个 ``index.json``。
        """
        path = exif_core.cache_directory()
        self.assertEqual(path.name, "cache")
        base = os.environ.get("LOCALAPPDATA")
        if base:
            self.assertNotEqual(path.parent, Path(base), "别写进 %LOCALAPPDATA% 根下")
            self.assertEqual(path.parent.name, "exif_to_docx")

    def test_unavailable_cache_directory_does_not_break(self):
        options = ReportOptions(incremental=True)
        with unittest.mock.patch("exif_core.cache_directory", side_effect=OSError("nope")):
            result = build_report(self.photos, self.workdir / "nocache.xlsx", options)
        self.assertEqual(result.total, 7, "缓存不可用就当普通模式跑")
        self.assertEqual(result.stats.cached_photos, 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
