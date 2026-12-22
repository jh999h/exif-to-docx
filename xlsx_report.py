# SPDX-License-Identifier: GPL-2.0-or-later
"""Excel 报告生成。

与 Word 报告共用 :func:`exif_core.prepare_photos`，因此缩略图同样是
“按原比例缩放 + 唯一文件名 + 临时目录自动清理”。
"""

from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from exif_core import (
    FIELD_WIDTHS,
    STAGE_WRITE,
    CancelCallback,
    PreparedPhotos,
    ProgressCallback,
    ReportCancelled,
    ReportOptions,
    ReportResult,
    cell_value,
    day_count,
    field_label,
    map_link,
    map_provider_label,
    prepare_photos,
    summary_line,
)

# 各列在 Excel 里的字符宽度。
FIELD_EXCEL_WIDTHS: dict[str, float] = {
    "thumbnail": 20, "name": 26, "folder": 30, "date": 20, "shutter": 11,
    "make": 12, "camera": 22, "lens": 28, "focal": 12, "focal35": 12, "aperture": 9,
    "exposure": 11, "iso": 8, "dimensions": 13, "filesize": 11,
    "latitude": 13, "longitude": 13, "map": 11,
}
HEADER_FILL = PatternFill("solid", fgColor="2563EB")
GROUP_FILL = PatternFill("solid", fgColor="E8EEFC")
HEADER_FONT = Font(bold=True, color="FFFFFF")
GROUP_FONT = Font(bold=True, color="1D4ED8")
THIN_BORDER = Border(*[Side(style="thin", color="D1D5DB")] * 4)
IMAGE_BOX = (150, 100)  # 缩略图显示框（像素）


def set_text_cell(cell, text: object) -> None:
    """写入文本，并强制按字符串存储。

    openpyxl 会把以 ``=`` 开头的值当成公式写进 XML（``<f>`` 节点），Excel 打开
    就会执行（CWE-1236）。把类型改回字符串后，写入的是 ``inlineStr``，Excel
    只当普通文本显示（实测 ``quotePrefix`` 挡不住公式，只有改类型才有效）。
    """
    cell.value = text
    if cell.data_type == "f":
        cell.data_type = "s"


def parse_datetime(text: str) -> datetime | None:
    """把 ``2023-05-12 10:23:45`` 解析成 datetime，供 Excel 排序/筛选。"""
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, pattern)
        except (TypeError, ValueError):
            continue
    return None


def scaled_image_size(width: int, height: int, box: tuple[int, int] = IMAGE_BOX) -> tuple[int, int]:
    """在给定显示框内按原比例缩放，避免所有照片被压成 4:3。"""
    if width <= 0 or height <= 0:
        return box
    scale = min(box[0] / width, box[1] / height)
    return max(1, round(width * scale)), max(1, round(height * scale))


def create_xlsx_report(
    source: Path,
    output_path: Path,
    options: ReportOptions | None = None,
    *,
    progress: ProgressCallback | None = None,
    should_cancel: CancelCallback | None = None,
    photos: Sequence[Path] | None = None,
) -> ReportResult:
    """生成一份 Excel 报告：一行一张照片，另加一张“汇总”工作表。"""
    options = options or ReportOptions()
    started = time.monotonic()
    prepared = prepare_photos(source, options, photos=photos, progress=progress, should_cancel=should_cancel)
    try:
        fields = options.effective_fields()
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "照片信息"

        sheet["A1"] = "照片信息报告"
        sheet["A1"].font = Font(size=16, bold=True)
        sheet["A2"] = "报告生成时间"
        sheet["B2"] = datetime.now().astimezone().isoformat(timespec="seconds")
        sheet["A3"] = "照片数量"
        sheet["B3"] = len(prepared.photos)
        summary = summary_line(prepared)
        if summary:
            sheet["A4"] = summary

        header_row = 6
        for column, field in enumerate(fields, 1):
            cell = sheet.cell(header_row, column, field_label(field))
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = THIN_BORDER

        if progress:
            progress(STAGE_WRITE, len(prepared.photos), len(prepared.photos),
                     prepared.photos[-1], prepared.fields.get(prepared.photos[-1], {}))

        row = header_row + 1
        previous_day = ""
        for photo in prepared.photos:
            if should_cancel and should_cancel():
                raise ReportCancelled()
            photo_fields = prepared.fields.get(photo, {})
            day = (photo_fields.get("date") or "")[:10]
            if options.group_by_date and day and day != previous_day:
                sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(fields))
                group_cell = sheet.cell(row, 1, f"{day}（{day_count(prepared, day)} 张）")
                group_cell.fill = GROUP_FILL
                group_cell.font = GROUP_FONT
                group_cell.alignment = Alignment(vertical="center")
                row += 1
                previous_day = day

            image_height = 0
            for column, field in enumerate(fields, 1):
                cell = sheet.cell(row, column)
                if field == "thumbnail":
                    thumbnail = prepared.thumbnails.get(photo)
                    if thumbnail:
                        image = ExcelImage(thumbnail)
                        size = scaled_image_size(image.width, image.height)
                        image.width, image.height = size
                        sheet.add_image(image, f"{get_column_letter(column)}{row}")
                        image_height = size[1]
                    else:
                        cell.value = "无预览"
                elif field == "map":
                    link = map_link(photo_fields.get("latitude", ""), photo_fields.get("longitude", ""),
                                    options.map_provider)
                    if link:
                        cell.value = map_provider_label(options.map_provider)
                        cell.hyperlink = link
                        cell.font = Font(color="2563EB", underline="single")
                    else:
                        cell.value = ""
                elif field == "date":
                    text = cell_value(prepared, photo, field, options.map_provider)
                    moment = parse_datetime(text)
                    if moment:
                        cell.value = moment
                        cell.number_format = ("yyyy-mm-dd hh:mm:ss" if moment.hour or moment.minute
                                              else "yyyy-mm-dd")
                    else:
                        set_text_cell(cell, text)
                else:
                    set_text_cell(cell, cell_value(prepared, photo, field, options.map_provider))
                cell.alignment = Alignment(vertical="center", wrap_text=field in {"name", "folder", "lens", "camera"})
                cell.border = THIN_BORDER
            sheet.row_dimensions[row].height = max(24, image_height * 0.78 + 6)
            row += 1

        for column, field in enumerate(fields, 1):
            sheet.column_dimensions[get_column_letter(column)].width = FIELD_EXCEL_WIDTHS.get(
                field, FIELD_WIDTHS.get(field, 1.2) * 12
            )
        sheet.freeze_panes = f"A{header_row + 1}"
        sheet.auto_filter.ref = f"A{header_row}:{get_column_letter(len(fields))}{max(header_row, row - 1)}"

        _write_summary_sheet(workbook, prepared)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(output_path)

        failures = prepared.failed
        elapsed = time.monotonic() - started
        return ReportResult(output_path, len(prepared.photos), len(prepared.photos) - len(failures),
                            failures, elapsed, prepared.stats)
    finally:
        prepared.close()


def _write_summary_sheet(workbook: Workbook, prepared: PreparedPhotos) -> None:
    """汇总：相机 / 镜头 / 日期三个维度的张数统计。"""
    sheet = workbook.create_sheet("汇总")
    sheet["A1"] = "汇总统计"
    sheet["A1"].font = Font(size=14, bold=True)
    row = 3
    for title, key in (("按厂商", "make"), ("按相机", "camera"), ("按镜头", "lens")):
        counters: dict[str, int] = {}
        for photo in prepared.photos:
            value = prepared.fields.get(photo, {}).get(key) or "未记录"
            counters[value] = counters.get(value, 0) + 1
        sheet.cell(row, 1, title).font = Font(bold=True)
        sheet.cell(row, 2, "张数").font = Font(bold=True)
        row += 1
        for name, count in sorted(counters.items(), key=lambda item: (-item[1], item[0])):
            set_text_cell(sheet.cell(row, 1), name)
            sheet.cell(row, 2, count)
            row += 1
        row += 1

    counters = {}
    for photo in prepared.photos:
        day = (prepared.fields.get(photo, {}).get("date") or "未记录")[:10] or "未记录"
        counters[day] = counters.get(day, 0) + 1
    sheet.cell(row, 1, "按日期").font = Font(bold=True)
    sheet.cell(row, 2, "张数").font = Font(bold=True)
    row += 1
    for day, count in sorted(counters.items()):
        sheet.cell(row, 1, day)
        sheet.cell(row, 2, count)
        row += 1

    failures = prepared.failed
    if failures:
        row += 1
        sheet.cell(row, 1, f"读取失败 {len(failures)} 张").font = Font(bold=True, color="B91C1C")
        for path, reason in failures:
            row += 1
            set_text_cell(sheet.cell(row, 1), path.name)
            set_text_cell(sheet.cell(row, 2), reason)

    sheet.column_dimensions["A"].width = 40
    sheet.column_dimensions["B"].width = 12
