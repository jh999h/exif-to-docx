# SPDX-License-Identifier: GPL-3.0-or-later
"""CSV / JSON 报告：方便后续用 Excel、pandas 或其他工具继续分析。

这两种格式不包含图片，因此速度最快，适合先把上千张照片的信息导出来。
CSV 使用 ``utf-8-sig``（带 BOM），双击就能用 Excel 正确打开中文。
"""

from __future__ import annotations

import csv
import json
import time
from datetime import datetime
from pathlib import Path
from typing import Sequence

from exif_core import (
    FIELD_LABELS,
    STAGE_WRITE,
    CancelCallback,
    ProgressCallback,
    ReportCancelled,
    ReportOptions,
    ReportResult,
    cell_value,
    map_link,
    map_provider_label,
    prepare_photos,
)

# CSV/JSON 里用英文键名，方便程序读取；同时把中文列名写进表头。
FIELD_KEYS: dict[str, str] = {
    "name": "file_name",
    "folder": "folder",
    "date": "date_taken",
    "shutter": "shutter_count",
    "make": "make",
    "camera": "camera",
    "lens": "lens",
    "focal": "focal_length",
    "focal35": "focal_length_35mm",
    "aperture": "aperture",
    "exposure": "exposure_time",
    "iso": "iso",
    "dimensions": "dimensions",
    "filesize": "file_size",
    "latitude": "gps_latitude",
    "longitude": "gps_longitude",
    "map": "map_url",
}
EXPORT_FIELDS: tuple[str, ...] = tuple(key for key in FIELD_KEYS if key != "thumbnail")


def create_data_report(
    source: Path,
    output_path: Path,
    options: ReportOptions | None = None,
    *,
    progress: ProgressCallback | None = None,
    should_cancel: CancelCallback | None = None,
    photos: Sequence[Path] | None = None,
) -> ReportResult:
    """按后缀生成 CSV 或 JSON 报告。"""
    options = options or ReportOptions()
    started = time.monotonic()
    # CSV/JSON 里没有图片，明确告诉底层不要生成缩略图（大目录能省下大部分时间）
    prepared = prepare_photos(source, options, photos=photos, progress=progress,
                              should_cancel=should_cancel, need_thumbnails=False)
    try:
        # 用户显式选择的字段优先，但要保证导出的是有意义的列。
        requested = [field for field in options.fields if field in FIELD_KEYS]
        fields = tuple(requested) or EXPORT_FIELDS
        if progress and prepared.photos:
            progress(STAGE_WRITE, len(prepared.photos), len(prepared.photos),
                     prepared.photos[-1], prepared.fields.get(prepared.photos[-1], {}))
        records = []
        for photo in prepared.photos:
            if should_cancel and should_cancel():
                raise ReportCancelled()
            photo_fields = prepared.fields.get(photo, {})
            record = {FIELD_KEYS[field]: cell_value(prepared, photo, field, options.map_provider)
                      for field in fields}
            record["map_url"] = map_link(photo_fields.get("latitude", ""), photo_fields.get("longitude", ""),
                                         options.map_provider)
            record["read_error"] = photo_fields.get("error", "")
            records.append(record)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        if output_path.suffix.lower() == ".json":
            _write_json(output_path, records, fields, prepared)
        else:
            _write_csv(output_path, records, fields, options.map_provider)

        failures = prepared.failed
        elapsed = time.monotonic() - started
        return ReportResult(output_path, len(prepared.photos), len(prepared.photos) - len(failures),
                            failures, elapsed, prepared.stats)
    finally:
        prepared.close()


# Excel 打开 CSV 时会按内容推断类型，下面这些字符开头的字段会被当成公式执行
# （CWE-1236），`=cmd|'/c calc'!A1` 就是典型的 DDE 载荷；加一个前导单引号让它
# 保持文本。`-` 特意不在此列：经纬度本来就可能为负（西经/南纬），一律加引号
# 会误伤正常数据，所以只处理“不像数字”的 `-` 开头值。
FORMULA_PREFIXES = ("=", "+", "@", "\t", "\r")


def _looks_numeric(text: str) -> bool:
    try:
        float(text)
    except (TypeError, ValueError):
        return False
    return True


def csv_safe(value: object) -> object:
    """给会被 Excel 当公式执行的字段加前导单引号（CWE-1236 防护）。"""
    text = "" if value is None else str(value)
    if text[:1] in FORMULA_PREFIXES:
        return "'" + text
    if text[:1] == "-" and not _looks_numeric(text):
        return "'" + text
    return value


def _write_csv(output_path: Path, records: list[dict[str, str]], fields: Sequence[str],
               map_provider: str = "amap") -> None:
    header = [FIELD_LABELS[field] for field in fields]
    extras = ["read_error"]
    extra_header = ["读取错误"]
    if "map" not in fields:
        # 字段里没选“地图”时才额外附上地图链接列；选了的话“地图”列本身就是链接，
        # 再追加一列服务商名字的同内容列就成了重复列（表头“地图”+“高德地图”）。
        extras.insert(0, "map_url")
        extra_header.insert(0, map_provider_label(map_provider))
    header += extra_header
    with output_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        for record in records:
            row = [csv_safe(record.get(FIELD_KEYS[field], "")) for field in fields]
            row += [csv_safe(record.get(key, "")) for key in extras]
            writer.writerow(row)


def _write_json(
    output_path: Path,
    records: list[dict[str, str]],
    fields: Sequence[str],
    prepared,
) -> None:
    payload = {
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "photo_count": len(records),
        "failed_count": len(prepared.failed),
        "fields": [FIELD_KEYS[field] for field in fields],
        "photos": records,
    }
    if prepared.failed:
        payload["failed"] = [{"file": path.name, "path": str(path), "error": reason}
                             for path, reason in prepared.failed]
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
