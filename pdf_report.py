# SPDX-License-Identifier: GPL-2.0-or-later
"""PDF 报告：把照片信息排成一张可分页的表格。

为什么加 PDF：手机、平板、别人的电脑都能直接打开，不依赖 Office。

排版要点：

* 用 reportlab 的 ``SimpleDocTemplate`` 流式排版，自动分页；
* 表头 ``repeatRows=1``，每页都会重复；
* **中文字体多级回退**：系统字体（微软雅黑 → 黑体 → 等线 → 宋体）→ reportlab
  自带的 CID 字体 ``STSong-Light``，保证任何环境都能出中文；
* 列宽按 ``exif_core.FIELD_WIDTHS`` 的比例分配，和 Word/Excel 用同一套权重；
* 字段多时自动缩小字号，避免挤爆页面。

与 docx 报告的差异：PDF 是固定版式，单元格里的长文本按列宽截断（保持行高整齐），
而不是像 Word 表格那样自动换行撑高整行。
"""

from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path
from typing import Sequence
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from exif_core import (
    FIELD_WIDTHS,
    STAGE_WRITE,
    CancelCallback,
    ProgressCallback,
    ReportCancelled,
    ReportOptions,
    ReportResult,
    cell_value,
    field_label,
    image_aspect_ratio,
    prepare_photos,
    summary_line,
)

PAGE_MARGIN = 12 * mm
HEADER_BG = colors.HexColor("#2563EB")
GRID_COLOR = colors.HexColor("#D1D5DB")
DIM_COLOR = colors.HexColor("#94A3B8")
META_COLOR = colors.HexColor("#4B5563")

MAX_TEXT_CHARS = 42          # 单元格最大字符数，超出截断以保持行高一致
THUMBNAIL_MAX_HEIGHT = 54.0  # 缩略图最大高度（pt）

# 中文字体候选：优先好看的系统字体，最后回退 reportlab 自带的 CID 字体。
_FONT_CANDIDATES: tuple[tuple[str, str, int | None], ...] = (
    ("MSYaHei", r"C:\Windows\Fonts\msyh.ttc", 0),
    ("SimHei", r"C:\Windows\Fonts\simhei.ttf", None),
    ("DengXian", r"C:\Windows\Fonts\Deng.ttf", None),
    ("SimSun", r"C:\Windows\Fonts\simsun.ttc", 0),
)
_BUILTIN_CJK = "STSong-Light"
_font_name: str | None = None


def ensure_cjk_font() -> str:
    """注册一个能显示中文的字体并返回字体名（结果会缓存）。"""
    global _font_name
    if _font_name:
        return _font_name
    for name, path, index in _FONT_CANDIDATES:
        if not Path(path).is_file():
            continue
        try:
            font = TTFont(name, path) if index is None else TTFont(name, path, subfontIndex=index)
            pdfmetrics.registerFont(font)
            _font_name = name
            return name
        except Exception:  # noqa: BLE001 - 字体损坏/格式不支持时换下一个候选
            continue
    pdfmetrics.registerFont(UnicodeCIDFont(_BUILTIN_CJK))
    _font_name = _BUILTIN_CJK
    return _font_name


def _font_size_for(column_count: int) -> float:
    """字段越多字号越小，否则一页塞不下。"""
    if column_count <= 10:
        return 8.5
    if column_count <= 14:
        return 7.0
    return 5.8


def _clip(text: str, limit: int = MAX_TEXT_CHARS) -> str:
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _paragraph(text: str, style: ParagraphStyle) -> Paragraph:
    # 必须转义：reportlab 的 Paragraph 按迷你 XML 解析，& < > 会直接报错。
    return Paragraph(escape(text), style)


def _thumbnail_flowable(prepared, photo: Path, column_width: float, style: ParagraphStyle):
    """缩略图单元格；没有缩略图时退化成浅灰占位文字。"""
    thumbnail = prepared.thumbnails.get(photo)
    if not thumbnail:
        return _paragraph("无预览", style)
    box = max(18.0, column_width - 6)
    aspect = image_aspect_ratio(thumbnail) or 4 / 3
    height = box / aspect if aspect else box * 0.75
    if height > THUMBNAIL_MAX_HEIGHT:
        height = THUMBNAIL_MAX_HEIGHT
        box = height * aspect
    try:
        return Image(thumbnail, width=box, height=height)
    except Exception:  # noqa: BLE001 - 图片坏了就降级，不中断整份报告
        return _paragraph("无预览", style)


def _page_decorator(font: str):
    """页脚页码。"""

    def draw(canvas, doc) -> None:  # noqa: ANN001 - reportlab 回调签名固定
        canvas.saveState()
        canvas.setFont(font, 7)
        canvas.setFillColor(DIM_COLOR)
        canvas.drawRightString(landscape(A4)[0] - PAGE_MARGIN, 6 * mm, f"第 {doc.page} 页")
        canvas.restoreState()

    return draw


def create_pdf_report(
    source: Path,
    output_path: Path,
    options: ReportOptions | None = None,
    *,
    progress: ProgressCallback | None = None,
    should_cancel: CancelCallback | None = None,
    photos: Sequence[Path] | None = None,
) -> ReportResult:
    """生成 PDF 报告：所有照片共用一张表，一行一张照片。"""
    options = options or ReportOptions()
    started = time.monotonic()
    prepared = prepare_photos(source, options, photos=photos, progress=progress,
                              should_cancel=should_cancel)
    try:
        fields = options.effective_fields()
        font = ensure_cjk_font()
        size = _font_size_for(len(fields))
        cell_style = ParagraphStyle("cell", fontName=font, fontSize=size, leading=size * 1.25)
        head_style = ParagraphStyle("head", fontName=font, fontSize=size, leading=size * 1.25,
                                    textColor=colors.white)
        title_style = ParagraphStyle("title", fontName=font, fontSize=16, leading=20)
        meta_style = ParagraphStyle("meta", fontName=font, fontSize=9, leading=12,
                                    textColor=META_COLOR)

        if progress and prepared.photos:
            last = prepared.photos[-1]
            progress(STAGE_WRITE, len(prepared.photos), len(prepared.photos), last,
                     prepared.fields.get(last, {}))

        usable = landscape(A4)[0] - 2 * PAGE_MARGIN
        weights = [FIELD_WIDTHS.get(field, 1.0) for field in fields]
        total_weight = sum(weights) or 1.0
        column_widths = [usable * weight / total_weight for weight in weights]

        story: list = [
            _paragraph("照片信息报告", title_style),
            _paragraph(f"生成时间：{datetime.now().astimezone().isoformat(timespec='seconds')}",
                       meta_style),
            _paragraph(f"照片数量：{len(prepared.photos)}", meta_style),
        ]
        summary = summary_line(prepared)
        if summary:
            story.append(_paragraph(summary, meta_style))
        story.append(Spacer(1, 4 * mm))

        rows: list[list] = [[_paragraph(field_label(field), head_style) for field in fields]]
        thumbnail_index = fields.index("thumbnail") if "thumbnail" in fields else None
        for photo in prepared.photos:
            if should_cancel and should_cancel():
                raise ReportCancelled()
            cells: list = []
            for index, field in enumerate(fields):
                if field == "thumbnail":
                    cells.append(_thumbnail_flowable(prepared, photo, column_widths[index],
                                                     cell_style))
                else:
                    cells.append(_paragraph(
                        _clip(cell_value(prepared, photo, field, options.map_provider)),
                        cell_style))
            rows.append(cells)
        if thumbnail_index is None:
            pass  # 没有缩略图列时不做任何事

        table = Table(rows, colWidths=column_widths, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
            ("GRID", (0, 0), (-1, -1), 0.25, GRID_COLOR),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(table)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        document = SimpleDocTemplate(
            str(output_path),
            pagesize=landscape(A4),
            leftMargin=PAGE_MARGIN, rightMargin=PAGE_MARGIN,
            topMargin=PAGE_MARGIN, bottomMargin=PAGE_MARGIN,
            title="照片信息报告", author="EXIF 照片信息整理器",
        )
        footer = _page_decorator(font)
        document.build(story, onFirstPage=footer, onLaterPages=footer)

        failures = prepared.failed
        elapsed = time.monotonic() - started
        return ReportResult(output_path, len(prepared.photos),
                            len(prepared.photos) - len(failures), failures,
                            elapsed, prepared.stats)
    finally:
        prepared.close()
