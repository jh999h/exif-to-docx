# SPDX-License-Identifier: GPL-3.0-or-later
"""统一入口：带参数时跑命令行，不带参数时打开图形界面。

Copyright (C) 2026 exif to docx contributors
本程序是自由软件，按 GNU General Public License 第 3 版（或更高版本）发布，
详见项目根目录的 LICENSE 文件。

命令行示例::

    python exif_to_docx.py "C:\\照片" -o 报告.xlsx
    python exif_to_docx.py "C:\\照片" -o 照片信息.csv --fields 文件名,拍摄日期,ISO
    python exif_to_docx.py --selftest          # 自检（打包后也可以用来排查）
"""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from exif_core import (
    DEFAULT_FIELDS,
    FIELD_LABELS,
    ReportCancelled,
    ReportOptions,
    build_report,
    field_label,
    resolve_fields,
)
from geo import DEFAULT_MAP_PROVIDER, MAP_PROVIDERS
from process_utils import (
    APP_NAME,
    APP_VERSION,
    environment_line,
    find_exiftool,
    find_ffmpeg,
    safe_print,
    show_message_box,
    write_crash_log,
)
from perf_stats import format_stats
from run_log import get_logger, redact, setup_logging

EXIT_OK = 0
EXIT_ERROR = 1
EXIT_CANCELLED = 2
OUTPUT_SUFFIXES = (".docx", ".xlsx", ".pdf", ".csv", ".json")


class ConsoleArgumentParser(argparse.ArgumentParser):
    """打包成窗口程序、从资源管理器启动时没有控制台（``sys.stdout`` 是 None）。

    argparse 默认会把帮助/版本信息写进 ``sys.stdout``，这时会抛 AttributeError，
    再被崩溃兜底弹出一个对话框 —— 自动化脚本调用 ``--help``/``--version`` 就会挂住。
    这里改成走安全输出：没有控制台就安静地跳过。
    """

    def _print_message(self, message: str, file=None) -> None:  # type: ignore[override]
        if message:
            safe_print(message, file=file or sys.stdout)


def build_parser() -> argparse.ArgumentParser:
    parser = ConsoleArgumentParser(
        prog="exif_to_docx",
        description="读取照片 EXIF 信息并生成 DOCX / XLSX / PDF / CSV / JSON 报告。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "可用字段：" + "、".join(f"{key}({label})" for key, label in FIELD_LABELS.items()) + "\n"
            "不带任何参数运行会打开图形界面。"
        ),
    )
    parser.add_argument("input", nargs="?", type=Path, help="照片文件或照片目录（省略则打开图形界面）")
    parser.add_argument("-o", "--output", type=Path,
                        default=Path("output") / "exif_report.docx",
                        help="输出路径，后缀决定格式：.docx/.xlsx/.pdf/.csv/.json")
    parser.add_argument("-f", "--format", choices=tuple(suffix.lstrip(".") for suffix in OUTPUT_SUFFIXES),
                        help="输出格式，省略时按 --output 的后缀判断")
    parser.add_argument("--fields", default=None,
                        help="要导出的列，逗号分隔，例如 文件名,拍摄日期,ISO；默认(default)或 all 也行")
    parser.add_argument("--no-thumbnail", action="store_true", help="不生成缩略图（速度快很多）")
    parser.add_argument("--thumbnail-size", default="640x480",
                        help="缩略图最大尺寸，默认 640x480")
    parser.add_argument("--quality", type=int, default=82, help="缩略图 JPEG 质量，默认 82")
    parser.add_argument("--no-recursive", action="store_true", help="只处理当前文件夹，不进入子文件夹")
    parser.add_argument("--sort", default="name", choices=("name", "date", "camera", "none"),
                        help="排序方式：文件名 / 拍摄时间 / 相机（默认文件名）")
    parser.add_argument("--group-by-date", action="store_true", help="在报告里按日期插入分组标题")
    parser.add_argument("--incremental", action="store_true",
                        help="增量：跳过大小/修改时间都没变的照片（复用上次的结果，报告仍含全部照片）")
    parser.add_argument("--map", default=DEFAULT_MAP_PROVIDER, choices=tuple(MAP_PROVIDERS),
                        help="“地图”列用哪家地图：amap=高德（默认，国内直连）、baidu=百度、osm=OpenStreetMap")
    parser.add_argument("--portrait", action="store_true", help="Word 报告使用纵向页面（默认横向）")
    parser.add_argument("--workers", type=int, default=0, help="缩略图并行线程数，0 表示自动")
    parser.add_argument("--quiet", action="store_true", help="不输出进度")
    parser.add_argument("--version", action="version", version=f"%(prog)s {APP_VERSION}")
    parser.add_argument("--selftest", action="store_true", help="生成示例照片并自检全部输出格式")
    return parser


def parse_thumbnail_size(text: str) -> tuple[int, int]:
    try:
        width, height = (int(part) for part in text.lower().replace("×", "x").split("x"))
    except (ValueError, AttributeError):
        raise SystemExit(f"缩略图尺寸格式应为 640x480，收到：{text}")
    return max(64, width), max(64, height)


def make_options(args: argparse.Namespace) -> ReportOptions:
    return ReportOptions(
        fields=resolve_fields(args.fields) if args.fields else DEFAULT_FIELDS,
        thumbnails=not args.no_thumbnail,
        thumbnail_box=parse_thumbnail_size(args.thumbnail_size),
        thumbnail_quality=max(10, min(100, args.quality)),
        orientation="portrait" if args.portrait else "landscape",
        sort_by=args.sort,
        recursive=not args.no_recursive,
        group_by_date=args.group_by_date,
        incremental=args.incremental,
        workers=max(0, args.workers),
        map_provider=args.map,
    )


def console_progress(stage: str, current: int, total: int, photo: Path, fields: dict) -> None:
    """命令行进度：大约每 5% 打一行，避免几千行刷屏。"""
    step = max(1, total // 20)
    if current == total or current % step == 0:
        percent = current / total * 100 if total else 100
        safe_print(f"[{percent:5.1f}%] {stage} {current}/{total} {photo.name}", flush=True)


def main(argv: list[str] | None = None) -> int:
    """带崩溃兜底：任何未预期的异常都会写入日志，不会“闪退无提示”。"""
    try:
        return run(argv)
    except SystemExit:
        raise
    except BaseException:  # noqa: BLE001 - 最终兜底
        try:
            get_logger("crash").exception("未处理的异常")
        except Exception:  # noqa: BLE001
            pass
        target = write_crash_log(context=f"参数：{argv if argv is not None else sys.argv[1:]}")
        message = "程序遇到未处理的错误。"
        if target:
            message += f"\n错误日志：{target}"
        if getattr(sys, "stdout", None) is None:
            show_message_box("出错了", message)
        return EXIT_ERROR


def run(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv:
        from exif_to_docx_gui import main as gui_main
        return gui_main()

    args = build_parser().parse_args(argv)
    if args.selftest:
        return run_selftest()
    if args.input is None:
        # 只给了选项、没给照片路径：别把 None 一路传到 find_photos 里炸出 TypeError
        safe_print("缺少输入路径：请指定照片文件或照片文件夹（不带任何参数运行会打开图形界面）。",
                   file=sys.stderr)
        return EXIT_ERROR

    # 运行日志：latest.log（本次）/ debug.log（含 DEBUG）/ 按日期归档
    setup_logging(console=not args.quiet)
    logger = get_logger("cli")
    logger.info("=" * 62)
    logger.info("%s %s 启动（命令行）", APP_NAME, APP_VERSION)
    logger.info("环境：%s", environment_line())
    logger.info("参数：%s", redact(str(argv)))
    logger.info("输入：%s", args.input)
    logger.debug("quiet=%s format=%s", args.quiet, args.format)
    for name, finder in (("ExifTool", find_exiftool), ("FFmpeg", find_ffmpeg)):
        logger.info("%s：%s", name, finder() or "未找到")

    output = args.output
    if args.format and output.suffix.lower() != f".{args.format}":
        output = output.with_suffix(f".{args.format}")
    if output.suffix.lower() not in OUTPUT_SUFFIXES:
        safe_print("生成报告失败：输出文件必须是 " + "、".join(OUTPUT_SUFFIXES), file=sys.stderr)
        return EXIT_ERROR

    options = make_options(args)
    try:
        result = build_report(
            args.input,
            output,
            options,
            progress=None if args.quiet else console_progress,
        )
    except ReportCancelled:
        logger.info("用户取消")
        safe_print("已取消。", file=sys.stderr)
        return EXIT_CANCELLED
    except KeyboardInterrupt:
        logger.info("键盘中断")
        safe_print("已取消。", file=sys.stderr)
        return EXIT_CANCELLED
    except Exception as error:  # noqa: BLE001 - 命令行需要给出可读的错误信息
        logger.exception("生成报告失败：%s", error)
        safe_print(f"生成报告失败：{error}", file=sys.stderr)
        return EXIT_ERROR

    logger.info("报告已生成：%s", result.output_path.resolve())
    logger.info("共 %d 张，成功 %d 张，用时 %.1f 秒", result.total, result.succeeded,
                result.elapsed)
    if result.stats is not None:
        # 分段耗时 / 峰值内存 / 来源盘类型：老机器上排查"慢在哪一段"全靠这几行。
        for line in format_stats(result.stats):
            logger.info("%s", line)
    safe_print(f"报告已生成：{result.output_path.resolve()}")
    safe_print(f"共 {result.total} 张，成功 {result.succeeded} 张，用时 {result.elapsed:.1f} 秒。")
    if result.failed:
        logger.warning("有 %d 张读取失败", result.failure_count)
        safe_print(f"有 {result.failure_count} 张读取失败：", file=sys.stderr)
        for path, reason in result.failed:
            logger.warning("读取失败：%s：%s", path.name, reason or "未知原因")
            safe_print(f"  - {path.name}：{reason or '未知原因'}", file=sys.stderr)
        return EXIT_ERROR
    return EXIT_OK


def run_selftest() -> int:
    """生成一批示例照片并跑通所有输出格式，用于自检打包结果。"""
    import shutil
    import zipfile

    from PIL import Image

    from process_utils import create_temp_dir, log_directory

    lines: list[str] = []

    def report(text: str = "") -> None:
        lines.append(text)
        safe_print(text)

    report(f"{APP_NAME} {APP_VERSION} 自检")
    report(f"ExifTool：{find_exiftool() or '未找到（不安装也能用，只是 MakerNote/RAW 预览会少一些）'}")
    report(f"FFmpeg ：{find_ffmpeg() or '未找到（缩略图会退回 Pillow）'}")

    failures: list[str] = []
    root = create_temp_dir("exif_selftest_")
    try:
        photos = root / "photos"
        photos.mkdir()
        for index, (size, orientation) in enumerate((((1600, 1200), 1), ((1200, 1600), 6), ((2000, 1000), 1))):
            image = Image.new("RGB", size, (30 + index * 40, 90, 160))
            exif = Image.Exif()
            exif[36867] = f"2023:05:1{index + 1} 10:23:45"
            exif[271] = "NIKON CORPORATION"
            exif[272] = "NIKON Z 6"
            exif[42036] = "NIKKOR Z 24-70mm f/2.8 S"
            exif[37386] = (24, 1)
            exif[34855] = 400
            exif[274] = orientation
            image.save(photos / f"照片_{index:02d}.jpg", exif=exif, quality=88)
        (photos / "坏文件.jpg").write_bytes(b"not an image at all")

        for suffix in OUTPUT_SUFFIXES:
            target = root / f"selftest{suffix}"
            try:
                result = build_report(photos, target, ReportOptions())
            except Exception as error:  # noqa: BLE001
                failures.append(f"{suffix}: 生成失败 {type(error).__name__}: {error}")
                continue
            if not target.exists() or target.stat().st_size == 0:
                failures.append(f"{suffix}: 没有生成文件")
                continue
            detail = f"{target.stat().st_size / 1024:.0f} KB"
            if suffix == ".docx":
                with zipfile.ZipFile(target) as archive:
                    images = len([name for name in archive.namelist() if name.startswith("word/media")])
                detail += f"，嵌入图片 {images} 张"
            report(f"  {suffix:6} OK  {detail}，读取成功 {result.succeeded}/{result.total}")
            if result.succeeded < result.total - 1:
                failures.append(f"{suffix}: 坏文件影响了其他照片（成功 {result.succeeded}/{result.total}）")
    finally:
        shutil.rmtree(root, ignore_errors=True)

    if failures:
        report("自检未通过：")
        for item in failures:
            report("  - " + item)
        exit_code = EXIT_ERROR
    else:
        report("自检通过。")
        exit_code = EXIT_OK

    # 打包成窗口程序时没有控制台，把结果写进日志；默认再弹窗提示，
    # 构建脚本可以用 EXIF_SELFTEST_SILENT=1 关掉弹窗，直接读日志。
    if getattr(sys, "stdout", None) is None:
        text = "\n".join(lines)
        log_file = log_directory() / "selftest_log.txt"
        try:
            log_file.write_text(text, encoding="utf-8")
        except OSError:
            log_file = None
        if not os.environ.get("EXIF_SELFTEST_SILENT"):
            show_message_box("自检结果", text + (f"\n\n日志文件：{log_file}" if log_file else ""))
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
