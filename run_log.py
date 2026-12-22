# SPDX-License-Identifier: GPL-2.0-or-later
"""运行日志：latest.log / debug.log / 按日期归档。

仿 Minecraft 的日志约定，几个文件各有分工：

* ``logs/latest.log`` —— **本次运行**（INFO 及以上），每次启动重写。
  出问题时看它最省事：永远只有当前这一次，不会被历史记录淹没。
* ``logs/debug.log`` —— **本次运行的完整细节**（含 DEBUG），每次启动重写；
  重写前会把上一份挪成 ``debug.1.log``（依次保留最近 ``DEBUG_BACKUPS`` 份）。
* ``logs/2026-10-08.log`` —— **按日期归档**（INFO 及以上，追加）。
  用于回溯"上周三那次到底怎么了"。
* ``crash-reports/crash-2026-10-08_22.30.00.txt`` —— 崩溃报告**每次一个文件**
  （见 ``process_utils.write_crash_log``）。

设计原则：

* **日志失败绝不影响主流程** —— 所有写文件都包在 try/except 里。
  用户是为了生成报告来的，不能因为日志目录写不进去就整个崩掉。
* **幂等** —— 重复调用 ``setup_logging()`` 不会叠加 handler（否则一条消息会写三遍）。
* **UTF-8** —— 路径和相机型号里有中文是常态。
* **不让日志无限增长** —— 日期归档保留 ``KEEP_DAYS`` 天，debug 备份保留固定份数。
* **不记凭证** —— 写日志前过一遍 :func:`redact`，免得密钥随日志被发出去。
"""

from __future__ import annotations

import logging
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path

LOGGER_NAME = "exif_to_docx"
KEEP_DAYS = 14
DEBUG_BACKUPS = 5
_FILE_FORMAT = "%(asctime)s [%(levelname)-5s] %(message)s"
_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"
_DATED_GLOB = "????-??-??.log"

# 命令行里的凭证。要容忍几种真实写法：
#     --api-key sk-xxx            （空格分隔）
#     --api-key=sk-xxx  --token:sk-xxx
#     ['--api-key', 'sk-xxx']     （Python list 的 repr —— 我们记的就是 str(argv)）
#     https://host/path?key=sk-xxx（URL query）
# 用几条窄模式而不是一条宽松规则：宽松规则会把普通路径也当成"值"遮掉
# （``-o report.docx`` 里的 report.docx 看着就很像值）。
_VALUE = r"([^'\"\s,\]]+)"
_KEY = (r"(?:api[-_]?key|apikey|token|secret|password|passwd|pwd|credential|"
        r"access[-_]?key|auth[-_]?key)")
_SECRET_PATTERNS = (
    # --key=值 / --key:值 / --key, '值'
    re.compile(rf"(?i)((?:--?)?[\w-]*{_KEY}[\w-]*['\"]?\s*[,:=]\s*['\"]?){_VALUE}"),
    # --key 值 / --key '值'
    re.compile(rf"(?i)((?:--?)?[\w-]*{_KEY}[\w-]*['\"]?\s+['\"]?){_VALUE}"),
    # URL query：?key=值 / &token=值（这里的 key 往往是裸词，不带前缀）
    re.compile(r"(?i)([?&](?:[\w-]*(?:api[-_]?key|apikey|token|secret|password|"
               r"access[-_]?key)|key)=)([^&\s]+)"),
)
_MASK = "********"


def redact(text: str) -> str:
    """把文本里像凭证的部分遮掉。

    只遮"键名里带 key/token/secret/password…"的那些值；普通路径、用户名、
    相机型号一律原样保留 —— 和 Minecraft 的处理一致（它把 ``--accessToken``
    打成 ``????????``，但 ``--username`` 照常显示）。
    """
    if not text:
        return text
    result = text
    for pattern in _SECRET_PATTERNS:
        result = pattern.sub(lambda match: match.group(1) + _MASK, result)
    return result


@dataclass(slots=True)
class LogPaths:
    """三个日志文件的位置。"""

    directory: Path
    latest: Path
    debug: Path
    dated: Path

    def as_dict(self) -> dict[str, Path]:
        return {"directory": self.directory, "latest": self.latest,
                "debug": self.debug, "dated": self.dated}


_paths: LogPaths | None = None


def get_logger(name: str | None = None) -> logging.Logger:
    """拿一个挂在应用根 logger 下的子 logger。"""
    return logging.getLogger(LOGGER_NAME if not name else f"{LOGGER_NAME}.{name}")


def log_paths() -> LogPaths | None:
    """已经初始化过就返回三个路径，否则 None。"""
    return _paths


def setup_logging(*, level: int = logging.INFO, console: bool = False,
                  directory: Path | None = None) -> LogPaths | None:
    """初始化日志系统；返回三个文件的位置，失败时返回 None。

    ``console=True`` 时同时输出到 stderr（命令行模式用）。
    ``level`` 只影响"控制台和 latest"的过滤门槛，debug.log 永远是 DEBUG。
    """
    global _paths

    logger = logging.getLogger(LOGGER_NAME)
    logger.setLevel(logging.DEBUG)
    logger.propagate = False
    # 幂等：先摘掉上次装的 handler
    for handler in list(logger.handlers):
        logger.removeHandler(handler)
        try:
            handler.close()
        except Exception:  # noqa: BLE001
            pass

    formatter = logging.Formatter(_FILE_FORMAT, datefmt=_DATE_FORMAT)

    try:
        base = directory or _base_directory()
        logs = base / "logs"
        logs.mkdir(parents=True, exist_ok=True)
        dated = logs / f"{time.strftime('%Y-%m-%d')}.log"

        # latest：本次运行，INFO 起
        latest_handler = logging.FileHandler(logs / "latest.log", mode="w", encoding="utf-8")
        latest_handler.setLevel(level)
        latest_handler.setFormatter(formatter)
        logger.addHandler(latest_handler)

        # debug：本次运行，全都要。写之前先把上一份挪成备份，保留最近几份
        _rotate_debug_log(logs)
        debug_handler = logging.FileHandler(logs / "debug.log", mode="w", encoding="utf-8")
        debug_handler.setLevel(logging.DEBUG)
        debug_handler.setFormatter(formatter)
        logger.addHandler(debug_handler)

        # 日期归档：追加
        dated_handler = logging.FileHandler(dated, mode="a", encoding="utf-8")
        dated_handler.setLevel(level)
        dated_handler.setFormatter(formatter)
        logger.addHandler(dated_handler)

        if console and getattr(sys, "stderr", None) is not None:
            stream = logging.StreamHandler(sys.stderr)
            stream.setLevel(level)
            stream.setFormatter(formatter)
            logger.addHandler(stream)

        _paths = LogPaths(directory=logs, latest=logs / "latest.log",
                          debug=logs / "debug.log", dated=dated)
        _prune_old_logs(logs)
        return _paths
    except Exception:  # noqa: BLE001 - 日志起不来也必须能继续跑
        _paths = None
        return None


def _base_directory() -> Path:
    from process_utils import log_directory

    return log_directory()


def _rotate_debug_log(logs: Path) -> None:
    """把上一份 debug.log 挪成 debug.1.log，旧的依次后移，超出份数的删掉。

    为什么要留备份：用户报障的典型场景是"上次那样操作就出错了，这次重现不出来"，
    这时候**上一次**的调试日志就是唯一线索。Minecraft 也是这么做的
    （``debug-1.log.gz`` 到 ``debug-5.log.gz``）。
    """
    try:
        oldest = logs / f"debug.{DEBUG_BACKUPS}.log"
        if oldest.is_file():
            oldest.unlink()
        for index in range(DEBUG_BACKUPS - 1, 0, -1):
            source = logs / f"debug.{index}.log"
            if source.is_file():
                source.replace(logs / f"debug.{index + 1}.log")
        current = logs / "debug.log"
        if current.is_file():
            current.replace(logs / "debug.1.log")
    except OSError:
        pass


def _prune_old_logs(logs: Path) -> None:
    """删掉超过 KEEP_DAYS 天的日期归档。"""
    try:
        cutoff = time.time() - KEEP_DAYS * 86400
        for path in logs.glob(_DATED_GLOB):
            try:
                if path.stat().st_mtime < cutoff:
                    path.unlink()
            except OSError:
                continue
    except Exception:  # noqa: BLE001
        pass


def tail_latest(lines: int = 120) -> str:
    """读回 latest.log 的末尾若干行（给界面/诊断用）。"""
    paths = _paths
    if paths is None or not paths.latest.is_file():
        return ""
    try:
        content = paths.latest.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        return ""
    return "\n".join(content[-lines:])
