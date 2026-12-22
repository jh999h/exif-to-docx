# SPDX-License-Identifier: GPL-2.0-or-later
"""后台生成报告的工作线程。

从 ``exif_to_docx_gui`` 拆出来的。界面跟它打交道只有四件事：
``progress`` / ``finished`` / ``failed`` / ``cancelled`` 四个信号，外加一个 ``cancel()``。
"""

from __future__ import annotations

import threading
import time
from pathlib import Path

from PyQt6.QtCore import QObject, pyqtSignal, pyqtSlot

from exif_core import ReportCancelled, ReportOptions, build_report


class Worker(QObject):
    """在后台线程里读取照片并生成报告。"""

    progress = pyqtSignal(str, int, int, str)
    finished = pyqtSignal(object)
    failed = pyqtSignal(str)
    cancelled = pyqtSignal()

    def __init__(self, source: Path, output: Path, options: ReportOptions):
        super().__init__()
        self.source = source
        self.output = output
        self.options = options
        self.cancel_event = threading.Event()
        self._last_emit = 0.0

    def cancel(self) -> None:
        self.cancel_event.set()

    @pyqtSlot()
    def run(self) -> None:
        try:
            result = build_report(
                self.source,
                self.output,
                self.options,
                progress=self._report,
                should_cancel=self.cancel_event.is_set,
            )
            self.finished.emit(result)
        except ReportCancelled:
            self.cancelled.emit()
        except Exception as error:  # noqa: BLE001 - 界面需要把任何失败都显示出来
            self.failed.emit(f"{type(error).__name__}: {error}")

    def _report(self, stage: str, current: int, total: int, photo: Path, fields: dict) -> None:
        # 信号太密会拖慢界面，这里限制在每秒约 30 次；进度条不会被拖后。
        now = time.monotonic()
        if current != total and now - self._last_emit < 0.03:
            return
        self._last_emit = now
        message = (
            f"{photo.name}: {fields.get('date') or '未找到'} / "
            f"{fields.get('camera') or '未找到'} / {fields.get('lens') or '未找到'} / "
            f"焦距: {fields.get('focal') or '未找到'} / "
            f"GPS: {fields.get('latitude') or '空'}, {fields.get('longitude') or '空'}"
        )
        self.progress.emit(stage, current, total, message)
