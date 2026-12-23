# SPDX-License-Identifier: GPL-3.0-or-later
"""独立预览相机拨盘组件（不启动主程序）。

用法：``python tools/preview_dial.py``

窗口里只有拨盘本身和它右侧的格式名 + 说明小字，顶部可以切浅色 / 深色主题、
调整拨盘尺寸、开关咔哒声，用来单独检查这个组件的样子和手感。
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from PyQt6.QtCore import Qt  # noqa: E402
from PyQt6.QtWidgets import (QApplication, QCheckBox, QComboBox, QHBoxLayout, QLabel,  # noqa: E402
                             QVBoxLayout, QWidget)

from format_dial import FormatDial  # noqa: E402
from theme import THEME_DARK, THEME_LIGHT  # noqa: E402

SIZES = (128, 160, 200, 240)


def preview_style(t: dict[str, str]) -> str:
    """预览窗口用的极简 QSS：只铺背景和右侧文字样式。"""
    return f"""
QWidget#previewRoot {{ background: {t['bg']}; }}
QWidget#card {{
    background: {t['card']};
    border: 1px solid {t['stroke']};
    border-radius: 8px;
}}
QLabel#title {{ color: {t['ink']}; font-size: 15pt; font-weight: 600; }}
QLabel#formatName {{ color: {t['ink']}; font-size: 15pt; font-weight: 600; }}
QLabel#formatDesc {{ color: {t['ink2']}; font-size: 10pt; }}
QLabel#dialHint {{ color: {t['ink3']}; font-size: 9pt; }}
QCheckBox {{ spacing: 7px; color: {t['ink']}; }}
QComboBox {{
    background: {t['field']}; color: {t['ink']}; border: none;
    border-bottom: 1px solid {t['underline']}; border-radius: 4px;
    padding: 5px 10px 5px 10px;
}}
QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox QAbstractItemView {{
    background: {t['card']}; color: {t['ink']};
    border: 1px solid {t['stroke']};
    selection-background-color: {t['accent']};
    selection-color: {t['on_accent']};
}}
"""


class DialPreview(QWidget):
    def __init__(self) -> None:
        super().__init__()
        self.setObjectName("previewRoot")
        self.setWindowTitle("相机拨盘预览")
        self.resize(600, 420)

        self.dial = FormatDial()
        self.dial.setFixedSize(160, 160)

        self.format_label = QLabel(self.dial.current_full_name())
        self.format_label.setObjectName("formatName")
        self.desc_label = QLabel(self.dial.current_description())
        self.desc_label.setObjectName("formatDesc")
        self.sound_box = QCheckBox("拨盘咔哒声")
        self.sound_box.setChecked(True)
        self.sound_box.toggled.connect(self.dial.set_muted)
        hint = QLabel("拖动 / 滚轮 / 方向键切换格式")
        hint.setObjectName("dialHint")

        side = QVBoxLayout()
        side.setSpacing(6)
        side.addStretch(1)
        side.addWidget(self.format_label)
        side.addWidget(self.desc_label)
        side.addSpacing(10)
        side.addWidget(self.sound_box)
        side.addWidget(hint)
        side.addStretch(1)

        card_row = QHBoxLayout()
        card_row.setContentsMargins(24, 24, 24, 24)
        card_row.setSpacing(22)
        card_row.addWidget(self.dial, 0, Qt.AlignmentFlag.AlignVCenter)
        card_row.addLayout(side, 1)
        card = QWidget()
        card.setObjectName("card")
        card.setLayout(card_row)

        title = QLabel("相机拨盘组件预览")
        title.setObjectName("title")
        self.theme_box = QComboBox()
        self.theme_box.addItem("浅色", False)
        self.theme_box.addItem("深色", True)
        self.theme_box.currentIndexChanged.connect(self._apply_theme)
        self.size_box = QComboBox()
        for size in SIZES:
            self.size_box.addItem(f"{size} px", size)
        self.size_box.setCurrentIndex(1)
        self.size_box.currentIndexChanged.connect(self._apply_size)

        top = QHBoxLayout()
        top.addWidget(title)
        top.addStretch(1)
        top.addWidget(QLabel("主题"))
        top.addWidget(self.theme_box)
        top.addSpacing(8)
        top.addWidget(QLabel("尺寸"))
        top.addWidget(self.size_box)

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 24)
        root.setSpacing(16)
        root.addLayout(top)
        root.addWidget(card, 1)

        self.dial.formatChanged.connect(self._on_format_changed)
        self._apply_theme(0)

    def _apply_theme(self, _index: int) -> None:
        dark = bool(self.theme_box.currentData())
        t = THEME_DARK if dark else THEME_LIGHT
        self.setStyleSheet(preview_style(t))
        self.dial.set_dark(dark)

    def _apply_size(self, _index: int) -> None:
        size = int(self.size_box.currentData())
        self.dial.setFixedSize(size, size)

    def _on_format_changed(self, _suffix: str) -> None:
        self.format_label.setText(self.dial.current_full_name())
        self.desc_label.setText(self.dial.current_description())


def main() -> int:
    app = QApplication.instance() or QApplication(sys.argv)
    window = DialPreview()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
