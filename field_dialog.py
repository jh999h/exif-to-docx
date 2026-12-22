# SPDX-License-Identifier: GPL-2.0-or-later
"""报告字段勾选。

从 ``exif_to_docx_gui`` 拆出来的（那个文件当时 1000 多行，塞了四件事）。

⚠️ 这里刻意分两层：

* ``FieldSelector`` —— **纯控件**，只有勾选框，自己不管去留；
* ``FieldDialog``   —— 把它包成模态对话框。

主窗口现在用的是"右侧抽屉"（直接嵌 ``FieldSelector``），弹窗版留着给老接口和测试用。
"""

from __future__ import annotations

from PyQt6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QGridLayout,
    QLabel,
    QVBoxLayout,
    QWidget,
)

from exif_core import DEFAULT_FIELDS, FIELD_LABELS, FIELD_ORDER


class FieldSelector(QWidget):
    """字段勾选列表（纯控件，不带按钮、不自己决定去留）。"""

    def __init__(self, parent: QWidget | None = None, *, columns: int = 3) -> None:
        super().__init__(parent)
        self.checkboxes: dict[str, QCheckBox] = {}
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        grid = QGridLayout()
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(6)
        for index, key in enumerate(FIELD_ORDER):
            box = QCheckBox(FIELD_LABELS[key])
            box.setChecked(key in DEFAULT_FIELDS)
            self.checkboxes[key] = box
            grid.addWidget(box, index // columns, index % columns)
        layout.addLayout(grid)

    def set_all(self, keys: tuple[str, ...]) -> None:
        for key, box in self.checkboxes.items():
            box.setChecked(key in keys)

    def selected_fields(self) -> tuple[str, ...]:
        """勾了哪些列；一个都没勾时退回默认字段（不能让报告没有列）。"""
        chosen = tuple(key for key in FIELD_ORDER if self.checkboxes[key].isChecked())
        return chosen or DEFAULT_FIELDS


class FieldDialog(QDialog):
    """勾选报告里要包含哪些列（模态弹窗版）。"""

    def __init__(self, parent: QWidget | None, selected: tuple[str, ...]):
        super().__init__(parent)
        self.setWindowTitle("选择报告字段")
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("勾选需要出现在报告里的列："))
        self.selector = FieldSelector(self)
        self.selector.set_all(selected)
        layout.addWidget(self.selector)

        buttons = QDialogButtonBox()
        all_button = buttons.addButton("全选", QDialogButtonBox.ButtonRole.ResetRole)
        default_button = buttons.addButton("恢复默认", QDialogButtonBox.ButtonRole.ResetRole)
        buttons.addButton("确定", QDialogButtonBox.ButtonRole.AcceptRole)
        buttons.addButton("取消", QDialogButtonBox.ButtonRole.RejectRole)
        all_button.clicked.connect(lambda: self.set_all(FIELD_ORDER))
        default_button.clicked.connect(lambda: self.set_all(DEFAULT_FIELDS))
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    # 下面三个是**老接口**，主窗口和测试都在用，转发给内层 selector
    @property
    def checkboxes(self) -> dict[str, QCheckBox]:
        return self.selector.checkboxes

    def set_all(self, keys: tuple[str, ...]) -> None:
        self.selector.set_all(keys)

    def selected_fields(self) -> tuple[str, ...]:
        return self.selector.selected_fields()
