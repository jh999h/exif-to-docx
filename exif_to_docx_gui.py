# SPDX-License-Identifier: GPL-3.0-or-later
"""PyQt6 桌面界面。

相比第一版新增：

* 停止按钮（真正中断处理，并清理临时文件）
* 处理完成后一键“打开报告 / 打开文件夹”
* 支持把照片或文件夹直接拖进窗口
* 记住上次的输入、输出和选项（QSettings）
* 字段勾选、排序方式、缩略图开关、按日期分组
* 失败清单单独列出，输出文件名缺少后缀时自动补全
"""

from __future__ import annotations

import os
import sys
import time
from pathlib import Path

from PyQt6.QtCore import (QAbstractAnimation, QEasingCurve, QObject, QPoint,
                          QPropertyAnimation, QSettings, QThread, QTimer, QUrl, Qt, pyqtSlot)
from PyQt6.QtGui import QDesktopServices, QFont, QIcon, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from exif_core import (
    DEFAULT_FIELDS,
    FIELD_LABELS,
    FIELD_ORDER,
    ReportCancelled,
    ReportOptions,
    ReportResult,
    build_report,
    resolve_fields,
)
from geo import DEFAULT_MAP_PROVIDER, MAP_PROVIDERS
from process_utils import (APP_NAME, APP_VERSION, app_icon_path, environment_line,
                           find_exiftool, find_ffmpeg)
from format_dial import FormatDial, resolve_ui_font
from perf_stats import format_stats
from run_log import get_logger, log_paths, setup_logging

# -------------------------------------------------------------------- 拆出去的模块
#
# 这个文件原来 1000 多行，里面塞了四件事：主窗口、字段对话框、工作线程、主题。
# 现在后三件各自成模块，这里**重新导出**一遍 —— 于是 `gui.FieldDialog`、
# `gui.THEME_DARK`、`gui.blend_color` 这些老写法照旧能用（测试和外部调用都不用改）。
#
#   * ``theme.py``         —— 主题 token / QSS 模板 / 颜色插值 / 系统深浅判断
#   * ``field_dialog.py``  —— 报告字段勾选对话框
#   * ``report_worker.py`` —— 后台生成报告的 worker
from field_dialog import FieldDialog, FieldSelector
from report_worker import Worker
from theme import (
    STYLE_SHEET,
    THEME_DARK,
    THEME_LIGHT,
    THEME_MODES,
    THEME_TRANSITION_MS,
    THEME_TRANSITION_TICK_MS,
    blend_color,
    blend_tokens,
    build_style_sheet,
    system_prefers_dark,
)

OUTPUT_FILTERS = {
    ".docx": "Word 文档 (*.docx)",
    ".xlsx": "Excel 工作簿 (*.xlsx)",
    ".pdf": "PDF 文档 (*.pdf)",
    ".csv": "CSV 表格 (*.csv)",
    ".json": "JSON 数据 (*.json)",
}
DEFAULT_OUTPUT = Path("output") / "exif_report.docx"

# 右侧字段抽屉展开后的宽度、日志区展开后的高度（都用 maximumWidth/Height 做动画）
FIELDS_PANEL_WIDTH = 250
LOG_EXPANDED_HEIGHT = 170
LOG_MIN_HEIGHT = 48              # 窗口矮时日志区允许压缩到这里，不能把拨盘 / 卡片挤出边界
DIAL_SIZE = 128                  # 拨盘固定正方形尺寸，不随窗口缩放（相机转盘是固定大小的实体）
PANEL_ANIMATION_MS = 180          # 与主题过渡同一个时长，手感一致
CLOSE_WAIT_MS = 5000              # 关窗口时等工作线程收尾的最长时间（毫秒）


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} · Word / Excel / PDF · v{APP_VERSION}")
        self.setAcceptDrops(True)
        self.resize(900, 660)
        # 最小高度要容得下拨盘卡片 + 日志区的最小高度，否则布局会把拨盘压扁。
        self.setMinimumSize(720, 630)

        self.settings = QSettings("exif-to-docx", "report")
        self.last_dir = str(self.settings.value("last_dir", str(Path.home())))
        self.selected_fields: tuple[str, ...] = tuple(
            resolve_fields(list(self.settings.value("fields", list(DEFAULT_FIELDS))))
        )
        # 上次关掉了缩略图，字段里也不该留着缩略图列（两者必须一致，否则会白跑一遍缩略图）
        if not self._as_bool(self.settings.value("thumbnails", True)):
            self.selected_fields = tuple(field for field in self.selected_fields if field != "thumbnail")
        self.thread: QThread | None = None
        self.worker: Worker | None = None
        self.result: ReportResult | None = None
        self.started_at = time.monotonic()

        # 主题过渡的状态。QSS 没有 transition，切换时自己逐帧插值（见 apply_theme）：
        # _theme_now 记的是**当前真正铺上去的**那组 token，所以连点几下切换也能从
        # 半路接着走，不会闪回起点。
        self._theme_now: dict[str, str] = dict(THEME_LIGHT)
        self._theme_now_mix = 0.0            # 0 = 浅色，1 = 深色（自绘拨盘跟着它走）
        self._theme_from: dict[str, str] = dict(THEME_LIGHT)
        self._theme_from_mix = 0.0
        self._theme_to: dict[str, str] = dict(THEME_LIGHT)
        self._theme_to_mix = 0.0
        self._theme_elapsed = 0.0
        self._theme_transitioning = False
        self._theme_timer: QTimer | None = None
        self._theme_last_tick = 0.0

        self.source = QLineEdit(str(self.settings.value("source", "")))
        self.source.setPlaceholderText("选择或拖入一张照片 / 一个文件夹")
        self.output = QLineEdit(str(self.settings.value("output", str(DEFAULT_OUTPUT))))
        self.output.setPlaceholderText("output\\exif_report.docx")

        # 输出格式用拨盘选（相机模式转盘那种手感），拨动时有咔哒声。
        # 它和输出路径框的后缀是双向同步的，见 _on_format_changed / _on_output_edited。
        self.format_dial = FormatDial()
        # 固定成 128×128 的正方形：拨盘不随窗口缩放，也不能被布局纵向压扁
        # （以前窗口矮 / 日志展开时会被压成 128×96，画出来也跟着变小）。
        self.format_dial.setFixedSize(DIAL_SIZE, DIAL_SIZE)
        self.format_dial.set_muted(not self._as_bool(self.settings.value("dial_sound", True)))
        self.format_dial.set_current_suffix(Path(self.output.text()).suffix or ".docx")
        self.format_dial.formatChanged.connect(self._on_format_changed)
        self.output.textChanged.connect(self._on_output_edited)
        self.format_dial.setToolTip(
            "拨动选择输出格式：拖拽旋转、点档位、滚轮或方向键都可以。\n"
            f"当前：{self.format_dial.current_full_name()}")

        self.sort_box = QComboBox()
        for label, value in (("文件名", "name"), ("拍摄时间", "date"), ("相机", "camera"), ("扫描顺序", "none")):
            self.sort_box.addItem(label, value)
        self.sort_box.setCurrentIndex(max(0, self.sort_box.findData(
            str(self.settings.value("sort", "name")))))

        self.thumbnails_box = QCheckBox("生成缩略图")
        # 这个开关和字段里的“缩略图”列必须同步：字段里没有缩略图时生成它就是白费时间
        self.thumbnails_box.setChecked("thumbnail" in self.selected_fields)
        self.thumbnails_box.toggled.connect(self.on_thumbnails_toggled)
        self.recursive_box = QCheckBox("包含子文件夹")
        self.recursive_box.setChecked(self._as_bool(self.settings.value("recursive", True)))
        self.group_box = QCheckBox("按日期分组")
        self.group_box.setChecked(self._as_bool(self.settings.value("group_by_date", False)))
        # 增量：同一批照片换格式/改字段重跑时，跳过没变过的那部分（省读取 + 缩略图）
        self.incremental_box = QCheckBox("增量")
        self.incremental_box.setChecked(self._as_bool(self.settings.value("incremental", False)))
        self.incremental_box.setToolTip(
            "跳过「大小和修改时间都没变」的照片，复用上次读到的信息和缩略图。\n"
            "报告内容不受影响 —— 仍然包含全部照片。")

        # 地图列用哪家地图：国内默认高德（直连可用，坐标会自动换算成 GCJ-02）
        self.map_box = QComboBox()
        for key, label in MAP_PROVIDERS.items():
            self.map_box.addItem(label, key)
        self.map_box.setCurrentIndex(max(0, self.map_box.findData(
            str(self.settings.value("map_provider", DEFAULT_MAP_PROVIDER)))))

        self.fields_button = QPushButton("报告字段…")
        self.fields_button.setObjectName("secondaryButton")
        self.fields_button.clicked.connect(self.choose_fields)

        # 主题：跟随系统 / 浅色 / 深色。默认跟随系统，用户可以主动覆盖。
        self.theme_box = QComboBox()
        for value, label in THEME_MODES:
            self.theme_box.addItem(label, value)
        self.theme_box.setCurrentIndex(max(0, self.theme_box.findData(
            str(self.settings.value("theme_mode", "system")))))
        self.theme_box.setToolTip("界面深浅配色；「跟随系统」跟随 Windows 的应用主题设置")
        self.theme_box.currentIndexChanged.connect(self._on_theme_mode_changed)

        files_card = self._build_files_card()
        format_card = self._build_format_card()
        options_card = self._build_options_card()
        self.fields_panel = self._build_fields_panel()
        self.start_button = QPushButton("开始生成报告")
        self.start_button.setObjectName("primaryButton")
        self.start_button.clicked.connect(self.start)
        self.stop_button = QPushButton("停止")
        self.stop_button.setObjectName("secondaryButton")
        self.stop_button.setEnabled(False)
        self.stop_button.clicked.connect(self.stop)
        self.open_button = QPushButton("打开报告")
        self.open_button.setObjectName("secondaryButton")
        self.open_button.setEnabled(False)
        self.open_button.setVisible(False)       # 完成之后才出现
        self.open_button.clicked.connect(self.open_report)
        self.folder_button = QPushButton("打开文件夹")
        self.folder_button.setObjectName("secondaryButton")
        self.folder_button.setEnabled(False)
        self.folder_button.setVisible(False)     # 完成之后才出现
        self.folder_button.clicked.connect(self.open_folder)
        self.log_button = QPushButton("日志目录")
        self.log_button.setObjectName("secondaryButton")
        self.log_button.clicked.connect(self.open_logs)
        self._refresh_log_button()

        # 进度区：6px 进度条 + 下面单独一行进度文字（当前文件 / 百分比 / 剩余时间）；
        # 工具状态（ExifTool / FFmpeg）再隔一条细分隔线单独放最底下。
        # 以前百分比文字压在 4px 的进度条上根本显示不出来，还和工具状态挤在一起。
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.status = QLabel("准备就绪")
        self.status.setObjectName("statusLabel")
        # 长文件名不要把窗口撑宽（窗口变宽时文字最多被截断，不撑破布局）
        self.status.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.status.setTextInteractionFlags(Qt.TextInteractionFlag.NoTextInteraction)
        self.tool_label = QLabel(self.tool_status())
        self.tool_label.setObjectName("toolStatus")
        divider = QFrame()
        divider.setObjectName("divider")
        divider.setFrameShape(QFrame.Shape.NoFrame)
        divider.setFixedHeight(1)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setPlaceholderText("处理日志会显示在这里…")
        self.log.document().setMaximumBlockCount(800)
        # 默认**收起**：以前它常驻占满下半屏，可实际上只有跑报告时才有东西看，
        # 平时就是一块占地方的黑框。折叠状态记进 QSettings（见 _set_log_visible）。
        self._log_target = False           # 目标状态（动画中间值不算）
        self.log.setMaximumHeight(0)
        self.log.setVisible(False)

        # 日志区的展开 / 收起开关（跟"日志目录"按钮是两码事：那个是打开日志目录）
        self.log_toggle = QPushButton("展开日志")
        self.log_toggle.setObjectName("secondaryButton")
        self.log_toggle.setCheckable(True)
        self.log_toggle.setToolTip("展开 / 收起下面的运行日志")
        self.log_toggle.toggled.connect(self._set_log_visible)

        # 按钮栏平时只留主按钮 + 两个日志按钮；停止 / 打开报告 / 打开文件夹
        # 按状态出现（见 _set_running），隐藏的按钮不占位置。
        self.stop_button.setVisible(False)
        buttons = QHBoxLayout()
        buttons.setSpacing(8)
        buttons.addWidget(self.start_button, 1)
        buttons.addWidget(self.stop_button)
        buttons.addWidget(self.open_button)
        buttons.addWidget(self.folder_button)
        buttons.addWidget(self.log_button)
        buttons.addWidget(self.log_toggle)

        title = QLabel("照片 EXIF 整理器")
        title.setObjectName("title")
        subtitle = QLabel("提取照片信息，可保存为 Word / Excel / PDF / CSV / JSON 报告")
        subtitle.setObjectName("subtitle")

        # 主题开关放标题行右侧：这里是全窗口最显眼的位置，而且标题行本来就空着。
        # （一开始塞在"选项"卡片里，结果把那一行挤爆了，下拉框全被压窄。）
        header = QHBoxLayout()
        header.setSpacing(8)
        header.addWidget(title)
        header.addStretch(1)
        header.addWidget(QLabel("主题："))
        header.addWidget(self.theme_box)

        layout = QVBoxLayout()
        # 上下边距和间距收紧一点：真实字体（微软雅黑 9pt）下各标签更高，
        # 要给「拨盘 128px + 展开的日志区最小 48px」在最小窗口 630px 高度里留出余量。
        layout.setContentsMargins(30, 20, 30, 20)
        layout.setSpacing(10)
        layout.addLayout(header)
        layout.addWidget(subtitle)
        # 拆成三张卡：文件（输入/输出）、输出格式（拨盘）、选项。
        # 原来全挤在一张卡里，找东西只能靠读标签；分区之后能"扫"了。
        layout.addWidget(files_card)
        layout.addWidget(format_card)
        layout.addWidget(options_card)
        layout.addLayout(buttons)
        layout.addWidget(self.progress)
        layout.addWidget(self.status)
        layout.addWidget(divider)
        layout.addWidget(self.tool_label)
        # 日志区**不给 stretch**：它的高度由折叠动画控制（0 ↔ LOG_EXPANDED_HEIGHT）
        layout.addWidget(self.log)

        container = QWidget()
        container.setLayout(layout)
        self.setCentralWidget(container)

        # 右侧字段抽屉是**浮层**：不参与布局，直接盖在内容之上、贴着右边缘。
        # ⚠️ 一开始把它放进 QHBoxLayout，结果 900px 宽的窗口一展开就把主内容挤变形 ——
        # 连"生成缩略图"都被截成"生成缩略"、拨盘也被压小。浮层才是抽屉该有的行为。
        self.fields_panel.setParent(container)
        self.fields_panel.raise_()
        self._position_fields_panel()
        geometry = self.settings.value("geometry")
        if geometry:
            self.restoreGeometry(geometry)

        # 主题要在控件都建好之后再铺：apply_theme 会同时设 QSS 和拨盘配色，
        # 启动和用户手动切换走的是同一条路径，不会出现两种情况下外观不一致。
        self.apply_theme()

        # 恢复上次的日志区状态（默认收起）；启动这一下不带动画
        log_visible = self._as_bool(self.settings.value("log_visible", False))
        self.log_toggle.blockSignals(True)
        self.log_toggle.setChecked(log_visible)
        self.log_toggle.blockSignals(False)
        self._set_log_visible(log_visible, animate=False)

        # 快捷键：Ctrl+Enter 开始、Esc 停止、Ctrl+L 收起/展开日志。
        # 挂在窗口上，对话框是独立窗口，不会抢 Esc（弹窗里 Esc 仍是"取消"）。
        QShortcut(QKeySequence("Ctrl+Return"), self, self.start)
        QShortcut(QKeySequence("Escape"), self, self.stop)
        QShortcut(QKeySequence("Ctrl+L"), self, self._toggle_log)

    def _toggle_log(self) -> None:
        """快捷键用：把"日志"开关反向拨一下（状态同步交给 _set_log_visible）。"""
        self.log_toggle.setChecked(not self.log_toggle.isChecked())

    # ------------------------------------------------------------ 界面构建

    @staticmethod
    def _as_bool(value: object) -> bool:
        if isinstance(value, bool):
            return value
        return str(value).lower() in {"true", "1", "yes"}

    @staticmethod
    def _wrap_card(inner) -> QWidget:
        """把一段布局包成一张卡片（QSS 里的 QWidget#card）。"""
        card = QWidget()
        card.setObjectName("card")
        card.setLayout(inner)
        return card

    # ------------------------------------------------------------ 主题
    def _current_dark(self) -> bool:
        """这会儿该用深色吗。"""
        mode = self.theme_box.currentData() if hasattr(self, "theme_box") else "system"
        if mode == "dark":
            return True
        if mode == "light":
            return False
        return system_prefers_dark()

    def apply_theme(self, *, animate: bool = False) -> None:
        """把当前主题铺到整个应用。

        两件事要一起做，少一件就会花：
          1. QSS 铺给所有 QWidget（走 build_style_sheet）
          2. 拨盘是**自绘**的，QSS 管不到它，得单独喂配色

        ``animate=False``（默认）立刻生效 —— **启动**走的就是这条路：
        开机第一眼不该先看一段变色动画。
        ``animate=True`` 是用户切换主题时走的，逐帧插值过去（见下面一节）。
        """
        dark = self._current_dark()
        target = THEME_DARK if dark else THEME_LIGHT
        if animate and self._theme_now != target:
            self._start_theme_transition(target, dark)
            return
        self._stop_theme_transition()
        self._paint_theme(dict(target), 1.0 if dark else 0.0)

    # ------------------------------------------------------------ 主题过渡
    def _paint_theme(self, tokens: dict[str, str], mix: float) -> None:
        """把一组 token 真正铺上去（QSS + 自绘拨盘），并记下"现在是什么颜色"。"""
        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(build_style_sheet(tokens))
        if hasattr(self, "format_dial"):
            # 拨盘是自绘的：它必须走**同一条插值曲线**，否则整个界面在渐变、
            # 只有拨盘"啪"地跳过去，反而比不做过渡更扎眼。
            self.format_dial.set_theme_mix(mix)
        self._theme_now = dict(tokens)
        self._theme_now_mix = mix

    def is_theme_transitioning(self) -> bool:
        """主题正在渐变中吗（测试用）。"""
        return self._theme_transitioning

    def _start_theme_transition(self, target: dict[str, str], dark: bool) -> None:
        # 起点取**当前实际颜色**而不是"上一个主题"：连点两下切换能从半路接上，不会闪回。
        self._theme_from = dict(self._theme_now)
        self._theme_from_mix = self._theme_now_mix
        self._theme_to = dict(target)
        self._theme_to_mix = 1.0 if dark else 0.0
        self._theme_elapsed = 0.0
        self._theme_transitioning = True
        if self._theme_timer is None:
            self._theme_timer = QTimer(self)
            self._theme_timer.setTimerType(Qt.TimerType.PreciseTimer)
            self._theme_timer.setInterval(THEME_TRANSITION_TICK_MS)
            self._theme_timer.timeout.connect(self._on_theme_tick)
        self._theme_last_tick = time.monotonic()
        self._theme_timer.start()

    def _stop_theme_transition(self) -> None:
        if self._theme_timer is not None and self._theme_timer.isActive():
            self._theme_timer.stop()
        self._theme_transitioning = False

    def _on_theme_tick(self) -> None:
        now = time.monotonic()
        dt = max(0.0, now - self._theme_last_tick)
        self._theme_last_tick = now
        if not self._advance_theme_transition(dt):
            self._stop_theme_transition()

    def _advance_theme_transition(self, dt: float) -> bool:
        """推进一帧主题过渡，返回 True 表示还在过渡中。

        做成"喂一个 dt"而不是自己读时钟，是为了**让测试能同步推进** ——
        否则测试只能 sleep 等定时器，既慢又随机器负载飘。
        """
        if not self._theme_transitioning or dt <= 0.0:
            return self._theme_transitioning
        self._theme_elapsed += dt
        duration = max(1, THEME_TRANSITION_MS) / 1000.0
        progress = min(1.0, self._theme_elapsed / duration)
        eased = 1.0 - (1.0 - progress) ** 2      # ease-out：起步利落，收尾稳住
        mix = self._theme_from_mix + (self._theme_to_mix - self._theme_from_mix) * eased
        self._paint_theme(blend_tokens(self._theme_from, self._theme_to, eased), mix)
        if progress >= 1.0:
            # 最后一帧铺**精确**目标值，不让浮点插值留下一点色差
            self._paint_theme(dict(self._theme_to), self._theme_to_mix)
            self._theme_transitioning = False
            return False
        return True

    def _on_theme_mode_changed(self) -> None:
        """用户主动切主题：渐变过去（约 180 ms）并记住选择。"""
        self.settings.setValue("theme_mode", self.theme_box.currentData())
        self.apply_theme(animate=True)

    def _build_files_card(self) -> QWidget:
        """卡片一：输入与输出路径。"""
        source_file_button = QPushButton("选择照片")
        source_file_button.setObjectName("secondaryButton")
        source_file_button.clicked.connect(self.choose_source_file)
        source_folder_button = QPushButton("选择文件夹")
        source_folder_button.setObjectName("secondaryButton")
        source_folder_button.clicked.connect(self.choose_source_folder)
        output_button = QPushButton("选择输出路径")
        output_button.setObjectName("secondaryButton")
        output_button.clicked.connect(self.choose_output)

        source_row = QHBoxLayout()
        source_row.setSpacing(8)
        source_row.addWidget(self.source, 1)
        source_row.addWidget(source_file_button)
        source_row.addWidget(source_folder_button)
        output_row = QHBoxLayout()
        output_row.setSpacing(8)
        output_row.addWidget(self.output, 1)
        output_row.addWidget(output_button)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        form.setFormAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        form.setVerticalSpacing(14)
        form.setHorizontalSpacing(12)
        form.addRow("输入：", source_row)
        form.addRow("报告输出：", output_row)
        return self._wrap_card(form)

    def _build_format_card(self) -> QWidget:
        """卡片二：输出格式拨盘。

        拨盘是方的，右边只有三行文字 —— 之前这三行**顶对齐**，下面拖着一大片空白，
        整张卡看着很空。现在上下各加一个 stretch 让它们相对拨盘**垂直居中**，
        并且把"当前格式"提成大字，一眼能看出选的是什么。
        """
        dial_side = QVBoxLayout()
        dial_side.setSpacing(8)

        self.format_label = QLabel(self.format_dial.current_full_name())
        self.format_label.setObjectName("formatName")     # QSS 里放大加粗
        # 格式名下面的一行说明小字（用强调色），帮用户理解各格式的用途
        self.format_desc = QLabel(self.format_dial.current_description())
        self.format_desc.setObjectName("formatDesc")
        self.sound_box = QCheckBox("拨盘咔哒声")
        self.sound_box.setChecked(self._as_bool(self.settings.value("dial_sound", True)))
        self.sound_box.toggled.connect(self._on_sound_toggled)
        hint = QLabel("拖动 / 滚轮 / 方向键切换格式")
        hint.setObjectName("dialHint")

        dial_side.addStretch(1)
        dial_side.addWidget(self.format_label)
        dial_side.addWidget(self.format_desc)
        dial_side.addSpacing(4)
        dial_side.addWidget(self.sound_box)
        dial_side.addWidget(hint)
        dial_side.addStretch(1)

        row = QHBoxLayout()
        row.setSpacing(18)
        row.addWidget(self.format_dial)
        row.addLayout(dial_side, 1)
        return self._wrap_card(row)

    def _build_options_card(self) -> QWidget:
        """卡片三：排序、缩略图、分组、地图、字段。"""
        options_row = QHBoxLayout()
        options_row.setSpacing(12)
        # 一律垂直居中：之前标签和复选框的基线不齐，一行里高高低低的
        vcenter = Qt.AlignmentFlag.AlignVCenter
        options_row.addWidget(QLabel("排序："), 0, vcenter)
        options_row.addWidget(self.sort_box, 0, vcenter)
        options_row.addSpacing(6)
        options_row.addWidget(self.thumbnails_box, 0, vcenter)
        options_row.addWidget(self.recursive_box, 0, vcenter)
        options_row.addWidget(self.group_box, 0, vcenter)
        options_row.addWidget(self.incremental_box, 0, vcenter)
        options_row.addSpacing(6)
        options_row.addWidget(QLabel("地图："), 0, vcenter)
        options_row.addWidget(self.map_box, 0, vcenter)
        options_row.addSpacing(6)
        options_row.addStretch(1)
        options_row.addWidget(self.fields_button, 0, vcenter)
        return self._wrap_card(options_row)

    def tool_status(self) -> str:
        exiftool = "已找到" if find_exiftool() else "未找到（MakerNote/RAW 预览会少一些）"
        ffmpeg = "已找到" if find_ffmpeg() else "未找到（缩略图使用 Pillow）"
        return f"ExifTool：{exiftool}　|　FFmpeg：{ffmpeg}"

    # ------------------------------------------------------------ 右侧字段抽屉
    def _build_fields_panel(self) -> QWidget:
        """右侧字段抽屉。**默认宽度 0**（等于隐形），展开时从右边滑出来。

        为什么不做成模态弹窗：勾字段的时候人是想"对着主界面比"的 ——
        少了哪一列、缩略图要不要留，得能同时看见那张卡。弹窗会把主界面整个盖住。
        """
        panel = QWidget()
        panel.setObjectName("fieldsPanel")
        panel.setFixedWidth(FIELDS_PANEL_WIDTH)
        panel.setVisible(False)            # 一开始整块在窗口右边缘之外（位置见 _position_fields_panel）
        self._fields_panel_target = False  # 目标状态（动画中间值不算，见 is_fields_panel_open）

        inner = QVBoxLayout(panel)
        inner.setContentsMargins(16, 16, 16, 16)
        inner.setSpacing(10)
        title = QLabel("报告字段")
        title.setObjectName("formatName")     # 复用那套 15pt 加粗标题样式
        inner.addWidget(title)
        hint = QLabel("勾选需要出现在报告里的列")
        hint.setObjectName("dialHint")
        inner.addWidget(hint)

        self.fields_selector = FieldSelector(panel)
        self.fields_selector.set_all(self.selected_fields)
        inner.addWidget(self.fields_selector)
        inner.addStretch(1)

        row = QHBoxLayout()
        row.setSpacing(8)
        all_button = QPushButton("全选")
        all_button.setObjectName("secondaryButton")
        all_button.clicked.connect(lambda: self.fields_selector.set_all(FIELD_ORDER))
        default_button = QPushButton("恢复默认")
        default_button.setObjectName("secondaryButton")
        default_button.clicked.connect(lambda: self.fields_selector.set_all(DEFAULT_FIELDS))
        row.addWidget(all_button)
        row.addWidget(default_button)
        inner.addLayout(row)

        done = QPushButton("完成")
        done.setObjectName("primaryButton")
        done.clicked.connect(self.apply_field_selection)
        inner.addWidget(done)
        return panel

    def _position_fields_panel(self) -> None:
        """把抽屉贴到窗口右边缘。

        它是浮层、不占布局空间，所以位置得自己算 —— 开了/收起分别对应
        "贴住右边缘"和"整块滑出窗口外"，窗口一改尺寸就得重算（见 resizeEvent）。
        """
        container = self.centralWidget()
        if container is None or not hasattr(self, "fields_panel"):
            return
        x = (container.width() - FIELDS_PANEL_WIDTH) if self._fields_panel_target else container.width()
        self.fields_panel.setGeometry(x, 0, FIELDS_PANEL_WIDTH, container.height())

    def resizeEvent(self, event) -> None:  # noqa: N802 - Qt 命名
        super().resizeEvent(event)
        self._position_fields_panel()

    def _set_fields_panel_visible(self, visible: bool, *, animate: bool = True) -> None:
        """展开 / 收起右侧字段抽屉（位置动画，复用主题过渡的时长）。

        ``animate=False`` 是给测试用的：动画要等事件循环推进，测试里没法立即断言。
        """
        self._fields_panel_target = bool(visible)
        self._stop_animation("_fields_animation")   # 上一次还没跑完的动画先停掉
        if visible:
            # 每次打开都同步一次当前选择 —— 否则上次改完没点"完成"的勾选会留着
            self.fields_selector.set_all(self.selected_fields)
        container = self.centralWidget()
        if container is None:
            return
        panel = self.fields_panel
        panel.setVisible(True)
        panel.raise_()                    # 浮层：永远盖在内容上面
        end_x = (container.width() - FIELDS_PANEL_WIDTH) if visible else container.width()
        if not animate:
            panel.setGeometry(end_x, 0, FIELDS_PANEL_WIDTH, container.height())
            panel.setVisible(visible)
            return
        animation = QPropertyAnimation(panel, b"pos", self)
        animation.setDuration(PANEL_ANIMATION_MS)
        animation.setStartValue(panel.pos())
        animation.setEndValue(QPoint(end_x, 0))
        animation.setEasingCurve(QEasingCurve.Type.OutCubic)
        if not visible:
            animation.finished.connect(self._hide_fields_panel_if_closed)
        animation.start(QAbstractAnimation.DeletionPolicy.DeleteWhenStopped)
        self._fields_animation = animation      # 保住引用，不然动画会被 GC 掉

    def _hide_fields_panel_if_closed(self) -> None:
        """收起动画结束：只有目标状态仍是“收起”时才真正隐藏（中途又点开就不动）。"""
        if not self._fields_panel_target:
            self.fields_panel.setVisible(False)

    def is_fields_panel_open(self) -> bool:
        """字段抽屉**是不是开着** —— 返回的是目标状态，不是动画中间值。

        这样判断有两处好处：动画进行中点第二下也算得准；测试不必等 180 ms 动画跑完。
        """
        return bool(self._fields_panel_target)

    def apply_field_selection(self) -> None:
        """把抽屉里的勾选应用到本次报告，并收起抽屉。"""
        self.selected_fields = self.fields_selector.selected_fields()
        # 字段里没勾"缩略图"时，把上面的开关也一起关掉（避免误以为还在生成图片）
        self.thumbnails_box.setChecked("thumbnail" in self.selected_fields)
        self.status.setText(f"已选择 {len(self.selected_fields)} 个字段。")
        self._set_fields_panel_visible(False)

    # ------------------------------------------------------------ 日志区折叠
    def _set_log_visible(self, visible: bool, *, animate: bool = True) -> None:
        """展开 / 收起日志区，并把状态记进 QSettings。

        为什么用 maximumHeight 动画而不是简单 show/hide：日志区在进度条下面，
        高度突变会把整个窗口内容顶一下；180 ms 的高度过渡看起来像"抽屉拉开"。
        """
        visible = bool(visible)
        self._log_target = visible
        self._stop_animation("_log_animation")      # 上一次还没跑完的动画先停掉
        # 按钮是**另一个入口**（toggled → 这里），所以这里必须回同步一次：
        # 否则"代码里直接调 _set_log_visible"会让按钮和实际状态分家 ——
        # 测试里就撞过：按钮本来就 checked，再 setChecked(True) 不触发信号，日志没出来。
        if self.log_toggle.isChecked() != visible:
            self.log_toggle.blockSignals(True)
            self.log_toggle.setChecked(visible)
            self.log_toggle.blockSignals(False)
        self.settings.setValue("log_visible", visible)
        if visible:
            # 展开时允许日志区在矮窗口里压缩到 LOG_MIN_HEIGHT，而不是挤压拨盘卡片
            self.log.setMinimumHeight(LOG_MIN_HEIGHT)
            self.log.setVisible(True)
        else:
            # 收起时把最小高度放开，maximumHeight 动画才能平滑降到 0
            self.log.setMinimumHeight(0)
        target = LOG_EXPANDED_HEIGHT if visible else 0
        if not animate:
            self.log.setMaximumHeight(target)
            self.log.setVisible(visible)
            return
        animation = QPropertyAnimation(self.log, b"maximumHeight", self)
        animation.setDuration(PANEL_ANIMATION_MS)
        animation.setStartValue(self.log.maximumHeight())
        animation.setEndValue(target)
        animation.setEasingCurve(QEasingCurve.Type.OutCubic)
        if not visible:
            animation.finished.connect(self._hide_log_if_closed)
        animation.start(QAbstractAnimation.DeletionPolicy.DeleteWhenStopped)
        self._log_animation = animation

    def _hide_log_if_closed(self) -> None:
        """收起动画结束：只有目标状态仍是“收起”时才真正隐藏（中途又展开就不动）。"""
        if not self._log_target:
            self.log.setVisible(False)

    def is_log_visible(self) -> bool:
        """日志区是不是展开着（目标状态，理由同 is_fields_panel_open）。"""
        return bool(self._log_target)

    def _stop_animation(self, name: str) -> None:
        animation = getattr(self, name, None)
        if animation is not None:
            try:
                animation.stop()
            except RuntimeError:      # 底层对象已经没了
                pass
            setattr(self, name, None)

    def _stop_panel_animations(self) -> None:
        """停掉抽屉 / 日志的高度动画。**必须在 closeEvent 里调。**

        动画是挂在窗口上的子对象，窗口一销毁它们就悬空，而事件队列里可能还排着
        下一帧 —— 实测这类悬空动画会让进程直接 ACCESS_VIOLATION（0xC0000005），
        而且崩在下一次 ``processEvents()`` 里，看起来像是别的测试挂了。
        """
        for name in ("_fields_animation", "_log_animation"):
            self._stop_animation(name)

    # ------------------------------------------------------------ 拖放

    def dragEnterEvent(self, event) -> None:  # noqa: N802 - Qt 命名
        if self._dropped_paths(event):
            event.acceptProposedAction()

    def dropEvent(self, event) -> None:  # noqa: N802 - Qt 命名
        paths = self._dropped_paths(event)
        if not paths:
            return
        path = paths[0]
        if len(paths) > 1:
            # 源输入框只能装**一个**路径，所以多选时退到它们的公共父目录 ——
            # "拖一叠照片进来"就处理整个文件夹，符合直觉（拖单张仍是单张）。
            try:
                common = Path(os.path.commonpath([str(item) for item in paths]))
            except ValueError:            # 不同盘符，没有公共路径
                common = None
            if common is not None and common.is_dir():
                path = common
            self.status.setText(f"拖入了 {len(paths)} 项，已选择共同文件夹：{path}")
        else:
            self.status.setText(f"已选择：{path}")
        self.source.setText(str(path))
        event.acceptProposedAction()

    @staticmethod
    def _dropped_paths(event) -> list[Path]:
        """拖放里所有存在的本地路径（多个文件/文件夹都收下）。"""
        mime = event.mimeData()
        if not mime.hasUrls():
            return []
        paths: list[Path] = []
        for url in mime.urls():
            if url.isLocalFile():
                candidate = Path(url.toLocalFile())
                if candidate.exists():
                    paths.append(candidate)
        return paths

    @staticmethod
    def _dropped_path(event) -> Path | None:
        """只取第一个（老接口，测试和拖放判定都在用）。"""
        paths = MainWindow._dropped_paths(event)
        return paths[0] if paths else None

    # ------------------------------------------------------------ 选择路径

    def choose_source_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择照片", self.last_dir,
            "照片 (*.jpg *.jpeg *.tif *.tiff *.png *.webp *.heic *.heif "
            "*.nef *.nrw *.cr2 *.cr3 *.arw *.raf *.orf *.rw2 *.dng *.pef *.srw);;所有文件 (*)",
        )
        if path:
            self._remember_dir(path)
            self.source.setText(path)

    def choose_source_folder(self):
        path = QFileDialog.getExistingDirectory(self, "选择照片文件夹", self.last_dir)
        if path:
            self._remember_dir(path)
            self.source.setText(path)

    def _refresh_format_labels(self) -> None:
        """同步拨盘右侧的格式名、说明小字和拨盘 tooltip。"""
        self.format_label.setText(self.format_dial.current_full_name())
        self.format_desc.setText(self.format_dial.current_description())
        self.format_dial.setToolTip(
            "拨动选择输出格式：拖拽旋转、点档位、滚轮或方向键都可以。\n"
            f"当前：{self.format_dial.current_full_name()}")

    def _on_format_changed(self, suffix: str) -> None:
        """拨盘转动：把输出路径的后缀跟着换掉，并更新说明文字。"""
        self._refresh_format_labels()
        text = self.output.text().strip()
        if text:
            path = Path(text)
            if path.suffix.lower() != suffix:
                self.output.setText(str(path.with_suffix(suffix)))
        else:
            self.output.setText(str(DEFAULT_OUTPUT.with_suffix(suffix)))

    def _on_output_edited(self, text: str) -> None:
        """用户手改了输出路径：如果后缀认识了，让拨盘跟过去。

        ``set_current_suffix`` 不会发出 ``formatChanged``，所以这里不会绕回
        ``_on_format_changed`` 形成死循环。
        """
        suffix = Path(text.strip()).suffix.lower()
        if suffix and suffix in OUTPUT_FILTERS and suffix != self.format_dial.current_suffix():
            self.format_dial.set_current_suffix(suffix)
            self._refresh_format_labels()

    def _on_sound_toggled(self, enabled: bool) -> None:
        self.format_dial.set_muted(not enabled)

    def choose_output(self):
        current = self.output.text().strip() or str(DEFAULT_OUTPUT)
        filters = ";;".join(OUTPUT_FILTERS.values())
        # 默认过滤器跟随拨盘，省得用户再选一遍格式
        initial = OUTPUT_FILTERS.get(self.format_dial.current_suffix(), "")
        path, selected = QFileDialog.getSaveFileName(self, "保存报告", current, filters, initial)
        if not path:
            return
        # 用户没写后缀时，按他选的过滤器补上，避免"必须是 .docx/.xlsx"这种报错。
        if not Path(path).suffix:
            for suffix, label in OUTPUT_FILTERS.items():
                if label == selected:
                    path += suffix
                    break
            else:
                path += self.format_dial.current_suffix()
        self._remember_dir(path)
        self.output.setText(path)

    def _remember_dir(self, path: str) -> None:
        directory = Path(path)
        self.last_dir = str(directory if directory.is_dir() else directory.parent)

    def choose_fields(self) -> None:
        """打开右侧字段抽屉（原来是个模态弹窗，理由见 _build_fields_panel 的说明）。

        再点一次就收起 —— 按钮的语义从"弹个窗"变成"开关一个面板"。
        """
        self._set_fields_panel_visible(not self.is_fields_panel_open())

    def on_thumbnails_toggled(self, checked: bool) -> None:
        """“生成缩略图”开关与字段里的“缩略图”列保持同步。"""
        wanted = set(self.selected_fields)
        if checked:
            wanted.add("thumbnail")
        else:
            wanted.discard("thumbnail")
        self.selected_fields = tuple(field for field in FIELD_ORDER if field in wanted)

    # ------------------------------------------------------------ 开始 / 停止

    def current_options(self) -> ReportOptions:
        return ReportOptions(
            fields=self.selected_fields,
            thumbnails=self.thumbnails_box.isChecked(),
            sort_by=self.sort_box.currentData(),
            recursive=self.recursive_box.isChecked(),
            group_by_date=self.group_box.isChecked(),
            map_provider=self.map_box.currentData(),
            incremental=self.incremental_box.isChecked(),
        )

    def start(self):
        source_text = self.source.text().strip()
        if not source_text:
            # Path("") 在 Windows 上等于**当前工作目录**（exists()/is_dir() 都是 True），
            # 直接往下走会递归扫描整个工作目录。空输入必须在这里拦住。
            QMessageBox.critical(self, "输入错误", "请先选择照片文件或照片文件夹。")
            return
        source = Path(source_text)
        output = Path(self.output.text().strip() or str(DEFAULT_OUTPUT))
        try:
            if not source.exists():
                raise FileNotFoundError(f"输入路径不存在：{source}")
            if not output.suffix:
                output = output.with_suffix(".docx")
                self.output.setText(str(output))
            if output.suffix.lower() not in OUTPUT_FILTERS:
                raise ValueError("输出文件必须是 " + "、".join(OUTPUT_FILTERS))
            if source.is_file() and output.resolve() == source.resolve():
                raise ValueError("输出文件不能覆盖输入的照片。")
        except Exception as error:  # noqa: BLE001
            QMessageBox.critical(self, "输入错误", str(error))
            return

        self.save_settings(source, output)
        self.result = None
        self._set_running(True)
        self.progress.setRange(0, 0)
        self.started_at = time.monotonic()
        self.log.clear()
        self.status.setText("正在扫描照片目录…")

        self.thread = QThread(self)
        self.worker = Worker(source, output, self.current_options())
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.progress.connect(self.on_progress)
        self.worker.finished.connect(self.done)
        self.worker.failed.connect(self.failed)
        self.worker.cancelled.connect(self.cancelled)
        for signal in (self.worker.finished, self.worker.failed, self.worker.cancelled):
            signal.connect(self.thread.quit)
        self.thread.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)
        self.thread.finished.connect(self.on_thread_finished)
        self.thread.start()

    def stop(self):
        if self.worker is not None:
            self.worker.cancel()
            self.stop_button.setEnabled(False)
            self.status.setText("正在停止…（会清理已生成的临时文件）")

    def _set_running(self, running: bool) -> None:
        self.start_button.setEnabled(not running)
        # 停止只在运行中出现；打开报告 / 打开文件夹只在完成后出现（不占位置）
        self.stop_button.setVisible(running)
        self.stop_button.setEnabled(running)
        done = not running and self.result is not None
        self.open_button.setVisible(done)
        self.open_button.setEnabled(done and self.result.output_path.exists())
        self.folder_button.setVisible(done)
        self.folder_button.setEnabled(done)
        for widget in (self.source, self.output, self.format_dial, self.sound_box,
                       self.sort_box, self.thumbnails_box,
                       self.recursive_box, self.group_box, self.incremental_box, self.map_box,
                       self.fields_button):
            widget.setEnabled(not running)

    @pyqtSlot(str, int, int, str)
    def on_progress(self, stage: str, current: int, total: int, message: str):
        if total <= 0:
            return
        self.progress.setRange(0, total)
        self.progress.setValue(current)
        remaining = self.estimate_remaining(current, total)
        percent = round(current * 100 / total)
        # worker 的 message 以 "照片文件名:" 开头（后面是字段摘要，进日志）
        file_name = message.split(":", 1)[0].strip() or "…"
        self.status.setText(
            f"{stage} {file_name} · {current} / {total} 张 · {percent}% · 预计剩余 {remaining}")
        self.append_log(message)

    def append_log(self, message: str, level: str = "info") -> None:
        """写进界面日志区，同时落到运行日志文件里。

        界面上的文字关掉窗口就没了，所以顺手同步一份到日志：
        用户回头能自己翻 ``logs\\latest.log`` 看刚才发生了什么。
        """
        self.log.append(message)
        logger = get_logger("gui")
        getattr(logger, level, logger.info)("%s", message)

    def estimate_remaining(self, current: int, total: int) -> str:
        if current <= 0:
            return "计算中…"
        elapsed = time.monotonic() - self.started_at
        return self.format_duration(max(0.0, elapsed / current * (total - current)))

    @staticmethod
    def format_duration(seconds: float) -> str:
        total_seconds = max(0, int(round(seconds)))
        minutes, seconds_left = divmod(total_seconds, 60)
        hours, minutes_left = divmod(minutes, 60)
        if hours:
            return f"{hours}小时{minutes_left:02d}分"
        if minutes:
            return f"{minutes}分{seconds_left:02d}秒"
        return f"{seconds_left}秒"

    # ------------------------------------------------------------ 结果处理

    def done(self, result: ReportResult):
        self.result = result
        self._set_running(False)
        self.progress.setRange(0, max(1, result.total))
        self.progress.setValue(result.total)
        self.status.setText(f"生成完成：成功 {result.succeeded}/{result.total} 张，用时 {result.elapsed:.1f} 秒。")
        self.append_log(f"已保存：{result.output_path}")
        if result.stats is not None:
            # 分段耗时 / 峰值内存 / 来源盘类型：老机器上排查"慢在哪一段"全靠这几行。
            for line in format_stats(result.stats):
                self.append_log(line)
        self.open_button.setEnabled(result.output_path.exists())

        if result.failed:
            self.append_log(f"以下 {result.failure_count} 张读取失败：", level="warning")
            for path, reason in result.failed[:50]:
                self.append_log(f"  · {path.name}：{reason or '未知原因'}", level="warning")
            if result.failure_count > 50:
                self.append_log(f"  …… 其余 {result.failure_count - 50} 张见汇总表/日志",
                                level="warning")
            QMessageBox.warning(
                self, "完成（有失败项）",
                f"报告已生成：\n{result.output_path}\n\n"
                f"成功 {result.succeeded} 张，失败 {result.failure_count} 张。\n"
                "失败清单已写入日志，Excel 报告的“汇总”工作表里也有。",
            )
        else:
            QMessageBox.information(
                self, "完成",
                f"报告已生成：\n{result.output_path}\n\n共 {result.total} 张，用时 {result.elapsed:.1f} 秒。",
            )

    def failed(self, message: str):
        self._set_running(False)
        self.status.setText("生成失败。")
        self.append_log(message, level="error")
        QMessageBox.critical(self, "生成失败", message)

    def cancelled(self):
        self._set_running(False)
        self.status.setText("已取消，临时文件已清理。")
        self.append_log("任务已取消。")

    @pyqtSlot()
    def on_thread_finished(self):
        self.thread = None
        self.worker = None

    # ------------------------------------------------------------ 打开

    def _refresh_log_button(self) -> None:
        """没有可用日志目录时把按钮禁掉，避免点了没反应。"""
        paths = log_paths()
        self.log_button.setEnabled(bool(paths and paths.directory.is_dir()))
        if paths:
            self.log_button.setToolTip(
                f"本次运行日志：{paths.latest}\n按日期归档：{paths.directory}")

    def open_logs(self) -> None:
        """打开日志目录（latest.log / debug.log / 按日期归档都在里面）。"""
        paths = log_paths()
        if paths and paths.directory.is_dir():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(paths.directory)))
            return
        QMessageBox.information(self, "日志", "当前没有可用的日志目录。")

    def open_report(self):
        if self.result and self.result.output_path.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.result.output_path.resolve())))

    def open_folder(self):
        target = None
        if self.result and self.result.output_path.exists():
            target = self.result.output_path.parent
        elif self.source.text().strip():
            candidate = Path(self.source.text().strip())
            target = candidate if candidate.is_dir() else candidate.parent
        if target and target.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(target.resolve())))

    # ------------------------------------------------------------ 设置持久化

    def save_settings(self, source: Path, output: Path) -> None:
        self.settings.setValue("source", str(source))
        self.settings.setValue("output", str(output))
        self.settings.setValue("last_dir", self.last_dir)
        self.settings.setValue("sort", self.sort_box.currentData())
        self.settings.setValue("thumbnails", self.thumbnails_box.isChecked())
        self.settings.setValue("recursive", self.recursive_box.isChecked())
        self.settings.setValue("group_by_date", self.group_box.isChecked())
        self.settings.setValue("incremental", self.incremental_box.isChecked())
        self.settings.setValue("map_provider", self.map_box.currentData())
        self.settings.setValue("fields", list(self.selected_fields))
        self.settings.setValue("dial_sound", self.sound_box.isChecked())

    def closeEvent(self, event) -> None:  # noqa: N802 - Qt 命名
        self.settings.setValue("geometry", self.saveGeometry())
        self._stop_theme_transition()      # 窗口都要关了，别让过渡定时器再铺样式
        self._stop_panel_animations()      # 抽屉/日志动画同理，悬空动画会直接把进程搞崩
        if self.worker is not None:
            self.worker.cancel()
        # 只 cancel 不够：QThread 还在跑就被销毁会触发 "QThread: Destroyed while thread is
        # still running" 直接把进程带走。这里等它收尾；quit() 是线程安全的，不依赖主线程
        # 事件循环去投递 worker 的 cancelled → thread.quit 信号。
        thread = self.thread
        if thread is not None and thread.isRunning():
            thread.quit()
            if not thread.wait(CLOSE_WAIT_MS):
                thread.terminate()        # 兜底：绝不让运行中的线程被销毁
                thread.wait(1000)
        super().closeEvent(event)


def _display_line() -> str:
    """显示缩放与字体 —— 界面错位、方块字那两个坑都跟它有关。

    只在 GUI 侧记：命令行没有"显示"这回事。
    """
    try:
        parts: list[str] = []
        screen = QApplication.primaryScreen()
        if screen is not None:
            size = screen.size()
            parts.append(f"{size.width()}×{size.height()}")
            dpi = screen.logicalDotsPerInch()
            if dpi:
                parts.append(f"{dpi:.0f} DPI")
            ratio = screen.devicePixelRatio()
            if ratio:
                parts.append(f"缩放 {ratio:.0%}")
        font = resolve_ui_font()
        parts.append(f"字体 {font}" if font else "字体 未解析（会显示方块）")
        return " · ".join(parts)
    except Exception:                       # noqa: BLE001 - 环境信息绝不影响启动
        return ""


def build_ui_font(base: QFont | None = None) -> QFont:
    """应用级字体：解析出的中文字体族 + 一个**合法**的字号。

    ``QFont.pointSizeF()`` 在基础字体只设了像素字号时返回 ``-1.0`` —— 它是真值，
    以前写的 ``pointSizeF() or 9.0`` 兜不住，会把 ``-1`` 原样设回去。
    """
    family = resolve_ui_font() or (base.family() if base is not None else "")
    font = QFont(family)
    point_size = base.pointSizeF() if base is not None else -1.0
    font.setPointSizeF(point_size if point_size > 0 else 9.0)
    return font


def main() -> int:
    app = QApplication(sys.argv)
    # 主题不在这里设 —— MainWindow.__init__ 末尾会调 apply_theme()，
    # 那里能同时处理 QSS 和自绘拨盘的配色，启动与切换走同一条路径。

    # 运行日志：latest.log（本次）/ debug.log（含 DEBUG）/ 按日期归档
    paths = setup_logging()
    logger = get_logger("gui")
    logger.info("=" * 62)
    logger.info("%s %s 启动（图形界面）", APP_NAME, APP_VERSION)
    logger.info("日志目录：%s", paths.directory if paths else "不可用")
    logger.info("环境：%s", environment_line())
    logger.info("显示：%s", _display_line())

    # 全局字体：Qt6 不再附带字体，某些环境里它甚至枚举不到系统字体
    # （实测离屏渲染时所有控件都会退化成方块）。这里显式解析一个中文字体并
    # 设成应用级字体，避免"标签正常但输入框是方块"这类局部失效。
    app.setFont(build_ui_font(app.font()))

    # 应用级图标：窗口左上角、任务栏、Alt-Tab 都用它。
    # 必须在创建窗口之前设置；设成应用级就不必给每个窗口单独设。
    icon_file = app_icon_path()
    if icon_file:
        app.setWindowIcon(QIcon(str(icon_file)))

    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
