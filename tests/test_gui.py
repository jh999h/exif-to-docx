"""图形界面测试：离屏运行，验证启动、拖放、完成与取消。

运行方式与其它测试相同：``python -m unittest discover -s tests``。
没有安装 PyQt6 时自动跳过。
"""

from __future__ import annotations

import os
import shutil
import sys
import time
import unittest
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from process_utils import create_temp_dir  # noqa: E402

try:
    from PyQt6.QtCore import QMimeData, QUrl
    from PyQt6.QtGui import QIcon
    from PyQt6.QtWidgets import QApplication, QMessageBox

    import exif_to_docx_gui as gui

    PYQT_AVAILABLE = True
except Exception:  # noqa: BLE001 - 没装 PyQt6 时跳过整个文件
    PYQT_AVAILABLE = False


class DropEventStub:
    """只实现代码用到的那两个方法。"""

    def __init__(self, path: Path):
        self._mime = QMimeData()
        self._mime.setUrls([QUrl.fromLocalFile(str(path))])
        self.accepted = False

    def mimeData(self):
        return self._mime

    def acceptProposedAction(self):
        self.accepted = True


@unittest.skipUnless(PYQT_AVAILABLE, "未安装 PyQt6")
class GuiTests(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.workdir = create_temp_dir("exif_gui_test_")
        cls.photos = cls.workdir / "photos"
        cls.photos.mkdir()
        from test_reports import write_photo

        for index in range(3):
            write_photo(cls.photos / f"照片_{index}.jpg", (900, 600), (20 * index, 90, 160),
                        date=f"2023:06:0{index + 1} 09:00:00")
        # 弹窗会阻塞离屏测试，这里替换成记录调用
        cls.popups: list[tuple[str, str]] = []
        for name in ("information", "warning", "critical"):
            setattr(QMessageBox, name, staticmethod(
                lambda *args, _name=name, **kwargs: cls.popups.append((_name, str(args[2] if len(args) > 2 else "")))
            ))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.workdir, ignore_errors=True)

    def wait_for(self, window, timeout: float = 120.0) -> None:
        deadline = time.monotonic() + timeout
        while window.thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.02)
        self.assertIsNone(window.thread, "后台线程没有在超时前结束")

    def test_window_defaults(self):
        window = gui.MainWindow()
        self.assertIn("EXIF", window.windowTitle())
        self.assertTrue(window.acceptDrops(), "窗口需要接受拖放")
        self.assertTrue(window.output.text())
        self.assertFalse(window.open_button.isEnabled())
        self.assertFalse(window.stop_button.isEnabled())
        window.close()

    def test_idle_bar_only_shows_primary_and_log_buttons(self):
        """按钮栏平时只留主按钮 + 日志按钮；停止 / 打开报告等不占位置。"""
        window = gui.MainWindow()
        try:
            self.assertFalse(window.start_button.isHidden())
            self.assertTrue(window.stop_button.isHidden(), "没在运行就不该出现停止按钮")
            self.assertTrue(window.open_button.isHidden(), "还没完成就不该出现打开报告")
            self.assertTrue(window.folder_button.isHidden())
            self.assertFalse(window.log_button.isHidden())
            self.assertFalse(window.log_toggle.isHidden())
            self.assertEqual(window.log_button.text(), "日志目录")
            self.assertEqual(window.log_toggle.text(), "展开日志")
        finally:
            window.close()

    def test_buttons_appear_by_run_state(self):
        """运行中才出现停止；完成后换成打开报告 / 打开文件夹；再开新任务又收起。"""
        from exif_core import ReportResult

        window = gui.MainWindow()
        try:
            window._set_running(True)
            self.assertFalse(window.stop_button.isHidden())
            self.assertTrue(window.stop_button.isEnabled())
            self.assertTrue(window.open_button.isHidden())
            self.assertTrue(window.folder_button.isHidden())

            output = self.workdir / "state.docx"
            output.write_bytes(b"x")
            window.result = ReportResult(output_path=output, total=1, succeeded=1)
            window._set_running(False)
            self.assertTrue(window.stop_button.isHidden())
            self.assertFalse(window.open_button.isHidden())
            self.assertFalse(window.folder_button.isHidden())
            self.assertTrue(window.open_button.isEnabled())
            self.assertTrue(window.folder_button.isEnabled())

            # 开始下一轮时，上一轮的报告按钮要收起来
            window.result = None
            window._set_running(True)
            self.assertTrue(window.open_button.isHidden())
            self.assertTrue(window.folder_button.isHidden())
        finally:
            window.close()

    def test_dial_stays_square_and_inside_card_when_window_resizes(self):
        """回归：窗口缩小 / 展开日志时，拨盘不能被布局压扁，也不能被卡片裁掉。

        用和正式启动一样的应用字体来跑 —— 默认离屏字体量出来的行高偏矮，
        会漏掉真实环境里"标签更高把卡片挤出窗口"的情况。
        """
        window = gui.MainWindow()
        original_font = self.app.font()
        original = window.settings.value("log_visible")
        try:
            self.app.setFont(gui.build_ui_font(original_font))
            window.show()
            card = window.format_dial.parentWidget()
            for log_visible in (False, True):
                window._set_log_visible(log_visible, animate=False)
                for size in ((900, 660), (720, 630),
                             (window.minimumWidth(), window.minimumHeight())):
                    window.resize(*size)
                    self.app.processEvents()
                    self.assertEqual(
                        (window.format_dial.width(), window.format_dial.height()),
                        (gui.DIAL_SIZE, gui.DIAL_SIZE),
                        f"拨盘被压扁了：窗口 {size}，日志 {'展开' if log_visible else '收起'}")
                    self.assertTrue(
                        card.rect().contains(window.format_dial.geometry()),
                        "拨盘超出了格式卡片边界："
                        f"窗口 {size}，日志 {'展开' if log_visible else '收起'}，"
                        f"拨盘 {window.format_dial.geometry()}，卡片 {card.rect()}")
                if log_visible:
                    self.assertGreaterEqual(window.log.height(), gui.LOG_MIN_HEIGHT)
        finally:
            self.app.setFont(original_font)
            window.settings.setValue("log_visible", original)
            window.close()

    def test_progress_text_has_its_own_line(self):
        """进度条不放字；当前文件 + 百分比单独一行，工具状态另起一行。"""
        window = gui.MainWindow()
        try:
            self.assertFalse(window.progress.isTextVisible())
            self.assertTrue(window.tool_label.text().startswith("ExifTool："))
            self.assertNotIn("ExifTool", window.status.text(),
                             "进度文字里不该再混着工具状态")
            window.started_at = time.monotonic()
            window.on_progress("读取信息", 38, 100,
                               "IMG_0042.jpg: 2023:06:01 / 相机 / 镜头 / 焦距: 50mm / GPS: 空, 空")
            self.assertEqual(window.progress.maximum(), 100)
            self.assertEqual(window.progress.value(), 38)
            text = window.status.text()
            self.assertIn("IMG_0042.jpg", text)
            self.assertIn("38 / 100", text)
            self.assertIn("38%", text)
        finally:
            window.close()

    def test_format_description_follows_dial(self):
        """拨盘右侧格式名下方要跟着换说明小字。"""
        from format_dial import DIAL_DESCRIPTIONS, DIAL_FORMATS

        window = gui.MainWindow()
        try:
            index = next(i for i, item in enumerate(DIAL_FORMATS) if item[3] == ".xlsx")
            window.format_dial._commit(index, audible=False)
            self.assertEqual(window.format_label.text(), "Excel 工作簿")
            self.assertEqual(window.format_desc.text(), DIAL_DESCRIPTIONS[".xlsx"])
            self.assertTrue(all(DIAL_DESCRIPTIONS.get(item[3]) for item in DIAL_FORMATS),
                            "五个格式都要有说明小字")
        finally:
            window.close()

    def test_drop_sets_source(self):
        window = gui.MainWindow()
        event = DropEventStub(self.photos)
        self.assertIsNotNone(window._dropped_path(event))
        window.dropEvent(event)
        self.assertEqual(Path(window.source.text()), self.photos)
        self.assertTrue(event.accepted)
        window.close()

    def test_field_dialog_selection(self):
        dialog = gui.FieldDialog(None, ("name", "iso"))
        self.assertEqual(dialog.selected_fields(), ("name", "iso"))
        dialog.set_all(("name", "date", "camera"))
        self.assertEqual(dialog.selected_fields(), ("name", "date", "camera"))

    def test_thumbnail_switch_syncs_with_fields(self):
        """“生成缩略图”开关与字段里的“缩略图”列必须一致，否则会白跑一遍缩略图。"""
        window = gui.MainWindow()
        window.thumbnails_box.setChecked(False)
        self.assertNotIn("thumbnail", window.selected_fields)
        options = window.current_options()
        self.assertFalse(options.thumbnails and "thumbnail" in options.fields)
        window.thumbnails_box.setChecked(True)
        self.assertIn("thumbnail", window.selected_fields)
        window.close()

    def test_fields_panel_is_a_drawer(self):
        """"报告字段…"开的是右侧抽屉，不是模态弹窗 —— 勾字段时要能看见主界面。

        （动画是异步的，所以这里走 ``animate=False`` 那条同步路径来断言状态。）
        """
        window = gui.MainWindow()
        try:
            self.assertFalse(window.is_fields_panel_open())
            window._set_fields_panel_visible(True, animate=False)
            self.assertTrue(window.is_fields_panel_open())
            self.assertEqual(window.fields_panel.width(), gui.FIELDS_PANEL_WIDTH)
            window._set_fields_panel_visible(False, animate=False)
            self.assertFalse(window.is_fields_panel_open())
            self.assertTrue(window.fields_panel.isHidden())
        finally:
            window.close()

    def test_applying_field_selection_updates_options(self):
        """抽屉里点"完成"才应用；一个字段都没勾时退回默认字段。"""
        window = gui.MainWindow()
        try:
            window._set_fields_panel_visible(True, animate=False)
            window.fields_selector.set_all(("name", "iso"))
            window.apply_field_selection()
            self.assertEqual(set(window.selected_fields), {"name", "iso"})
            self.assertNotIn("thumbnail", window.selected_fields)
            self.assertFalse(window.thumbnails_box.isChecked(), "缩略图列没了，开关也该跟着关")
            self.assertFalse(window.is_fields_panel_open(), "点完成之后抽屉要收起来")
            self.assertEqual(set(window.current_options().fields), {"name", "iso"})

            window.fields_selector.set_all(())
            window.apply_field_selection()
            self.assertEqual(window.selected_fields, gui.DEFAULT_FIELDS, "一个都不勾要退回默认")
        finally:
            window.close()

    def test_log_area_can_collapse(self):
        """日志区默认收起、可以展开（以前它常驻占满下半屏）。"""
        window = gui.MainWindow()
        original = window.settings.value("log_visible")
        try:
            window._set_log_visible(False, animate=False)
            self.assertFalse(window.is_log_visible())
            window._set_log_visible(True, animate=False)
            self.assertTrue(window.is_log_visible())
            self.assertEqual(window.log.maximumHeight(), gui.LOG_EXPANDED_HEIGHT)
            window._set_log_visible(False, animate=False)
            self.assertTrue(window.log.isHidden())
        finally:
            window.settings.setValue("log_visible", original)   # 别把用户设置改了
            window.close()

    def test_log_toggle_button_matches_state(self):
        """按钮是 checkable 的：点开 → 日志区可见且状态落盘；点关 → 状态也落盘。"""
        window = gui.MainWindow()
        original = window.settings.value("log_visible")
        try:
            window._set_log_visible(False, animate=False)
            window.log_toggle.setChecked(True)
            # 动画是异步的，这里只断言"意图"：控件已显示、状态已记下
            self.assertFalse(window.log.isHidden())
            self.assertEqual(str(window.settings.value("log_visible")).lower(), "true")
            window.log_toggle.setChecked(False)
            self.assertEqual(str(window.settings.value("log_visible")).lower(), "false")
        finally:
            window.settings.setValue("log_visible", original)
            window.close()

    def test_full_run_produces_report(self):
        window = gui.MainWindow()
        target = self.workdir / "gui_report.xlsx"
        window.source.setText(str(self.photos))
        window.output.setText(str(target))
        window.thumbnails_box.setChecked(True)
        window.start()
        self.assertTrue(window.stop_button.isEnabled())
        self.wait_for(window)
        self.assertIsNotNone(window.result)
        self.assertTrue(target.exists())
        self.assertEqual(window.result.total, 3)
        self.assertTrue(window.open_button.isEnabled())
        self.assertIn("完成", window.status.text())
        window.close()

    def test_stop_cancels_run(self):
        window = gui.MainWindow()
        window.source.setText(str(self.photos))
        window.output.setText(str(self.workdir / "cancelled.docx"))
        window.start()
        window.stop()
        self.wait_for(window)
        self.assertIsNone(window.result)
        self.assertIn("取消", window.status.text())
        window.close()

    def pump(self, milliseconds: float) -> None:
        """让事件循环跑一小段时间（给 QPropertyAnimation 用）。"""
        deadline = time.monotonic() + milliseconds / 1000.0
        while time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.005)

    def test_empty_source_shows_error_and_does_not_start(self):
        """回归：空输入框不能变成 Path("")（= 当前目录）然后递归扫描整个工作目录。"""
        for text in ("", "   "):
            window = gui.MainWindow()
            try:
                self.popups.clear()
                window.source.setText(text)
                window.start()
                self.assertIsNone(window.thread, "空路径不该启动后台任务")
                self.assertIsNone(window.worker)
                self.assertTrue(
                    any(name == "critical" and "照片" in message for name, message in self.popups),
                    f"应弹出输入错误提示，实际：{self.popups}")
            finally:
                window.close()

    def test_running_disables_all_option_controls(self):
        """任务运行期间所有会改变本次任务结果的选项都要禁用（包括“增量模式”）。"""
        window = gui.MainWindow()
        try:
            window._set_running(True)
            for widget in (window.source, window.output, window.format_dial, window.sound_box,
                           window.sort_box, window.thumbnails_box, window.recursive_box,
                           window.group_box, window.incremental_box, window.map_box,
                           window.fields_button):
                self.assertFalse(widget.isEnabled(), "运行期间该控件应当禁用")
            self.assertFalse(window.start_button.isEnabled())
            self.assertTrue(window.stop_button.isEnabled())
            window._set_running(False)
            self.assertTrue(window.incremental_box.isEnabled())
            self.assertTrue(window.start_button.isEnabled())
        finally:
            window.close()

    def test_closing_window_waits_for_worker_thread(self):
        """回归：关窗口时不能只 cancel 就走 —— QThread 还在跑就被销毁会直接崩进程。"""
        import threading

        import report_worker

        entered = threading.Event()

        def slow_report(source, output, options, *, progress=None, should_cancel=None):
            entered.set()
            while not (should_cancel and should_cancel()):
                time.sleep(0.01)
            time.sleep(0.15)            # 模拟取消后的收尾清理
            raise report_worker.ReportCancelled()

        original = report_worker.build_report
        report_worker.build_report = slow_report
        window = gui.MainWindow()
        try:
            window.source.setText(str(self.photos))
            window.output.setText(str(self.workdir / "closing.docx"))
            window.start()
            thread = window.thread
            deadline = time.monotonic() + 5
            while not entered.is_set() and time.monotonic() < deadline:
                self.app.processEvents()
                time.sleep(0.01)
            self.assertTrue(entered.is_set(), "后台任务没有启动")
            window.close()
            self.assertTrue(thread.isFinished(), "closeEvent 返回时工作线程必须已经结束")
        finally:
            report_worker.build_report = original
            self.app.processEvents()

    def test_fields_panel_reopened_mid_close_stays_open(self):
        """回归：收起动画还没跑完又点开，旧动画的 finished 不能把面板重新藏掉。"""
        window = gui.MainWindow()
        try:
            window._set_fields_panel_visible(False, animate=False)
            window._set_fields_panel_visible(True, animate=True)
            self.pump(50)
            window._set_fields_panel_visible(False, animate=True)
            self.pump(40)                       # 收起动画跑到一半
            window._set_fields_panel_visible(True, animate=True)
            self.pump(400)                      # 两个动画都早该结束了
            self.assertTrue(window.is_fields_panel_open())
            self.assertFalse(window.fields_panel.isHidden(), "面板被上一次收起的动画藏掉了")
        finally:
            window.close()

    def test_log_reopened_mid_close_stays_open(self):
        """回归：日志区收起途中又展开，旧动画结束时不能把它重新藏掉。"""
        window = gui.MainWindow()
        original = window.settings.value("log_visible")
        try:
            window._set_log_visible(True, animate=False)
            window._set_log_visible(False, animate=True)
            self.pump(40)
            window._set_log_visible(True, animate=True)
            self.pump(400)
            self.assertTrue(window.is_log_visible())
            self.assertFalse(window.log.isHidden(), "日志区被上一次收起的动画藏掉了")
            self.assertEqual(window.log.maximumHeight(), gui.LOG_EXPANDED_HEIGHT)
        finally:
            window.settings.setValue("log_visible", original)
            window.close()

    def test_ui_font_never_gets_negative_point_size(self):
        """回归：基础字体只设了像素字号时 pointSizeF() 是 -1（真值），不能原样设回去。"""
        from PyQt6.QtGui import QFont

        pixel_sized = QFont()
        pixel_sized.setPixelSize(14)
        self.assertEqual(pixel_sized.pointSizeF(), -1.0)
        font = gui.build_ui_font(pixel_sized)
        self.assertGreater(font.pointSizeF(), 0)

        normal = QFont()
        normal.setPointSizeF(10.5)
        self.assertAlmostEqual(gui.build_ui_font(normal).pointSizeF(), 10.5)


@unittest.skipUnless(PYQT_AVAILABLE, "未安装 PyQt6")
class IconTests(unittest.TestCase):
    """回归：运行时的窗口 / 任务栏图标。

    这跟 exe 文件在资源管理器里的图标是两码事——那个是 EXE 资源（PyInstaller 的
    ``icon=`` 写入的），而任务栏和窗口左上角取的是 Qt 的 ``setWindowIcon``。
    这里没有设过，所以任务栏一直是空白。
    """

    def test_app_icon_loads_with_all_sizes(self):
        from process_utils import app_icon_path

        icon_path = app_icon_path()
        self.assertIsNotNone(icon_path, "找不到 assets/icon.ico（打包时也不会带进包里）")
        self.assertTrue(icon_path.is_file())

        icon = QIcon(str(icon_path))
        self.assertFalse(icon.isNull(), "QIcon 无法加载 .ico")
        sizes = sorted(size.width() for size in icon.availableSizes())
        # 16 给任务栏、256 给"大图标"视图，两头都得有
        self.assertIn(16, sizes, f"ico 缺少 16px：{sizes}")
        self.assertIn(256, sizes, f"ico 缺少 256px：{sizes}")
        self.assertGreaterEqual(len(sizes), 5, f"ico 里的尺寸太少：{sizes}")

    def test_icon_is_applied_to_application(self):
        """main() 里会调 setWindowIcon；这里确认应用级图标确实生效。"""
        from process_utils import app_icon_path

        application = QApplication.instance() or QApplication([])
        icon_path = app_icon_path()
        application.setWindowIcon(QIcon(str(icon_path)))
        applied = application.windowIcon()
        self.assertFalse(applied.isNull(), "应用级图标没设上")
        self.assertIn(32, sorted(size.width() for size in applied.availableSizes()))


@unittest.skipUnless(PYQT_AVAILABLE, "未安装 PyQt6")
class FormatDialTests(unittest.TestCase):
    """输出格式拨盘：档位顺序、吸附、信号与静音。"""

    def setUp(self):
        self.app = QApplication.instance() or QApplication([])

    def test_five_formats_in_order(self):
        """档位顺序 = 尼康 D5300 转盘的**顺时针物理排列**。

        数组下标递增就是顺时针（见 ``_angle_for``），所以排出来是
        AUTO → P → S → A → M，对到输出格式是 PDF → Word → Excel → CSV → JSON。

        ⚠️ 这条**曾经写反**（早先排成 `M → A → S → P → AUTO`）。依据是用户拍的
        真机照片（项目根目录 ``IMG_4981.JPG``，2026-10-12）：照片里 AUTO 在盘面
        正下方，从它顺时针依次是 P → S → A → M。改顺序时这条断言必须跟着改 ——
        它就是"数组顺序 = 顺时针物理顺序"这个约定的哨兵。
        """
        from format_dial import DIAL_FORMATS, FormatDial

        self.assertEqual([item[0] for item in DIAL_FORMATS],
                         ["AUTO", "P", "S", "A", "M"])
        self.assertEqual([item[3] for item in DIAL_FORMATS],
                         [".pdf", ".docx", ".xlsx", ".csv", ".json"])

        # 从 AUTO **顺时针**数一档应当是 P —— 这条直接盯住真机的方向
        auto = next(i for i, item in enumerate(DIAL_FORMATS) if item[0] == "AUTO")
        self.assertEqual(DIAL_FORMATS[(auto + 1) % len(DIAL_FORMATS)][3], ".docx")

        # 裸构造停在 AUTO（相机拨盘的默认位置）
        self.assertEqual(FormatDial().current_suffix(), ".pdf")

    def test_commit_snaps_exactly_onto_detent(self):
        """多段开关的本质：一定停在某个档位上，不会卡在两档之间。"""
        from format_dial import DIAL_FORMATS, FormatDial

        dial = FormatDial()
        for index in range(len(DIAL_FORMATS)):
            dial._commit(index, audible=False)
            self.assertEqual(dial.current_suffix(), DIAL_FORMATS[index][3])
            self.assertAlmostEqual(dial._angle, dial._angle_for(index), places=6)

    def test_commit_wraps_around(self):
        """``_commit`` 收的是**绝对下标**（内部取模），越界要绕回。"""
        from format_dial import FormatDial

        dial = FormatDial()                                  # 默认 AUTO = 下标 0
        dial._commit(5, audible=False)
        self.assertEqual(dial.current_suffix(), ".pdf")      # 5 % 5 = 0 → AUTO
        dial._commit(-1, audible=False)
        self.assertEqual(dial.current_suffix(), ".json")     # -1 % 5 = 4 → M
        dial._commit(-2, audible=False)
        self.assertEqual(dial.current_suffix(), ".csv")      # -2 % 5 = 3 → A

    def test_signal_only_on_real_change(self):
        from format_dial import FormatDial

        seen: list[str] = []
        dial = FormatDial()                                  # 默认 AUTO，所以这里要拨到别的档
        dial.formatChanged.connect(seen.append)
        dial._commit(1, audible=False)                       # 下标 1 = P
        self.assertEqual(seen, [".docx"])
        dial._commit(1, audible=False)      # 同一档再点一次不该重复发信号
        self.assertEqual(seen, [".docx"])

    def test_set_current_suffix_is_silent(self):
        """这条性质是主窗口防止"路径框 <-> 拨盘"死循环的基础。"""
        from format_dial import FormatDial

        seen: list[str] = []
        dial = FormatDial()
        dial.formatChanged.connect(seen.append)
        self.assertTrue(dial.set_current_suffix(".xlsx"))
        self.assertEqual(dial.current_suffix(), ".xlsx")
        self.assertEqual(seen, [], "set_current_suffix 不应发出信号")
        self.assertFalse(dial.set_current_suffix(".nope"))

    def test_keyboard_switching(self):
        """键盘可用（无障碍）：方向键 / Home / End / 数字键。"""
        from PyQt6.QtCore import QEvent, Qt
        from PyQt6.QtGui import QKeyEvent

        from format_dial import FormatDial

        dial = FormatDial()

        def press(key):
            dial.keyPressEvent(QKeyEvent(QEvent.Type.KeyPress, key,
                                         Qt.KeyboardModifier.NoModifier))

        press(Qt.Key.Key_Right)
        self.assertEqual(dial.current_suffix(), ".docx")     # 默认 AUTO(0) 往右一档 = P
        press(Qt.Key.Key_Left)
        self.assertEqual(dial.current_suffix(), ".pdf")      # 回到 AUTO
        press(Qt.Key.Key_End)
        self.assertEqual(dial.current_suffix(), ".json")     # 最后一档 = M
        press(Qt.Key.Key_Home)
        self.assertEqual(dial.current_suffix(), ".pdf")      # 第一档 = AUTO
        press(Qt.Key.Key_3)
        self.assertEqual(dial.current_suffix(), ".xlsx")     # 第三档 = S

    def test_mute_roundtrip(self):
        from format_dial import FormatDial

        dial = FormatDial()
        dial.set_muted(True)
        self.assertTrue(dial.is_muted())
        dial.set_muted(False)
        self.assertFalse(dial.is_muted())

    # ------------------------------------------------------------ 真实鼠标事件
    #
    # 之前只测了内部方法（_advance_inertia / _estimate_velocity / _commit），
    # 而"按下 → 拖动 → 松手"这段是把它们串起来的地方 —— 真改坏了，测试不会红。
    # 这里用 QMouseEvent + sendEvent 走**真实的事件入口**（QTest.mouseMove 在
    # offscreen 平台下不保证真的发 move，所以不用它）。

    @staticmethod
    def _send_mouse(dial, kind, x: float, y: float) -> None:
        from PyQt6.QtCore import QPointF, Qt
        from PyQt6.QtGui import QMouseEvent
        from PyQt6.QtWidgets import QApplication

        event = QMouseEvent(kind, QPointF(x, y),
                            Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton,
                            Qt.KeyboardModifier.NoModifier)
        QApplication.sendEvent(dial, event)

    def test_real_mouse_drag_rotates_and_snaps(self):
        """真实鼠标：12 点按下 → 拖到 3 点（顺时针 90°）→ 松手，必须换档并精确吸附。"""
        from PyQt6.QtCore import QEvent

        from format_dial import FormatDial

        dial = FormatDial()
        dial.set_muted(True)
        dial.resize(200, 200)          # 中心 (100,100)，半径 98

        before = dial.current_suffix()
        self._send_mouse(dial, QEvent.Type.MouseButtonPress, 100, 40)
        self._send_mouse(dial, QEvent.Type.MouseMove, 150, 90)
        self._send_mouse(dial, QEvent.Type.MouseMove, 160, 100)
        self._send_mouse(dial, QEvent.Type.MouseButtonRelease, 160, 100)

        self.assertNotEqual(dial.current_suffix(), before, "顺时针拖 90° 至少该换一档")
        self.assertAlmostEqual(
            dial._angle, dial._angle_for(dial._index), places=6,
            msg="松手必须精确落在档位角上（多段开关的本质）")

    def test_clockwise_drag_turns_the_dial_clockwise_and_snaps_to_dial_detent(self):
        """回归两处：

        1. 顺时针拖指针时盘面也要顺时针转（以前方向相反）；
        2. 慢慢松手时吸附到**盘面当前**正对标记的那一档，而不是指针绝对角度
           最近的那一档（以前会跳到无关档位）。
        """
        from PyQt6.QtCore import QEvent, QPointF

        from format_dial import DIAL_FORMATS, MARK_ANGLE, FormatDial, shortest_delta

        dial = FormatDial()
        dial.set_muted(True)
        dial.resize(200, 200)          # 中心 (100,100)

        def screen_angles():
            spin = MARK_ANGLE - dial._angle
            return [(spin + dial._angle_for(i)) % 360.0 for i in range(len(DIAL_FORMATS))]

        before = screen_angles()
        # 12 点按下 → 拖到 3 点：指针顺时针转了 90°
        self._send_mouse(dial, QEvent.Type.MouseButtonPress, 100, 40)
        self._send_mouse(dial, QEvent.Type.MouseMove, 130, 70)
        self._send_mouse(dial, QEvent.Type.MouseMove, 160, 100)
        after = screen_angles()
        for index, (old, new) in enumerate(zip(before, after)):
            self.assertAlmostEqual(shortest_delta(old, new), 90.0, places=6,
                                   msg=f"第 {index} 档没有跟着指针顺时针转 90°")

        expected = dial._active_index_for(dial._angle)
        # 指针停在 3 点方向（0°）：它"最近"的档位和盘面正对标记的档位并不是同一个
        pointer_index = dial._active_index_for(dial._pointer_angle(QPointF(160, 100)))
        self.assertNotEqual(expected, pointer_index,
                            "这个用例要能区分“按盘面角度”和“按指针角度”，两者不该相同")
        self._send_mouse(dial, QEvent.Type.MouseButtonRelease, 160, 100)
        self.assertEqual(dial._index, expected, "松手应吸附到盘面当前正对标记的那一档")
        self.assertEqual(dial.current_suffix(), DIAL_FORMATS[expected][3])
        self.assertAlmostEqual(dial._angle, dial._angle_for(expected), places=6)

    def test_clicking_the_hub_advances_one_detent(self):
        """点轴心 = 按一下旋钮：直接跳一档。"""
        from PyQt6.QtCore import QEvent

        from format_dial import FormatDial

        dial = FormatDial()
        dial.set_muted(True)
        dial.resize(200, 200)
        before = dial.current_suffix()
        self._send_mouse(dial, QEvent.Type.MouseButtonPress, 100, 100)
        self.assertNotEqual(dial.current_suffix(), before)

    def test_drag_outside_the_hub_does_not_commit_immediately(self):
        """按住盘面（非轴心）时不该立刻定档 —— 要等松手/惯性。"""
        from PyQt6.QtCore import QEvent

        from format_dial import FormatDial

        dial = FormatDial()
        dial.set_muted(True)
        dial.resize(200, 200)
        before = dial.current_suffix()
        self._send_mouse(dial, QEvent.Type.MouseButtonPress, 100, 40)
        self.assertEqual(dial.current_suffix(), before, "刚按下不该换档")
        self.assertTrue(dial._dragging)


    # ------------------------------------------------------------ 松手惯性

    def _spin_down(self, dial, step: float = 1.0 / 60.0, limit: int = 600) -> float:
        """同步把惯性推进到停下，返回**净转角**（带符号，度）。

        直接喂 dt 而不是 sleep 等 QTimer：测试要的是**确定性**，
        等真实定时器既慢又会随机器负载飘。

        返回的是逐帧累加的角度，不能用"首尾角度的最短差"代替 ——
        甩得狠时能滑过一整圈，最短差会把 434° 缩成 72°。
        """
        from format_dial import shortest_delta

        total = 0.0
        previous = dial._angle
        frames = 0
        try:
            while frames < limit:
                moving = dial._advance_inertia(step)
                total += shortest_delta(previous, dial._angle)
                previous = dial._angle
                frames += 1
                if not moving:
                    break
        finally:
            dial._halt_inertia()          # _fling 真的启过定时器，收尾务必停掉
        self.assertLess(frames, limit, "惯性没有在预期帧数内停下来")
        return total

    def test_fling_slides_further_when_faster(self):
        """惯性最直观的一条性质：甩得越快，滑过的角度越大。"""
        from format_dial import FormatDial

        def travel(velocity: float) -> float:
            dial = FormatDial()
            dial.set_muted(True)
            dial._fling(velocity)
            return abs(self._spin_down(dial))

        slow, fast = travel(150.0), travel(1200.0)
        self.assertGreater(fast, slow + 72.0,
                           f"快甩至少要能多滑过一个档位（{fast:.1f}° vs {slow:.1f}°）")

    def test_fling_always_lands_on_a_detent(self):
        """惯性**不能破坏**多段开关的本质：不管怎么甩，最后精确停在档位上。

        顺带守住一条：滑行途中不发 ``formatChanged`` —— 否则主窗口的输出路径
        会跟着一档一档地跳。
        """
        from format_dial import FormatDial, shortest_delta

        for velocity in (80.0, -80.0, 300.0, -900.0, 5000.0, -5000.0):
            dial = FormatDial()
            dial.set_muted(True)
            seen: list[str] = []
            dial.formatChanged.connect(seen.append)
            dial._fling(velocity)
            self._spin_down(dial)

            self.assertFalse(dial.is_flinging(), f"甩完还在转：{velocity}")
            self.assertAlmostEqual(
                shortest_delta(dial._angle, dial._angle_for(dial._index)), 0.0, places=6,
                msg=f"没落在档位角上（速度 {velocity}）")
            self.assertLessEqual(len(seen), 1, f"滑行途中反复发了信号：{seen}")

    def test_grabbing_the_dial_stops_the_fling(self):
        """手重新按住拨盘必须立刻刹住，而且停在合法的档位上。"""
        from format_dial import FormatDial, shortest_delta

        dial = FormatDial()
        dial.set_muted(True)
        dial._fling(900.0)
        for _ in range(10):
            dial._advance_inertia(1.0 / 60.0)
        self.assertTrue(dial.is_flinging())

        dial.stop_inertia()
        self.assertFalse(dial.is_flinging())
        self.assertAlmostEqual(shortest_delta(dial._angle, dial._angle_for(dial._index)),
                               0.0, places=6)

    def test_velocity_estimate_uses_a_short_recent_window(self):
        """松手速度取"最近 120 ms 的平均"，不是最后两个事件之间的瞬时值。"""
        from format_dial import FormatDial

        dial = FormatDial()
        dial.set_muted(True)
        # 样本时间戳是相对的：估算只看样本之间的时间差
        dial._move_samples = [(0.0, 0.0), (0.40, 0.0), (0.46, 36.0)]
        # 若把 0.40 之前的也算进来，会得到 36/0.46 ≈ 78；取窗口内应为 36/0.06 = 600
        self.assertAlmostEqual(dial._estimate_velocity(), 600.0, delta=1.0)

        # 只有一个样本落在窗口里（等于没动）→ 不该算出一个凭空的速度
        dial._move_samples = [(0.0, 0.0), (0.5, 180.0)]
        self.assertAlmostEqual(dial._estimate_velocity(), 0.0, places=6)

        # 跨越 0°/360° 时要走最短路径，不能算成"倒着转一圈"
        dial._move_samples = [(0.0, 350.0), (0.1, 10.0)]
        self.assertAlmostEqual(dial._estimate_velocity(), 200.0, delta=1.0)

    def test_theme_mix_blends_the_plate(self):
        """盘面是自绘的：主题过渡时必须跟着渐变，否则全界面在渐变只有它跳。"""
        from format_dial import DIAL_PALETTE, FormatDial, mix_color

        dial = FormatDial()
        dial.set_theme_mix(1.0)
        self.assertTrue(dial.is_dark())
        self.assertAlmostEqual(dial.theme_mix(), 1.0, places=6)

        dial.set_theme_mix(0.0)
        self.assertFalse(dial.is_dark())
        self.assertEqual(dial._plate, DIAL_PALETTE["light"]["plate"])

        dial.set_theme_mix(0.5)                      # 过渡中的一帧
        expected = mix_color(DIAL_PALETTE["light"]["plate"],
                             DIAL_PALETTE["dark"]["plate"], 0.5)
        self.assertEqual(dial._plate, expected)
        self.assertNotEqual(dial._plate, DIAL_PALETTE["light"]["plate"])
        self.assertNotEqual(dial._plate, DIAL_PALETTE["dark"]["plate"])


@unittest.skipUnless(PYQT_AVAILABLE, "未安装 PyQt6")
class ThemeTransitionTests(unittest.TestCase):
    """主题切换的渐变过渡。

    QSS 里没有 CSS 那种 ``transition``，所以这一版是**自己按帧插值**：
    把两组 token 逐通道混合，一帧铺一次样式表。既然是自己算的，就得有测试守着
    "半路确实是中间色"以及"不管怎么连点，最后一定收敛到目标主题"。
    """

    def setUp(self):
        self.app = QApplication.instance() or QApplication([])

    @staticmethod
    def _force_mode(window, mode: str) -> None:
        """改主题下拉框但**不发信号**：免得测试把用户设置写进 QSettings。"""
        window.theme_box.blockSignals(True)
        window.theme_box.setCurrentIndex(window.theme_box.findData(mode))
        window.theme_box.blockSignals(False)

    def test_accent_is_amber(self):
        """强调色换成琥珀色（与拨盘尼康黄同色系），进度条加高到 6px。"""
        self.assertEqual(gui.THEME_LIGHT["accent"].upper(), "#BA7517")
        self.assertEqual(gui.THEME_DARK["accent"].upper(), "#E8A33D")
        for tokens in (gui.THEME_LIGHT, gui.THEME_DARK):
            qss = gui.build_style_sheet(tokens)
            self.assertIn(tokens["accent"], qss)
            self.assertIn("min-height: 6px", qss)
            self.assertIn("QLabel#formatDesc", qss)

    def test_blend_color(self):
        self.assertEqual(gui.blend_color("#000000", "#FFFFFF", 0.5), "#808080")
        self.assertEqual(gui.blend_color("#000000", "#FFFFFF", 0.0), "#000000")
        self.assertEqual(gui.blend_color("#000000", "#FFFFFF", 1.0), "#FFFFFF")
        self.assertEqual(gui.blend_color("#005FB8", "#005FB8", 0.7), "#005FB8")
        # 认不出来的写法原样返回：过渡只是观感，不能因此让整个界面铺不上样式
        self.assertEqual(gui.blend_color("rgb(1,2,3)", "#FFFFFF", 0.5), "rgb(1,2,3)")
        self.assertEqual(gui.blend_color("#GGGGGG", "#FFFFFF", 0.5), "#GGGGGG")

    def test_blend_tokens_makes_a_usable_middle_theme(self):
        middle = gui.blend_tokens(gui.THEME_LIGHT, gui.THEME_DARK, 0.5)
        self.assertEqual(set(middle), set(gui.THEME_LIGHT))
        self.assertEqual(set(middle), set(gui.THEME_DARK))
        for name, value in middle.items():
            self.assertRegex(value, r"^#[0-9A-F]{6}$", f"中间帧的 {name} 不是合法颜色")
        gui.build_style_sheet(middle)      # 中间帧也要能拼出完整 QSS

    def test_switching_is_a_transition_not_a_jump(self):
        window = gui.MainWindow()
        try:
            self._force_mode(window, "light")
            window.apply_theme()                     # 启动路径：立即生效，不动画
            self.assertFalse(window.is_theme_transitioning())

            window.apply_theme(animate=True)         # 已经在浅色上：没什么可渐变
            self.assertFalse(window.is_theme_transitioning())

            self._force_mode(window, "dark")
            window.apply_theme(animate=True)
            self.assertTrue(window.is_theme_transitioning(), "切换主题应当走过渡")

            window._advance_theme_transition(0.05)   # 走到半路
            self.assertNotIn(window._theme_now["bg"],
                             (gui.THEME_LIGHT["bg"], gui.THEME_DARK["bg"]),
                             "半路应当是中间色，而不是直接跳到目标色")
            self.assertGreater(window.format_dial.theme_mix(), 0.0)
            self.assertLess(window.format_dial.theme_mix(), 1.0)

            frames = 0
            while window._advance_theme_transition(1 / 60) and frames < 200:
                frames += 1
            self.assertFalse(window.is_theme_transitioning())
            self.assertEqual(window._theme_now, gui.THEME_DARK)
            self.assertAlmostEqual(window.format_dial.theme_mix(), 1.0, places=6)
            self.assertIn(gui.THEME_DARK["accent"], self.app.styleSheet())
        finally:
            window.close()

    def test_switching_again_midway_continues_from_current_colors(self):
        """连点两下切换：新过渡要从**当前半路颜色**起步，不能闪回上一个主题。"""
        window = gui.MainWindow()
        try:
            self._force_mode(window, "light")
            window.apply_theme()
            self._force_mode(window, "dark")
            window.apply_theme(animate=True)
            window._advance_theme_transition(0.05)
            midway = dict(window._theme_now)

            self._force_mode(window, "light")
            window.apply_theme(animate=True)
            self.assertTrue(window.is_theme_transitioning())
            self.assertEqual(window._theme_from, midway,
                             "新过渡应当从当前颜色起步，而不是回到深色")

            frames = 0
            while window._advance_theme_transition(1 / 60) and frames < 200:
                frames += 1
            self.assertEqual(window._theme_now, gui.THEME_LIGHT)
            self.assertAlmostEqual(window.format_dial.theme_mix(), 0.0, places=6)
        finally:
            window.close()


class DialSoundScratchTests(unittest.TestCase):
    """合成咔哒声用的临时目录不该每次构造都新建一个。

    原先 ``dial_sound`` 用的是 ``tempfile.mkdtemp()`` —— 只创建、不清理，于是
    每跑一次 GUI 测试（每构造一次 ``DialSound``）就往 %TEMP% 里留一个
    ``exif_dial_sound_xxxx``，实测攒了 87 个。
    """

    def test_scratch_directory_is_reused(self):
        from dial_sound import _scratch_directory

        first = _scratch_directory()
        second = _scratch_directory()
        self.assertEqual(first, second)
        self.assertTrue(first.is_dir())

    def test_scratch_directory_is_per_process(self):
        from dial_sound import _scratch_directory

        name = _scratch_directory().name
        self.assertTrue(name.startswith("exif_dial_sound_"))
        # 目录名带 PID，两个进程同时跑也不会互相覆盖 wav。
        self.assertTrue(name.endswith(str(os.getpid())))


if __name__ == "__main__":
    unittest.main(verbosity=2)
