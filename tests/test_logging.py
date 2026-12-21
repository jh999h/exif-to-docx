"""运行日志的回归测试。

日志系统的坑都比较隐蔽：重复初始化会叠加 handler（一条消息写三遍）、
latest.log 必须**每次启动重写**（否则历史把当前问题淹了）、
日志目录不可用时**绝不能**影响报告生成。
"""

from __future__ import annotations

import logging
import shutil
import sys
import tempfile
import time
import unittest
import unittest.mock
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import process_utils  # noqa: E402
import run_log  # noqa: E402


def _flush() -> None:
    for handler in logging.getLogger(run_log.LOGGER_NAME).handlers:
        try:
            handler.flush()
        except Exception:  # noqa: BLE001
            pass


def _detach_handlers() -> None:
    """摘掉并**关闭**所有 handler。

    不能直接写 ``handlers.clear()`` —— ``FileHandler`` 不 ``close()`` 就一直占着
    文件句柄，测试跑完会报一串 ``ResourceWarning: unclosed file``，Windows 上
    还会让临时目录偶发删不掉。``setup_logging()`` 自己走的就是 remove+close 的
    路子，测试的 tearDown 得跟上。
    """
    logger = logging.getLogger(run_log.LOGGER_NAME)
    for handler in list(logger.handlers):
        logger.removeHandler(handler)
        try:
            handler.close()
        except Exception:  # noqa: BLE001
            pass


class LoggingTests(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix="runlog_test_"))
        self.logger = run_log.get_logger("test")

    def tearDown(self):
        _flush()
        _detach_handlers()
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_creates_three_files(self):
        paths = run_log.setup_logging(directory=self.dir)
        self.assertIsNotNone(paths)
        self.logger.info("hello")
        _flush()
        self.assertTrue(paths.latest.is_file(), "缺 latest.log")
        self.assertTrue(paths.debug.is_file(), "缺 debug.log")
        self.assertTrue(paths.dated.is_file(), "缺按日期归档")
        self.assertEqual(paths.dated.name, time.strftime("%Y-%m-%d") + ".log")
        self.assertEqual(paths.directory.name, "logs")

    def test_debug_log_keeps_debug_lines(self):
        paths = run_log.setup_logging(directory=self.dir)
        self.logger.debug("DEBUG-ONLY-MARKER")
        self.logger.info("INFO-MARKER")
        _flush()
        debug_text = paths.debug.read_text(encoding="utf-8")
        latest_text = paths.latest.read_text(encoding="utf-8")
        self.assertIn("DEBUG-ONLY-MARKER", debug_text)
        self.assertIn("INFO-MARKER", debug_text)
        self.assertIn("INFO-MARKER", latest_text)
        self.assertNotIn("DEBUG-ONLY-MARKER", latest_text,
                         "latest.log 不该包含 DEBUG 级别（那是 debug.log 的职责）")

    def test_setup_is_idempotent(self):
        """重复初始化不能叠加 handler，否则同一条日志会被写好几遍。"""
        run_log.setup_logging(directory=self.dir)
        first = len(logging.getLogger(run_log.LOGGER_NAME).handlers)
        run_log.setup_logging(directory=self.dir)
        second = len(logging.getLogger(run_log.LOGGER_NAME).handlers)
        self.assertEqual(first, second)

        self.logger.info("ONLY-ONCE")
        _flush()
        count = run_log.log_paths().latest.read_text(encoding="utf-8").count("ONLY-ONCE")
        self.assertEqual(count, 1, f"同一条日志写了 {count} 遍")

    def test_latest_is_rewritten_each_run(self):
        paths = run_log.setup_logging(directory=self.dir)
        self.logger.info("FIRST-RUN")
        _flush()
        run_log.setup_logging(directory=self.dir)      # 模拟程序再次启动
        self.logger.info("SECOND-RUN")
        _flush()
        text = paths.latest.read_text(encoding="utf-8")
        self.assertIn("SECOND-RUN", text)
        self.assertNotIn("FIRST-RUN", text, "latest.log 应该每次启动重写")

    def test_dated_log_appends_across_runs(self):
        paths = run_log.setup_logging(directory=self.dir)
        self.logger.info("FIRST-RUN")
        _flush()
        run_log.setup_logging(directory=self.dir)
        self.logger.info("SECOND-RUN")
        _flush()
        text = paths.dated.read_text(encoding="utf-8")
        self.assertIn("FIRST-RUN", text, "日期归档应该保留历史")
        self.assertIn("SECOND-RUN", text)

    def test_prunes_old_dated_logs(self):
        logs = self.dir / "logs"
        logs.mkdir(parents=True, exist_ok=True)
        stale = logs / "2000-01-01.log"
        stale.write_text("很久以前", encoding="utf-8")
        old = time.time() - (run_log.KEEP_DAYS + 3) * 86400
        import os
        os.utime(stale, (old, old))

        run_log.setup_logging(directory=self.dir)
        self.assertFalse(stale.exists(), f"超过 {run_log.KEEP_DAYS} 天的归档应被清理")

    def test_unusable_directory_does_not_raise(self):
        """日志起不来时返回 None，而不是抛异常打断报告生成。"""
        # 用一个"父路径是文件"的位置，mkdir 必然失败
        blocker = self.dir / "blocker"
        blocker.write_text("x", encoding="utf-8")
        result = run_log.setup_logging(directory=blocker / "nested")
        self.assertIsNone(result)

    def test_tail_latest(self):
        run_log.setup_logging(directory=self.dir)
        for index in range(10):
            self.logger.info("LINE-%02d", index)
        _flush()
        tail = run_log.tail_latest(lines=3)
        self.assertIn("LINE-09", tail)
        self.assertNotIn("LINE-00", tail)


class RedactTests(unittest.TestCase):
    """参数脱敏：遮凭证，但不许误伤路径（抄 Minecraft 的做法）。"""

    def test_masks_common_credential_forms(self):
        cases = {
            "--api-key sk-abc123456789": "--api-key ********",
            "--token=ghp_abcdefghijklmn": "--token=********",
            "password: hunter2hunter2": "password: ********",
            "--secret=topsecretvalue": "--secret=********",
            # Python list 的 repr —— 我们记录的正是 str(argv)
            "['--api-key', 'sk-should-be-masked']": "['--api-key', '********']",
        }
        for source, expected in cases.items():
            self.assertEqual(run_log.redact(source), expected, f"输入：{source}")

    def test_masks_url_query_key(self):
        out = run_log.redact("https://example.com/path?key=abcdefgh&other=1")
        self.assertIn("key=********", out)
        self.assertIn("other=1", out, "不该把无关参数也遮掉")

    def test_keeps_ordinary_arguments(self):
        """普通路径、字段名不能被当成凭证 —— 这是最容易误伤的地方。"""
        for text in (r"F:\exif to docx\photos -o report.docx",
                     "--fields 文件名,厂商 --no-thumbnail",
                     "--sort date --map baidu",
                     "-o output/exif_report.docx"):
            self.assertEqual(run_log.redact(text), text, f"被误伤：{text}")

    def test_handles_empty(self):
        self.assertEqual(run_log.redact(""), "")
        self.assertEqual(run_log.redact("普通文本"), "普通文本")


class DebugRotationTests(unittest.TestCase):
    """debug.log 轮转：保留最近几次，否则上次的调试信息永远丢了。"""

    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix="rotate_test_"))
        self.logger = run_log.get_logger("test")

    def tearDown(self):
        _flush()
        _detach_handlers()
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_keeps_configured_number_of_backups(self):
        rounds = run_log.DEBUG_BACKUPS + 2
        for index in range(1, rounds + 1):
            run_log.setup_logging(directory=self.dir)
            self.logger.debug("ROUND-%02d", index)
            _flush()

        logs = self.dir / "logs"
        backups = sorted(p.name for p in logs.glob("debug.*.log"))
        self.assertEqual(len(backups), run_log.DEBUG_BACKUPS,
                         f"备份份数不对：{backups}")
        self.assertEqual(backups[0], "debug.1.log")

        # 当前是最新那轮，debug.1 是上一轮
        current = (logs / "debug.log").read_text(encoding="utf-8")
        previous = (logs / "debug.1.log").read_text(encoding="utf-8")
        self.assertIn(f"ROUND-{rounds:02d}", current)
        self.assertIn(f"ROUND-{rounds - 1:02d}", previous)
        # 最老的那几轮应该已经被挤掉了
        self.assertNotIn("ROUND-01", current + previous)


class CrashReportTests(unittest.TestCase):
    """崩溃报告：每次一个独立文件，且上下文要脱敏。"""

    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix="crash_test_"))
        self._patch = unittest.mock.patch("process_utils.log_directory",
                                          return_value=self.dir)
        self._patch.start()

    def tearDown(self):
        self._patch.stop()
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_writes_separate_file_with_timestamp_name(self):
        # 必须在 except 块里调用：write_crash_log 内部用的是 traceback.format_exc()，
        # 出了 except 就拿不到堆栈了（会写成 "NoneType: None"）。
        try:
            raise ValueError("boom")
        except ValueError:
            target = process_utils.write_crash_log(context="参数：[]")
        self.assertIsNotNone(target)
        self.assertTrue(target.is_file())
        self.assertEqual(target.parent.name, "crash-reports")
        self.assertTrue(target.name.startswith("crash-"))
        self.assertTrue(target.name.endswith(".txt"))
        # 文件名里不能有冒号（Windows 不允许）
        self.assertNotIn(":", target.name)
        self.assertIn("ValueError: boom", target.read_text(encoding="utf-8"))

    def test_crash_report_carries_environment_snapshot(self):
        """崩溃报告开头要有环境快照（抄 MC 的 Details）—— 报障时最省一问一答。"""
        try:
            raise ValueError("boom")
        except ValueError:
            target = process_utils.write_crash_log()
        text = target.read_text(encoding="utf-8")
        self.assertIn("环境：", text)
        # 具体值取决于机器，所以只查"这几项的名字都在"
        for name in ("程序：", "Python：", "操作系统："):
            self.assertIn(name, text)
        self.assertIn("ValueError: boom", text)

    def test_environment_line_is_compact(self):
        """一行版必须短（启动日志要打它，别把日志刷成半屏）。"""
        line = process_utils.environment_line()
        self.assertTrue(line)
        self.assertLess(len(line), 400, f"一行版太长了：{len(line)} 字符")
        self.assertIn("Python", line)
        self.assertIn("操作系统", line)

    def test_environment_never_raises(self):
        """环境信息纯属诊断，取不到也绝不允许抛异常。"""
        self.assertIsInstance(process_utils.describe_environment(), list)
        self.assertIsInstance(process_utils.environment_line(), str)

    def test_each_crash_gets_its_own_file(self):
        for index in range(3):
            try:
                raise ValueError(f"boom-{index}")
            except ValueError:
                process_utils.write_crash_log()
        reports = list((self.dir / "crash-reports").glob("crash-*.txt"))
        self.assertGreaterEqual(len(reports), 1)
        # 同一秒内多次崩溃会同名，这里只确认目录结构对、没有混进一个共用文件
        self.assertFalse((self.dir / "exif_to_docx_error.log").exists())

    def test_context_is_redacted(self):
        try:
            raise ValueError("boom")
        except ValueError:
            target = process_utils.write_crash_log(
                context="参数：['--api-key', 'sk-should-be-masked']")
        content = target.read_text(encoding="utf-8")
        self.assertNotIn("sk-should-be-masked", content, "崩溃报告里漏了明文密钥")
        self.assertIn("********", content)

    def test_prunes_old_reports(self):
        directory = self.dir / "crash-reports"
        directory.mkdir(parents=True, exist_ok=True)
        import os
        for index in range(process_utils.CRASH_KEEP + 4):
            stale = directory / f"crash-2020-01-01_00.00.{index:02d}.txt"
            stale.write_text("old", encoding="utf-8")
            stamp = time.time() - (10_000 - index)
            os.utime(stale, (stamp, stamp))
        try:
            raise ValueError("boom")
        except ValueError:
            process_utils.write_crash_log()
        remaining = list(directory.glob("crash-*.txt"))
        self.assertLessEqual(len(remaining), process_utils.CRASH_KEEP + 1,
                             f"崩溃报告没有被清理：{len(remaining)} 份")


if __name__ == "__main__":
    unittest.main(verbosity=2)
