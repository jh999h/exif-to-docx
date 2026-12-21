"""命令行入口的回归测试：参数解析与错误提示。

运行方式与其它测试相同：``python -m unittest discover -s tests``。
"""

from __future__ import annotations

import contextlib
import io
import shutil
import sys
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import exif_to_docx as cli  # noqa: E402
from process_utils import create_temp_dir  # noqa: E402


class CliArgumentTests(unittest.TestCase):
    def test_every_output_suffix_is_a_valid_format(self):
        """``OUTPUT_SUFFIXES`` 里有的格式，``-f`` 都必须认（以前漏了 pdf）。"""
        parser = cli.build_parser()
        for suffix in cli.OUTPUT_SUFFIXES:
            name = suffix.lstrip(".")
            args = parser.parse_args(["photos", "-f", name])
            self.assertEqual(args.format, name)

    def test_help_mentions_pdf(self):
        parser = cli.build_parser()
        help_text = parser.format_help()
        self.assertIn(".pdf", help_text)
        self.assertIn("PDF", parser.description)


class CliRunTests(unittest.TestCase):
    def setUp(self):
        self.workdir = create_temp_dir("exif_cli_test_")
        from test_reports import write_photo

        self.photo = write_photo(self.workdir / "photo.jpg", (320, 240))

    def tearDown(self):
        shutil.rmtree(self.workdir, ignore_errors=True)

    def run_cli(self, argv: list[str]) -> tuple[int, str, str]:
        stdout, stderr = io.StringIO(), io.StringIO()
        # 别往用户真实的日志目录里写文件；日志初始化本身有 test_logging 盯着
        with mock.patch.object(cli, "setup_logging", lambda **kwargs: None), \
                contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            code = cli.run(argv)
        return code, stdout.getvalue(), stderr.getvalue()

    def test_format_pdf_writes_pdf(self):
        """``-f pdf`` 能真正生成 PDF；输出路径不带后缀时由 ``-f`` 决定。"""
        target = self.workdir / "report"
        code, stdout, stderr = self.run_cli(
            [str(self.photo), "-o", str(target), "-f", "pdf", "--quiet", "--no-thumbnail"])
        self.assertEqual(code, cli.EXIT_OK, stderr)
        self.assertTrue((self.workdir / "report.pdf").is_file(), "没有生成 report.pdf")
        self.assertIn("report.pdf", stdout)

    def test_missing_input_is_reported_without_traceback(self):
        """只给选项不给输入路径时，要给出可读的中文提示并返回错误码，不能把 None 传下去。"""
        code, stdout, stderr = self.run_cli(["--quiet", "-o", str(self.workdir / "x.docx")])
        self.assertEqual(code, cli.EXIT_ERROR)
        self.assertIn("缺少输入路径", stderr)
        self.assertNotIn("Traceback", stderr)
        self.assertFalse((self.workdir / "x.docx").exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
