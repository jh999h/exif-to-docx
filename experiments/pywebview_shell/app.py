"""pywebview 空壳实验 —— 用 HTML/CSS 复刻"文件选择 + 拨盘"两屏。

⚠️ **纯新建的实验代码，一行都不碰现有的 PyQt6 实现**（会话摘要 0.13 节的待办）。
要回答的就两个问题：

1. **观感**：HTML/CSS 能不能做出 WinUI 3 那个样子？跟现在的 Qt 界面比是进步还是退步？
2. **工作量**：这两屏要写多少前端代码？前后端通信（IPC）麻烦到什么程度？

结论写在同目录的 ``README.md`` 里（那是这个实验真正的产物）。

运行：

    python experiments/pywebview_shell/app.py
    python experiments/pywebview_shell/app.py --debug     # 打开 F12 开发者工具

用的是**系统自带的 WebView2**（Win11 自带，不像 Electron 要捎带整个 Chromium），
所以整个实验目录只有几个文本文件，没有任何二进制依赖。
"""

from __future__ import annotations

import argparse
import faulthandler
import os
import shutil
import sys
import threading
import time
from pathlib import Path

import webview

HERE = Path(__file__).resolve().parent
WEB_DIR = HERE / "web"
PROJECT_ROOT = HERE.parent.parent
ASSETS_DIR = PROJECT_ROOT / "assets"          # 复用主项目的真机录音（拨盘咔哒声）
PHOTOS_DIR = PROJECT_ROOT / "photos"
DIAG_LOG = HERE / "app.log"                    # 诊断日志，见 note()


def note(message: str) -> None:
    """写一行诊断日志。

    ⚠️ **不要用 print**：pywebview 在 Windows 上会接管 stdout（它自己那套控制台处理），
    连 ``sys.stdout = open(...)`` 都会被它覆盖掉 —— 实测日志文件一直是空的，
    白白多花了两轮排查。诊断信息直接 open/append 写文件才可靠。
    """
    try:
        with DIAG_LOG.open("a", encoding="utf-8") as handle:
            handle.write(f"{time.strftime('%H:%M:%S')} {message}\n")
    except OSError:
        pass

# 拨盘档位。**优先复用主项目的定义** —— 这是评估要点之一：换成 pywebview 之后，
# ``exif_core`` / ``format_dial`` 这些纯 Python 逻辑能不能原样接着用？
# （DIAL_FORMATS 只是元组常量，导入它不会拉起 Qt 的界面部分。）
#
# 拿不到就退回内置副本，实验本身不依赖主项目能 import。
_FALLBACK_FORMATS = (
    ("AUTO", "PDF", "PDF 文档", ".pdf"),
    ("P", "Word", "Word 文档", ".docx"),
    ("S", "Excel", "Excel 工作簿", ".xlsx"),
    ("A", "CSV", "CSV 表格", ".csv"),
    ("M", "JSON", "JSON 数据", ".json"),
)


def load_dial_formats(use_project: bool) -> tuple[tuple[str, str, str, str], ...]:
    """借主项目的档位定义（拿不到就用副本）。

    这是评估要点之一：换成 pywebview 之后，``exif_core`` / ``format_dial`` 这些
    Python 逻辑能不能原样接着用？默认不借只是为了让实验**独立**跑得起来；
    加 ``--import-formats`` 就会真去 import ``format_dial``（连带拉进 PyQt6）。
    """
    if not use_project:
        return _FALLBACK_FORMATS
    try:
        if str(PROJECT_ROOT) not in sys.path:
            sys.path.insert(0, str(PROJECT_ROOT))
        from format_dial import DIAL_FORMATS       # noqa: PLC0415 - 故意的延迟导入

        note(f"成功导入主项目的 DIAL_FORMATS：{DIAL_FORMATS}")
        return tuple(DIAL_FORMATS)
    except Exception as error:                     # noqa: BLE001 - 实验要能独立跑起来
        note(f"没能复用主项目的 DIAL_FORMATS（{error!r}），改用内置副本")
        return _FALLBACK_FORMATS


class Api:
    """暴露给前端的 Python 接口。

    pywebview 会把这里的公开方法挂到 JS 的 ``pywebview.api`` 上，
    前端一律 **await** 调用（每次调用都是一趟跨语言 IPC）。
    """

    def __init__(self, formats: tuple[tuple[str, str, str, str], ...]) -> None:
        # ⚠️ 属性名**必须带下划线**。pywebview 生成 JS 侧的 api 对象时会用
        # ``util.get_functions()`` 遍历这个实例，而且**会递归进它的属性**；
        # Window 对象内部有反向引用，于是一路递归到死 —— 症状是：
        #   * JS 侧 ``window.pywebview.api`` 是**空的**（前端报 "xxx is not a function"）
        #   * 窗口创建卡住，日志里冒出 ``Windows fatal exception: code 0x8001010d``（COM STA）
        # 排查靠 faulthandler 导出线程栈（见 main 里的 EXIF_SHELL_DUMP）。
        # pywebview 的 get_functions 会跳过下划线开头的名字，所以叫 _window 就没事。
        self._window: webview.Window | None = None
        self.formats = formats

    # ------------------------------------------------------------ 对话框
    def pick_photos(self) -> list[str]:
        """原生"选照片"对话框（多选）。"""
        result = self._window.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=True,
            directory=str(PHOTOS_DIR if PHOTOS_DIR.is_dir() else PROJECT_ROOT),
            file_types=(
                "照片 (*.jpg;*.jpeg;*.png;*.heic;*.heif;*.tif;*.tiff;*.webp;*.cr2;*.nef;*.arw)",
                "所有文件 (*.*)",
            ),
        )
        return [str(item) for item in (result or [])]

    def pick_folder(self) -> str:
        """原生"选文件夹"对话框。"""
        result = self._window.create_file_dialog(
            webview.FOLDER_DIALOG,
            directory=str(PHOTOS_DIR if PHOTOS_DIR.is_dir() else PROJECT_ROOT),
        )
        if not result:
            return ""
        return str(result[0])

    def pick_output(self, suffix: str) -> str:
        """原生"保存到"对话框，后缀跟着拨盘走。"""
        suffix = suffix or ".docx"
        label = {".docx": "Word 文档", ".xlsx": "Excel 工作簿", ".csv": "CSV 表格",
                 ".json": "JSON 数据", ".pdf": "PDF 文档"}.get(suffix, "报告")
        result = self._window.create_file_dialog(
            webview.SAVE_DIALOG,
            directory=str(PROJECT_ROOT / "output"),
            save_filename=f"exif_report{suffix}",
            file_types=(f"{label} (*{suffix})", "所有文件 (*.*)"),
        )
        if not result:
            return ""
        return str(result if isinstance(result, str) else result[0])

    # ------------------------------------------------------------ 数据
    def dial_formats(self) -> list[dict]:
        """拨盘的五个档位（数组顺序 = 顺时针物理顺序，跟主项目一致）。"""
        return [{"abbr": abbr, "short": short, "full": full, "suffix": suffix}
                for abbr, short, full, suffix in self.formats]

    def sound_urls(self) -> dict[str, str]:
        """真机录音的地址（相对页面，file:// 下也能解析到）。

        素材复制进 ``web/audio/`` 而不是直接给 ``assets/`` 的 file:// 绝对地址 ——
        相对路径在 file:// 和 http:// 两种加载方式下都成立，少一个坑。
        """
        target_dir = WEB_DIR / "audio"
        urls: dict[str, str] = {}
        for name in ("detent", "pass"):
            source = ASSETS_DIR / f"dial_{name}.wav"
            if not source.is_file():
                continue
            target_dir.mkdir(parents=True, exist_ok=True)
            target = target_dir / source.name
            if not target.is_file() or target.stat().st_mtime < source.stat().st_mtime:
                shutil.copy2(source, target)
            urls[name] = f"audio/{source.name}"
        return urls

    def sample_photos(self) -> list[str]:
        """主项目 ``photos\\`` 里的现成样本，方便一进来就有东西可选。"""
        if not PHOTOS_DIR.is_dir():
            return []
        found = sorted(path for path in PHOTOS_DIR.iterdir() if path.is_file())
        return [str(path) for path in found[:60]]

    def report_env(self) -> dict:
        """前端"关于"用的一点点环境信息（顺便验证 IPC 传 dict 没问题）。"""
        import platform

        return {
            "python": platform.python_version(),
            "system": f"{platform.system()} {platform.release()}",
            "webview2": _webview2_version(),
            "formats_from": "format_dial.DIAL_FORMATS" if self.formats is not _FALLBACK_FORMATS
                            else "内置副本",
        }

    # ------------------------------------------------------------ 其它
    def report_log(self, message: str) -> None:
        """前端把消息报给 Python 侧（转发进诊断日志）。

        ⚠️ 名字**不能叫 ``log``**：pywebview 的 JS 桥接层里 ``log`` 这个名字被占了，
        前端会直接报 ``api.log is not a function``，而 Python 侧一片安静 ——
        调了半天才发现是撞名（最小复现里换成 ``ping`` 立刻就通了）。
        """
        note(f"[前端] {message}")


def _webview2_version() -> str:
    """读 WebView2 运行时的版本号（读不到就返回空串）。"""
    import os

    for root in (r"C:\Program Files (x86)\Microsoft\EdgeWebView\Application",
                 r"C:\Program Files\Microsoft\EdgeWebView\Application"):
        try:
            versions = sorted(os.listdir(root))
        except OSError:
            continue
        for name in reversed(versions):
            if name[0].isdigit():
                return name
    return ""


def main() -> int:
    parser = argparse.ArgumentParser(description="pywebview 空壳实验（文件选择 + 拨盘）")
    parser.add_argument("--debug", action="store_true", help="打开开发者工具（F12）")
    parser.add_argument("--on-top", dest="on_top", action="store_true",
                        help="窗口置顶（截图时用：SetForegroundWindow 会被前台锁定策略拒掉）")
    parser.add_argument("--width", type=int, default=900, help="窗口宽度")
    parser.add_argument("--height", type=int, default=680, help="窗口高度")
    parser.add_argument("--import-formats", dest="import_formats", action="store_true",
                        help="从主项目 format_dial 借档位定义（会拉进 PyQt6，见 load_dial_formats 的说明）")
    args = parser.parse_args()
    note(f"启动：{vars(args)}")

    # 诊断开关：设了 EXIF_SHELL_DUMP=1 就 12 秒后把所有线程的调用栈倒进 traceback.log。
    # 窗口"起来但什么都不发生"这种症状，靠猜没用 —— 这是最快看到卡在哪一行的手段。
    if os.environ.get("EXIF_SHELL_DUMP"):
        dump = open(HERE / "traceback.log", "w", encoding="utf-8")
        faulthandler.enable(file=dump)
        faulthandler.dump_traceback_later(12, file=dump, exit=False)

    api = Api(load_dial_formats(args.import_formats))
    window = webview.create_window(
        "照片 EXIF 整理器 · pywebview 空壳实验",
        url=str(WEB_DIR / "index.html"),
        js_api=api,
        width=args.width,
        height=args.height,
        min_size=(720, 520),
        background_color="#F3F3F3",
        text_select=False,          # 拖动拨盘时不要顺手选中文字
        on_top=args.on_top,
    )
    api._window = window

    # 启动后回读一次前端状态。
    #
    # 这是 pywebview 里唯一"不靠人眼看"的调试手段：Python 侧看不到 JS 的状态，
    # 而 evaluate_js 能把 DOM 读回来。没有这一手，前端静默失败只能靠盯窗口猜。
    def probe_state() -> None:
        try:
            state = window.evaluate_js(
                "JSON.stringify({"
                "hasApi: !!(window.pywebview && window.pywebview.api),"
                " probe: (document.getElementById('probe')||{}).textContent,"
                " version: (document.getElementById('app-version')||{}).textContent,"
                " summary: (document.getElementById('picked-summary')||{}).textContent,"
                " env: (document.getElementById('env-hint')||{}).textContent,"
                " format: (document.getElementById('dial-value')||{}).textContent})")
            note(f"前端状态：{state}")
        except Exception as error:                       # noqa: BLE001 - 诊断代码不该影响运行
            note(f"回读前端状态失败：{type(error).__name__}: {error}")

    def on_loaded() -> None:
        note("页面 loaded 事件已触发")
        threading.Timer(2.0, probe_state).start()

    # ⚠️ 事件订阅留作参考，但**默认不挂**：实测挂上 `window.events.loaded` 之后，
    # 自己的 daemon 线程 （连 watchdog） 都不再被调度 —— 主线程像是被 .NET 侧
    # 长期占着 GIL。改用官方推荐的 webview.start(func)：那个 func 由 pywebview
    # 自己在 GUI 就绪后拉起，比自建线程可靠。
    if os.environ.get("EXIF_SHELL_SUBSCRIBE"):
        window.events.loaded += on_loaded

    def after_start() -> None:
        time.sleep(6.0)
        note("看门狗：开始回读前端状态")
        probe_state()

    # gui="edgechromium" 明确指定用 WebView2，别让它去猜。
    #
    # ⚠️ 这里**没有**用 http_server=True。实测：开了内置 http 服务之后窗口里是空白页，
    # 连 ``window.events.loaded`` 都不触发（Python 侧什么都收不到）。原因是 file://
    # 下 Chromium 会拒掉 localStorage，本来想靠 http 绕开，结果绕出了更大的坑。
    # 改用 file:// 加载 + 前端把 localStorage 包进 try/catch（见 web/app.js 的 storeGet）。
    webview.start(after_start, gui="edgechromium", debug=args.debug)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
