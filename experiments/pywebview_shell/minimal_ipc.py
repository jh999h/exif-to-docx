"""最小 IPC 复现：只验证一件事 —— **JS 调 Python 的 API 到底通不通**。

背景：空壳实验里 ``window.pywebview.api`` 明明存在（``hasApi: true``），
但前端 ``await api.dial_formats()`` 之后就没有下文了（页面上版本号一直是空的）。
要分清是"我的实验代码写错了"还是"这台机器上 pywebview 的桥接就是不通"，
最省事的办法就是把它砍到最小。

结论写在 minimal.log 里；页面上也直接显示。

运行：
    python experiments/pywebview_shell/minimal_ipc.py
"""

from __future__ import annotations

import sys
import tempfile
import threading
import time
from pathlib import Path

import webview

HERE = Path(__file__).resolve().parent
LOG = HERE / "minimal.log"

PAGE = """<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>最小 IPC 复现</title></head>
<body style="font:14px 'Microsoft YaHei UI',sans-serif;padding:24px">
<h3 style="margin:0 0 8px">pywebview 最小 IPC 复现</h3>
<div id="out">等待后端…</div>
<script>
(async () => {
    const out = document.getElementById("out");
    const say = (text) => { out.textContent = text; };

    // 等 window.pywebview.api 出现（最多 5 秒）
    const deadline = Date.now() + 5000;
    while (Date.now() < deadline && !(window.pywebview && window.pywebview.api)) {
        await new Promise((resolve) => setTimeout(resolve, 50));
    }
    const hasApi = !!(window.pywebview && window.pywebview.api);
    say("hasApi=" + hasApi);
    if (!hasApi) return;

    // ★ 决定性的一步：把 JS 侧 api 对象上**真实存在的方法名**报回去。
    //   实验里 api.log / api.report_log 都报 "is not a function"，
    //   这里就能看出 pywebview 到底暴露了哪些名字。
    const keys = Object.keys(window.pywebview.api).join(",");
    say("api 方法：" + keys);

    // ping 已知可用，用它把结果带回去
    await window.pywebview.api.ping("keys=" + keys);

    // 逐个试：能不能调、返回什么
    for (const name of ["ping", "report_log", "dial_formats", "log"]) {
        const fn = window.pywebview.api[name];
        if (typeof fn !== "function") { await window.pywebview.api.ping("✗ " + name + " 不是函数"); continue; }
        try {
            const reply = await fn(name === "ping" ? "来自前端" : "x");
            await window.pywebview.api.ping("✓ " + name + " → " + JSON.stringify(reply));
        } catch (error) {
            await window.pywebview.api.ping("✗ " + name + " 调用抛错：" + error);
        }
    }
})();
</script></body></html>
"""


def note(message: str) -> None:
    with LOG.open("a", encoding="utf-8") as handle:
        handle.write(f"{time.strftime('%H:%M:%S')} {message}\n")


class Api:
    def ping(self, value: str) -> str:
        note(f"✅ Python 收到了前端调用：ping({value!r})")
        return "pong（Python 回的）"

    def report_log(self, message: str) -> None:
        note(f"✅ report_log 被调用了：{message}")

    def dial_formats(self) -> list[dict]:
        note("✅ dial_formats 被调用了")
        return [{"abbr": "M", "suffix": ".json"}, {"abbr": "AUTO", "suffix": ".pdf"}]


def main() -> int:
    page = Path(tempfile.gettempdir()) / "pywebview_minimal_ipc.html"
    page.write_text(PAGE, encoding="utf-8")

    api = Api()
    window = webview.create_window("最小 IPC 复现", url=str(page), js_api=api,
                                   width=560, height=220, on_top=True)

    def probe() -> None:
        time.sleep(5.0)
        try:
            state = window.evaluate_js("document.getElementById('out').textContent")
            note(f"回读页面：{state}")
        except Exception as error:                       # noqa: BLE001
            note(f"回读失败：{type(error).__name__}: {error}")

    threading.Thread(target=probe, daemon=True).start()
    note("启动最小复现")
    webview.start(gui="edgechromium")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
