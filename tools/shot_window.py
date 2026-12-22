# SPDX-License-Identifier: GPL-2.0-or-later
"""给 pywebview 实验窗口截图。

为什么不用 PrintWindow：WebView2 的内容是**硬件合成**的，PrintWindow 抓窗口 DC
只能得到一张黑图（主项目当初抓 WinUI 3 Gallery 也踩过同一类问题，那次靠
PW_RENDERFULLCONTENT 解决，WebView2 这里不行）。

ImageGrab 走的是桌面 DC（屏幕像素），抓得到 —— 前提是窗口在最前面、没被别的窗口压住。

用法：python shot_window.py <窗口标题关键字> <输出 png>
"""

from __future__ import annotations

import ctypes
import sys
import time
from ctypes import wintypes

from PIL import ImageGrab

user32 = ctypes.windll.user32
user32.SetProcessDPIAware()

# SetForegroundWindow 会被 Windows 的"前台锁定"策略拒掉（非前台进程不许抢焦点），
# 截图时就截到别人家的窗口。直接临时置顶（TOPMOST）最稳。
HWND_TOPMOST = -1
HWND_NOTOPMOST = -2
SWP_NOSIZE = 0x0001
SWP_NOMOVE = 0x0002
SWP_SHOWWINDOW = 0x0040

# ⚠️ 必须声明 argtypes：不声明的话 ctypes 把 -1 当 32 位 int 传，
# 而 HWND 是 64 位指针 —— 参数直接错乱，SetWindowPos 静默失败（踩过）。
user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                                ctypes.c_int, ctypes.c_int, ctypes.c_uint]
user32.SetWindowPos.restype = wintypes.BOOL
user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
user32.GetWindowRect.restype = wintypes.BOOL


def find_windows(title_part: str) -> list[tuple[int, str]]:
    found: list[tuple[int, str]] = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
    def callback(hwnd, _lparam):  # noqa: ANN001 - ctypes 回调签名固定
        length = user32.GetWindowTextLengthW(hwnd)
        if length and user32.IsWindowVisible(hwnd):
            buffer = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buffer, length + 1)
            if title_part in buffer.value:
                found.append((int(hwnd), buffer.value))
        return True

    user32.EnumWindows(callback, 0)
    return found


def main() -> int:
    title_part = sys.argv[1] if len(sys.argv) > 1 else "pywebview"
    target = sys.argv[2] if len(sys.argv) > 2 else "shot.png"

    windows = find_windows(title_part)
    for handle, title in windows:
        print(f"窗口 {handle}: {title}")
    if not windows:
        print("没找到窗口")
        return 1

    hwnd = windows[0][0]
    user32.ShowWindow(hwnd, 9)              # SW_RESTORE
    user32.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW)
    user32.SetForegroundWindow(hwnd)
    time.sleep(1.5)

    rect = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(rect))
    box = (rect.left, rect.top, rect.right, rect.bottom)
    print(f"位置 {box}，尺寸 {rect.right - rect.left}x{rect.bottom - rect.top}")

    image = ImageGrab.grab(bbox=box, all_screens=True)
    image.save(target)

    user32.SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW)
    print(f"已保存 {target}（{image.size[0]}x{image.size[1]}）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
