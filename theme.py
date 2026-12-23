# SPDX-License-Identifier: GPL-3.0-or-later
"""主题：WinUI 3 (Fluent) 的浅色 / 深色两套 token、QSS 模板，以及切换时的颜色插值。

从 ``exif_to_docx_gui`` 拆出来的。这里**只有数据和纯函数**，一个控件都不碰 ——
所以它能被单独测（``tests/test_gui.py`` 的 ThemeTransitionTests 直接调
``blend_color`` / ``blend_tokens``），主窗口那边只管把它铺上去。
"""

from __future__ import annotations

import os


# 主题：**WinUI 3 (Fluent)** 静态规范，浅色 / 深色两套。
#
# 取值对照 WinUI 3 Gallery 的实现：
#   * 靠"卡片与背景的明度差"分层，不靠阴影；描边极淡
#   * 卡片圆角 8px（OverlayCornerRadius），按钮/输入框 4px（ControlCornerRadius）
#   * 输入框是**下划线式**：浅填充 + 底部强调线，聚焦时线变 accent 色并加粗
#   * 层次靠灰度，不靠色相
#   * accent 只出现在**主操作**和**聚焦态**
#
# ⚠️ 深色模式有一条必须遵守的规矩：**accent 要变亮，而且文字从白改黑**。
#    深色背景上继续用深色 amber，按钮会整个陷进背景；而亮 amber 配白字会晃眼。
#
# 强调色是琥珀色（与拨盘的尼康黄同色系）：浅色用偏深的 #BA7517 才压得住
# 浅灰底，深色用提亮的 #E8A33D 才不会糊进 #202020。主按钮是"亮 amber 底 +
# 深色字"，跟 mockup 一致。
#
# 拨盘不在这里 —— 它是自绘的，配色见 format_dial.py 的 DIAL_PALETTE，
# 由主窗口切主题时调 set_dark() 同步。
THEME_LIGHT: dict[str, str] = {
    "bg": "#F3F3F3", "card": "#FFFFFF", "stroke": "#E5E5E5", "field": "#FDFDFD",
    "underline": "#8A8A8A", "ink": "#1A1A1A", "ink2": "#5D5D5D", "ink3": "#9A9A9A",
    "accent": "#BA7517", "accent_hover": "#CC8421", "accent_press": "#9E6212",
    "on_accent": "#1E1E1E", "accent_disabled": "#DDD0BC",
    "btn_hover": "#F5F5F5", "btn_press": "#EDEDED", "btn_disabled": "#FAFAFA",
    "log_bg": "#1F1F1F", "log_ink": "#D6D6D6", "track": "#E0E0E0",
}

THEME_DARK: dict[str, str] = {
    "bg": "#202020", "card": "#2B2B2B", "stroke": "#3A3A3A", "field": "#2D2D2D",
    "underline": "#9A9A9A", "ink": "#FFFFFF", "ink2": "#C5C5C5", "ink3": "#7A7A7A",
    "accent": "#E8A33D", "accent_hover": "#F2B45C", "accent_press": "#D08E2A",
    "on_accent": "#1E1E1E", "accent_disabled": "#4A4133",
    "btn_hover": "#323232", "btn_press": "#3A3A3A", "btn_disabled": "#262626",
    "log_bg": "#1A1A1A", "log_ink": "#D0D0D0", "track": "#3A3A3A",
}

# 主题模式 -> 界面上的名字
THEME_MODES: tuple[tuple[str, str], ...] = (
    ("system", "跟随系统"),
    ("light", "浅色"),
    ("dark", "深色"),
)

# 主题切换的过渡时长。WinUI 的隐式过渡大致就在 150–250 ms 这个区间里。
#
# ⚠️ QSS **没有** CSS 那样的 transition：想让颜色渐变，只能自己按帧插值 ——
# 把两组 token 逐通道混合，一帧铺一次 QSS，见 MainWindow._advance_theme_transition。
# （这也正是"Qt 拿不到 WinUI 隐式过渡"的那条短板的绕法：用帧换观感。）
THEME_TRANSITION_MS = 180
THEME_TRANSITION_TICK_MS = 16      # 约 60 fps：180 ms 大概 11 帧


def _rgb(text: str) -> tuple[int, int, int] | None:
    """``#RRGGBB`` → (r, g, b)；不是这个形状就返回 None。"""
    value = str(text or "").lstrip("#")
    if len(value) != 6:
        return None
    try:
        return int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
    except ValueError:
        return None


def blend_color(start: str, end: str, progress: float) -> str:
    """两个 ``#RRGGBB`` 之间按 progress(0..1) 线性混合。

    解析不出来就**原样返回 start** —— 主题过渡纯属观感，不能因为某个 token
    写成了别的颜色写法，就让整个界面铺不上样式。
    """
    first, second = _rgb(start), _rgb(end)
    if first is None or second is None:
        return start
    t = max(0.0, min(1.0, float(progress)))
    return "#{:02X}{:02X}{:02X}".format(
        *(round(a + (b - a) * t) for a, b in zip(first, second)))


def blend_tokens(start: dict[str, str], end: dict[str, str], progress: float) -> dict[str, str]:
    """两组主题 token 之间的中间态（逐个颜色插值）。"""
    return {key: blend_color(start.get(key, ""), end.get(key, start.get(key, "")), progress)
            for key in set(start) | set(end)}


def build_style_sheet(t: dict[str, str]) -> str:
    """用一组颜色 token 拼出 QSS。深浅两套共用这一份模板，避免两处手动同步。"""
    return f"""
QWidget {{
    background: {t['bg']};
    color: {t['ink']};
    font-family: "Microsoft YaHei", "Segoe UI Variable", "Segoe UI";
    font-size: 10pt;
}}
QMainWindow {{ background: {t['bg']}; }}
/* 标签 / 复选框放在卡片上时不能露出主题底色的方块（QWidget 规则会把背景铺满它们） */
QLabel, QCheckBox {{ background: transparent; }}
QLabel#title {{ color: {t['ink']}; font-size: 22pt; font-weight: 600; }}
QLabel#subtitle {{ color: {t['ink2']}; font-size: 10pt; }}
QLabel#statusLabel {{ color: {t['ink2']}; font-size: 9pt; padding: 0; }}
/* 拨盘右侧：格式名下面那行说明小字，用强调色 */
QLabel#formatDesc {{ color: {t['accent']}; font-size: 9pt; }}
/* 底部工具状态：比进度文字更淡，上面用一条细分隔线隔开 */
QLabel#toolStatus {{ color: {t['ink3']}; font-size: 9pt; }}
QFrame#divider {{ background: {t['stroke']}; border: none; min-height: 1px; max-height: 1px; }}
QLabel#dialCaption {{ color: {t['ink2']}; }}
/* 拨盘旁"当前格式"：提成大字，一眼看出选的是什么 */
QLabel#formatName {{ color: {t['ink']}; font-size: 15pt; font-weight: 600; }}
QLabel#dialHint {{ color: {t['ink3']}; font-size: 9pt; }}

QWidget#card {{
    background: {t['card']};
    border: 1px solid {t['stroke']};
    border-radius: 8px;
    padding: 14px;
}}

/* 右侧字段抽屉：像一张从右边滑进来的卡（左边框当分界线，不画阴影） */
QWidget#fieldsPanel {{
    background: {t['card']};
    border-left: 1px solid {t['stroke']};
}}

/* 输入类控件：下划线式 */
QLineEdit, QComboBox {{
    background: {t['field']};
    color: {t['ink']};
    border: none;
    border-bottom: 1px solid {t['underline']};
    border-radius: 4px;
    padding: 7px 10px;
    selection-background-color: {t['accent']};
    selection-color: {t['on_accent']};
}}
QLineEdit:focus, QComboBox:focus {{
    border-bottom: 2px solid {t['accent']};
    padding-bottom: 6px;
}}
QComboBox {{ padding-right: 24px; }}
QComboBox::drop-down {{ border: none; width: 22px; }}
/* 下拉列表也要跟着主题，否则深色下弹出来是白底黑字 */
QComboBox QAbstractItemView {{
    background: {t['card']};
    color: {t['ink']};
    border: 1px solid {t['stroke']};
    selection-background-color: {t['accent']};
    selection-color: {t['on_accent']};
}}

QCheckBox {{ spacing: 7px; color: {t['ink']}; }}

QPushButton {{
    min-height: 32px;
    padding: 0 14px;
    border-radius: 4px;
    font-weight: 600;
}}
QPushButton#primaryButton {{
    background: {t['accent']};
    color: {t['on_accent']};
    min-height: 40px;
    font-size: 11pt;
    border: none;
}}
QPushButton#primaryButton:hover {{ background: {t['accent_hover']}; }}
QPushButton#primaryButton:pressed {{ background: {t['accent_press']}; }}
QPushButton#primaryButton:disabled {{ background: {t['accent_disabled']}; color: {t['ink3']}; }}
QPushButton#secondaryButton {{
    background: {t['field']};
    color: {t['ink']};
    border: 1px solid {t['stroke']};
}}
QPushButton#secondaryButton:hover {{ background: {t['btn_hover']}; }}
QPushButton#secondaryButton:pressed {{ background: {t['btn_press']}; }}
QPushButton#secondaryButton:disabled {{ background: {t['btn_disabled']}; color: {t['ink3']}; }}

QProgressBar {{
    min-height: 6px;
    max-height: 6px;
    border: none;
    border-radius: 3px;
    background: {t['track']};
}}
QProgressBar::chunk {{ border-radius: 3px; background: {t['accent']}; }}

/* 日志区：深色等宽，语义上就是"控制台" */
QTextEdit {{
    background: {t['log_bg']};
    color: {t['log_ink']};
    border: 1px solid {t['stroke']};
    border-radius: 8px;
    font-family: "Consolas", "Cascadia Mono", monospace;
    padding: 8px 10px;
}}
"""


STYLE_SHEET = build_style_sheet(THEME_LIGHT)   # 兜底用；实际由 apply_theme() 决定


def system_prefers_dark() -> bool:
    """Windows 是不是"应用使用深色模式"。

    注册表读不到就当作浅色 —— 宁可错成浅色（多数人第一眼看到的默认），
    也不要错成深色（深色下如果样式没跟上会很难看）。
    """
    if os.name != "nt":
        return False
    try:
        import winreg
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        ) as key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return int(value) == 0
    except Exception:  # noqa: BLE001 - 读不到就退回浅色
        return False
