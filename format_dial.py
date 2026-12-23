# SPDX-License-Identifier: GPL-3.0-or-later
"""输出格式拨盘：相机模式转盘风格的多段开关。

设计目标是把"选输出格式"从下拉框变成一个可以拨的转盘，转动时发出咔哒声。

* **矢量绘制**：全部走 ``QPainter``，任意尺寸都不糊，不需要图片素材。
* **多种操作方式**：鼠标拖拽旋转、点击档位直接跳过去、滚轮切换、键盘方向键 /
  数字键（键盘操作保证它不只是"好看"，也能被无障碍工具识别）。
* **档位吸附**：松手后一定停在某个档位上，不会卡在两个档之间 —— 这是"多段开关"
  和"连续滑杆"的本质区别。
* **松手惯性**：真机转盘在手指离开之后还会凭惯性再滑一点，最后被弹簧卡进档位。
  这里照做 —— 松手时按**最近 120 ms 的平均角速度**起算，滑行阶段角速度指数衰减，
  掉到阈值以下再花 140 ms 平滑地"吸"进最近的那一档，到位才响咔哒声。
* **盘面转、标记不动**：跟真相机的模式转盘一样 —— 刻度和字母印在盘面上一起转，
  而"机身标记"（那根指针）固定指正上方。字母沿半径方向印（字顶朝盘外），
  所以不论转到哪一档，落在正上方的那一个字**正好是正的**。
* **两种声音**：转动经过档位时是较轻的过档声，真正吸附到位时是较实的咔哒声
  （音源见 ``dial_sound.py``，是真机录音）。

对外接口：``formatChanged`` 信号发出后缀（如 ``".pdf"``），另有
``current_suffix()`` / ``set_current_suffix()`` 供主窗口读写。
"""

from __future__ import annotations

import math
import time

from PyQt6.QtCore import QPointF, QRectF, Qt, QTimer, pyqtSignal
from PyQt6.QtGui import (QBrush, QColor, QFont, QFontMetrics, QPainter, QPainterPath, QPen,
                         QRadialGradient)
from PyQt6.QtWidgets import QSizePolicy, QWidget

from dial_sound import DialSound

# (盘内缩写, 简短名, 完整名, 后缀)
#
# 盘内缩写借用**尼康 D5300 的模式转盘**：AUTO / M / A / S / P。
#
# ⚠️ **数组顺序 = 顺时针物理顺序**（`_angle_for` 里 index 递增是顺时针），
# 所以这里必须按"从 AUTO 往顺时针数"的顺序排：
#
#     顺时针 →   AUTO   P      S      A      M
#     输出格式   PDF    Word   Excel  CSV    JSON
#
# **顺序由用户拍的真机照片最终确认（2026-10-12，项目根目录 `IMG_4981.JPG`）**：
# 照片里 AUTO 在盘面正下方（6 点方向），从它顺时针依次是 P → S → A → M，
# 再往上才是 EFFECTS / 闪光灯禁止自动 / SCENE（这三档本项目不用）。
#
# ⚠️ 这里**曾经排反过**：早先按说明书那张示意图写成 `M → A → S → P → AUTO`，
# 等于把顺时针整个搞反。那张图只是"解释模式分类"的示意（四个方框指向圆盘不同区域），
# 并不反映真实物理顺序 —— **实物照片才算依据**。
DIAL_FORMATS: tuple[tuple[str, str, str, str], ...] = (
    ("AUTO", "PDF", "PDF 文档", ".pdf"),
    ("P", "Word", "Word 文档", ".docx"),
    ("S", "Excel", "Excel 工作簿", ".xlsx"),
    ("A", "CSV", "CSV 表格", ".csv"),
    ("M", "JSON", "JSON 数据", ".json"),
)

# 每个格式在右侧的大字名称下面配一行说明小字（后缀 -> 说明）
DIAL_DESCRIPTIONS: dict[str, str] = {
    ".pdf": "版式固定，适合打印与分享",
    ".docx": "Word 文档，可继续编辑",
    ".xlsx": "Excel 工作簿，便于筛选统计",
    ".csv": "纯文本表格，通用性强",
    ".json": "完整字段数据，便于程序处理",
}

# 机身标记固定在哪个角度：**左侧**（9 点方向 = 180°）。
# 尼康 D5300 的模式转盘就是这样 —— 说明书「模式拨盘」那页的实物图里，
# 那个缺口（标记）画在 AUTO 的左边。拨盘是"盘面转、标记不动"。
MARK_ANGLE = 180.0

# ---- 松手惯性（真机转盘手感）----
#
# 真机上手指离开转盘之后，盘面还会凭惯性再滑一点，最后被弹簧卡进档位。这里分两段模拟：
#
#   1. **滑行**：角速度按 FLING_DAMPING 指数衰减（e^-3.2 ≈ 1 秒后只剩 4%），
#      期间每跨过一个档位响一声过档声；
#   2. **收尾**：速度掉到 FLING_MIN_SPEED 以下时，用 SNAP_DURATION 秒做一次
#      ease-out 缓动，把盘面平滑地吸进**最近**的那一档 —— 到位才响咔哒声。
#
# 于是"甩得快就多转过几档、轻轻一推就停在原地"这种手感自然就有了，
# 而且无论怎么甩，最后一定精确停在档位上（多段开关的本质不能被惯性破坏）。
FLING_DAMPING = 2.6              # 角速度衰减系数（1/秒）
FLING_MIN_SPEED = 70.0           # 转入收尾阶段的角速度阈值（度/秒）
FLING_MAX_SPEED = 1440.0         # 角速度上限（度/秒 = 每秒四圈），防止甩飞
FLING_START_SPEED = 60.0         # 低于这个速度不算"甩"：直接吸附，保留"点击档位"的手感
FLING_SAMPLE_WINDOW = 0.12       # 估算松手速度用的时间窗（秒）
SNAP_DURATION = 0.14             # 收尾吸附时长（秒）
INERTIA_TICK_MS = 16             # 惯性刷新间隔（约 60 fps）
PASS_SOUND_MIN_INTERVAL = 0.045  # 过档声最小间隔（秒）：快甩时一帧可能连跨几档，不限会卡壳

# 拨盘配色。**跟着应用主题走** —— 这个不能靠 QSS，因为盘面是自绘的。
#
# 浅色主题下窗口底是 #F3F3F3（浅灰），深色盘面对比强烈，好看；
# 深色主题下窗口底是 #202020，盘面**必须提亮**，否则整个盘会糊进背景里。
#
# 注意 ring 与 tick_on 要分开：
#   * ring（盘体外环）深色下要**变亮**，盘才浮得出来
#   * tick_on（当前档的刻度线）在深色盘面上画深色等于看不见，所以深色下改用尼康黄
DIAL_PALETTE: dict[str, dict[str, QColor]] = {
    "light": {
        "plate": QColor("#334155"),      # 内盘
        "ring": QColor("#1E293B"),       # 外环
        "tick_on": QColor("#1E293B"),    # 当前档刻度线
    },
    "dark": {
        "plate": QColor("#46566E"),      # 比浅色版提亮两档，压在 #202020 上才分明
        "ring": QColor("#5A6D88"),       # 外环提亮，给盘一圈边界
        "tick_on": QColor("#FFE100"),    # 深盘上画深线看不见，改用尼康黄
    },
}

NIKON = QColor("#FFE100")
WHITE = QColor("#FFFFFF")
HALO = QColor(255, 225, 0, 70)

# 中文字体候选（按好看程度排）；最后才直接注册字体文件。
_FONT_FAMILIES = ("Microsoft YaHei", "微软雅黑", "SimHei", "DengXian", "SimSun")
_FONT_FILES = (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf",
               r"C:\Windows\Fonts\Deng.ttf")
_resolved_font: str | None = None


def resolve_ui_font() -> str:
    """返回一个能显示中文的字体族名，找不到就返回空串。

    Qt6 起不再附带字体，而且**在某些环境里它连系统字体都枚举不到**
    （实测离屏渲染时 ``QFontDatabase.families()`` 返回空列表）——
    这时画出来的文字全是方块。所以这里多一层兜底：直接把字体文件注册进去。
    """
    global _resolved_font
    if _resolved_font is not None:
        return _resolved_font

    from PyQt6.QtGui import QFontDatabase

    families = set(QFontDatabase.families())
    for name in _FONT_FAMILIES:
        if name in families:
            _resolved_font = name
            return _resolved_font

    from pathlib import Path as _Path
    for path in _FONT_FILES:
        if not _Path(path).is_file():
            continue
        font_id = QFontDatabase.addApplicationFont(path)
        if font_id == -1:
            continue
        loaded = QFontDatabase.applicationFontFamilies(font_id)
        if loaded:
            _resolved_font = loaded[0]
            return _resolved_font

    _resolved_font = ""
    return _resolved_font


def mix_color(start: QColor, end: QColor, progress: float) -> QColor:
    """两个颜色之间按 ``progress``（0..1）线性混合（alpha 一起混）。

    主题切换是逐帧插值的（QSS 那边也是），自绘的盘面必须跟着一起插，
    否则整个界面在渐变、只有拨盘"啪"地跳过去。
    """
    t = max(0.0, min(1.0, float(progress)))
    return QColor(
        round(start.red() + (end.red() - start.red()) * t),
        round(start.green() + (end.green() - start.green()) * t),
        round(start.blue() + (end.blue() - start.blue()) * t),
        round(start.alpha() + (end.alpha() - start.alpha()) * t),
    )


def shortest_delta(start: float, end: float) -> float:
    """从 ``start`` 转到 ``end`` 的最短角差（带符号，范围 -180..180）。

    角度是"盘面转了多少度"的连续值，可能累积到 300° 甚至 -450°。直接相减会
    让盘面"倒着绕一大圈"，取最短路径才是转盘该有的动作。
    """
    return (end - start + 180.0) % 360.0 - 180.0


class FormatDial(QWidget):
    """五档输出格式拨盘。"""

    formatChanged = pyqtSignal(str)

    def __init__(self, parent: QWidget | None = None, *, sound: DialSound | None = None,
                 formats: tuple[tuple[str, str, str, str], ...] = DIAL_FORMATS) -> None:
        super().__init__(parent)
        self.formats = formats
        self._step = 360.0 / len(formats)
        # 默认停在 **AUTO** 档 —— 相机拨盘的默认位置就是 AUTO。
        # 刻意**按字母查找下标，不写死数字**：这个顺序已经改过一次
        # （见 DIAL_FORMATS 上面的说明），写死就会在下一次调整时变成别的档。
        self._index = next((i for i, item in enumerate(formats) if item[0] == "AUTO"), 0)
        self._angle = self._angle_for(self._index)   # 当前显示角度（连续值）
        self._drag_from_angle = 0.0
        self._drag_from_value = 0.0
        self._dragging = False
        self._hover_index: int | None = None
        self._sound = sound if sound is not None else DialSound()
        self._dark = False
        self._mix = 0.0                  # 盘面的"深色程度"，主题过渡时会走中间值
        self._apply_palette()

        # 松手惯性的状态机：_phase 为 None 表示盘面静止，
        # "glide" = 松手后的惯性滑行，"snap" = 落进档位前的收尾缓动。
        self._phase: str | None = None
        self._velocity = 0.0                      # 当前角速度（度/秒，带符号）
        self._snap_from = 0.0
        self._snap_to = 0.0
        self._snap_elapsed = 0.0
        self._snap_index = 0
        self._move_samples: list[tuple[float, float]] = []   # [(时刻, 角度)]，用来估算松手速度
        self._last_pass_sound = 0.0
        self._timer: QTimer | None = None
        self._last_tick = 0.0

        self.setMinimumSize(96, 96)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setMouseTracking(True)
        self.setCursor(Qt.CursorShape.OpenHandCursor)
        self.setAccessibleName("输出格式拨盘")
        self.setToolTip("转动拨盘选择输出格式（也可用滚轮、方向键或点击档位）")

    # ------------------------------------------------------------ 主题
    def _apply_palette(self, mix: float | None = None) -> None:
        """按"深色程度"取盘面颜色：``mix`` 0 = 浅色主题，1 = 深色主题。

        中间值是**主题过渡中的一帧**（主窗口切主题时会逐帧喂进来）。
        """
        if mix is None:
            mix = 1.0 if self._dark else 0.0
        mix = max(0.0, min(1.0, float(mix)))
        light = DIAL_PALETTE["light"]
        dark = DIAL_PALETTE["dark"]
        self._plate = mix_color(light["plate"], dark["plate"], mix)
        self._ring = mix_color(light["ring"], dark["ring"], mix)
        self._tick_on = mix_color(light["tick_on"], dark["tick_on"], mix)
        self._mix = mix

    def theme_mix(self) -> float:
        """当前盘面的深色程度（0 = 浅色，1 = 深色）。"""
        return self._mix

    def is_dark(self) -> bool:
        return bool(self._dark)

    def set_dark(self, dark: bool) -> None:
        """切换深/浅配色并重绘。盘面是自绘的，QSS 管不到它。"""
        self.set_theme_mix(1.0 if bool(dark) else 0.0)

    def set_theme_mix(self, mix: float) -> None:
        """铺一帧"深色程度"。

        主窗口切主题时不是"啪"一下换色，而是把两份 token 逐帧插值 ——
        盘面也必须走同一条曲线，不然界面上唯一会跳的就是它。
        """
        mix = max(0.0, min(1.0, float(mix)))
        if mix == self._mix and (mix >= 0.5) == bool(self._dark):
            return
        self._dark = mix >= 0.5
        self._apply_palette(mix)
        self.update()

    # ------------------------------------------------------------ 几何
    def _angle_for(self, index: int) -> float:
        """第 index 档对应的角度：0 档在正上方，顺时针递增。"""
        return -90.0 + index * self._step

    def _active_index_for(self, angle: float) -> int:
        """离给定角度最近、且已经转过去的那一档。"""
        offset = (angle + 90.0) % 360.0
        return int(round(offset / self._step)) % len(self.formats)

    def _center(self) -> QPointF:
        return QPointF(self.width() / 2.0, self.height() / 2.0)

    def _radius(self) -> float:
        return min(self.width(), self.height()) / 2.0 - 2.0

    def _pointer_angle(self, point: QPointF) -> float:
        center = self._center()
        return math.degrees(math.atan2(point.y() - center.y(), point.x() - center.x()))

    # ------------------------------------------------------------ 对外接口
    def current_suffix(self) -> str:
        return self.formats[self._index][3]

    def current_name(self) -> str:
        return self.formats[self._index][1]

    def current_full_name(self) -> str:
        return self.formats[self._index][2]

    def current_description(self) -> str:
        """当前格式的一行说明小字。"""
        return DIAL_DESCRIPTIONS.get(self.formats[self._index][3], "")

    def set_current_suffix(self, suffix: str) -> bool:
        """按后缀设置档位（大小写无关）；找不到返回 False。

        刻意**不**发 ``formatChanged`` 信号：这样主窗口同步"路径框 -> 拨盘"时
        不会绕回"拨盘 -> 路径框"，省掉一套防死循环的标志位。
        """
        wanted = (suffix or "").lower()
        self._halt_inertia()          # 外部直接指定档位：先停住惯性，别被下一帧推走
        for index, item in enumerate(self.formats):
            if item[3] == wanted:
                self._index = index
                self._angle = self._angle_for(index)
                self.update()
                return True
        return False

    def set_muted(self, muted: bool) -> None:
        """静音 / 恢复拨盘音效。"""
        self._sound.muted = bool(muted)

    def is_muted(self) -> bool:
        return bool(self._sound.muted)

    def set_volume(self, volume: float) -> None:
        self._sound.set_volume(volume)

    # ------------------------------------------------------------ 绘制
    def paintEvent(self, event) -> None:  # noqa: ANN001 - Qt 回调签名固定
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)

        center = self._center()
        radius = self._radius()
        plate_r = radius
        face_r = radius - max(9.0, radius * 0.16)

        # 盘体：外环 + 内盘（内盘用径向渐变做出一点"凹陷"感）
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(self._ring))
        painter.drawEllipse(center, plate_r, plate_r)

        gradient = QRadialGradient(center, face_r)
        gradient.setColorAt(0.0, self._plate.lighter(112))
        gradient.setColorAt(1.0, self._plate.darker(112))
        painter.setBrush(QBrush(gradient))
        painter.drawEllipse(center, face_r, face_r)

        # 盘面要转多少度：把当前档转到**机身标记**的位置（左侧）。
        # 真相机的模式转盘是**盘面转、机身标记不动**，这里照做 —— 所以下面
        # 刻度和缩写都在"盘面坐标系"里画，而黄色扇形和指针留在固定坐标系。
        spin = MARK_ANGLE - self._angle

        # 悬浮档位的柔光提示（属于盘面，跟着一起转）
        if self._hover_index is not None and not self._dragging:
            painter.save()
            painter.translate(center)
            painter.rotate(spin)
            painter.translate(-center.x(), -center.y())
            self._draw_sector(painter, center, plate_r, face_r,
                              self._angle_for(self._hover_index), HALO)
            painter.restore()

        # 当前档位：尼康黄扇形。盘面转过之后它总在标记位置，所以角度写死 MARK_ANGLE。
        self._draw_sector(painter, center, plate_r, face_r, MARK_ANGLE, NIKON)

        # 内盘重新盖在扇形之上，让黄色只留在外环上
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(gradient))
        painter.drawEllipse(center, face_r, face_r)

        # 刻度 + 缩写（整块盘面一起旋转）
        # 字体走 resolve_ui_font()：Qt 可能枚举不到任何字体，那时继承来的字体
        # 会渲染成方块（离屏渲染实测如此）。
        abbr_font = QFont(resolve_ui_font() or self.font().family())
        abbr_font.setStyleHint(QFont.StyleHint.SansSerif)
        abbr_font.setPointSizeF(max(7.0, radius * 0.17))
        abbr_font.setBold(True)
        painter.setFont(abbr_font)
        metrics = QFontMetrics(abbr_font)

        painter.save()
        painter.translate(center)
        painter.rotate(spin)
        painter.translate(-center.x(), -center.y())

        # 外环细齿纹（防滑滚花）：真实相机转盘边缘的一圈细竖纹，随盘面一起转。
        # 用半透明白线压在深色外环和尼康黄扇形上，两种主题下都看得清。
        ring_width = plate_r - face_r
        tooth_count = 48
        tooth_pen = QPen(QColor(255, 255, 255, 54), max(1.1, radius * 0.014),
                         Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
        painter.setPen(tooth_pen)
        tooth_out = plate_r - 0.6
        tooth_in = face_r + ring_width * 0.36
        for tooth in range(tooth_count):
            radians_t = 2.0 * math.pi * tooth / tooth_count
            painter.drawLine(QPointF(center.x() + tooth_in * math.cos(radians_t),
                                     center.y() + tooth_in * math.sin(radians_t)),
                             QPointF(center.x() + tooth_out * math.cos(radians_t),
                                     center.y() + tooth_out * math.sin(radians_t)))

        for index, (abbr, _short, _full, _suffix) in enumerate(self.formats):
            angle = self._angle_for(index)
            active = index == self._index
            radians = math.radians(angle)

            # 刻度线
            r1 = face_r - 1.0
            r2 = face_r - max(5.0, radius * 0.09)
            painter.setPen(QPen(self._tick_on if active else WHITE, max(1.6, radius * 0.022),
                                Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            painter.drawLine(QPointF(center.x() + r1 * math.cos(radians),
                                     center.y() + r1 * math.sin(radians)),
                             QPointF(center.x() + r2 * math.cos(radians),
                                     center.y() + r2 * math.sin(radians)))

            # 缩写：沿半径方向摆放（字顶朝盘外），跟相机转盘的印字一样。
            # 这样无论盘面转到哪一档，那一档的字母都正好**正立**：
            # 最终朝向 = spin + (angle - MARK_ANGLE)，而 spin = MARK_ANGLE - angle，
            # 两者相加恒为 0。
            #
            # 一律画白色：字母位于**内盘**（深色）上，而高亮扇形只在**外环**，
            # 所以给当前档用深色会导致它落到深色底上看不清。区分当前档靠扇形本身。
            text_r = face_r - max(13.0, radius * 0.30)
            painter.setPen(WHITE)
            box = metrics.boundingRect(abbr)
            painter.save()
            painter.translate(center.x() + text_r * math.cos(radians),
                              center.y() + text_r * math.sin(radians))
            painter.rotate(angle - MARK_ANGLE)
            painter.drawText(QPointF(-box.width() / 2.0,
                                     box.height() / 2.0 - metrics.descent()), abbr)
            painter.restore()

        painter.restore()

        # 机身标记：固定在**左侧**（盘面转到位，当前档永远落在那里）。
        # 画成一颗朝左的白色小三角（◀），压在外环的尼康黄扇形上；加一圈深色
        # 描边，否则白三角落在亮黄上对比不够。它不随盘面转，只标"挡位就在这"。
        ring_width = plate_r - face_r
        apex_r = plate_r - max(2.4, ring_width * 0.20)
        base_r = apex_r - max(7.5, ring_width * 0.86)
        half_h = max(3.4, ring_width * 0.42)
        marker = QPainterPath()
        marker.moveTo(center.x() - apex_r, center.y())
        marker.lineTo(center.x() - base_r, center.y() - half_h)
        marker.lineTo(center.x() - base_r, center.y() + half_h)
        marker.closeSubpath()
        painter.setPen(QPen(self._ring.darker(135), max(1.2, radius * 0.016),
                            Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap,
                            Qt.PenJoinStyle.RoundJoin))
        painter.setBrush(QBrush(WHITE))
        painter.drawPath(marker)

        # 轴心：白圆 + 一个跟盘面同色系但更深的点。
        # 不能写死深色 —— 深色主题下盘面本身是亮的，写死会失去对比。
        hub = max(3.5, radius * 0.09)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(WHITE))
        painter.drawEllipse(center, hub, hub)
        painter.setBrush(QBrush(self._plate.darker(150)))
        painter.drawEllipse(center, hub * 0.42, hub * 0.42)

        # 焦点框（键盘操作时可见）
        if self.hasFocus():
            pen = QPen(NIKON, 2.0, Qt.PenStyle.DashLine)
            painter.setPen(pen)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawEllipse(center, plate_r - 1.0, plate_r - 1.0)

    def _draw_sector(self, painter: QPainter, center: QPointF, plate_r: float,
                     face_r: float, angle: float, color: QColor) -> None:
        """在"外环"区域画一个扇形高亮。

        注意角度方向的差异：``QPainter.drawPie`` 按**逆时针**解释角度（以 3 点钟为 0），
        而本控件的角度是屏幕坐标下的顺时针（y 轴向下）。所以这里要取负号，
        否则扇形会跑到指针的镜像位置上去。
        """
        inset = 3.0
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(color))
        painter.drawPie(QRectF(center.x() - plate_r, center.y() - plate_r,
                               plate_r * 2, plate_r * 2),
                        int(-(angle + self._step / 2 - inset) * 16),
                        int((self._step - inset * 2) * 16))

    # ------------------------------------------------------------ 松手惯性
    def is_flinging(self) -> bool:
        """盘面正在凭惯性转动吗（松手之后的滑行或落档阶段）。"""
        return self._phase is not None

    def stop_inertia(self) -> None:
        """立刻刹住惯性，并落到最近的档位上。

        用户重新按住拨盘时调用 —— 否则定时器会在下一帧把盘面又推走，
        出现"手按住了它还在自己转"。
        """
        if self._phase is None:
            return
        self._halt_inertia()
        self._commit(self._active_index_for(self._angle), audible=False)

    def _halt_inertia(self) -> None:
        """停住惯性但**不碰档位**。

        给"马上就要自己指定档位"的路径用（滚轮 / 方向键 / ``set_current_suffix``）：
        那里紧接着就会 ``_commit`` 到新档位，先落一次旧档位会白发一个信号。
        """
        self._stop_motion_timer()
        self._velocity = 0.0

    def _fling(self, velocity: float) -> None:
        """以给定的角速度（度/秒）开始惯性滑行。"""
        self._velocity = max(-FLING_MAX_SPEED, min(FLING_MAX_SPEED, float(velocity)))
        self._phase = "glide"
        self._start_motion_timer()

    def _start_motion_timer(self) -> None:
        if self._timer is None:
            self._timer = QTimer(self)
            self._timer.setTimerType(Qt.TimerType.PreciseTimer)   # 默认的粗定时器会抖
            self._timer.setInterval(INERTIA_TICK_MS)
            self._timer.timeout.connect(self._on_inertia_tick)
        self._last_tick = time.monotonic()
        self._timer.start()

    def _stop_motion_timer(self) -> None:
        if self._timer is not None and self._timer.isActive():
            self._timer.stop()
        self._phase = None

    def _on_inertia_tick(self) -> None:
        """定时器回调：按真实流逝的时间推进一帧。"""
        now = time.monotonic()
        # 卡顿时（拖窗口、GC、磁盘忙）不要一帧跳过好几档，最多按 50 ms 算。
        dt = min(0.05, max(0.0, now - self._last_tick))
        self._last_tick = now
        if not self._advance_inertia(dt):
            self._stop_motion_timer()

    def _advance_inertia(self, dt: float) -> bool:
        """推进一帧惯性，返回 True 表示还在动。

        做成"喂一个 dt"而不是自己去读时钟，是为了**让测试能同步推进**：
        否则测试只能 sleep 等定时器，既慢又不稳。
        """
        if self._phase is None or dt <= 0.0:
            return False

        if self._phase == "glide":
            self._velocity *= math.exp(-FLING_DAMPING * dt)
            self._apply_angle(self._angle + self._velocity * dt, audible=True)
            if abs(self._velocity) <= FLING_MIN_SPEED:
                self._begin_snap()
            return True

        # 收尾：ease-out cubic，最后一刻才"咔"地贴住档位
        self._snap_elapsed += dt
        progress = min(1.0, self._snap_elapsed / SNAP_DURATION)
        eased = 1.0 - (1.0 - progress) ** 3
        travel = shortest_delta(self._snap_from, self._snap_to)
        self._apply_angle(self._snap_from + travel * eased, audible=False)
        if progress >= 1.0:
            index = self._snap_index
            self._stop_motion_timer()
            self._velocity = 0.0
            self._commit(index, audible=True)     # 到位：实的咔哒声
            return False
        return True

    def _begin_snap(self) -> None:
        """滑行结束 → 收尾阶段：把盘面平滑地吸进最近的那一档。"""
        self._snap_index = self._active_index_for(self._angle)
        self._snap_from = self._angle
        self._snap_to = self._angle_for(self._snap_index)
        self._snap_elapsed = 0.0
        self._phase = "snap"

    def _estimate_velocity(self) -> float:
        """用最近 ``FLING_SAMPLE_WINDOW`` 秒的移动估算松手角速度（度/秒）。

        不取"最后两个事件之间"的速度：那可能只跨一两毫秒，鼠标抖一下就变成
        一个荒唐的大速度。取一小段时间的平均更接近手感。
        """
        samples = self._move_samples
        if len(samples) < 2:
            return 0.0
        last_time, last_angle = samples[-1]
        first_time, first_angle = samples[0]
        for stamp, angle in samples:
            if last_time - stamp <= FLING_SAMPLE_WINDOW:
                first_time, first_angle = stamp, angle
                break
        elapsed = last_time - first_time
        if elapsed < 1e-3:
            return 0.0
        return shortest_delta(first_angle, last_angle) / elapsed

    # ------------------------------------------------------------ 交互
    def _apply_angle(self, angle: float, *, audible: bool) -> None:
        before = self._active_index_for(self._angle)
        self._angle = angle % 360.0
        after = self._active_index_for(self._angle)
        if audible and before != after:
            now = time.monotonic()
            if now - self._last_pass_sound >= PASS_SOUND_MIN_INTERVAL:
                self._last_pass_sound = now
                self._sound.play("pass")    # 转过一个档位：轻响
        self.update()

    def _commit(self, index: int, *, audible: bool) -> None:
        """吸附到指定档位。"""
        index %= len(self.formats)
        changed = index != self._index
        self._index = index
        self._angle = self._angle_for(index)
        self.update()
        if audible:
            self._sound.play("detent")      # 到位：实的咔哒声
        if changed:
            self.formatChanged.emit(self.formats[index][3])

    def mousePressEvent(self, event) -> None:  # noqa: ANN001
        if event.button() != Qt.MouseButton.LeftButton:
            super().mousePressEvent(event)
            return
        self.setFocus(Qt.FocusReason.MouseFocusReason)
        self.stop_inertia()          # 手重新按住：先刹住还在滑的盘面
        point = event.position()
        distance = math.hypot(point.x() - self._center().x(), point.y() - self._center().y())
        if distance < self._radius() * 0.35:
            # 点轴心：切到下一档，像按一下旋钮
            self._commit(self._index + 1, audible=True)
            return
        self._dragging = True
        self._drag_from_angle = self._pointer_angle(point)
        self._drag_from_value = self._angle
        self._move_samples = [(time.monotonic(), self._angle)]   # 速度采样的起点
        self.setCursor(Qt.CursorShape.ClosedHandCursor)

    def mouseMoveEvent(self, event) -> None:  # noqa: ANN001
        point = event.position()
        if self._dragging:
            delta = self._pointer_angle(point) - self._drag_from_angle
            # 处理跨越 ±180° 的跳变
            while delta > 180.0:
                delta -= 360.0
            while delta < -180.0:
                delta += 360.0
            # 指针顺时针转（delta > 0）时盘面也要顺时针转；盘面旋转角是 spin = MARK_ANGLE - _angle，
            # 所以 _angle 要跟着**减小**，方向才和手的动作一致。
            self._apply_angle(self._drag_from_value - delta, audible=True)
            # 记下这一点的时刻和角度，松手时用来估算甩动速度
            self._move_samples.append((time.monotonic(), self._angle))
            del self._move_samples[:-32]
            return

        # 悬浮高亮
        distance = math.hypot(point.x() - self._center().x(), point.y() - self._center().y())
        previous = self._hover_index
        if distance <= self._radius():
            self._hover_index = self._active_index_for(self._pointer_angle(point))
        else:
            self._hover_index = None
        if previous != self._hover_index:
            self.update()

    def mouseReleaseEvent(self, event) -> None:  # noqa: ANN001
        if not self._dragging:
            super().mouseReleaseEvent(event)
            return
        self._dragging = False
        self.unsetCursor()
        velocity = self._estimate_velocity()
        self._move_samples = []
        if abs(velocity) >= FLING_START_SPEED:
            # 甩得够快：交给惯性，滑到停为止（真机就是这么停下来的）
            self._fling(velocity)
            return
        # 轻点或慢慢拖：吸附到盘面**当前**正对机身标记的那一档。
        # 不能拿指针的绝对角度去算 —— 盘面转过的角度和指针转过的角度不是一回事
        # （指针停在哪儿，和哪一档现在正对标记没有直接关系），那样会跳到无关档位。
        target = self._active_index_for(self._angle)
        self._commit(target, audible=True)

    def leaveEvent(self, event) -> None:  # noqa: ANN001
        if self._hover_index is not None:
            self._hover_index = None
            self.update()
        super().leaveEvent(event)

    def wheelEvent(self, event) -> None:  # noqa: ANN001
        steps = event.angleDelta().y()
        if not steps:
            return
        self._halt_inertia()          # 滚轮接管：惯性让位
        self._commit(self._index + (1 if steps > 0 else -1), audible=True)
        event.accept()

    def keyPressEvent(self, event) -> None:  # noqa: ANN001
        key = event.key()
        if key in (Qt.Key.Key_Right, Qt.Key.Key_Down):
            self._halt_inertia()
            self._commit(self._index + 1, audible=True)
        elif key in (Qt.Key.Key_Left, Qt.Key.Key_Up):
            self._halt_inertia()
            self._commit(self._index - 1, audible=True)
        elif key == Qt.Key.Key_Home:
            self._halt_inertia()
            self._commit(0, audible=True)
        elif key == Qt.Key.Key_End:
            self._halt_inertia()
            self._commit(len(self.formats) - 1, audible=True)
        elif Qt.Key.Key_1 <= key <= Qt.Key.Key_9:
            index = key - Qt.Key.Key_1
            self._halt_inertia()
            if index < len(self.formats):
                self._commit(index, audible=True)
            else:
                super().keyPressEvent(event)
        else:
            super().keyPressEvent(event)

    def sizeHint(self):  # noqa: ANN201
        from PyQt6.QtCore import QSize
        return QSize(128, 128)
