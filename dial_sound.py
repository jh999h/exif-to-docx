# SPDX-License-Identifier: GPL-2.0-or-later
"""拨盘的"咔哒"声：用 QSoundEffect 播放两声短音效。

音源有两套，**优先用真实录音**：

1. ``assets/dial_detent.wav`` / ``assets/dial_pass.wav`` —— 用户拿 iPhone 录的
   尼康 D5300 模式转盘声，用 ffmpeg 裁出来的一声"吸附"（150 ms）和一声"过档"
   （22 ms，高通 600 Hz 让它更脆）。真实转盘那点"第二声"回响保留着，比合成音有质感。
2. 找不到上面两个文件时，回退到**程序合成**（最早的做法）：噪声脉冲 × 指数衰减，
   再叠一点正弦 body。这样源码运行和打包运行都不会哑。

音色分工：

* **detent**：吸附到档位时响，一声偏"实"的咔哒 —— 合成版是噪声脉冲 + 快速指数衰减，
  再叠一点 900Hz 的"body"，让它听起来不像纯电流噪声；
* **pass**：转动经过中间位置时响，比 detent 轻、短、脆，模拟拨盘齿划过的手感。

播放用 ``QSoundEffect``：它是为游戏音效设计的，延迟低、支持快速重复触发，
正好适合"快速转动时连发好几声"的场景（``winsound`` 在这里会互相打断）。

没有音频设备（比如无头环境）时不会炸 —— 构造或播放失败就静默降级。
"""

from __future__ import annotations

import array
import atexit
import math
import os
import random
import shutil
import tempfile
import wave
from pathlib import Path

from run_log import get_logger

logger = get_logger(__name__)

SAMPLE_RATE = 44100

_scratch_directory_cache: Path | None = None


def _scratch_directory() -> Path:
    """进程内复用一个临时目录放合成的 wav，退出时清理。

    原先直接用 ``tempfile.mkdtemp()`` —— 它**只创建、不清理**，于是每构造一次
    ``DialSound``（每跑一次测试、每启动一次程序）就在 %TEMP% 里留下一个
    ``exif_dial_sound_xxxx`` 目录，实测攒了 87 个。现在按进程 PID 复用同一个
    目录，并注册 ``atexit`` 在退出时删掉它。
    """
    global _scratch_directory_cache
    if _scratch_directory_cache is None:
        directory = Path(tempfile.gettempdir()) / f"exif_dial_sound_{os.getpid()}"
        directory.mkdir(parents=True, exist_ok=True)
        atexit.register(shutil.rmtree, directory, ignore_errors=True)
        _scratch_directory_cache = directory
    return _scratch_directory_cache


def _synthesize(path: Path, *, duration_ms: int, decay: float, noise: float,
                body_hz: float, body: float, seed: int) -> None:
    """合成一声短促的敲击：噪声脉冲 × 指数衰减（+ 一点正弦 body）。"""
    count = max(1, int(SAMPLE_RATE * duration_ms / 1000))
    rng = random.Random(seed)
    samples = array.array("h")
    for index in range(count):
        progress = index / count
        envelope = math.exp(-progress * decay)
        value = rng.uniform(-1.0, 1.0) * noise
        if body:
            value += math.sin(2 * math.pi * body_hz * index / SAMPLE_RATE) * body
        value *= envelope
        samples.append(int(max(-1.0, min(1.0, value)) * 20000))

    with wave.open(str(path), "wb") as handle:
        handle.setnchannels(1)
        handle.setsampwidth(2)
        handle.setframerate(SAMPLE_RATE)
        handle.writeframes(samples.tobytes())


def _packaged_clip(name: str) -> Path | None:
    """在 ``assets/`` 里找随包分发的录音。

    复用 ``process_utils.search_directories()`` —— 它已经把"源码目录、exe 所在目录、
    PyInstaller 解压目录（``sys._MEIPASS``）"都列进去了，所以源码运行和打包运行
    走的是同一条查找逻辑（图标就是这么找的，见 ``app_icon_path``）。
    """
    from process_utils import search_directories

    for directory in search_directories():
        candidate = directory / "assets" / name
        if candidate.is_file():
            return candidate
    return None


def build_click_files(directory: Path) -> dict[str, Path]:
    """返回 {名字: 路径}：优先真实录音，找不到才合成。"""
    directory.mkdir(parents=True, exist_ok=True)
    specs = {
        # 回退用的合成参数。吸附声：短、脆、有实体感
        "detent": dict(duration_ms=26, decay=9.0, noise=0.85, body_hz=900.0,
                       body=0.35, seed=20261),
        # 过档声：更短、更闷、更轻
        "pass": dict(duration_ms=12, decay=16.0, noise=0.55, body_hz=1500.0,
                     body=0.10, seed=777),
    }
    result: dict[str, Path] = {}
    for name, spec in specs.items():
        packaged = _packaged_clip(f"dial_{name}.wav")
        if packaged is not None:
            result[name] = packaged
            continue
        target = directory / f"dial_{name}.wav"
        if not target.is_file():
            _synthesize(target, **spec)
        result[name] = target
    return result


class DialSound:
    """拨盘音效播放器；构造失败或没有音频设备时静默降级。"""

    def __init__(self, directory: Path | None = None, volume: float = 0.35) -> None:
        self.available = False
        self.muted = False
        self.volume = volume
        self._effects: dict[str, object] = {}
        self._directory = directory

        try:
            from PyQt6.QtCore import QUrl
            from PyQt6.QtMultimedia import QSoundEffect

            base = directory or _scratch_directory()
            sources = build_click_files(base)
            for name, path in sources.items():
                effect = QSoundEffect()
                effect.setSource(QUrl.fromLocalFile(str(path)))
                effect.setVolume(volume)
                self._effects[name] = effect
            self.available = bool(self._effects)
            # 记下实际用的是**录音**还是**合成音**。打包版"拨盘不响"曾经是彻头彻尾的
            # 静默失败（QtMultimedia 被 excludes 掉那回），有这行日志才知道该查哪一步。
            logger.debug("拨盘音效：%s", {name: str(path) for name, path in sources.items()})
        except Exception as error:  # noqa: BLE001 - 没装 QtMultimedia / 没有音频设备都不该影响主流程
            logger.warning("拨盘音效不可用（不影响报告生成）：%s", error)
            self._effects = {}
            self.available = False

    def play(self, kind: str = "detent") -> None:
        """播放一声；静音、不可用或出错都直接返回。"""
        if self.muted or not self.available:
            return
        effect = self._effects.get(kind)
        if effect is None:
            return
        try:
            effect.stop()
            effect.play()
        except Exception:  # noqa: BLE001
            pass

    def set_volume(self, volume: float) -> None:
        self.volume = max(0.0, min(1.0, volume))
        for effect in self._effects.values():
            try:
                effect.setVolume(self.volume)
            except Exception:  # noqa: BLE001
                pass
