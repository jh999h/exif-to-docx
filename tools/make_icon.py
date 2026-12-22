# SPDX-License-Identifier: GPL-2.0-or-later
"""生成程序图标（assets/icon.ico）。

用法::

    python tools/make_icon.py

图标源图是 ``assets/icon-source.png`` —— 一张 1024×1024 的透明 PNG，由
Photoshop 绘制（黑色圆盘 + 6 片 #FFE100 尼康黄快门叶片 + 六边形中心孔）。
本脚本只负责把它合成为多尺寸 .ico，并生成一张 256 的预览图。

**为什么不用代码硬画**：ico 里 16/32 这些极小尺寸需要单独的形体取舍，
纯几何代码画出来的东西在 16px 下容易糊成一团；用设计软件出源图、再按尺寸
合成，效果可控得多。

（2.1.0 之前这里是用 Pillow 画一个蓝色相机图标；换成尼康配色后改为上述流程。
 要改设计就重新导出一张 1024×1024 透明 PNG 覆盖 ``assets/icon-source.png``，
 再跑本脚本即可 —— 不要直接改 icon.ico，它每次都是从这里重新生成的。）
"""

from __future__ import annotations

from pathlib import Path

from PIL import Image

# ico 里要包含的尺寸；16/32 给任务栏和文件列表，256 给"大图标"视图。
ICON_SIZES = ((16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256))
ASSETS = Path(__file__).resolve().parent.parent / "assets"
SOURCE = ASSETS / "icon-source.png"
TARGET = ASSETS / "icon.ico"
PREVIEW = ASSETS / "icon_preview.png"


def main() -> int:
    if not SOURCE.is_file():
        raise SystemExit(f"缺少图标源图：{SOURCE}\n（需要一张 1024×1024 的透明 PNG）")

    source = Image.open(SOURCE).convert("RGBA")
    if source.width != source.height:
        raise SystemExit(f"源图必须是正方形，当前是 {source.size}")
    if source.width < 256:
        raise SystemExit(f"源图太小（{source.width}px），至少 256×256，推荐 1024×1024")

    TARGET.parent.mkdir(parents=True, exist_ok=True)
    source.save(TARGET, format="ICO", sizes=ICON_SIZES)
    source.resize((256, 256), Image.LANCZOS).save(PREVIEW)

    with Image.open(TARGET) as written:
        sizes = sorted(written.info.get("sizes", []))
    print(f"已生成：{TARGET}")
    print(f"  尺寸：{', '.join(str(w) for w, _ in sizes)}")
    print(f"预览图：{PREVIEW}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
