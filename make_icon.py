# -*- coding: utf-8 -*-
"""一次性生成应用图标 assets/icon.ico（多尺寸，供 PyInstaller --icon 与窗口使用）。

运行：python make_icon.py
产物：assets/icon.ico
"""
import os

from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "assets")
os.makedirs(ASSETS, exist_ok=True)

SIZE = 256


def _font(size):
    for name in ("msyh.ttc", "msyhbd.ttc", "simhei.ttf", "simsun.ttc"):
        path = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", name)
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def draw_icon(size):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    # 圆角方形底色：深蓝 → 蓝紫 垂直渐变
    top = (38, 86, 186)      # #2656BA
    bottom = (88, 58, 176)   # #583AB0
    radius = size * 0.18
    for y in range(size):
        t = y / max(size - 1, 1)
        color = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3)) + (255,)
        d.line([(0, y), (size, y)], fill=color)
    # 用圆角遮罩裁出圆角方形
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, size - 1, size - 1], radius=radius, fill=255)
    img.putalpha(mask)

    # 白色文档轮廓（居中偏上）
    scale = size / SIZE
    doc_w, doc_h = 150 * scale, 180 * scale
    x0 = (size - doc_w) / 2
    y0 = (size - doc_h) / 2 - 18 * scale
    fold = 34 * scale
    d.rounded_rectangle([x0, y0, x0 + doc_w, y0 + doc_h], radius=14 * scale, fill=(255, 255, 255, 255))
    # 折角
    d.polygon(
        [(x0 + doc_w - fold, y0), (x0 + doc_w, y0 + fold), (x0 + doc_w - fold, y0 + fold)],
        fill=(0, 0, 0, 0),
    )
    d.rectangle([x0 + doc_w - fold, y0, x0 + doc_w, y0 + fold], fill=(205, 210, 225, 255))
    # 文字行
    line_y = y0 + 78 * scale
    for i, w in enumerate((0.62, 0.78, 0.5)):
        lx = x0 + 26 * scale
        ly = line_y + i * 30 * scale
        d.rounded_rectangle([lx, ly, lx + doc_w * w, ly + 10 * scale], radius=5 * scale,
                            fill=(56, 74, 128, 255))
    return img


def main():
    # 大图（256）绘制，其余尺寸由 PIL 缩放，保证小尺寸清晰
    base = draw_icon(256)
    sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    base.save(os.path.join(ASSETS, "icon.ico"), format="ICO", sizes=sizes)
    print("已生成 assets/icon.ico")


if __name__ == "__main__":
    main()
