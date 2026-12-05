# -*- coding: utf-8 -*-
"""Tạo icon ứng dụng assets/app_icon.ico từ ảnh nguồn bằng Pillow (chỉ dùng lúc build)."""

import os
import sys
from PIL import Image, ImageDraw

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_SRC = os.path.join(ROOT, "assets", "image_202606139f1dd8ae9a92dfae127fe5d5a952e93f.jpg")
OUT_PATH = os.path.join(ROOT, "assets", "app_icon.ico")


def build_icon(src_path=DEFAULT_SRC, out_path=OUT_PATH):
    """Cắt vuông, resize 512x512, bo góc mượt và xuất multi-size .ico."""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    img = Image.open(src_path).convert("RGBA")
    w, h = img.size
    side = min(w, h)
    left = (w - side) // 2
    top = (h - side) // 2
    img = img.crop((left, top, left + side, top + side))

    size = 512
    img = img.resize((size, size), Image.Resampling.LANCZOS)

    # Mặt nạ bo góc mềm dùng supersample 2x để viền mượt
    scale = 2
    mask_hi = Image.new("L", (size * scale, size * scale), 0)
    draw = ImageDraw.Draw(mask_hi)
    draw.rounded_rectangle(
        [0, 0, size * scale - 1, size * scale - 1],
        radius=96 * scale,
        fill=255,
    )
    mask = mask_hi.resize((size, size), Image.Resampling.LANCZOS)
    img.putalpha(mask)

    sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    img.save(out_path, format="ICO", sizes=sizes)
    return out_path


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_SRC
    p = build_icon(src)
    print(f"Created icon from {src} -> {p} ({os.path.getsize(p)} bytes)")
