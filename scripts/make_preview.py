# -*- coding: utf-8 -*-
"""把 render_check.sh 导出的 p-*.png 拼成一张总览图。

用法:
    python scripts/make_preview.py <png_dir> <out.png> [--cols 5] [--width 640]
"""
import argparse
import glob
import os

from PIL import Image, ImageDraw


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("png_dir")
    ap.add_argument("out")
    ap.add_argument("--cols", type=int, default=5)
    ap.add_argument("--width", type=int, default=640)
    ap.add_argument("--height", type=int, default=360)
    ap.add_argument("--pad", type=int, default=18)
    args = ap.parse_args()

    files = sorted(glob.glob(os.path.join(args.png_dir, "p-*.png")))
    if not files:
        raise SystemExit("未找到 p-*.png，请先运行 render_check.sh")

    cols = args.cols
    rows = (len(files) + cols - 1) // cols
    w, h, pad = args.width, args.height, args.pad
    canvas = Image.new("RGB", (pad + cols * (w + pad), pad + rows * (h + pad)), (236, 232, 222))
    draw = ImageDraw.Draw(canvas)
    for i, fp in enumerate(files):
        im = Image.open(fp).convert("RGB").resize((w, h), Image.LANCZOS)
        x = pad + (i % cols) * (w + pad)
        y = pad + (i // cols) * (h + pad)
        canvas.paste(im, (x, y))
        draw.rectangle([x, y, x + w - 1, y + h - 1], outline=(200, 188, 165), width=1)

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    canvas.save(args.out, optimize=True)
    print("saved:", args.out)


if __name__ == "__main__":
    main()
