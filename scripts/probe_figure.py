# -*- coding: utf-8 -*-
"""量图：报告尺寸、坐标轴边框位置、指定颜色的色块行范围。

用法：
  python probe_figure.py fig.png
  python probe_figure.py fig.png --colors "190,76,234;242,91,172"

输出用于填 figure_localize.py 的 plan.json：
- axes：长横线/竖线的位置（推断子图边界）
- swatches：每种颜色出现的行区间与 x 范围（图例色块位置）
"""
import sys, argparse
import numpy as np
from PIL import Image


def groups(vals, gap=2):
    out = []
    for v in vals:
        if out and v - out[-1][-1] <= gap:
            out[-1].append(v)
        else:
            out.append([v])
    return [(g[0], g[-1]) for g in out]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("image")
    ap.add_argument("--colors", default="", help='如 "190,76,234;242,91,172"')
    ap.add_argument("--tol", type=int, default=15)
    args = ap.parse_args()

    a = np.array(Image.open(args.image).convert("RGB")).astype(int)
    h, w, _ = a.shape
    print(f"size: {w} x {h}")

    dark = a.mean(axis=2) < 200
    rows = groups([i for i, v in enumerate(dark.sum(axis=1)) if v > w * 0.25])
    cols = groups([i for i, v in enumerate(dark.sum(axis=0)) if v > h * 0.25])
    print("axes rows:", rows)
    print("axes cols:", cols)

    for spec in [s for s in args.colors.split(";") if s.strip()]:
        c = [int(x) for x in spec.split(",")]
        m = ((np.abs(a[:, :, 0] - c[0]) < args.tol) &
             (np.abs(a[:, :, 1] - c[1]) < args.tol) &
             (np.abs(a[:, :, 2] - c[2]) < args.tol))
        cnt = m.sum(axis=1)
        ys = [i for i, v in enumerate(cnt) if v >= 15]
        print(f"color {tuple(c)}:")
        for y0, y1 in groups(ys):
            xs = np.where(m[y0:y1 + 1].any(axis=0))[0]
            print(f"  rows {y0}-{y1}  x {int(xs.min())}-{int(xs.max())}")


if __name__ == "__main__":
    main()
