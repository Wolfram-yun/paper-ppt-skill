# -*- coding: utf-8 -*-
"""按行/列墨迹剖面切出「内容带」（inked runs）——用于读图版栅格。

与 grid_lines.py 互补：那个找**白沟槽**（空白带），这个找**有墨带**。
整幅是一张位图的 Extended Data 图，行间的标签行会把内容切成一条条有墨带，
用这个比找白沟槽稳得多（各行的列边界往往互不对齐）。

用法:
    ink_bands.py <pdf> <page> <x0> <y0> <x1> <y1> [--thr 0.02] [--minw 2.0] [--axis both]
示例:
    ink_bands.py paper.pdf 15 40 50 562 496 --axis y      # 先切行
    ink_bands.py paper.pdf 15 40 50 562 496 --axis x      # 再看列
    ink_bands.py paper.pdf 15 134.5 50 216.4 496 --axis y # 单列窄扫，拆开粘连的行
"""
import sys, argparse
import numpy as np
import pymupdf

ap = argparse.ArgumentParser()
ap.add_argument("pdf")
ap.add_argument("page", type=int)
ap.add_argument("box", nargs=4, type=float)
ap.add_argument("--thr", type=float, default=0.02, help="该列/行有墨像素占比超过此值即算有墨")
ap.add_argument("--minw", type=float, default=2.0, help="内容带最小宽度(pt)，滤掉单根坐标轴")
ap.add_argument("--minh", type=float, default=2.0, help="内容带最小高度(pt)")
ap.add_argument("--axis", default="both", choices=("both", "x", "y"))
ap.add_argument("--dpi", type=int, default=300)
a = ap.parse_args()

doc = pymupdf.open(a.pdf)
p = doc[a.page - 1]
pix = p.get_pixmap(dpi=a.dpi, clip=pymupdf.Rect(*a.box))
arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
mask = arr[:, :, :3].min(axis=2) < 246
sc = a.dpi / 72.0


def bands(prof, o, minw):
    out, s = [], None
    for i, v in enumerate(prof):
        if v > a.thr:
            if s is None:
                s = i
        else:
            if s is not None:
                out.append((s, i))
                s = None
    if s is not None:
        out.append((s, len(prof)))
    return [(round(o + s0 / sc, 2), round(o + s1 / sc, 2), round((s1 - s0) / sc, 2))
            for s0, s1 in out if (s1 - s0) / sc >= minw]


if a.axis in ("both", "x"):
    print("—— 竖向内容带（x 起, x 止, 宽pt）")
    for r in bands(mask.mean(axis=0), a.box[0], a.minw):
        print("   x %8.2f → %8.2f   w=%6.2f" % r)
if a.axis in ("both", "y"):
    print("—— 横向内容带（y 起, y 止, 高pt）")
    for r in bands(mask.mean(axis=1), a.box[1], a.minh):
        print("   y %8.2f → %8.2f   h=%6.2f" % r)
