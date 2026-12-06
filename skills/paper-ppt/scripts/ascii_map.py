# -*- coding: utf-8 -*-
"""把 PDF 的一块区域渲染成 ASCII 密度图 —— 无需"看图"就能目检版面。

用途：核对裁切框位置、看两个面板之间到底有没有空白沟槽、确认某条边界是不是
切在实体上。比导出 PNG 再肉眼/多模态读可靠得多，也快得多。

用法：
  python ascii_map.py paper.pdf 3 36 44 563 200 [--cols 140] [--rows 40] [--dpi 300]
                     <pdf> <页> <x0> <y0> <x1> <y1>  [列数] [行数]

字符含义：' ' 全白  .=:-+* 逐渐变密  #%@ 接近实心。
每行左边标出该行的 y（pt），顶部有 10 格一档的 x 标尺。

技巧：先粗看整体（100 列 × 30 行），再对可疑边界做局部放大（1.5–2pt/字符）。
"""
import sys, argparse
import numpy as np
import pymupdf

RAMP = " .:-=+*#%@"


def render(pdf, page_no, rect, dpi=300, thr=246):
    doc = pymupdf.open(pdf)
    pix = doc[page_no - 1].get_pixmap(dpi=dpi, clip=pymupdf.Rect(*rect))
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    return arr[:, :, :3].min(axis=2) < thr


def show(mask, rect, cols, rows):
    x0, y0, x1, y1 = rect
    H, W = mask.shape
    print("region x[%.1f,%.1f] y[%.1f,%.1f]  pt/char: %.2f x %.2f"
          % (x0, x1, y0, y1, (x1 - x0) / cols, (y1 - y0) / rows))
    print("        " + "".join("|" if c % 10 == 0 else " " for c in range(cols)))
    for r in range(rows):
        r0, r1 = int(H * r / rows), max(int(H * r / rows) + 1, int(H * (r + 1) / rows))
        line = ""
        for c in range(cols):
            c0, c1 = int(W * c / cols), max(int(W * c / cols) + 1, int(W * (c + 1) / cols))
            v = float(mask[r0:r1, c0:c1].mean())
            line += RAMP[min(len(RAMP) - 1, int(v * (len(RAMP) - 1) * 1.6))]
        print("y=%6.1f %s" % (y0 + (y1 - y0) * r / rows, line))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("page", type=int)
    ap.add_argument("box", nargs=4, type=float, metavar=("x0", "y0", "x1", "y1"))
    ap.add_argument("--cols", type=int, default=140)
    ap.add_argument("--rows", type=int, default=40)
    ap.add_argument("--dpi", type=int, default=300)
    a = ap.parse_args()
    show(render(a.pdf, a.page, a.box, a.dpi), a.box, a.cols, a.rows)
