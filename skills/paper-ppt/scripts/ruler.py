# -*- coding: utf-8 -*-
"""ruler.py —— 把 PDF 的一个区域渲染出来，叠红色网格 + 坐标标注，用于肉眼读坐标。

用途：ED 图（整页一张栅格）无法用对象包围盒定面板，只能先用 ink_bands.py 找到
「有墨迹的带」，再把这个带渲出来叠网格，人工把粗框四边读准（见 SKILL.md §3.1）。

用法:
    python ruler.py <pdf> <page> x0 y0 x1 y1 <out.png> [--dpi 200] [--step 20]

page 从 1 起（与阅读器页码一致）。
坐标单位是 **PDF point**（72/inch），原点在页面左上。
"""
import argparse
import io
import sys

import pymupdf
from PIL import Image, ImageDraw

RED = (255, 0, 0)
FONT_H = 14


def render(pdf, page, box, out, dpi=200, step=20):
    x0, y0, x1, y1 = box
    doc = pymupdf.open(pdf)
    if not (1 <= page <= doc.page_count):
        sys.exit("page out of range 1..%d" % doc.page_count)
    pg = doc[page - 1]

    pix = pg.get_pixmap(dpi=dpi, clip=pymupdf.Rect(x0, y0, x1, y1))
    im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
    dr = ImageDraw.Draw(im)
    sc = dpi / 72.0

    # 竖线：从 box 内第一个 step 整数倍开始
    x = (int(x0) // step + 1) * step
    while x < x1:
        cx = (x - x0) * sc
        dr.line([(cx, 0), (cx, im.height)], fill=RED, width=1)
        dr.text((cx + 2, 1), str(int(x)), fill=RED)
        x += step
    # 横线
    y = (int(y0) // step + 1) * step
    while y < y1:
        cy = (y - y0) * sc
        dr.line([(0, cy), (im.width, cy)], fill=RED, width=1)
        dr.text((1, cy), str(int(y)), fill=RED)
        y += step

    # 左上角回填区域原点，方便换算
    dr.rectangle([0, 0, 150, FONT_H + 2], fill=(255, 255, 255))
    dr.text((2, 1), "origin %.1f,%.1f" % (x0, y0), fill=RED)

    im.save(out)
    print("%s  %dx%d  box=(%.1f,%.1f,%.1f,%.1f)  dpi=%d step=%d"
          % (out, im.width, im.height, x0, y0, x1, y1, dpi, step))
    return out


def main():
    ap = argparse.ArgumentParser(description="渲染 PDF 区域并叠坐标网格，用于人工读坐标")
    ap.add_argument("pdf")
    ap.add_argument("page", type=int, help="页码，从 1 起")
    ap.add_argument("box", nargs=4, type=float, metavar=("X0", "Y0", "X1", "Y1"))
    ap.add_argument("out")
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--step", type=float, default=20.0, help="网格间距（pt），默认 20")
    a = ap.parse_args()
    render(a.pdf, a.page, a.box, a.out, a.dpi, int(a.step))


if __name__ == "__main__":
    main()
