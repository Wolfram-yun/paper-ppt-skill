# -*- coding: utf-8 -*-
"""Contact sheet of a deck's exported PNGs, for eyeballing every page at once.

Usage:  python make_contact_sheet.py <png_dir> <out.png> [cols]
Sorts by the integer in the filename (PowerPoint emits 幻灯片1.PNG …), which
lexical sorting would get wrong past 9.
"""
import os
import re
import sys

from PIL import Image, ImageDraw, ImageFont

PNG_DIR, OUT = os.path.abspath(sys.argv[1]), os.path.abspath(sys.argv[2])
COLS = int(sys.argv[3]) if len(sys.argv) > 3 else 3
CW, CH, PAD, LABEL = 620, 349, 10, 30

files = [f for f in os.listdir(PNG_DIR) if f.lower().endswith(".png")]
files.sort(key=lambda s: int(re.findall(r"\d+", s)[0]))
font = ImageFont.truetype(r"C:\Windows\Fonts\msyh.ttc", 24)

rows = (len(files) + COLS - 1) // COLS
sheet = Image.new("RGB", (COLS * (CW + PAD) + PAD, rows * (CH + LABEL + PAD) + PAD),
                  (232, 234, 240))
dr = ImageDraw.Draw(sheet)
for i, f in enumerate(files):
    im = Image.open(os.path.join(PNG_DIR, f)).convert("RGB").resize((CW, CH), Image.LANCZOS)
    r, c = divmod(i, COLS)
    x, y = PAD + c * (CW + PAD), PAD + r * (CH + LABEL + PAD)
    dr.text((x, y), "slide %d" % (i + 1), fill=(20, 20, 20), font=font)
    sheet.paste(im, (x, y + LABEL))
sheet.save(OUT)
print(OUT, sheet.width, sheet.height, "(%d pages)" % len(files))
