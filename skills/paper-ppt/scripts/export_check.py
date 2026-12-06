# -*- coding: utf-8 -*-
"""Export a .pptx to per-page PNG (+ optional PDF) via PowerPoint COM.

Usage:  python export_check.py <deck.pptx> <out_png_dir>
The PNG names come back localised (幻灯片1.PNG), so callers must sort by the
integer embedded in the name, never lexically (10 would sort before 2).
"""
import os
import sys

import win32com.client

PPTX = os.path.abspath(sys.argv[1])
PNG_DIR = os.path.abspath(sys.argv[2])
os.makedirs(PNG_DIR, exist_ok=True)

app = win32com.client.Dispatch("PowerPoint.Application")
pres = app.Presentations.Open(PPTX, ReadOnly=1, WithWindow=0)
try:
    pres.Export(PNG_DIR, "PNG", 1920, 1080)
    pdf = os.path.splitext(PPTX)[0] + ".pdf"
    pres.SaveAs(pdf, 32)
    print("pdf:", pdf, "%.1f MB" % (os.path.getsize(pdf) / 1048576))
finally:
    pres.Close()
    app.Quit()

files = [f for f in os.listdir(PNG_DIR) if f.lower().endswith(".png")]
print("png: %d pages -> %s" % (len(files), PNG_DIR))
