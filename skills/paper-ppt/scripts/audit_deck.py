# -*- coding: utf-8 -*-
"""Audit a deck against 规范 §10: canvas, colour tokens, font-size ladder,
page-number fields, notes presence.

Usage:  python audit_deck.py <deck.pptx>

Walks every shape (recursing into groups) and reports any run colour, solid fill
or line colour outside the 4-token palette, any font size outside the allowed
ladder, plus page count and which slides carry speaker notes.

v1.3 additions:
  * scans <a:fld> elements (python-pptx does NOT expose them as runs), so the
    page-number field's size/colour are audited too;
  * verifies the page-number rule of §1 — every content slide (2..N-1) carries a
    `slidenum` field and the cover / back cover carry none.
"""
import os
import sys

from pptx import Presentation
from pptx.oxml.ns import qn

ALLOWED_COLORS = {"0C4994", "5B9BD5", "FFFFFF", "000000", "FF0000"}
ALLOWED_SIZES = {12, 16, 18, 20, 24, 32, 44}
EMU_PER_IN = 914400

PPTX = os.path.abspath(sys.argv[1])
prs = Presentation(PPTX)

bad_c, bad_s, sizes, colors = [], [], {}, {}
overlaps, out_of_bounds = [], []
tables, pictures, notes_at, fields = 0, 0, [], {}


def check_slide_geometry(slide_idx, slide):
    """Verify no content shape overlaps or escapes safe canvas bounds on content slides."""
    boxes = []
    for sh in slide.shapes:
        if sh.shape_type in (9, 14):  # skip lines & page-number placeholder
            continue
        x0 = sh.left / EMU_PER_IN
        y0 = sh.top / EMU_PER_IN
        w = sh.width / EMU_PER_IN
        h = sh.height / EMU_PER_IN
        if y0 <= 0.80 or (w < 0.10 and h < 0.10):
            continue
        x1, y1 = x0 + w, y0 + h
        label = sh.shape_type.name
        if getattr(sh, "has_text_frame", False) and sh.text.strip():
            label += f"[{sh.text.strip()[:16]}]"
        if x0 < 0.05 or x1 > 13.28 or y1 > 7.15:
            out_of_bounds.append((slide_idx, label, round(x0, 2), round(y0, 2), round(x1, 2), round(y1, 2)))
        boxes.append((label, x0, y0, x1, y1))

    for i in range(len(boxes)):
        l1, ax0, ay0, ax1, ay1 = boxes[i]
        for j in range(i + 1, len(boxes)):
            l2, bx0, by0, bx1, by1 = boxes[j]
            ow = min(ax1, bx1) - max(ax0, bx0)
            oh = min(ay1, by1) - max(ay0, by0)
            if ow > 0.02 and oh > 0.02:
                overlaps.append((slide_idx, l1, l2, round(ow, 2), round(oh, 2)))


def walk(shapes):
    global pictures, tables
    for sh in shapes:
        if sh.shape_type == 6:                      # GROUP
            walk(sh.shapes)
            continue
        if sh.shape_type == 13:
            pictures += 1
        if getattr(sh, "has_table", False):
            tables += 1
        if getattr(sh, "has_text_frame", False):
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size:
                        pt = int(r.font.size / 12700)
                        sizes[pt] = sizes.get(pt, 0) + 1
                        if pt not in ALLOWED_SIZES:
                            bad_s.append((sh.slide_id if hasattr(sh, "slide_id") else "?", pt,
                                          r.text[:24]))
                    try:
                        if r.font.color and r.font.color.type is not None:
                            hexv = str(r.font.color.rgb)
                            colors[hexv] = colors.get(hexv, 0) + 1
                            if hexv not in ALLOWED_COLORS:
                                bad_c.append((hexv, r.text[:24]))
                    except Exception:
                        pass
        try:
            fill_obj = sh.fill
            if fill_obj.type == 1:
                hexv = str(fill_obj.fore_color.rgb)
                colors[hexv] = colors.get(hexv, 0) + 1
                if hexv not in ALLOWED_COLORS:
                    bad_c.append((hexv, "<fill of %s>" % sh.shape_type))
        except Exception:
            pass
        try:
            ln_obj = sh.line
            if ln_obj.fill.type == 1:
                hexv = str(ln_obj.color.rgb)
                colors[hexv] = colors.get(hexv, 0) + 1
                if hexv not in ALLOWED_COLORS:
                    bad_c.append((hexv, "<line of %s>" % sh.shape_type))
        except Exception:
            pass


def scan_fields(slide):
    """<a:fld> 不是 run，python-pptx 不会把它列进 paragraph.runs —— 必须自己遍历。"""
    out = []
    for fld in slide._element.iter(qn("a:fld")):
        text = "".join(t.text or "" for t in fld.iter(qn("a:t")))
        rPr = fld.find(qn("a:rPr"))
        pt = None
        if rPr is not None and rPr.get("sz"):
            pt = int(rPr.get("sz")) // 100
            sizes[pt] = sizes.get(pt, 0) + 1
            if pt not in ALLOWED_SIZES:
                bad_s.append(("slide-field", pt, text[:24]))
            srgb = rPr.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
            if srgb is not None:
                hexv = (srgb.get("val") or "").upper()
                colors[hexv] = colors.get(hexv, 0) + 1
                if hexv not in ALLOWED_COLORS:
                    bad_c.append((hexv, "<field>"))
        out.append((fld.get("type"), text, pt))
    return out


for i, slide in enumerate(prs.slides, 1):
    walk(slide.shapes)
    tables += sum(1 for sh in slide.shapes if getattr(sh, "has_table", False))
    pictures += sum(1 for sh in slide.shapes if sh.shape_type == 13)
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
        notes_at.append(i)
    f = scan_fields(slide)
    if f:
        fields[i] = f

total = len(prs.slides._sldIdLst)
for i, slide in enumerate(prs.slides, 1):
    if 2 <= i <= total - 1:
        check_slide_geometry(i, slide)
w, h = prs.slide_width / 914400, prs.slide_height / 914400

# §1 页码规则：内容页 2..N-1 带 slidenum 字段，封面与封底不带
expect = set(range(2, total))
got = {k for k, vv in fields.items() if any(t == "slidenum" for t, _, _ in vv)}
if got == expect:
    pn_rule = "OK  (slides 2..%d carry slidenum; 1 and %d carry none)" % (total - 1, total)
else:
    pn_rule = ("VIOLATION  expected %s, got %s (missing %s, extra %s)"
               % (sorted(expect), sorted(got),
                  sorted(expect - got), sorted(got - expect)))

print("file      : %s  (%.2f MB)" % (os.path.basename(PPTX), os.path.getsize(PPTX) / 1048576))
print("canvas    : %.3f x %.3f in  -> %s" % (w, h, "OK 16:9" if abs(w / h - 16 / 9) < 0.01 else "NOT 16:9"))
print("slides    : %d | pictures: %d | tables: %d" % (total, pictures, tables))
print("notes on  : %s" % (notes_at or "none"))
print("fields    : %s" % ("  ".join(
    "s%d:%s" % (k, ",".join("%s/%s@%spt" % (t, v, p) for t, v, p in vv)) for k, vv in fields.items()
) or "none"))
print("page-num  : %s" % pn_rule)
print("sizes     : %s" % "  ".join("%dpt x%d" % (k, sizes[k]) for k in sorted(sizes)))
print("colors    : %s" % "  ".join("#%s x%d" % (k, colors[k]) for k in sorted(colors)))
print("out-of-palette colors : %s" % (bad_c[:8] if bad_c else "none"))
print("out-of-ladder sizes   : %s" % (bad_s[:8] if bad_s else "none"))
print("overlaps              : %s" % (overlaps[:8] if overlaps else "none"))
print("out-of-bounds         : %s" % (out_of_bounds[:8] if out_of_bounds else "none"))
if "--strict" in sys.argv:
    if bad_c or bad_s or overlaps or out_of_bounds or not pn_rule.startswith("OK"):
        sys.exit(1)
