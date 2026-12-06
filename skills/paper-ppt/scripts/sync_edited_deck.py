# -*- coding: utf-8 -*-
"""Mode B: Post-edit in-place polish & slide-script sync for user-edited PPTX/DOCX.

Preserves all user-added cover graphics, GROUP overlays, red highlights, arrows,
and speaker notes while fixing chapter numbering, header badge geometry, 12pt
slide numbers, report date, Unicode ⁺/⁻ markers, and slide-to-script (pN) audits.

Usage:
    python sync_edited_deck.py <deck.pptx> [--docx <script.docx>] \
        --backup-dir <non_desktop_dir> [--date YYYY/MM/DD] [--write]
"""
import argparse
import os
import re
import shutil
import sys

from docx import Document
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

EMU_PER_IN = 914400
FONT = "微软雅黑"
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def standardize_markers(text):
    if not text:
        return text
    text = text.replace("CD45−", "CD45⁻")
    text = re.sub(r"\b(CXCR5|CD8|CD45|CD14|CD206|CXCL13|Ly6C|F4/80)\+", r"\1⁺", text)
    text = re.sub(r"\b(CXCR5|CD45|MHC\s*II)-(?!\w)", r"\1⁻", text)
    return text


def is_desktop_path(path):
    norm = os.path.abspath(path).lower().replace("/", "\\")
    return "\\desktop\\" in norm or norm.endswith("\\desktop")


def find_header_title(slide):
    cands = [
        sh for sh in slide.shapes
        if sh.has_text_frame
        and sh.shape_type != 14
        and sh.top / EMU_PER_IN < 0.85
        and sh.left / EMU_PER_IN >= 0.95
        and sh.text.strip()
    ]
    if not cands:
        return ""
    cands.sort(key=lambda s: s.left)
    return " ".join(cands[0].text.split())


def compute_sections(slides):
    """Assign sequential chapter numbers 1..K across slides 2..N-1 by consecutive title text."""
    sec_num = 0
    prev_key = None
    mapping = {}
    for idx in range(2, len(slides)):
        title = find_header_title(slides[idx - 1])
        # Consecutive slides sharing exact header title keep the same section number
        key = title or f"__slide_{idx}"
        if key != prev_key:
            sec_num += 1
            prev_key = key
        mapping[idx] = (sec_num, title)
    return mapping


def apply_badge_and_slidenum(slide, sec_str):
    for sh in slide.shapes:
        if sh.has_text_frame and sh.shape_type != 14 and sh.left / EMU_PER_IN < 1.0 and sh.top / EMU_PER_IN < 1.0:
            sh.left = Inches(0.4383)
            sh.top = Inches(0.3672)
            sh.width = Inches(0.6693)
            sh.height = Inches(0.6693)
            tf = sh.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = sec_str
            r.font.name = FONT
            r.font.size = Pt(24)
            r.font.bold = True
            r.font.color.rgb = WHITE
            rPr = r._r.get_or_add_rPr()
            for tag in ("a:latin", "a:ea", "a:cs"):
                el = rPr.find(qn(tag))
                if el is None:
                    el = rPr.makeelement(qn(tag), {})
                    rPr.append(el)
                el.set("typeface", FONT)
            break

    for fld in slide._element.iter(qn("a:fld")):
        if fld.get("type") == "slidenum":
            rPr = fld.find(qn("a:rPr"))
            if rPr is None:
                rPr = fld.makeelement(qn("a:rPr"), {})
                fld.insert(0, rPr)
            rPr.set("sz", "1200")
            sf = rPr.find(qn("a:solidFill"))
            if sf is None:
                sf = rPr.makeelement(qn("a:solidFill"), {})
                rPr.append(sf)
            srgb = sf.find(qn("a:srgbClr"))
            if srgb is None:
                srgb = sf.makeelement(qn("a:srgbClr"), {})
                sf.append(srgb)
            srgb.set("val", "000000")
            for tag in ("a:latin", "a:ea"):
                el = rPr.find(qn(tag))
                if el is None:
                    el = rPr.makeelement(qn(tag), {})
                    rPr.append(el)
                el.set("typeface", FONT)


def scan_geometry(slides):
    overlaps, bounds = [], []
    total = len(slides)
    for idx in range(2, total):
        boxes = []
        for sh in slides[idx - 1].shapes:
            if sh.shape_type in (9, 14):
                continue
            x0, y0 = sh.left / EMU_PER_IN, sh.top / EMU_PER_IN
            w, h = sh.width / EMU_PER_IN, sh.height / EMU_PER_IN
            if y0 <= 0.80 or (w < 0.10 and h < 0.10):
                continue
            x1, y1 = x0 + w, y0 + h
            lbl = sh.shape_type.name
            if getattr(sh, "has_text_frame", False) and sh.text.strip():
                lbl += f"[{sh.text.strip()[:14]}]"
            if x0 < 0.05 or x1 > 13.28 or y1 > 7.15:
                bounds.append((idx, lbl, round(x0, 2), round(y1, 2)))
            boxes.append((lbl, x0, y0, x1, y1))
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                ow = min(boxes[i][3], boxes[j][3]) - max(boxes[i][1], boxes[j][1])
                oh = min(boxes[i][4], boxes[j][4]) - max(boxes[i][2], boxes[j][2])
                if ow > 0.02 and oh > 0.02:
                    overlaps.append((idx, boxes[i][0], boxes[j][0], round(ow, 2), round(oh, 2)))
    return overlaps, bounds


def inspect_docx_sync(docx_path, slides):
    doc = Document(docx_path)
    pnos = []
    for p in doc.paragraphs:
        if p.style.name == "汇报稿·块头" or re.search(r"（p\d+）$", p.text.strip()):
            m = re.search(r"（p(\d+)）$", p.text.strip())
            if m:
                pnos.append(int(m.group(1)))
    fig_slides = [
        idx for idx in range(2, len(slides))
        if any(sh.shape_type in (6, 13) for sh in slides[idx - 1].shapes)
        and find_header_title(slides[idx - 1]) not in ("Introduction", "Abstract")
    ]
    return pnos, fig_slides


def main():
    ap = argparse.ArgumentParser(description="Safe in-place post-edit sync for user-modified PPTX/DOCX.")
    ap.add_argument("pptx", help="Path to user-edited PPTX.")
    ap.add_argument("--docx", default=None, help="Optional path to paired speech script DOCX.")
    ap.add_argument("--backup-dir", required=True, help="Non-desktop directory to save pre-edit backups.")
    ap.add_argument("--date", default=None, help="Optional date string YYYY/MM/DD to update on Cover/Back.")
    ap.add_argument("--write", action="store_true", help="Actually back up and overwrite target PPTX.")
    args = ap.parse_args()

    pptx_path = os.path.abspath(args.pptx)
    if args.write and is_desktop_path(args.backup_dir):
        print("ERR [E_BACKUP]: --backup-dir must NOT be inside Desktop.", file=sys.stderr)
        return 6

    prs = Presentation(pptx_path)
    slides = list(prs.slides)
    sec_map = compute_sections(slides)
    overlaps, bounds = scan_geometry(slides)

    print(f"PPTX: {os.path.basename(pptx_path)} ({len(slides)} slides)")
    print("Proposed section map:")
    for idx in sorted(sec_map):
        sec, title = sec_map[idx]
        print(f"  p{idx:02d} -> sec={sec} | {title[:64]}")
    print("Geometry overlaps   :", overlaps[:6] if overlaps else "none")
    print("Out-of-bounds shapes:", bounds[:6] if bounds else "none")

    if args.docx:
        pnos, fig_slides = inspect_docx_sync(os.path.abspath(args.docx), slides)
        print(f"DOCX blocks (pN)    : {pnos}")
        print(f"PPT figure slides   : {fig_slides}")
        miss = sorted(set(fig_slides) - set(pnos))
        extra = sorted(set(pnos) - set(fig_slides))
        if miss or extra:
            print(f"SYNC DIFF           : missing_in_docx={miss}, extra_in_docx={extra}")
        else:
            print("SYNC DIFF           : OK (1:1 aligned)")

    if not args.write:
        print("\nDRY-RUN complete. Pass --write to back up and apply badge/section/date/marker updates.")
        return 0

    os.makedirs(args.backup_dir, exist_ok=True)
    shutil.copy2(pptx_path, os.path.join(args.backup_dir, os.path.basename(pptx_path)))
    if args.docx:
        docx_path = os.path.abspath(args.docx)
        shutil.copy2(docx_path, os.path.join(args.backup_dir, os.path.basename(docx_path)))

    if args.date:
        for s in (slides[0], slides[-1]):
            for sh in s.shapes:
                if sh.has_text_frame and "汇报时间：" in sh.text:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            r.text = re.sub(r"\d{4}/\d{2}/\d{2}", args.date, r.text)

    for idx, (sec, _) in sec_map.items():
        sl = slides[idx - 1]
        apply_badge_and_slidenum(sl, str(sec))
        for sh in sl.shapes:
            if sh.has_text_frame and sh.shape_type != 14:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text:
                            r.text = standardize_markers(r.text)

    prs.save(pptx_path)
    print(f"✔ Updated in place (backup saved in {args.backup_dir}): {pptx_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
