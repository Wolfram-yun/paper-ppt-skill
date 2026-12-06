# -*- coding: utf-8 -*-
"""Unified parameterized figure scout & hybrid srcRect/standalone cropper for paper-ppt v3.0.

Subcommands:
    scout  <paper.pdf> --outdir <work_dir> [--pages 3,4,5] [--dpi 150]
    export <paper.pdf> <crop_spec.json> --outdir <work_dir> [--dpi 350]
"""
import argparse
import json
import math
import os
import re
import sys

import numpy as np
import pymupdf
from PIL import Image, ImageDraw, ImageFont

FIG_RE = re.compile(r"(?:Extended Data Fig\.|Supplementary Fig\.|Fig\.|Figure)\s*(S?\d+)", re.I)


def inked_mask(pix, thr=246):
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    return arr[:, :, :3].min(axis=2) < thr


def detect_figure_pages(doc):
    pages = []
    for idx, page in enumerate(doc, 1):
        drawings = len(page.get_drawings())
        imgs = page.get_image_info(xrefs=True)
        big_imgs = [im for im in imgs if im.get("width", 0) >= 1200 or im.get("height", 0) >= 1200]
        text = page.get_text("text") or ""
        has_fig_text = bool(FIG_RE.search(text))
        if big_imgs and drawings < 80:
            pages.append((idx, "ed", len(big_imgs), drawings))
        elif drawings >= 150 or (has_fig_text and (drawings >= 40 or imgs)):
            pages.append((idx, "main", len(imgs), drawings))
    return pages


def find_ink_bands(mask, axis="y", thr=0.015, min_len=4):
    """Return contiguous (start_px, end_px) bands along axis where ink fraction > thr."""
    frac = mask.mean(axis=1 if axis == "y" else 0)
    active = frac > thr
    bands = []
    start = None
    for i, val in enumerate(active):
        if val and start is None:
            start = i
        elif not val and start is not None:
            if i - start >= min_len:
                bands.append((start, i - 1))
            start = None
    if start is not None and len(active) - start >= min_len:
        bands.append((start, len(active) - 1))
    return bands


def estimate_figure_region(page, dpi=120):
    """Estimate overall figure region in PDF points, excluding top running header / bottom caption if clear."""
    W, H = page.rect.width, page.rect.height
    pix = page.get_pixmap(dpi=dpi)
    mask = inked_mask(pix, thr=246)
    sc = dpi / 72.0
    # Ignore very top 28pt (running header) and bottom 40pt (page footer)
    y_top_px = int(28 * sc)
    y_bot_px = int((H - 36) * sc)
    sub = mask[y_top_px:y_bot_px, :]
    ys, xs = np.where(sub)
    if len(ys) == 0:
        return [36.0, 48.0, round(W - 36.0, 1), round(H * 0.72, 1)]
    x0 = max(20.0, xs.min() / sc - 4.0)
    x1 = min(W - 20.0, xs.max() / sc + 4.0)
    y0 = max(30.0, (ys.min() + y_top_px) / sc - 4.0)
    y1 = min(H - 36.0, (ys.max() + y_top_px) / sc + 4.0)
    return [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)]


def render_ruler_preview(page, region, out_png, dpi=150, step=20):
    x0, y0, x1, y1 = region
    pix = page.get_pixmap(dpi=dpi, clip=pymupdf.Rect(x0, y0, x1, y1))
    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    draw = ImageDraw.Draw(im)
    sc = dpi / 72.0
    font = ImageFont.load_default()

    vx = int(math.ceil(x0 / step) * step)
    while vx <= x1:
        px = int(round((vx - x0) * sc))
        draw.line([(px, 0), (px, pix.height)], fill=(235, 64, 52), width=1)
        draw.rectangle([px + 1, 1, px + 26, 13], fill=(255, 255, 255))
        draw.text((px + 2, 2), str(vx), fill=(200, 20, 20), font=font)
        vx += step

    vy = int(math.ceil(y0 / step) * step)
    while vy <= y1:
        py = int(round((vy - y0) * sc))
        draw.line([(0, py), (pix.width, py)], fill=(235, 64, 52), width=1)
        draw.rectangle([1, py + 1, 28, py + 13], fill=(255, 255, 255))
        draw.text((2, py + 2), str(vy), fill=(200, 20, 20), font=font)
        vy += step

    im.save(out_png)
    return out_png


def make_grid_sheet(labeled_images, out_png, cols=2, thumb_w=960):
    """Combine multiple preview/QC images into ONE contact sheet to save vision tokens."""
    if not labeled_images:
        return None
    font = ImageFont.load_default()
    thumbs = []
    for label, path in labeled_images:
        with Image.open(path) as im:
            im = im.convert("RGB")
            ratio = thumb_w / float(im.width)
            nh = max(120, int(round(im.height * ratio)))
            res = im.resize((thumb_w, nh), Image.Resampling.LANCZOS)
            canvas = Image.new("RGB", (thumb_w, nh + 28), (248, 250, 252))
            canvas.paste(res, (0, 28))
            d = ImageDraw.Draw(canvas)
            d.rectangle([0, 0, thumb_w, 27], fill=(12, 73, 148))
            d.text((8, 7), label, fill=(255, 255, 255), font=font)
            thumbs.append(canvas)

    rows = [thumbs[i : i + cols] for i in range(0, len(thumbs), cols)]
    pad = 16
    row_heights = [max(t.height for t in r) for r in rows]
    total_w = cols * thumb_w + (cols + 1) * pad
    total_h = sum(row_heights) + (len(rows) + 1) * pad
    sheet = Image.new("RGB", (total_w, total_h), (235, 239, 245))
    y = pad
    for r, rh in zip(rows, row_heights):
        x = pad
        for t in r:
            sheet.paste(t, (x, y))
            x += thumb_w + pad
        y += rh + pad
    os.makedirs(os.path.dirname(out_png), exist_ok=True)
    sheet.save(out_png)
    return out_png


def cmd_scout(args):
    doc = pymupdf.open(args.pdf)
    os.makedirs(args.outdir, exist_ok=True)
    qa_dir = os.path.join(args.outdir, "qa")
    scout_dir = os.path.join(qa_dir, "scout_pages")
    os.makedirs(scout_dir, exist_ok=True)

    if args.pages:
        page_list = [(int(p.strip()), "main", 0, 0) for p in args.pages.split(",") if p.strip()]
    else:
        page_list = detect_figure_pages(doc)

    figures = []
    previews = []
    for idx, (pno, ftype, _, _) in enumerate(page_list, 1):
        page = doc[pno - 1]
        text = page.get_text("text") or ""
        m = FIG_RE.search(text)
        fig_id = f"fig{m.group(1).lower()}" if m else f"page{pno}"
        region = estimate_figure_region(page)
        rx0, ry0, rx1, ry1 = region

        # Coarse row band suggestion from ink projection
        pix = page.get_pixmap(dpi=120, clip=pymupdf.Rect(rx0, ry0, rx1, ry1))
        mask = inked_mask(pix, thr=246)
        sc = 120.0 / 72.0
        ybands = find_ink_bands(mask, axis="y", thr=0.015, min_len=8)
        panels = {}
        if ybands:
            for bi, (by0, by1) in enumerate(ybands, 1):
                py0 = round(ry0 + by0 / sc, 1)
                py1 = round(ry0 + by1 / sc, 1)
                panels[f"{fig_id}-band{bi}"] = [rx0, py0, rx1, py1]
        else:
            panels[f"{fig_id}-full"] = region

        figures.append({
            "id": fig_id,
            "page": pno,
            "type": ftype,
            "mode": "srcrect",
            "photo": ftype == "ed",
            "region": region,
            "panels": panels,
        })
        out_png = os.path.join(scout_dir, f"p{pno:02d}_{fig_id}_ruler.png")
        render_ruler_preview(page, region, out_png, dpi=args.dpi, step=20)
        previews.append((f"p{pno} | {fig_id} ({ftype}) region={region}", out_png))

    spec_path = os.path.join(args.outdir, "crop_spec.json")
    with open(spec_path, "w", encoding="utf-8") as f:
        json.dump({"pdf": os.path.abspath(args.pdf), "figures": figures}, f, ensure_ascii=False, indent=2)

    grid_path = os.path.join(qa_dir, "fig_scout_grid.png")
    make_grid_sheet(previews, grid_path, cols=2, thumb_w=900)
    print(f"Scouted {len(figures)} figure pages -> {spec_path}")
    print(f"Combined ruler grid -> {grid_path}")
    return 0


def refine_box(mask, ox, oy, sc, coarse_box, ftype="main", pad_pt=2.0):
    """Tighten main vector panels to ink bbox + pad, or expand ED raster boxes by +pad."""
    H, W = mask.shape
    cx0, cy0, cx1, cy1 = coarse_box
    px0 = max(0, min(W - 1, int(round((cx0 - ox) * sc))))
    py0 = max(0, min(H - 1, int(round((cy0 - oy) * sc))))
    px1 = max(px0 + 1, min(W, int(round((cx1 - ox) * sc))))
    py1 = max(py0 + 1, min(H, int(round((cy1 - oy) * sc))))

    sub = mask[py0:py1, px0:px1]
    ys, xs = np.where(sub)
    if len(ys) == 0:
        return list(coarse_box)

    ix0 = ox + (px0 + xs.min()) / sc
    iy0 = oy + (py0 + ys.min()) / sc
    ix1 = ox + (px0 + xs.max() + 1) / sc
    iy1 = oy + (py0 + ys.max() + 1) / sc

    # Clamp expanded ink bbox strictly inside both sheet bounds and coarse_box
    # so pad_pt never pulls adjacent panel letters across narrow gutters.
    min_x = max(ox, cx0)
    min_y = max(oy, cy0)
    max_x = min(ox + W / sc, cx1)
    max_y = min(oy + H / sc, cy1)
    nx0 = max(min_x, ix0 - pad_pt)
    ny0 = max(min_y, iy0 - pad_pt)
    nx1 = min(max_x, ix1 + pad_pt)
    ny1 = min(max_y, iy1 + pad_pt)

    return [round(nx0, 2), round(ny0, 2), round(nx1, 2), round(ny1, 2)]


def resize_cap(im, max_edge):
    w, h = im.size
    if max(w, h) <= max_edge:
        return im
    scale = max_edge / float(max(w, h))
    return im.resize((max(1, int(round(w * scale))), max(1, int(round(h * scale)))), Image.Resampling.LANCZOS)


def cmd_export(args):
    with open(args.spec, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    doc = pymupdf.open(args.pdf)

    assets_dir = os.path.join(args.outdir, "assets")
    sheets_dir = os.path.join(assets_dir, "sheets")
    panels_dir = os.path.join(assets_dir, "panels")
    qa_dir = os.path.join(args.outdir, "qa")
    qa_tiles_dir = os.path.join(qa_dir, "_tiles")
    for d in (sheets_dir, panels_dir, qa_tiles_dir):
        os.makedirs(d, exist_ok=True)

    manifest = {}
    qc_items = []
    dpi = args.dpi
    sc = dpi / 72.0

    for fig in cfg.get("figures", []):
        fig_id = fig["id"]
        page = doc[int(fig["page"]) - 1]
        ftype = fig.get("type", "main")
        mode = fig.get("mode", "srcrect")
        is_photo = bool(fig.get("photo", ftype == "ed"))
        pad_pt = float(fig.get("pad_pt", 2.0))
        rx0, ry0, rx1, ry1 = [float(v) for v in fig["region"]]

        # Render full figure region once at export DPI
        pix = page.get_pixmap(dpi=dpi, clip=pymupdf.Rect(rx0, ry0, rx1, ry1))
        sheet_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        mask = inked_mask(pix, thr=246)

        # Save sheet if srcrect is needed by any panel
        ext = ".jpg" if is_photo else ".png"
        max_edge = 2600 if is_photo else 2400
        sheet_save_im = resize_cap(sheet_im, max_edge)
        sheet_path = os.path.join(sheets_dir, f"{fig_id}_sheet{ext}")
        if is_photo:
            sheet_save_im.save(sheet_path, format="JPEG", quality=90)
        else:
            sheet_save_im.save(sheet_path, format="PNG")

        rw = rx1 - rx0
        rh = ry1 - ry0

        for pname, cbox in fig.get("panels", {}).items():
            box = refine_box(mask, rx0, ry0, sc, [float(v) for v in cbox], ftype=ftype, pad_pt=pad_pt)
            bx0, by0, bx1, by1 = box
            aspect = round((bx1 - bx0) / max(by1 - by0, 1e-6), 4)

            # Auto-switch tall thin strips (<0.35) or explicit standalone to independent image
            panel_mode = "standalone" if (mode == "standalone" or aspect < 0.35) else "srcrect"

            # Save small QA crop tile for contact sheet regardless of mode
            cx0_px = max(0, int(round((bx0 - rx0) * sc)))
            cy0_px = max(0, int(round((by0 - ry0) * sc)))
            cx1_px = min(sheet_im.width, int(round((bx1 - rx0) * sc)))
            cy1_px = min(sheet_im.height, int(round((by1 - ry0) * sc)))
            crop_im = sheet_im.crop((cx0_px, cy0_px, max(cx0_px + 2, cx1_px), max(cy0_px + 2, cy1_px)))

            tile_path = os.path.join(qa_tiles_dir, f"{pname}.png")
            resize_cap(crop_im, 720).save(tile_path, format="PNG")

            if panel_mode == "standalone":
                p_out = os.path.join(panels_dir, f"{pname}{ext}")
                p_save = resize_cap(crop_im, max_edge)
                if is_photo:
                    p_save.save(p_out, format="JPEG", quality=90)
                else:
                    p_save.save(p_out, format="PNG")
                manifest[pname] = {
                    "path": os.path.abspath(p_out),
                    "crop": None,
                    "aspect": aspect,
                    "mode": "standalone",
                    "page": fig["page"],
                    "box_pt": box,
                }
            else:
                cl = round(max(0.0, (bx0 - rx0) / rw), 5)
                ct = round(max(0.0, (by0 - ry0) / rh), 5)
                cr = round(max(0.0, (rx1 - bx1) / rw), 5)
                cb = round(max(0.0, (ry1 - by1) / rh), 5)
                manifest[pname] = {
                    "path": os.path.abspath(sheet_path),
                    "crop": [cl, ct, cr, cb],
                    "aspect": aspect,
                    "mode": "srcrect",
                    "page": fig["page"],
                    "box_pt": box,
                }
            qc_items.append((f"{pname} | {panel_mode} | ar={aspect:.2f}", tile_path))

    manifest_path = os.path.join(assets_dir, "manifest.json")
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)

    contact_path = os.path.join(qa_dir, "crop_contact.png")
    make_grid_sheet(qc_items, contact_path, cols=3, thumb_w=540)
    print(f"Exported {len(manifest)} panels -> {manifest_path}")
    print(f"Visual QC contact sheet -> {contact_path}")
    return 0


def main():
    ap = argparse.ArgumentParser(description="Figure scout and hybrid srcRect/standalone cropper.")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sp_scout = sub.add_parser("scout", help="Detect figure pages, generate ruler grid & starter crop_spec.json.")
    sp_scout.add_argument("pdf", help="Path to paper PDF.")
    sp_scout.add_argument("--outdir", required=True, help="Output working directory.")
    sp_scout.add_argument("--pages", default=None, help="Comma-separated 1-based pages, e.g. 3,4,5.")
    sp_scout.add_argument("--dpi", type=int, default=150, help="Ruler preview DPI (default 150).")
    sp_scout.set_defaults(func=cmd_scout)

    sp_exp = sub.add_parser("export", help="Export hybrid srcRect sheets + standalone panels + manifest.json.")
    sp_exp.add_argument("pdf", help="Path to paper PDF.")
    sp_exp.add_argument("spec", help="Path to crop_spec.json.")
    sp_exp.add_argument("--outdir", required=True, help="Output working directory.")
    sp_exp.add_argument("--dpi", type=int, default=350, help="Render DPI for figure sheets (default 350).")
    sp_exp.set_defaults(func=cmd_export)

    args = ap.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
