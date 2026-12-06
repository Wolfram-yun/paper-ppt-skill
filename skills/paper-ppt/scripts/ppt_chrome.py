# -*- coding: utf-8 -*-
"""Shared template-append primitives and layout renderers for paper-ppt v3.0.

Key rules:
  * Never build a deck from scratch: copy the 2-page base template (Cover + Back)
    and append content slides on the `空白` layout before moving Back Cover to end.
  * Figure borders use native `pic.line` (#5B9BD5, 1.0 pt) instead of overlay rectangles.
  * Hybrid insertion: supports both `srcRect` crops (`crop=[l, t, r, b]`) and
    standalone image files.
"""
import math
import os
import re
import shutil
import uuid

from lxml import etree
from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# ---------------------------------------------------------------- Visual Tokens
PRIMARY = RGBColor(0x0C, 0x49, 0x94)
ACCENT = RGBColor(0x5B, 0x9B, 0xD5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
RED = RGBColor(0xFF, 0x00, 0x00)
P_HEX, A_HEX, W_HEX, B_HEX, R_HEX = "0C4994", "5B9BD5", "FFFFFF", "000000", "FF0000"
FONT = "微软雅黑"

SW, SH = 13.333, 7.5
E = 914400

# ---------------------------------------------------------------- Header Chrome
BADGE_X, BADGE_Y = 0.4383, 0.3672
BADGE_W = BADGE_H = 0.6693

CHAPTER_TITLES = ("Introduction", "Discussion", "Abstract")
TITLE_CHAPTER = (1.1048, 0.4494, 0.5049, 24)
TITLE_RESULT = (1.1255, 0.3147, 0.7742, 20)
TITLE_RESULT_W = 11.5613
TITLE_PAD = 0.22
RULE_Y, RULE_X1 = 0.6918, 11.880
RULE_MIN = 0.30
SLDNUM_PH_IDX = 12

# ---------------------------------------------------------------- Content Geometries
BODY_Y, BODY_B = 1.28, 6.86
ML, CW = 0.56, 12.21

L1_MAIN = (0.56, 1.28, 12.21, 3.40)
L1_LBL = (3.05, 5.32, 6.58, 0.42)
L1_Q = (3.30, 5.78, 6.33, 1.10)

L6_YS = (1.18, 3.06, 4.94)
L6_HEAD = (0.50, 4.00, 0.50)
L6_BODY = (0.78, 11.90, 1.15)
L6_HEADS = ("创新点", "局限", "我的展望")

L7_BOX = (0.56, 1.28, 12.21, 5.12)
L7_GAP, L7_CAP_H = 0.14, 0.40
L7_MIN_ASPECT = 3.0

GAP_IMG = 0.22
CAP_GAP = 0.14
CAP_LINE = 0.30
CAP_PAD = 0.14
CAP_W_EXTRA = 0.20

_IDS = [700]
_FCACHE = {}


def nid():
    _IDS[0] += 1
    return _IDS[0]


def _font(size_pt, bold):
    key = (int(round(size_pt)), bool(bold))
    if key not in _FCACHE:
        for path in (
            r"C:\Windows\Fonts\msyhbd.ttc" if bold else r"C:\Windows\Fonts\msyh.ttc",
            r"C:\Windows\Fonts\msyh.ttc",
        ):
            if os.path.exists(path):
                _FCACHE[key] = ImageFont.truetype(path, key[0], index=0)
                break
        else:
            _FCACHE[key] = ImageFont.load_default()
    return _FCACHE[key]


def text_w(text, size_pt, bold=False):
    """Measure string width in inches using Microsoft YaHei font metrics."""
    return _font(size_pt, bold).getlength(text) / 72.0


def cap_lines(text, width, size=18):
    return max(1, int(math.ceil(text_w(text, size) / max(width * 0.985, 0.1))))


def cap_height(text, width, size=18):
    return round(CAP_LINE * cap_lines(text, width, size=size) + CAP_PAD, 3)


def standardize_markers(text):
    """Unify single-charge surface marker +/- into Unicode superscripts without touching hyphens."""
    if not text:
        return text
    text = text.replace("CD45−", "CD45⁻")
    text = re.sub(r"\b(CXCR5|CD8|CD45|CD14|CD206|CXCL13|Ly6C|F4/80)\+", r"\1⁺", text)
    text = re.sub(r"\b(CXCR5|CD45|MHC\s*II)-(?!\w)", r"\1⁻", text)
    return text


_RICH_RE = re.compile(r"(==.+?==|\*\*.+?\*\*|\^[^^\s]+\^)")


def parse_rich_line(text, base_color=BLACK, base_bold=False):
    """Parse inline ==red==, **bold**, and ^sup^ tokens into (txt, color, bold, is_sup) tuples."""
    text = standardize_markers(text)
    out = []
    pos = 0
    for m in _RICH_RE.finditer(text):
        if m.start() > pos:
            out.append((text[pos:m.start()], base_color, base_bold, False))
        tok = m.group(0)
        if tok.startswith("=="):
            inner = tok[2:-2]
            # Support **bold** nested inside ==...==
            if "**" in inner:
                sub = parse_rich_line(inner, base_color=RED, base_bold=base_bold)
                out.extend(sub)
            else:
                out.append((inner, RED, base_bold, False))
        elif tok.startswith("**"):
            inner = tok[2:-2]
            out.append((inner, base_color, True, False))
        else:
            out.append((tok[1:-1], base_color, base_bold, True))
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:], base_color, base_bold, False))
    return out or [(text, base_color, base_bold, False)]


def _plain_text(ln):
    if isinstance(ln, str):
        return re.sub(r"(==|\*\*|\^)", "", ln)
    return "".join(part[0] for part in ln)


def textbox(
    slide,
    x,
    y,
    w,
    h,
    lines,
    size=18,
    bold=False,
    color=BLACK,
    align="l",
    anchor="t",
    spacing=None,
    space_before=None,
    space_after=None,
    wrap=True,
    insets=(0.0, 0.0, 0.0, 0.0),
    font=FONT,
    rich=True,
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = [Inches(v) for v in insets]
    tf.vertical_anchor = {
        "t": MSO_ANCHOR.TOP,
        "ctr": MSO_ANCHOR.MIDDLE,
        "b": MSO_ANCHOR.BOTTOM,
    }[anchor]
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    for tag in ("a:normAutofit", "a:spAutoFit"):
        e = bodyPr.find(qn(tag))
        if e is not None:
            bodyPr.remove(e)
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        if spacing:
            p.line_spacing = spacing
        if space_before is not None:
            p.space_before = Pt(space_before)
        if space_after is not None:
            p.space_after = Pt(space_after)
        if isinstance(ln, str):
            parts = parse_rich_line(ln, color, bold) if rich else [(standardize_markers(ln), color, bold, False)]
        else:
            parts = [(standardize_markers(pt[0]), pt[1], pt[2], pt[3] if len(pt) > 3 else False) for pt in ln]
        for txt, col, bd, is_sup in parts:
            r = p.add_run()
            r.text = txt
            f = r.font
            f.size, f.bold, f.name = Pt(size), bd, font
            f.color.rgb = col
            rPr = r._r.get_or_add_rPr()
            if is_sup:
                rPr.set("baseline", "30000")
            for tag in ("a:latin", "a:ea", "a:cs"):
                el = rPr.find(qn(tag))
                if el is None:
                    el = rPr.makeelement(qn(tag), {})
                    rPr.append(el)
                el.set("typeface", font)
    return tb


def connector(slide, x0, y0, x1, y1, hexcolor=P_HEX, w_pt=1.0):
    xml = (
        '<p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<p:nvCxnSpPr><p:cNvPr id="%d" name="直接连接符 %d"/><p:cNvCxnSpPr/>'
        '<p:nvPr/></p:nvCxnSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="0"/></a:xfrm>'
        '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        '<a:ln w="%d" cap="flat"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
        '<a:prstDash val="solid"/></a:ln></p:spPr>'
        '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>'
        '<a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>'
        '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
        '<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>'
        '</p:cxnSp>'
        % (
            nid(),
            nid(),
            int(x0 * E),
            int(y0 * E),
            max(1, int((x1 - x0) * E)),
            int(w_pt * 12700),
            hexcolor,
        )
    )
    el = etree.fromstring(xml)
    slide.shapes._spTree.append(el)
    return el


def sldnum_placeholder(slide, fallback=1):
    xml = (
        '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<p:nvSpPr><p:cNvPr id="%d" name="灯片编号占位符"/><p:cNvSpPr>'
        '<a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="sldNum" sz="quarter" idx="%d"/></p:nvPr></p:nvSpPr>'
        '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>'
        '<a:fld id="{%s}" type="slidenum"><a:rPr lang="zh-CN" smtClean="0" sz="1200">'
        '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'
        '<a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/>'
        '</a:rPr><a:t>%d</a:t></a:fld><a:endParaRPr lang="zh-CN"/></a:p>'
        '</p:txBody></p:sp>'
        % (nid(), SLDNUM_PH_IDX, str(uuid.uuid4()).upper(), fallback)
    )
    el = etree.fromstring(xml)
    slide.shapes._spTree.append(el)
    return el


def finalize_pagenums(slides):
    """Sync fallback text on every <a:fld type='slidenum'> to physical slide index."""
    for i, s in enumerate(slides, 1):
        for t in s._element.iter(qn("a:t")):
            p = t.getparent()
            if p is not None and p.tag == qn("a:fld") and p.get("type") == "slidenum":
                t.text = str(i)


def header(slide, serial, title, kind=None, title_color=BLACK):
    """Add header triad: serial number inside layout badge + title + optional chapter rule."""
    title = standardize_markers(title)
    if kind is None:
        kind = "chapter" if title in CHAPTER_TITLES else "result"
    tx, ty, th, fs = TITLE_CHAPTER if kind == "chapter" else TITLE_RESULT
    textbox(
        slide,
        BADGE_X,
        BADGE_Y,
        BADGE_W,
        BADGE_H,
        [str(serial)],
        size=24,
        bold=True,
        color=WHITE,
        align="ctr",
        anchor="ctr",
        rich=False,
    )
    if kind == "chapter":
        tw = text_w(title, fs, True) + TITLE_PAD
        textbox(
            slide,
            tx,
            ty,
            tw,
            th,
            [title],
            size=fs,
            bold=True,
            color=title_color,
            align="l",
            anchor="ctr",
            wrap=False,
            insets=(0.10, 0.10, 0.05, 0.05),
            rich=False,
        )
        x0 = tx + tw
        if RULE_X1 - x0 >= RULE_MIN:
            connector(slide, x0, RULE_Y, RULE_X1, RULE_Y, P_HEX, 1.0)
    else:
        tw = TITLE_RESULT_W
        textbox(
            slide,
            tx,
            ty,
            tw,
            th,
            [title],
            size=fs,
            bold=True,
            color=title_color,
            align="l",
            anchor="ctr",
            wrap=True,
            insets=(0.10, 0.10, 0.05, 0.05),
            rich=False,
        )
    return tx + tw


def notes(slide, lines):
    if not lines:
        return
    tf = slide.notes_slide.notes_text_frame
    tf.clear()
    tf.text = lines[0]
    for ln in lines[1:]:
        tf.add_paragraph().text = ln


def set_para_text(slide, key, newtext):
    n = 0
    for p in slide._element.iter(qn("a:p")):
        ts = list(p.iter(qn("a:t")))
        joined = "".join(t.text or "" for t in ts)
        if not joined.startswith(key):
            continue
        runs = p.findall(qn("a:r"))
        if not runs:
            continue
        for r in runs[1:]:
            p.remove(r)
        t = runs[0].find(qn("a:t"))
        if t is None:
            t = etree.SubElement(runs[0], qn("a:t"))
        t.text = newtext
        n += 1
    return n


def apply_pic_border(pic, color=ACCENT, w_pt=1.0):
    """Apply native picture outline (#5B9BD5, 1.0 pt) directly on <p:pic>."""
    pic.line.color.rgb = color
    pic.line.width = Pt(w_pt)


def add_figure_pic(slide, img_path, x, y, w, h, crop=None, border=True):
    """Place a figure image with optional native srcRect crop [l, t, r, b] and native border."""
    pic = slide.shapes.add_picture(img_path, Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    if crop:
        cl, ct, cr, cb = [float(v) for v in crop]
        pic.crop_left = cl
        pic.crop_top = ct
        pic.crop_right = cr
        pic.crop_bottom = cb
    if border:
        apply_pic_border(pic)
    return pic


# ---------------------------------------------------------------- Layout Renderers
def render_l1(slide, items, label=None, qs=None):
    bullets = [f"• {it}" if not it.startswith("•") else it for it in items]
    has_q = bool(label or qs)
    box = L1_MAIN if has_q else (0.56, 1.28, 12.21, 5.50)
    sp_after = 8 if has_q else 14
    textbox(
        slide,
        *box,
        bullets,
        size=18,
        color=BLACK,
        align="l",
        anchor="t",
        spacing=1.25,
        space_after=sp_after,
    )
    if has_q:
        if label:
            textbox(slide, *L1_LBL, [label], size=18, bold=True, color=PRIMARY, align="ctr", anchor="ctr")
        if qs:
            qlines = [f"• {q}" if (len(qs) > 1 and not q.startswith("•")) else q for q in qs]
            textbox(
                slide,
                *L1_Q,
                qlines,
                size=18,
                color=BLACK,
                align="ctr" if len(qlines) == 1 else "l",
                anchor="t",
                spacing=1.2,
                space_after=4,
            )


def render_abstract(slide, pairs):
    """Render bilingual Abstract cards: EN 16pt Bold top + ZH 16pt Regular bottom, ==red== supported."""
    valid = [(en or "", zh or "") for en, zh in pairs if (en or zh)]
    if not valid:
        return
    ax, aw = 0.45, 12.43
    y0, y1 = 1.10, 6.84
    avail = y1 - y0
    # Compute natural box height per (en, zh) pair from line counts
    nat_hs = []
    for en, zh in valid:
        en_lines = max(1, int(math.ceil(text_w(_plain_text(en), 16, True) / (aw * 0.94)))) if en else 0
        zh_lines = max(1, int(math.ceil(text_w(_plain_text(zh), 16, False) / (aw * 0.94)))) if zh else 0
        # ~0.27" per 16pt line at 1.05 spacing + small padding
        h_box = 0.08 + 0.27 * (en_lines + zh_lines) + (0.04 if (en and zh) else 0.0)
        nat_hs.append(round(h_box, 3))
    n = len(valid)
    min_gap = 0.08
    sum_h = sum(nat_hs)
    if sum_h + min_gap * max(0, n - 1) <= avail:
        gap = min(0.18, (avail - sum_h) / max(1, n - 1)) if n > 1 else 0.0
        hs = nat_hs
    else:
        gap = min_gap
        scale = (avail - gap * max(0, n - 1)) / max(sum_h, 0.1)
        hs = [round(h * scale, 3) for h in nat_hs]

    y = y0
    for (en, zh), bh in zip(valid, hs):
        tb = slide.shapes.add_textbox(Inches(ax), Inches(y), Inches(aw), Inches(bh))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.05)
        tf.margin_right = Inches(0.05)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        bodyPr = tf._txBody.find(qn("a:bodyPr"))
        for tag in ("a:normAutofit", "a:spAutoFit"):
            e = bodyPr.find(qn(tag))
            if e is not None:
                bodyPr.remove(e)
        first_p = True
        for txt, is_bold in ((en, True), (zh, False)):
            if not txt:
                continue
            p = tf.paragraphs[0] if first_p else tf.add_paragraph()
            first_p = False
            p.alignment = PP_ALIGN.LEFT
            p.line_spacing = 1.05
            p.space_before = Pt(0)
            p.space_after = Pt(1 if is_bold and zh else 0)
            for part_txt, col, bd, is_sup in parse_rich_line(txt, base_color=BLACK, base_bold=is_bold):
                r = p.add_run()
                r.text = part_txt
                f = r.font
                f.size, f.bold, f.name = Pt(16), bd, FONT
                f.color.rgb = col
                rPr = r._r.get_or_add_rPr()
                if is_sup:
                    rPr.set("baseline", "30000")
                for tag in ("a:latin", "a:ea", "a:cs"):
                    el = rPr.find(qn(tag))
                    if el is None:
                        el = rPr.makeelement(qn(tag), {})
                        rPr.append(el)
                    el.set("typeface", FONT)
        y += bh + gap


def render_rows(slide, rows, manifest, box=(ML, BODY_Y, CW, BODY_B - BODY_Y)):
    """Place rows of figures + captions (supports per-row `cap` or per-image `caps`)."""
    bx, by, bw, bh = box
    row_meta = []
    for r in rows:
        imgs = r["imgs"]
        n = len(imgs)
        asps = [float(manifest[k]["aspect"]) for k in imgs]
        h_nat = (bw / asps[0]) if n == 1 else (bw - GAP_IMG * (n - 1)) / sum(asps)
        h_nat = min(h_nat, 5.10)
        widths = [h_nat * a for a in asps]
        if "cap" in r and r["cap"]:
            cap_txt = standardize_markers(r["cap"])
            cap_w = min(bw, max(sum(widths) + GAP_IMG * (n - 1), bw * 0.75))
            ch = cap_height(cap_txt, cap_w)
            mode = "row"
        else:
            caps = [standardize_markers(c) for c in r.get("caps", [""] * n)]
            ch = max(cap_height(c, (bw if n == 1 else iw + CAP_W_EXTRA)) for c, iw in zip(caps, widths))
            mode = "per_img"
        row_meta.append((r, asps, h_nat, ch, mode))

    nat_totals = [m[2] + CAP_GAP + m[3] for m in row_meta]
    vgap = 0.18
    free = bh - vgap * (len(rows) - 1)
    hs = [0.0] * len(rows)
    budget = free
    left = set(range(len(rows)))
    while left:
        share = budget / len(left)
        small = [i for i in left if nat_totals[i] <= share + 1e-9]
        if small:
            for i in small:
                hs[i] = nat_totals[i]
                budget -= nat_totals[i]
                left.discard(i)
        else:
            for i in left:
                hs[i] = share
            break

    y = by + max(0.0, (bh - (sum(hs) + vgap * (len(rows) - 1))) / 2.0)
    warnings = []
    for (r, asps, _, ch, mode), row_h in zip(row_meta, hs):
        img_h = max(0.8, row_h - CAP_GAP - ch)
        if img_h < 1.6:
            warnings.append(f"Row {r['imgs']} height {img_h:.2f}\" < 1.6\"")
        imgs = r["imgs"]
        n = len(imgs)
        widths = [img_h * a for a in asps]
        total_w = sum(widths) + GAP_IMG * (n - 1)
        if total_w > bw:
            scale = bw / total_w
            img_h *= scale
            widths = [w * scale for w in widths]
            total_w = bw
        cx = bx + (bw - total_w) / 2.0
        row_left = cx
        for k, (nm, iw) in enumerate(zip(imgs, widths)):
            info = manifest[nm]
            add_figure_pic(slide, info["path"], cx, y, iw, img_h, crop=info.get("crop"), border=True)
            if mode == "per_img":
                cap_txt = r.get("caps", [""] * n)[k]
                if cap_txt:
                    cw = bw if n == 1 else min(bw, iw + CAP_W_EXTRA)
                    ccx = min(max(cx + iw / 2.0 - cw / 2.0, 0.20), SW - 0.20 - cw)
                    textbox(
                        slide,
                        ccx,
                        y + img_h + CAP_GAP,
                        cw,
                        ch,
                        [cap_txt],
                        size=18,
                        color=BLACK,
                        align="ctr",
                        anchor="t",
                        spacing=1.0,
                    )
            cx += iw + GAP_IMG
        if mode == "row":
            cw = min(bw, max(total_w + 0.4, bw * 0.85))
            ccx = bx + (bw - cw) / 2.0
            textbox(
                slide,
                ccx,
                y + img_h + CAP_GAP,
                cw,
                ch,
                [r["cap"]],
                size=18,
                color=BLACK,
                align="ctr",
                anchor="t",
                spacing=1.0,
            )
        y += row_h + vgap
    return warnings


def render_l7(slide, items, manifest):
    """Full-width ultra-wide strip layout (aspect >= 3:1)."""
    x, y0, w, bh = L7_BOX
    tot = sum(w / float(manifest[nm]["aspect"]) + L7_GAP + L7_CAP_H for nm, _ in items)
    y = y0 + max(0.0, (bh - tot) / 2.0)
    for nm, cap in items:
        info = manifest[nm]
        h = w / float(info["aspect"])
        add_figure_pic(slide, info["path"], x, y, w, h, crop=info.get("crop"), border=True)
        if cap:
            textbox(
                slide,
                x,
                y + h + L7_GAP,
                w,
                L7_CAP_H,
                [cap],
                size=18,
                color=BLACK,
                align="ctr",
                anchor="t",
                spacing=1.0,
            )
        y += h + L7_GAP + L7_CAP_H + 0.16


def render_two_col(slide, left_rows, right_img, manifest, right_cap=None, left_ratio=0.58):
    """Left 1-2 rows (strictly confined captions) + right tall clinical/CT/IF panel."""
    lx, ly, l_total_h = 0.45, 1.18, 5.64
    col_gap = 0.30
    left_w = round(12.43 * float(left_ratio) - col_gap / 2.0, 3)
    right_x = round(lx + left_w + col_gap, 3)
    right_w = round(12.88 - right_x, 3)

    # Left column uses render_rows logic but keeps each row caption strictly inside left_w (16pt fallback if needed)
    warnings = []
    if left_rows:
        row_meta = []
        max_row_nat = 2.45 if len(left_rows) >= 2 else 4.80
        for r in left_rows:
            imgs = r["imgs"]
            n = len(imgs)
            asps = [float(manifest[k]["aspect"]) for k in imgs]
            h_nat = min((left_w / asps[0]) if n == 1 else (left_w - GAP_IMG * (n - 1)) / sum(asps), max_row_nat)
            cap_txt = standardize_markers(r.get("cap") or "")
            cap_sz = 18
            if cap_txt and cap_lines(cap_txt, left_w, size=18) > 1:
                cap_sz = 16
            ch = cap_height(cap_txt, left_w, size=cap_sz) if cap_txt else 0.0
            row_meta.append((r, asps, h_nat, cap_txt, cap_sz, ch))

        vgap = 0.16
        nat_totals = [m[2] + (CAP_GAP + m[5] if m[3] else 0.0) for m in row_meta]
        free = l_total_h - vgap * (len(left_rows) - 1)
        sum_nat = sum(nat_totals)
        if sum_nat <= free:
            hs = nat_totals
        else:
            scale = free / max(sum_nat, 0.1)
            hs = [x * scale for x in nat_totals]
        y = ly + max(0.0, (l_total_h - (sum(hs) + vgap * (len(left_rows) - 1))) / 2.0)
        for (r, asps, _, cap_txt, cap_sz, ch), row_h in zip(row_meta, hs):
            img_h = max(0.8, row_h - (CAP_GAP + ch if cap_txt else 0.0))
            if img_h < 1.5:
                warnings.append(f"two_col left row {r['imgs']} height {img_h:.2f}\" < 1.5\"")
            imgs = r["imgs"]
            n = len(imgs)
            widths = [img_h * a for a in asps]
            total_w = sum(widths) + GAP_IMG * (n - 1)
            if total_w > left_w:
                sc = left_w / total_w
                img_h *= sc
                widths = [w * sc for w in widths]
                total_w = left_w
            cx = lx + (left_w - total_w) / 2.0
            for nm, iw in zip(imgs, widths):
                info = manifest[nm]
                add_figure_pic(slide, info["path"], cx, y, iw, img_h, crop=info.get("crop"), border=True)
                cx += iw + GAP_IMG
            if cap_txt:
                textbox(
                    slide,
                    lx,
                    y + img_h + CAP_GAP,
                    left_w,
                    ch,
                    [cap_txt],
                    size=cap_sz,
                    color=BLACK,
                    align="ctr",
                    anchor="t",
                    spacing=1.0,
                )
            y += row_h + vgap

    # Right tall panel
    r_info = manifest[right_img]
    r_asp = float(r_info["aspect"])
    rc_txt = standardize_markers(right_cap or "")
    rc_sz = 16 if (rc_txt and cap_lines(rc_txt, right_w, size=18) > 1) else 18
    rc_h = cap_height(rc_txt, right_w, size=rc_sz) if rc_txt else 0.0
    max_rh = (5.42 - (CAP_GAP + rc_h)) if rc_txt else 5.42
    rw = min(right_w, max_rh * r_asp)
    rh = rw / r_asp
    rx = right_x + (right_w - rw) / 2.0
    ry = ly + max(0.0, (5.42 - rh - (CAP_GAP + rc_h if rc_txt else 0.0)) / 2.0)
    add_figure_pic(slide, r_info["path"], rx, ry, rw, rh, crop=r_info.get("crop"), border=True)
    if rc_txt:
        textbox(
            slide,
            right_x,
            ry + rh + CAP_GAP,
            right_w,
            rc_h,
            [rc_txt],
            size=rc_sz,
            color=BLACK,
            align="ctr",
            anchor="t",
            spacing=1.0,
        )
    return warnings


def render_l6(slide, innov, limit, outlook):
    """Mandatory Discussion 3-section stack (20pt primary headers + 18pt bullets)."""
    hx, hw, hh = L6_HEAD
    bx, bw, bh = L6_BODY
    for y, head, items in zip(L6_YS, L6_HEADS, (innov, limit, outlook)):
        textbox(slide, hx, y, hw, hh, [head], size=20, bold=True, color=PRIMARY, align="l", anchor="t")
        bullets = [f"• {it}" if not it.startswith("•") else it for it in items]
        textbox(
            slide,
            bx,
            y + 0.50,
            bw,
            bh,
            bullets,
            size=18,
            color=BLACK,
            align="l",
            anchor="t",
            spacing=1.15,
            space_before=2,
            space_after=6,
        )


# ---------------------------------------------------------------- Template Append Wrapper
class TemplateDeckBuilder:
    """Copy a 2-page template (Cover + Back Cover) and append content slides between them."""

    def __init__(self, template_path, out_path):
        self.template_path = os.path.abspath(template_path)
        self.out_path = os.path.abspath(out_path)
        os.makedirs(os.path.dirname(self.out_path), exist_ok=True)
        shutil.copyfile(self.template_path, self.out_path)
        self.prs = Presentation(self.out_path)
        if len(self.prs.slides) < 2:
            raise ValueError(f"Template must have >=2 slides (Cover + Back Cover), got {len(self.prs.slides)}")
        self.blank_layout = next((l for l in self.prs.slide_layouts if l.name == "空白"), None)
        if self.blank_layout is None:
            raise ValueError("Template missing required layout named '空白'")
        self.cover = self.prs.slides[0]
        self.back = self.prs.slides[-1]
        self._back_sldId = self.prs.slides._sldIdLst[-1]

    def update_cover_back(self, author=None, date_str=""):
        author = author or os.environ.get("PAPER_PPT_AUTHOR", "Presenter")
        for s in (self.cover, self.back):
            if author:
                set_para_text(s, "汇报人：", f"汇报人：{author}")
            if date_str:
                set_para_text(s, "汇报时间：", f"汇报时间：{date_str}")

    def add_content_slide(self):
        slide = self.prs.slides.add_slide(self.blank_layout)
        sldnum_placeholder(slide, fallback=len(self.prs.slides))
        return slide

    def save(self):
        sldIdLst = self.prs.slides._sldIdLst
        sldIdLst.remove(self._back_sldId)
        sldIdLst.append(self._back_sldId)
        finalize_pagenums(self.prs.slides)
        self.prs.save(self.out_path)
        return self.out_path
