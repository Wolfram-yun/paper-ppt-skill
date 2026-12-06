# -*- coding: utf-8 -*-
"""Extract a clean 2-page base template (Cover + Back Cover) from a finished deck.

Usage:
    python make_clean_template.py --source <src.pptx> -o <out.pptx> [--author "Presenter"] [--date "YYYY/MM/DD"]

Safety:
    Never modifies --source. Copies --source to -o first, removes middle slides,
    strips paper-specific cover shapes (title/authors/journal/cover image), prunes
    orphaned relationships, updates presenter/date placeholders, and keeps all
    slide masters/layouts intact.
"""
import argparse
import datetime
import os
import re
import shutil
import sys

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

# Permanent chrome shapes on Slide 0 (Cover) in 《文献汇报 26.10.29.pptx》
COVER_CHROME_NAMES = {
    "文本框 4",              # 「文献分享」
    "矩形: 圆角 33",         # 底部深蓝胶囊底条
    "图形 13",               # 人物图标
    "文本框 14",             # 汇报人：...
    "iconfont-11845-5652464",# 时钟图标
    "文本框 16",             # 汇报时间：...
    "直接连接符 29",         # 竖分隔符
}


def set_para_text(slide, prefix, newtext):
    """Replace the full text of any paragraph starting with `prefix`, preserving first run style."""
    count = 0
    for p in slide._element.iter(qn("a:p")):
        ts = list(p.iter(qn("a:t")))
        joined = "".join(t.text or "" for t in ts)
        if not joined.startswith(prefix):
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
        count += 1
    return count


def prune_rels(slide, keep_types=("slideLayout",)):
    """Drop unused relationships (such as removed cover images) from a slide part."""
    xml = slide._element.xml
    used = set(re.findall(r'r:(?:embed|link|id)="([^"]+)"', xml))
    for rId, rel in list(slide.part.rels.items()):
        if rel.reltype.rsplit("/", 1)[-1] in keep_types:
            continue
        if rId not in used:
            slide.part.drop_rel(rId)


def clear_notes(slide):
    if slide.has_notes_slide:
        slide.notes_slide.notes_text_frame.clear()


def build_clean_template(source_pptx, out_pptx, author=None, date_str=None):
    author = author or os.environ.get("PAPER_PPT_AUTHOR", "Presenter")
    src = os.path.abspath(source_pptx)
    dst = os.path.abspath(out_pptx)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PPTX not found: {src}")
    if src == dst:
        raise ValueError("Output path must differ from source path.")

    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copyfile(src, dst)

    prs = Presentation(dst)
    if len(prs.slides) < 2:
        raise ValueError(f"Source PPTX must have at least 2 slides, got {len(prs.slides)}.")

    # 1. Remove all middle slides in reverse order
    sldIdLst = prs.slides._sldIdLst
    for i in reversed(range(1, len(prs.slides) - 1)):
        sid = list(sldIdLst)[i]
        prs.part.drop_rel(sid.rId)
        sldIdLst.remove(sid)

    # 2. Clean Cover (Slide 0): keep only permanent chrome
    cover = prs.slides[0]
    spTree = cover.shapes._spTree
    removed = []
    for sh in list(cover.shapes):
        if sh.name not in COVER_CHROME_NAMES:
            removed.append(sh.name)
            spTree.remove(sh._element)
    prune_rels(cover)
    clear_notes(cover)

    # 3. Clean Back Cover (Slide 1)
    back = prs.slides[1]
    clear_notes(back)

    # 4. Update presenter & date on both Cover and Back Cover
    date_val = date_str or datetime.date.today().strftime("%Y/%m/%d")
    for s in (cover, back):
        set_para_text(s, "汇报人：", f"汇报人：{author}")
        set_para_text(s, "汇报时间：", f"汇报时间：{date_val}")

    prs.save(dst)

    # Report summary
    prs_check = Presentation(dst)
    size_kb = os.path.getsize(dst) / 1024.0
    layouts = [l.name for l in prs_check.slide_layouts]
    print(f"Created clean template : {dst}")
    print(f"Slides                 : {len(prs_check.slides)} (removed cover shapes: {removed})")
    print(f"Size                   : {size_kb:.1f} KB")
    print(f"Layouts                : {layouts}")
    if "空白" not in layouts:
        print("WARNING: Layout '空白' not found!", file=sys.stderr)
        return 1
    if len(prs_check.slides) != 2:
        print("WARNING: Expected 2 slides!", file=sys.stderr)
        return 1
    return 0


def main():
    ap = argparse.ArgumentParser(description="Extract 2-page clean base template from reference PPTX.")
    ap.add_argument("--source", required=True, help="Path to source reference PPTX (read-only).")
    ap.add_argument("-o", "--out", required=True, help="Output 2-page template PPTX path.")
    ap.add_argument("--author", default=os.environ.get("PAPER_PPT_AUTHOR", "Presenter"), help="Default presenter name.")
    ap.add_argument("--date", default=None, help="Default date string, e.g. 2026/12/02 (defaults to today).")
    args = ap.parse_args()
    return build_clean_template(args.source, args.out, author=args.author, date_str=args.date)


if __name__ == "__main__":
    sys.exit(main())
