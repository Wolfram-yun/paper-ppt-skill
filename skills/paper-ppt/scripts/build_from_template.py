# -*- coding: utf-8 -*-
"""Unified Deck (.pptx) + Speech Script (.docx) + Title Crosswalk (.md) generator.

Appends content slides into the clean 2-page base template (`组会文献汇报母版_2页.pptx`)
between Cover and Back Cover, keeping Cover paper info blank for the user to fill.

Usage:
    python build_from_template.py <deck_plan.json> [--manifest <assets/manifest.json>] \
        [--template <2page_template.pptx>] [--outdir <out_dir>]
"""
import argparse
import datetime
import json
import os
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

import build_script_docx as BSD  # noqa: E402
import ppt_chrome as PC  # noqa: E402

DEFAULT_TEMPLATE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "templates", "journal_club_template_2p.pptx")


def validate_plan(plan, manifest):
    if not isinstance(plan, dict) or "slides" not in plan:
        raise ValueError("deck_plan.json must be an object containing a 'slides' list.")
    missing = []
    for idx, sl in enumerate(plan["slides"], 1):
        kind = sl.get("kind")
        if kind not in ("l1", "abstract", "rows", "two_col", "l7", "l6"):
            raise ValueError(f"Slide entry #{idx} has unsupported kind={kind!r}")
        if kind == "rows":
            for r in sl.get("rows", []):
                for nm in r.get("imgs", []):
                    if nm not in manifest:
                        missing.append(nm)
        elif kind == "two_col":
            for r in sl.get("left_rows", []):
                for nm in r.get("imgs", []):
                    if nm not in manifest:
                        missing.append(nm)
            rimg = sl.get("right_img")
            if not rimg or rimg not in manifest:
                missing.append(rimg or "<missing right_img>")
        elif kind == "l7":
            for nm, _ in sl.get("items", []):
                if nm not in manifest:
                    missing.append(nm)
    if missing:
        raise KeyError(f"Panel keys missing from manifest.json: {sorted(set(missing))}")


def build_all(plan_path, manifest_path=None, template_path=DEFAULT_TEMPLATE, outdir=None):
    with open(plan_path, "r", encoding="utf-8") as f:
        plan = json.load(f)

    manifest = {}
    if manifest_path and os.path.isfile(manifest_path):
        with open(manifest_path, "r", encoding="utf-8") as f:
            manifest = json.load(f)

    validate_plan(plan, manifest)

    project = plan.get("project") or "组会文献汇报"
    author = plan.get("author") or os.environ.get("PAPER_PPT_AUTHOR", "Presenter")
    report_date = plan.get("report_date") or datetime.date.today().strftime("%Y/%m/%d")
    out_dir = os.path.abspath(outdir or os.path.dirname(os.path.abspath(plan_path)))
    os.makedirs(out_dir, exist_ok=True)

    pptx_out = os.path.join(out_dir, f"{project}.pptx")
    docx_out = os.path.join(out_dir, f"{project}-汇报稿.docx")
    title_md = os.path.join(out_dir, "英文标题对照表.md")

    builder = PC.TemplateDeckBuilder(template_path, pptx_out)
    builder.update_cover_back(author=author, date_str=report_date)

    crosswalk = [
        "# 英文标题对照表",
        "",
        f"- 项目：`{project}`",
        f"- 基座母版：`{os.path.basename(template_path)}`",
        "",
        "| 页码 | 章节序号 | 英文标题 | 页型 | 备注 / AI拟稿标注 |",
        "|---|---|---|---|---|",
    ]
    all_warnings = []

    for idx, sl in enumerate(plan["slides"], start=2):
        slide = builder.add_content_slide()
        kind = sl["kind"]
        serial = sl.get("serial", "")
        title = sl.get("title", "")
        PC.header(slide, serial, title, kind=sl.get("header_kind"))

        if kind == "l1":
            PC.render_l1(slide, sl.get("items", []), label=sl.get("label"), qs=sl.get("qs"))
        elif kind == "abstract":
            PC.render_abstract(slide, sl.get("pairs", []))
        elif kind == "rows":
            warns = PC.render_rows(slide, sl.get("rows", []), manifest)
            for w in warns:
                all_warnings.append(f"p{idx}: {w}")
        elif kind == "two_col":
            warns = PC.render_two_col(
                slide,
                sl.get("left_rows", []),
                sl["right_img"],
                manifest,
                right_cap=sl.get("right_cap"),
                left_ratio=sl.get("left_ratio", 0.58),
            )
            for w in warns:
                all_warnings.append(f"p{idx}: {w}")
        elif kind == "l7":
            PC.render_l7(slide, sl.get("items", []), manifest)
        elif kind == "l6":
            PC.render_l6(slide, sl.get("innov", []), sl.get("limit", []), sl.get("outlook", []))

        if sl.get("note"):
            PC.notes(slide, sl["note"])

        remark = "含 AI 拟稿" if kind == "l6" else ("章名" if title in PC.CHAPTER_TITLES else "正文小节原句")
        crosswalk.append(f"| p{idx} | {serial} | {title} | {kind} | {remark} |")

    builder.save()

    # Build synchronized speech script docx
    blocks = BSD.extract_blocks_from_plan(plan)
    if blocks:
        BSD.build_docx_from_data(
            project=project,
            paper=plan.get("paper", ""),
            blocks=blocks,
            out_path=docx_out,
            author=author,
            note=plan.get("note", BSD.DEFAULT_NOTE),
        )
    else:
        print("NOTE: No `script` blocks found in deck_plan.json; skipped -汇报稿.docx.")

    with open(title_md, "w", encoding="utf-8") as f:
        f.write("\n".join(crosswalk) + "\n")

    total_slides = len(plan["slides"]) + 2
    print(f"✔ Deck saved   : {pptx_out} ({total_slides} slides)")
    print(f"✔ Crosswalk    : {title_md}")
    if all_warnings:
        print("WARNINGS:")
        for w in all_warnings:
            print("  -", w)
    return 0


def main():
    ap = argparse.ArgumentParser(description="Build editable PPTX + synced DOCX from 2-page template.")
    ap.add_argument("plan", help="Path to deck_plan.json.")
    ap.add_argument("--manifest", default=None, help="Path to assets/manifest.json.")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE, help="Path to 2-page base template PPTX.")
    ap.add_argument("--outdir", default=None, help="Output directory (defaults to plan directory).")
    args = ap.parse_args()

    manifest_path = args.manifest
    if not manifest_path:
        guess = os.path.join(os.path.dirname(os.path.abspath(args.plan)), "assets", "manifest.json")
        if os.path.isfile(guess):
            manifest_path = guess

    return build_all(args.plan, manifest_path=manifest_path, template_path=args.template, outdir=args.outdir)


if __name__ == "__main__":
    sys.exit(main())
