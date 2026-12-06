# -*- coding: utf-8 -*-
"""0-Token PDF scout and low-cost bridge packager for paper-ppt v3.0.

Usage:
    python extract_paper.py <paper.pdf> --outdir <work_dir> [--manifest <assets/manifest.json>] [--copy-clipboard] [--max-chars 42000]

Outputs:
    <work_dir>/paper_extract.json   Structured pages, headings, figure legends, and page types
    <work_dir>/llm_packet.md        Compact prompt ready for Gemini Web / external-subagent / Hermes
                                    to generate `deck_plan.json` at near-zero AGY quota cost.
"""
import argparse
import ctypes
import json
import os
import re
import sys

import pymupdf

FIG_LEGEND_RE = re.compile(
    r"(?:Extended Data Fig\.|Supplementary Fig\.|Fig\.|Figure)\s*(S?\d+)\s*[|:.]",
    re.I,
)
SECTION_RE = re.compile(
    r"^(Abstract|Introduction|Results|Discussion|Methods|References|"
    r"[A-Z][A-Za-z0-9 ,\-–/()]{8,140})$"
)


def copy_to_clipboard_win32(text):
    """Copy Unicode text to Windows clipboard via Win32 ctypes (no tkinter/PowerShell)."""
    CF_UNICODETEXT = 13
    GMEM_MOVEABLE = 0x0002
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32

    user32.OpenClipboard.argtypes = [ctypes.c_void_p]
    user32.OpenClipboard.restype = ctypes.c_bool
    user32.EmptyClipboard.argtypes = []
    user32.EmptyClipboard.restype = ctypes.c_bool
    user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p
    user32.CloseClipboard.argtypes = []
    user32.CloseClipboard.restype = ctypes.c_bool

    kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.restype = ctypes.c_bool

    data = text.encode("utf-16-le") + b"\x00\x00"
    hmem = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(data))
    if not hmem:
        raise RuntimeError("GlobalAlloc failed")
    ptr = kernel32.GlobalLock(hmem)
    if not ptr:
        raise RuntimeError("GlobalLock failed")
    ctypes.memmove(ptr, data, len(data))
    kernel32.GlobalUnlock(hmem)

    if not user32.OpenClipboard(None):
        raise RuntimeError("OpenClipboard failed")
    try:
        user32.EmptyClipboard()
        if not user32.SetClipboardData(CF_UNICODETEXT, hmem):
            raise RuntimeError("SetClipboardData failed")
    finally:
        user32.CloseClipboard()


def classify_page(page):
    drawings = len(page.get_drawings())
    imgs = page.get_image_info(xrefs=True)
    big_imgs = [im for im in imgs if im.get("width", 0) >= 1200 or im.get("height", 0) >= 1200]
    text = page.get_text("text") or ""
    legends = FIG_LEGEND_RE.findall(text)
    if big_imgs and drawings < 80:
        kind = "ed_raster"
    elif drawings >= 150 or (legends and (drawings >= 40 or imgs)):
        kind = "main_vector"
    else:
        kind = "text"
    return {
        "kind": kind,
        "drawings": drawings,
        "images": len(imgs),
        "big_images": len(big_imgs),
        "legends": sorted(set(legends)),
    }


def extract_legends(text):
    out = []
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    buf = []
    in_leg = False
    for ln in lines:
        if FIG_LEGEND_RE.match(ln):
            if buf:
                out.append(" ".join(buf))
            buf = [ln]
            in_leg = True
        elif in_leg:
            if len(ln) < 3 or re.match(r"^(Article|Letter|Extended Data|Methods|References)\b", ln):
                out.append(" ".join(buf))
                buf = []
                in_leg = False
            else:
                buf.append(ln)
                if len(" ".join(buf)) > 1600:
                    out.append(" ".join(buf))
                    buf = []
                    in_leg = False
    if buf:
        out.append(" ".join(buf))
    return out


def extract_pdf(pdf_path, outdir, max_chars=42000, manifest_path=None):
    os.makedirs(outdir, exist_ok=True)
    doc = pymupdf.open(pdf_path)
    pages_data = []
    fig_pages = []
    all_legends = []
    candidate_headings = []

    for i, page in enumerate(doc, 1):
        txt = page.get_text("text") or ""
        info = classify_page(page)
        legends = extract_legends(txt)
        for lg in legends:
            all_legends.append({"page": i, "text": lg})
        if info["kind"] in ("main_vector", "ed_raster") or legends:
            fig_pages.append({"page": i, **info})

        for ln in txt.splitlines():
            s = ln.strip()
            if 10 <= len(s) <= 150 and not s.endswith(".") and SECTION_RE.match(s):
                if s not in candidate_headings:
                    candidate_headings.append(s)

        pages_data.append({
            "page": i,
            "kind": info["kind"],
            "drawings": info["drawings"],
            "images": info["images"],
            "legends": legends,
            "text": txt.strip(),
        })

    data = {
        "pdf": os.path.abspath(pdf_path),
        "num_pages": len(doc),
        "figure_pages": fig_pages,
        "candidate_headings": candidate_headings[:60],
        "legends": all_legends,
        "pages": pages_data,
    }

    json_path = os.path.join(outdir, "paper_extract.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    # Build compact llm_packet.md
    parts = [
        "# 组会文献汇报 · 结构化抽取包（供生成 deck_plan.json）",
        "",
        f"- 源文件：`{os.path.basename(pdf_path)}`（共 {len(doc)} 页）",
        "- 请直接输出**一个合法的 JSON 代码块（`deck_plan.json`）**，供本地脚本直接生成 PPT 与配套 `汇报稿.docx`。",
        "- **红线**：",
        "  1. 封面（title/authors/journal）留空不填（用户自行补入），只填 `project`、`author`、`report_date`。",
        "  2. Results 每页英文标题必须**逐字抄录**论文 Results 小节标题（≤2 行）；`Introduction` 与 `Discussion` 固定用这两个章名。",
        "  3. `rows` 中每行默认只写 **1 条汇总中文结论 `cap`**（或需要拆注时写 `caps`），单条 ≤32 字；每页 2–6 个面板。",
        "  4. `Discussion` 收尾页 `l6`（创新点 / 局限 / 我的展望）**必须存在**，每栏 2–3 条，若原文未提局限/展望请在句末标 `（AI 拟稿）`。",
        "  5. 每页结果页与 Discussion 要点页均须附 `script` 字段，供同步生成中文 `汇报稿.docx`（定性+关键数字，不堆砌 P 值）。",
        "",
        "## 候选小节标题（请对照正文核实 Results 小节）",
        "\n".join(f"- {h}" for h in candidate_headings[:35]) or "- （未自动识别，请看正文）",
        "",
        "## 图注与图页分布",
    ]
    for fp in fig_pages:
        parts.append(f"- p{fp['page']} [{fp['kind']}] drawings={fp['drawings']} imgs={fp['images']} legends={fp['legends']}")
    for lg in all_legends:
        parts.append(f"- **[p{lg['page']}]** {lg['text'][:900]}")

    if manifest_path and os.path.isfile(manifest_path):
        with open(manifest_path, "r", encoding="utf-8") as mf:
            manifest = json.load(mf)
        parts.extend([
            "",
            "## 已裁面板清单（请严格使用下列 panel_id，aspect >= 3.0 走 L7）",
            "| panel_id | mode | page | aspect | 排版提示 |",
            "|---|---|---|---|---|",
        ])
        for pid, info in manifest.items():
            ar = float(info.get("aspect", 1.0))
            hint = "推荐 L7 超宽条带" if ar >= 3.0 else ("独立竖条" if info.get("mode") == "standalone" else "常规行排布")
            parts.append(f"| `{pid}` | {info.get('mode', '?')} | p{info.get('page', '?')} | {ar:.2f} | {hint} |")

    parts.extend([
        "",
        "## 输出 JSON Schema 示例",
        "```json",
        json.dumps({
            "project": "组会文献汇报-论文简称",
            "paper": "Paper Title (FirstAuthor et al., Journal Year)",
            "author": os.environ.get("PAPER_PPT_AUTHOR", "Presenter"),
            "report_date": "2026/12/02",
            "slides": [
                {
                    "kind": "l1",
                    "serial": 1,
                    "title": "Introduction",
                    "items": ["背景要点1", "背景要点2", "背景要点3"],
                    "label": "核心问题：",
                    "qs": ["本文要解决的核心科学问题？"],
                    "note": ["【文案来源】由 Abstract 与 Introduction 提炼"],
                },
                {
                    "kind": "rows",
                    "serial": 2,
                    "title": "Verbatim Results Subheading from Paper",
                    "rows": [
                        {"imgs": ["fig1-a", "fig1-b"], "cap": "一句话概括本行面板共同结论"}
                    ],
                    "note": ["【出处】Fig. 1a-b"],
                    "script": {
                        "theme": "本页一句话中文主题",
                        "items": [["Fig. 1a", "读图说明..."], ["Fig. 1b", "读图说明..."]],
                        "closing": "本页总结句（整段加粗）。",
                    },
                },
                {
                    "kind": "l6",
                    "serial": 3,
                    "title": "Discussion",
                    "innov": ["创新点1", "创新点2"],
                    "limit": ["局限1（AI 拟稿）", "局限2（AI 拟稿）"],
                    "outlook": ["展望1（AI 拟稿）", "展望2（AI 拟稿）"],
                },
            ],
        }, ensure_ascii=False, indent=2),
        "```",
        "",
        "## 论文正文（按页摘录，已截断超长参考文献）",
    ])

    cur_len = sum(len(x) for x in parts)
    for pg in pages_data:
        txt = pg["text"]
        if not txt or pg["kind"] == "ed_raster" and len(txt) < 120:
            continue
        if re.match(r"^(References|Bibliography)\b", txt, re.I):
            break
        block = f"\n### Page {pg['page']}\n{txt}\n"
        if cur_len + len(block) > max_chars:
            parts.append("\n（后文已按 max-chars 截断，完整文本见 paper_extract.json）")
            break
        parts.append(block)
        cur_len += len(block)

    pkt_path = os.path.join(outdir, "llm_packet.md")
    pkt_text = "\n".join(parts)
    with open(pkt_path, "w", encoding="utf-8") as f:
        f.write(pkt_text)

    print(f"Extracted {len(doc)} pages -> {json_path}")
    print(f"LLM packet ({len(pkt_text)} chars) -> {pkt_path}")
    fig_summary = [f"p{x['page']}({x['kind']})" for x in fig_pages]
    print(f"Figure pages detected: {fig_summary}")
    return json_path, pkt_path, pkt_text


def main():
    ap = argparse.ArgumentParser(description="0-Token PDF text/legend extractor and low-cost bridge packager.")
    ap.add_argument("pdf", help="Path to paper PDF.")
    ap.add_argument("--outdir", required=True, help="Output working directory.")
    ap.add_argument("--manifest", default=None, help="Optional assets/manifest.json to inject exact panel IDs and aspect ratios.")
    ap.add_argument("--copy-clipboard", action="store_true", help="Copy llm_packet.md to Windows clipboard.")
    ap.add_argument("--max-chars", type=int, default=42000, help="Max characters in llm_packet.md.")
    args = ap.parse_args()

    _, _, pkt_text = extract_pdf(args.pdf, args.outdir, max_chars=args.max_chars, manifest_path=args.manifest)
    if args.copy_clipboard:
        copy_to_clipboard_win32(pkt_text)
        print("Copied llm_packet.md to Windows clipboard.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
