# -*- coding: utf-8 -*-
"""
生成「组会文献汇报模板-汇报稿骨架.docx」

骨架 = 样式 + 版式的唯一实物形态（**不含任何真实内容**，只有占位与填写说明）。
样式定义由 build_script_docx.py 的 build_styles() 提供 → 骨架与生成器永不漂移。

用法：
    python build_script_skeleton.py -o "templates/journal_club_script_skeleton.docx"
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_script_docx import (  # noqa: E402
    build_styles, setup_page, STYLE_HEAD, STYLE_BODY, STYLE_CONC, STYLE_FIG, STYLE_NOTE,
)
from docx import Document  # noqa: E402

TITLE = "组会文献汇报模板-汇报稿骨架"

HOWTO = (
    "【骨架使用说明】本文件只提供样式与版式，不含任何真实内容；正文内容由生成器按页面清单写入。\n"
    "填写规则：① 一段 = 一份汇报稿，按幻灯片物理页序分块，每块一个块头；"
    "② 块头 = 本页的一句话中文主题 + （pN），N 为幻灯片序号（封面 / Background / 三栏页 / 封底不写）；"
    "③ 块内每条读图说明以「Fig. X：」开头、前缀加粗，只写定性结论与关键数字，不给 P 值 / n；"
    "④ 每块末尾恰好一句结论句、整段加粗；"
    f"⑤ 样式名：{STYLE_HEAD} / {STYLE_BODY} / {STYLE_CONC} / {STYLE_FIG}（字符级）/ {STYLE_NOTE}。"
)


def main():
    out = sys.argv[sys.argv.index("-o") + 1] if "-o" in sys.argv else os.path.join(
        os.getcwd(), TITLE + ".docx")
    doc = Document()
    setup_page(doc)
    _, body, conc, figc, note = build_styles(doc)

    doc.add_paragraph(HOWTO, style=note)

    # ---- 一个示范块（全部为占位）----
    doc.add_paragraph("【本页一句话中文主题】（p3）", style=STYLE_HEAD)

    for lab, hint in (("Fig. 【X】【A–B】",
                       "【此处写该面板的读图说明：一句话讲清这块图证明了什么，只写定性结论与关键数字】"),
                      ("Fig. 【X】【C–F】", "【此处写同行/同列其他面板的说明】")):
        par = doc.add_paragraph(style=STYLE_BODY)
        r = par.add_run(lab + "：")
        r.style = figc
        par.add_run(hint)

    doc.add_paragraph("【此处写本块末尾的一句话结论（整段加粗）】", style=STYLE_CONC)

    # ---- 文末标准标注（生成器也会自动加这一条）----
    doc.add_paragraph(
        "【说明】本稿的读图说明由 AI 依据论文正文与图注提炼，汇报前请逐条核对；"
        "块头末尾「（pN）」中的 N 为演示文稿的幻灯片序号（物理页序）。", style=note)

    cp = doc.core_properties
    default_author = os.environ.get("PAPER_PPT_AUTHOR", "Presenter")
    cp.author = default_author
    cp.last_modified_by = default_author
    cp.title = TITLE
    doc.save(out)
    print("✔", out)
    print("  样式:", ", ".join(s.name for s in doc.styles
                              if s.name.startswith("汇报稿") or s.name == "Normal"))


if __name__ == "__main__":
    main()
