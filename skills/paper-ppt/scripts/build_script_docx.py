# -*- coding: utf-8 -*-
"""
汇报稿 docx 生成器（组会文献汇报体例）

用法：
    python build_script_docx.py <spec.py> [-o <out.docx>]

spec.py 里必须定义（见 SKELETON_SPEC 注释）：
    PROJECT      项目名（决定默认输出文件名 <PROJECT>-汇报稿.docx）
    PAPER        论文全名（写进 docx 文档属性 title）
    BLOCKS       块列表，每项 dict(p=幻灯片序号, theme=中文主题, items=[(图号, 说明)], closing=结论句)
可选：
    NOTE         文末 AI 标注（默认给一句标准标注）
    FIG_COVERAGE 本稿应覆盖的图号集合，如 ["Fig. 1", ..., "Fig. S14"]（供 script_qc.py 校验）

设计要点（全部来自对样例《文献汇报稿 26.9.17.docx》的实测）：
  · 块头  = 加粗 + 16pt + 中文要点 + （pN），N 为**幻灯片物理序号**
  · 正文  = 等线 10.5pt，段首 `Fig. X：` 前缀加粗
  · 结论句 = 每块末尾恰好一句，整段加粗
  · A4、左右 3.17cm、上下 2.54cm，无页眉页脚
本文件的 build_styles() 是**样式的唯一真源**，骨架 docx 也由它生成。
"""
import os
import re
import sys
import importlib.util

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NOTE_GRAY = RGBColor(0x59, 0x59, 0x59)


def standardize_markers(text):
    """Unify single-charge surface marker +/- into Unicode superscripts without touching hyphens."""
    if not text:
        return text
    text = text.replace("CD45−", "CD45⁻")
    text = re.sub(r"\b(CXCR5|CD8|CD45|CD14|CD206|CXCL13|Ly6C|F4/80)\+", r"\1⁺", text)
    text = re.sub(r"\b(CXCR5|CD45|MHC\s*II)-(?!\w)", r"\1⁻", text)
    return text

# ---------------------------------------------------------------- 常量
EA_FONT = "等线"          # 样例 docDefaults：minorEastAsia = 等线
BODY_PT = 10.5           # 样例 docDefaults：w:sz = 21 半点 = 10.5pt（五号）
HEAD_PT = 16.0           # 样例块头：16pt（三号）

STYLE_HEAD = "汇报稿·块头"
STYLE_BODY = "汇报稿·正文"
STYLE_CONC = "汇报稿·结论句"
STYLE_FIG = "汇报稿·图号"
STYLE_NOTE = "汇报稿·注"

DEFAULT_NOTE = ("【说明】本稿的读图说明由 AI 依据论文正文与图注提炼，汇报前请逐条核对；"
                "块头末尾「（pN）」中的 N 为演示文稿的幻灯片序号（物理页序）。")
DEFAULT_AUTHOR = os.environ.get("PAPER_PPT_AUTHOR", "Presenter")


# ---------------------------------------------------------------- 样式工具
def _set_ea(style, name=EA_FONT):
    """给样式补 w:eastAsia 字体（python-docx 的 font.name 只管 ascii/hAnsi）。"""
    rPr = style.element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(attr), name)


def _clear_style(doc, name, kind=WD_STYLE_TYPE.PARAGRAPH, base=None):
    """已存在就删掉重建，保证样式定义唯一且可重复生成。"""
    try:
        doc.styles[name].delete()
    except KeyError:
        pass
    st = doc.styles.add_style(name, kind)
    if base is not None:
        st.base_style = base
    return st


def _frame(st, size_pt, bold, ea=EA_FONT):
    f = st.font
    f.name = ea
    f.size = Pt(size_pt)
    f.bold = bold
    f.color.rgb = RGBColor(0x00, 0x00, 0x00)
    _set_ea(st, ea)


def build_styles(doc):
    """定义整套样式。返回 (head, body, conc, fig, note) 五个样式对象。"""
    # 1) Normal：复刻样例的 docDefaults（等线 10.5pt）
    nm = doc.styles["Normal"]
    _frame(nm, BODY_PT, False)
    pf = nm.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = None
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 2) 块头：真 Heading 2（保留 outlineLvl → Word 导航窗格可用），外观覆盖为 加粗 16pt 等线黑
    head = _clear_style(doc, STYLE_HEAD, base=doc.styles["Heading 2"])
    _frame(head, HEAD_PT, True)
    hpf = head.paragraph_format
    hpf.space_before = Pt(44)     # 视觉上等价于样例「块间空 3 行」，但由样式控制而非空段落
    hpf.space_after = Pt(8)
    hpf.first_line_indent = Pt(0)
    hpf.left_indent = Pt(0)
    hpf.keep_with_next = True
    hpf.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 3) 正文
    body = _clear_style(doc, STYLE_BODY, base=doc.styles["Normal"])
    _frame(body, BODY_PT, False)
    bpf = body.paragraph_format
    bpf.space_before = Pt(0)
    bpf.space_after = Pt(8)
    bpf.first_line_indent = Pt(0)
    bpf.line_spacing = None
    bpf.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 4) 结论句：正文 + 整段加粗
    conc = _clear_style(doc, STYLE_CONC, base=body)
    _frame(conc, BODY_PT, True)
    cpf = conc.paragraph_format
    cpf.space_before = Pt(4)
    cpf.space_after = Pt(10)

    # 5) 图号：字符级加粗（只给 `Fig. X：` 前缀）
    fig = _clear_style(doc, STYLE_FIG, kind=WD_STYLE_TYPE.CHARACTER, base=None)
    _frame(fig, BODY_PT, True)

    # 6) 注：9pt 等线灰色（块内答疑/技术口径备忘；文末说明段落单独加段前距）
    note = _clear_style(doc, STYLE_NOTE, base=body)
    nf = note.font
    nf.name = EA_FONT
    nf.size = Pt(9)
    nf.italic = False
    nf.bold = False
    nf.color.rgb = NOTE_GRAY
    _set_ea(note)
    npf = note.paragraph_format
    npf.left_indent = Cm(0.5)
    npf.space_before = Pt(1)
    npf.space_after = Pt(4)
    npf.line_spacing = 1.25

    return head, body, conc, fig, note


def setup_page(doc):
    """A4 + 左右 3.17cm / 上下 2.54cm（复刻样例）。"""
    for s in doc.sections:
        s.page_width = Cm(21.0)
        s.page_height = Cm(29.7)
        s.left_margin = Cm(3.17)
        s.right_margin = Cm(3.17)
        s.top_margin = Cm(2.54)
        s.bottom_margin = Cm(2.54)


# ---------------------------------------------------------------- 生成
def load_spec(path):
    spec = importlib.util.spec_from_file_location("script_spec", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def extract_blocks_from_plan(plan_data):
    """Extract speech-script blocks from a deck_plan.json dict using physical slide index."""
    blocks = []
    # Cover is p1; slides list starts at p2
    for idx, sl in enumerate(plan_data.get("slides", []), start=2):
        sc = sl.get("script")
        if not sc:
            continue
        blocks.append({
            "p": idx,
            "theme": sc["theme"],
            "items": sc.get("items", []),
            "closing": sc.get("closing", ""),
        })
    return blocks


_RICH_TOK_RE = re.compile(r"(\*\*.+?\*\*|\^[^^\s]+\^)")


def emit_rich_runs(par, text, is_note=False):
    """Parse **bold** and ^sup^ tokens into formatted Word runs with unified ⁺/⁻ markers."""
    text = standardize_markers(text)
    pos = 0
    for m in _RICH_TOK_RE.finditer(text):
        if m.start() > pos:
            r = par.add_run(text[pos:m.start()])
            if is_note:
                r.font.size = Pt(9)
                r.font.color.rgb = NOTE_GRAY
        tok = m.group(0)
        if tok.startswith("**"):
            r = par.add_run(tok[2:-2])
            r.bold = True
        else:
            r = par.add_run(tok[1:-1])
            r.font.superscript = True
        if is_note:
            r.font.size = Pt(9)
            r.font.color.rgb = NOTE_GRAY
        pos = m.end()
    if pos < len(text):
        r = par.add_run(text[pos:])
        if is_note:
            r.font.size = Pt(9)
            r.font.color.rgb = NOTE_GRAY


def _unpack_item(item):
    if isinstance(item, dict):
        return item.get("fig") or item.get("label") or "", item.get("text", ""), item.get("note", "")
    fig_label = item[0] if len(item) > 0 else ""
    text = item[1] if len(item) > 1 else ""
    note_txt = item[2] if len(item) > 2 else ""
    return fig_label, text, note_txt


def build_docx_from_data(project, paper, blocks, out_path, author=DEFAULT_AUTHOR, note=DEFAULT_NOTE):
    doc = Document()
    setup_page(doc)
    _, _, _, figc, note_st = build_styles(doc)

    for b in blocks:
        p = int(b["p"])
        h = doc.add_paragraph(style=STYLE_HEAD)
        h.add_run(f'{standardize_markers(b["theme"])}（p{p}）')

        for item in b.get("items", []):
            fig_label, text, item_note = _unpack_item(item)
            par = doc.add_paragraph(style=STYLE_BODY)
            if fig_label:
                r = par.add_run(f"{standardize_markers(fig_label)}：")
                r.style = figc
            emit_rich_runs(par, text)
            if item_note and str(item_note).strip():
                nt = str(item_note).strip()
                if not nt.startswith(("注：", "注:", "【")):
                    nt = "注：" + nt
                np = doc.add_paragraph(style=STYLE_NOTE)
                emit_rich_runs(np, nt, is_note=True)

        closing = b.get("closing") or ""
        closings = [closing] if isinstance(closing, str) else list(closing)
        for cl in closings:
            cl_s = (cl or "").strip()
            if cl_s:
                cp_p = doc.add_paragraph(style=STYLE_CONC)
                emit_rich_runs(cp_p, cl_s)

    trail = doc.add_paragraph(note or DEFAULT_NOTE, style=note_st)
    trail.paragraph_format.space_before = Pt(18)
    trail.paragraph_format.left_indent = Cm(0)

    cp = doc.core_properties
    cp.author = author or DEFAULT_AUTHOR
    cp.last_modified_by = cp.author
    cp.title = paper or project or ""
    cp.comments = ""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)

    nbody = sum(len(b.get("items", [])) for b in blocks)
    nconc = sum(
        (1 if isinstance(b.get("closing"), str) and b.get("closing").strip() else
         len([x for x in (b.get("closing") or []) if str(x).strip()]))
        for b in blocks
    )
    chars = 0
    for b in blocks:
        chars += len(b["theme"])
        for it in b.get("items", []):
            fl, tx, _ = _unpack_item(it)
            chars += len(str(fl or "")) + len(str(tx or ""))
        cl_val = b.get("closing") or ""
        chars += len(cl_val) if isinstance(cl_val, str) else sum(len(str(x)) for x in cl_val)
    p_range = f"p{blocks[0]['p']}–p{blocks[-1]['p']}" if blocks else "empty"
    print(f"✔ {os.path.basename(out_path)}")
    print(f"  块数 {len(blocks)}（{p_range}）｜读图说明段 {nbody} 条｜结论句 {nconc} 条")
    print(f"  正文可见字符 ≈ {chars}")
    return doc


def build(spec, out_path):
    return build_docx_from_data(
        project=getattr(spec, "PROJECT", "汇报稿"),
        paper=getattr(spec, "PAPER", ""),
        blocks=list(spec.BLOCKS),
        out_path=out_path,
        author=getattr(spec, "AUTHOR", DEFAULT_AUTHOR),
        note=getattr(spec, "NOTE", DEFAULT_NOTE),
    )


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    in_path = sys.argv[1]
    out = sys.argv[sys.argv.index("-o") + 1] if "-o" in sys.argv else None

    if in_path.lower().endswith(".json"):
        import json
        with open(in_path, "r", encoding="utf-8") as f:
            plan = json.load(f)
        blocks = extract_blocks_from_plan(plan)
        project = plan.get("project", "汇报稿")
        if not out:
            out = os.path.join(os.path.dirname(os.path.abspath(in_path)), f"{project}-汇报稿.docx")
        build_docx_from_data(
            project=project,
            paper=plan.get("paper", ""),
            blocks=blocks,
            out_path=out,
            author=plan.get("author", DEFAULT_AUTHOR),
            note=plan.get("note", DEFAULT_NOTE),
        )
        return 0

    spec = load_spec(in_path)
    if not out:
        out = os.path.join(
            os.path.dirname(os.path.abspath(in_path)),
            f'{getattr(spec, "PROJECT", "汇报稿")}-汇报稿.docx',
        )
    build(spec, out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
