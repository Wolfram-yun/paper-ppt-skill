# -*- coding: utf-8 -*-
"""
汇报稿 docx 机械自检

用法：
    python script_qc.py <汇报稿.docx> [--spec <spec.py>] [--min-chars 60] [--max-chars 800]

九项体检（全部机械化，不依赖人眼）：
  ① 块结构：块头 / 读图说明段 / 结论句 三种样式的层级是否正确，结论句是否恰好在块末
  ② （pN）：格式合法、N 与幻灯片物理页序连续递增、无跳号
  ③ 图号：每段前缀解析成功、全文图号序列单调不减、覆盖 spec 声明的 FIG_COVERAGE
  ④ 加粗：块头 16pt 加粗（样式级）、Fig 前缀走字符样式、结论句整段加粗（均无 run 级覆盖）
  ⑤ 无占位符残留 / 无空段落
  ⑥ 文档属性（author / title）
  ⑦ 篇幅：逐块字数落区间
退出码：0 = 全绿；1 = 有 FAIL
"""
import os
import re
import sys
import importlib.util

from docx import Document

STYLE_HEAD = "汇报稿·块头"
STYLE_BODY = "汇报稿·正文"
STYLE_CONC = "汇报稿·结论句"
STYLE_FIG = "汇报稿·图号"
STYLE_NOTE = "汇报稿·注"

HEAD_RE = re.compile(r"^(.+)（p(\d+)）$")
# 支持 Fig. / Extended Data Fig. / ED Fig. / Supplementary Fig.，面板字母大小写均可
FIG_RE = re.compile(
    r"^(?:Extended Data Fig\.|ED Fig\.|Supplementary Fig\.|Fig\.)\s*(S?\d+)([A-Za-z](?:\s*[–-]\s*[A-Za-z])?)?\s*[:：]?",
    re.I,
)
INTRO_HEAD_RE = re.compile(r"^(?:Introduction|Background|引言|背景)", re.I)
PLACEHOLDERS = ["【", "TODO", "todo", "XXX", "xxx", "{{", "}}", "占位", "此处写"]
PVAL_RE = re.compile(r"(?:(?<![A-Za-z])[Pp]\s*[<>=]\s*0\.\d+|P\s*值)")

ok, fail, warn = [], [], []


def get_style(doc, name):
    try:
        return doc.styles[name]
    except KeyError:
        return None


def C(cond, msg_ok, msg_bad, hard=True):
    if cond:
        ok.append(msg_ok)
    else:
        (fail if hard else warn).append(msg_bad)
    return cond


def load_spec(path):
    spec = importlib.util.spec_from_file_location("script_spec", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def load_plan(path):
    import json
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    docx_path = sys.argv[1]
    spec = load_spec(sys.argv[sys.argv.index("--spec") + 1]) if "--spec" in sys.argv else None
    plan = load_plan(sys.argv[sys.argv.index("--plan") + 1]) if "--plan" in sys.argv else None
    min_c = int(sys.argv[sys.argv.index("--min-chars") + 1]) if "--min-chars" in sys.argv else 60
    max_c = int(sys.argv[sys.argv.index("--max-chars") + 1]) if "--max-chars" in sys.argv else 800

    doc = Document(docx_path)
    paras = doc.paragraphs

    # ---------- ⑤ 空段落 ----------
    empties = [i for i, p in enumerate(paras) if not p.text.strip()]
    C(not empties, "无空段落", f"存在 {len(empties)} 个空段落（应为 0：间距由样式控制）", hard=False)

    # ---------- 结构 ----------
    blocks, cur, notes = [], None, []
    for i, p in enumerate(paras):
        t, s = p.text.strip(), p.style.name
        if not t:
            continue
        if s == STYLE_HEAD:
            cur = {"i": i, "head": t, "body": [], "notes": [], "conc": [], "other": []}
            blocks.append(cur)
        elif s == STYLE_BODY:
            if cur is None:
                fail.append(f"段{i} 读图说明段出现在任何块头之前")
            else:
                cur["body"].append((i, t))
        elif s == STYLE_CONC:
            if cur is None:
                fail.append(f"段{i} 结论句出现在任何块头之前")
            else:
                cur["conc"].append((i, t))
        elif s == STYLE_NOTE:
            notes.append((i, t))
            if cur is not None and not t.startswith("【"):
                cur["notes"].append((i, t))
        else:
            if cur is not None:
                cur["other"].append((i, t))

    C(len(blocks) > 0, f"块数 {len(blocks)}", "没有任何块头段落")

    # ---------- ② （pN） ----------
    pnos = []
    for b in blocks:
        m = HEAD_RE.match(b["head"])
        if not m:
            fail.append(f"块头格式不合规（缺「（pN）」或缺主题）：{b['head'][:40]}")
            b["p"] = None
            continue
        pnos.append(int(m.group(2)))
        b["p"] = int(m.group(2))
    if pnos:
        C(all(pnos[i] + 1 == pnos[i + 1] for i in range(len(pnos) - 1)),
          f"（pN）连续递增 p{pnos[0]}–p{pnos[-1]}",
          f"（pN）不连续：{pnos}")

    # ---------- ① 每块结构 ----------
    for k, b in enumerate(blocks, 1):
        is_intro = bool(INTRO_HEAD_RE.match(b["head"]))
        b["is_intro"] = is_intro
        if not b["body"]:
            fail.append(f"块{k}（{b['head'][:24]}）没有读图说明段")
        if is_intro:
            if len(b["conc"]) > 1:
                fail.append(f"块{k}（{b['head'][:24]}）Introduction 块结论句 {len(b['conc'])} 条，应为 0–1 条")
        else:
            if not (1 <= len(b["conc"]) <= 2):
                fail.append(f"块{k}（{b['head'][:24]}）结论句 {len(b['conc'])} 条，应为 1–2 条")
        if b["conc"] and (b["body"] or b["notes"]):
            last_content = max([i for i, _ in b["body"]] + [i for i, _ in b["notes"]])
            if min(i for i, _ in b["conc"]) <= last_content:
                fail.append(f"块{k} 结论句未全部落在块末")
        if b["other"]:
            fail.append(f"块{k} 出现 {len(b['other'])} 个非本套样式的段落："
                        f"{[t[:20] for _, t in b['other']][:3]}")
    C(all(len(b["body"]) >= 1 and (len(b["conc"]) <= 1 if b.get("is_intro") else 1 <= len(b["conc"]) <= 2) for b in blocks),
      "每块均有说明段 + 块末 1–2 条结论句", "块结构有缺（见上）")

    # ---------- ③ 图号 ----------
    seq = []
    for k, b in enumerate(blocks, 1):
        if b.get("is_intro"):
            continue
        for i, t in b["body"]:
            m = FIG_RE.match(t)
            if not m:
                fail.append(f"段{i} 未以合法图号开头：{t[:40]}")
                continue
            letters = (m.group(2) or "").upper()
            num = m.group(1).upper()
            is_supp = num.startswith("S") or t.lower().startswith(("extended data", "ed fig", "supplementary"))
            a, amax = (letters[0], letters[-1]) if letters else ("", "")
            key = (1 if is_supp else 0, int(num.lstrip("S")),
                   ord(a) if a else 0, ord(amax) if amax else 0)
            seq.append((key, f"Fig. {num}{letters}", k))
    if seq:
        # 主图与补充图分开校验单调性：补充图（Fig. S… / ED Fig.）在正文里本就穿插出现
        main_seq = [x for x in seq if x[0][0] == 0]
        supp_seq = [x for x in seq if x[0][0] == 1]
        for tag, grp in (("主图", main_seq), ("补充/ED图", supp_seq)):
            bad = [f"块{a[2]}→块{b[2]}" for a, b in zip(grp, grp[1:]) if a[0] > b[0]]
            if grp:
                C(not bad, f"{tag}号序列单调不减（{grp[0][1]} → {grp[-1][1]}，共 {len(grp)} 条）",
                  f"{tag}号序列回退：{bad}")
    if spec is not None and getattr(spec, "FIG_COVERAGE", None):
        got = {re.match(r"^Fig\. (S?\d+)", s).group(1) for _, s, _ in seq}
        miss = [f for f in spec.FIG_COVERAGE if re.sub(r"^Fig\. ", "", f) not in got]
        C(not miss, f"图号覆盖完整（{len(spec.FIG_COVERAGE)} 项）", f"未覆盖声明的图号：{miss}")
    elif plan is not None:
        expected_blocks = sum(1 for sl in plan.get("slides", []) if sl.get("script"))
        C(len(blocks) == expected_blocks,
          f"块数与 deck_plan 同步（{len(blocks)} 块）",
          f"块数 {len(blocks)} != deck_plan script 块数 {expected_blocks}")

    # ---------- ④ 加粗与字号 ----------
    hs = get_style(doc, STYLE_HEAD)
    if hs is not None:
        C(hs.font.size is not None and abs(hs.font.size.pt - 16.0) < 0.01 and hs.font.bold is True,
          "块头样式 = 加粗 16pt",
          f"块头样式字号/加粗不符：size={hs.font.size}, bold={hs.font.bold}")
        C(hs.base_style is not None and "eading" in hs.base_style.name,
          f"块头基于真标题样式（{hs.base_style.name}，Word 导航窗格可用）",
          "块头不是基于标题样式 → 导航窗格不可用", hard=False)
    direct = [(i, p.text[:20]) for i, p in enumerate(paras)
              if p.style.name == STYLE_HEAD and any(
                  r.font.size is not None or r.font.bold is not None for r in p.runs)]
    C(not direct, "块头无 run 级字号/加粗覆盖", f"块头存在 run 级覆盖：{direct}")
    cs = get_style(doc, STYLE_CONC)
    C(cs is not None and cs.font.bold is True, "结论句样式 = 整段加粗",
      "结论句样式未加粗")
    fg = get_style(doc, STYLE_FIG)
    C(fg is not None and fg.font.bold is True, "图号字符样式 = 加粗", "图号字符样式未加粗")
    bad_fig = [(i, p.text[:24]) for i, p in enumerate(paras) if p.style.name == STYLE_BODY
               and FIG_RE.match(p.text.strip())
               and not (p.runs and p.runs[0].style is not None and p.runs[0].style.name == STYLE_FIG)]
    C(not bad_fig, "所有读图说明段的 Fig 前缀均走加粗字符样式", f"前缀未加粗：{bad_fig[:3]}")

    # ---------- ⑤ 占位符（只查正文三类段落；文末 AI 标注里的「【说明】」是合法的）----------
    hits = [(i, t) for i, p in enumerate(paras)
            if p.style.name in (STYLE_HEAD, STYLE_BODY, STYLE_CONC) and (t := p.text.strip())
            for kw in PLACEHOLDERS if kw in t]
    C(not hits, "无占位符残留", f"发现占位符残留在 {len(hits)} 段：{[h[1][:26] for h in hits[:3]]}")

    # 空括号检查 & 口播 P 值检查 & 附注字体检查
    empty_parens = [(i, p.text.strip()[:24]) for i, p in enumerate(paras)
                    if p.style.name in (STYLE_BODY, STYLE_CONC, STYLE_NOTE)
                    and ("（）" in p.text or "()" in p.text)]
    C(not empty_parens, "无空括号残留", f"存在空括号 {empty_parens[:3]}")

    pval_hits = [(i, m.group(0)) for i, p in enumerate(paras)
                 if p.style.name in (STYLE_BODY, STYLE_CONC)
                 for m in [PVAL_RE.search(p.text)] if m]
    C(not pval_hits, "无多余 P 值读数",
      f"发现 {len(pval_hits)} 处 P 值残留（口播默认不念 P 值）：{pval_hits[:4]}",
      hard=("--no-pvals" in sys.argv))

    ns = get_style(doc, STYLE_NOTE)
    if ns is not None:
        C(ns.font.name in (None, "等线"), "附注样式字体一致（等线）",
          f"附注样式字体={ns.font.name!r}，应为等线", hard=False)

    # ---------- ⑥ 文档属性 ----------
    cp = doc.core_properties
    C(bool(cp.author), f"文档属性 author = {cp.author}", "文档属性 author 为空")
    C(bool(cp.title), f"文档属性 title = {cp.title[:50]}", "文档属性 title 为空", hard=False)

    # ---------- ⑦ 篇幅 ----------
    for k, b in enumerate(blocks, 1):
        n = sum(len(t) for _, t in b["body"]) + sum(len(t) for _, t in b["conc"])
        if not (min_c <= n <= max_c):
            warn.append(f"块{k}（p{b.get('p')}）字数 {n} 超出 {min_c}–{max_c}")
    total = sum(len(p.text.strip()) for p in paras if p.style.name != STYLE_NOTE)
    print("=" * 74)
    print(f"汇报稿自检：{os.path.basename(docx_path)}")
    print("=" * 74)
    for x in ok:
        print("  ✔", x)
    for x in warn:
        print("  ▲", x)
    for x in fail:
        print("  ✘", x)
    print("-" * 74)
    print(f"块数 {len(blocks)}｜读图说明段 {sum(len(b['body']) for b in blocks)}｜"
          f"正文可见字符 {total}｜FAIL {len(fail)}｜WARN {len(warn)}")
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
