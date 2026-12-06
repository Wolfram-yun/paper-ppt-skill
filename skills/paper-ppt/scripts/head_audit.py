# -*- coding: utf-8 -*-
"""页眉验收：检查每一页的英文标题是「章名页」还是「结果页」，四条一起查。

用法：
    python head_audit.py <deck.pptx> [<another.pptx> ...]

查什么（对照源 PPT 的两套实测值）：
    章名页（Introduction / Discussion）：24pt, x=1.1048, y=0.4494, h=0.5049, 有右段横线
    结果页（论文原句长标题）            ：20pt, x=1.1255, y=0.3147, h=0.7742, 无横线
    另外算「结果页标题在固定宽框里折几行」，>2 行判 FAIL。

为什么需要它：源文件的页眉有两种页型，极易被"统一"成一种（本流程 v1.3 与 v1.4 首轮各错一次）。
注意：像素级配色/字号能自动查，**折行与溢出不能** —— 本脚本只把"标题折行"这一项自动化了，
其余仍要逐页目看（见 SKILL.md §8）。
"""
import os
import sys

from pptx import Presentation
from PIL import ImageFont

E = 914400.0
# 源实测（换成你自己源文件的实测值）
TITLE_CHAPTER = (1.1048, 0.4494, 0.5049, 24)
TITLE_RESULT = (1.1255, 0.3147, 0.7742, 20)
TITLE_RESULT_W = 11.5613
TOL = 1e-3
NS_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
CHAPTER_TITLES = ("Introduction", "Discussion", "Abstract")

_fc = {}


def font(pt):
    if pt not in _fc:
        for path in (r"C:\Windows\Fonts\msyhbd.ttc", r"C:\Windows\Fonts\msyh.ttc"):
            try:
                _fc[pt] = ImageFont.truetype(path, pt, index=0)
                break
            except OSError:
                continue
        else:
            raise SystemExit("找不到微软雅黑字体文件")
    return _fc[pt]


def wrap_lines(text, pt, usable_in):
    """按可容纳宽度（英寸）统计折行数 —— 粗略但足够用来抓 >2 行。"""
    w = usable_in * 72.0
    lines, cur = 0, ""
    for ch in text:
        if font(pt).getlength(cur + ch) > w:
            lines += 1
            cur = ch
        else:
            cur += ch
    return lines + 1


def audit(path):
    prs = Presentation(path)
    bad = 0
    print("=" * 78)
    print(os.path.basename(path))
    total_slides = len(prs.slides)
    for pi, s in enumerate(prs.slides, 1):
        if pi == 1 or pi == total_slides:
            continue
        title = None
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            t = sh.text_frame.text.strip()
            if t and sh.top is not None and sh.top / E < 0.95 and sh.left / E >= 0.95:
                title = (t, sh)
        rules = []
        for c in s.shapes._spTree:
            if c.tag != NS_P + "cxnSp":
                continue
            off = c.find(".//" + NS_A + "xfrm/" + NS_A + "off")
            ext = c.find(".//" + NS_A + "xfrm/" + NS_A + "ext")
            if off is not None and int(off.get("y")) / E < 1.5:      # 只算页眉带里的
                rules.append(round(int(ext.get("cx")) / E, 4))
        if title is None:
            print("  p%-3d [无标题]  页眉横线=%d" % (pi, len(rules)))
            continue
        t, sh = title
        sz = sorted({r.font.size.pt for p in sh.text_frame.paragraphs
                     for r in p.runs if r.font.size})
        chapter = t in CHAPTER_TITLES
        exp = TITLE_CHAPTER if chapter else TITLE_RESULT
        ok_geo = (abs(sh.left / E - exp[0]) < TOL and abs(sh.top / E - exp[1]) < TOL
                  and abs(sh.height / E - exp[2]) < TOL and sz == [float(exp[3])])
        ok_rule = len(rules) == 1 if chapter else len(rules) == 0
        nl = 1 if chapter else wrap_lines(t, exp[3], TITLE_RESULT_W - 0.20)
        ok = ok_geo and ok_rule and nl <= 2
        if not ok:
            bad += 1
        print("  p%-3d %-4s sz=%-6s x=%-8.4f y=%-7.4f h=%-7.4f 线=%d %s 行=%d  %s" % (
            pi, "章名" if chapter else "结果", sz, sh.left / E, sh.top / E, sh.height / E,
            len(rules), "OK  " if ok else "FAIL", nl, t[:36]))
    return bad


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    total = sum(audit(p) for p in sys.argv[1:])
    print("=" * 78)
    print("FAIL 数 =", total)
    sys.exit(1 if total else 0)
