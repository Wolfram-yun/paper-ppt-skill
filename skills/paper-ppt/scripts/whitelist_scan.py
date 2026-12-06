# -*- coding: utf-8 -*-
"""白名单扫描：验证「装饰图形一律取自源 PPT」——白名单外自绘形状必须 = 0。

用法：
    python whitelist_scan.py <target.pptx> [--source <src.pptx>] [--md <报告.md>]

target = 你的骨架或 deck；source = 作为基座的源 PPT（给了才能自动取白名单）。
不给 --source 时用 --assets 手工列源资产名（逗号分隔）。

判定规则（一条一条过）：
    连接符 cxnSp                     → 允许（页眉横线 / 源同款构造）
    grpSp 组合                        → 违规（必须拆开搬运，否则 z-order 与几何不可控）
    图片 pic                          → 名字必须在源资产白名单里
    ph type="pic"  占位符             → 允许（图片槽）
    ph type="sldNum" 占位符           → 允许（页码，几何由版式继承）
    ph 其它（date/footer 等）          → 允许（版式继承）
    sp，名字在源资产白名单里            → 允许（原样搬运）
    sp，无填充 + rect/无几何            → 允许（文本框）
    sp，无填充 + 辅色 1pt 描边         → 允许（论文图蓝框，功能标注）
    其余                               → ❌ 违规（自绘图形）

为什么需要它：用户说"图形从源 PPT 直接取得、不要自行添加"时，肉眼是查不出违规的 ——
自绘的椭圆+圆角矩形"看起来"和源图标一样，只有逐个对象比对名字与填充才能发现。
"""
import os
import sys
import zipfile

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
E = 914400.0
FRAME_HEX = "5B9BD5"           # 论文图蓝框的辅色


def _slides(zf):
    """按演示文稿的**真实页序**返回 slide part（不能用文件名排序！）。

    删过页的 pptx 里，part 名会留空洞（如 slide1..slide10 + slide20），
    而文件名顺序 ≠ 放映顺序 —— 必须走 presentation.xml 的 sldIdLst。
    """
    pres = etree.fromstring(zf.read("ppt/presentation.xml"))
    rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    out = []
    for sid in pres.find("{%s}sldIdLst" % P):
        tgt = rmap[sid.get("{%s}id" % R)]
        out.append("ppt/" + tgt.lstrip("/").replace("../", ""))
    return out


def _shape_names(el):
    """形状名 —— 必须在**后代**里找，cNvPr 是 nvSpPr / nvPicPr 的子节点，不是 sp 的直接子节点。"""
    nv = el.find(".//{%s}cNvPr" % P)
    return nv.get("name") if nv is not None else "?"


def _spTree(zf, part):
    root = etree.fromstring(zf.read(part))
    return root.find("{%s}cSld" % P).find("{%s}spTree" % P)


def harvest_assets(src_pptx):
    """源 PPT 上出现过的所有形状名 = 白名单。"""
    zf = zipfile.ZipFile(src_pptx)
    names = set()
    for part in _slides(zf):
        for el in _spTree(zf, part).iter():
            if etree.QName(el).localname in ("sp", "pic", "cxnSp", "graphicFrame"):
                names.add(_shape_names(el))
    names.discard("?")
    return names


def classify(el, assets, allow_pics=False):
    ln = etree.QName(el).localname
    if ln not in ("sp", "pic", "cxnSp", "grpSp", "graphicFrame"):
        return None
    name = _shape_names(el)
    if ln == "cxnSp":
        return "连接符（源同款构造）", name
    if ln == "grpSp":
        if allow_pics:
            # Allow user-grouped callouts (e.g. picture + textbox + callout line) when all children are valid
            child_cats = []
            for ch in list(el):
                res = classify(ch, assets, allow_pics=True)
                if res is not None:
                    child_cats.append(res)
            if child_cats and all(not c.startswith("❌") for c, _ in child_cats):
                return "图注组合（允许）", name
        return "❌ 未拆分组合", name
    ph = el.find(".//{%s}nvPr/{%s}ph" % (P, P))
    if ln == "pic":
        if name in assets:
            return "源图片资产", name
        if allow_pics:
            # deck 里新插入的论文插图（python-pptx 命名为 Picture N，且每张页从 Picture 3 重数）
            return "论文内容图", name
        return "❌ 未知图片", name
    if ph is not None:
        t = ph.get("type")
        if t == "pic":
            return "图片占位符", name
        if t == "sldNum":
            return "页码占位符", name
        return "版式占位符（%s）" % t, name
    if name in assets:
        return "源资产", name
    spPr = el.find("{%s}spPr" % P)
    geom = fill = None
    lnc = lnw = None
    if spPr is not None:
        g = spPr.find("{%s}prstGeom" % A)
        geom = g.get("prst") if g is not None else None
        if spPr.find("{%s}custGeom" % A) is not None:
            geom = "custGeom"
        if spPr.find("{%s}noFill" % A) is not None:
            fill = "none"
        else:
            sf = spPr.find("{%s}solidFill" % A)
            if sf is not None:
                c, s = sf.find("{%s}srgbClr" % A), sf.find("{%s}schemeClr" % A)
                fill = c.get("val") if c is not None else (
                    "scheme:" + s.get("val") if s is not None else "?")
        l = spPr.find("{%s}ln" % A)
        if l is not None:
            if l.get("w"):
                lnw = round(int(l.get("w")) / 12700.0, 2)
            lsf = l.find("{%s}solidFill" % A)
            if lsf is not None:
                c = lsf.find("{%s}srgbClr" % A)
                lnc = c.get("val") if c is not None else None
    if fill in (None, "none") and geom in (None, "rect"):
        if lnc and lnc.upper() == FRAME_HEX:
            return "论文图蓝框（功能标注）", name
        return "文本框", name
    return "❌ 自绘图形", name


def scan(target, assets, md_path=None, allow_pics=False):
    zf = zipfile.ZipFile(target)
    counts, bad = {}, []
    for pg, part in enumerate(_slides(zf), 1):
        for el in list(_spTree(zf, part)):
            r = classify(el, assets, allow_pics)
            if r is None:
                continue
            cat, name = r
            counts[cat] = counts.get(cat, 0) + 1
            if cat.startswith("❌"):
                bad.append((pg, cat, name))
    print("白名单外自绘形状：", len(bad))
    for pg, cat, name in bad:
        print("   p%d %s %s" % (pg, cat, name))
    print("计数：", counts)
    if md_path:
        lines = ["# 白名单扫描报告", "",
                 "- 目标文件：`%s`" % os.path.basename(target),
                 "- **白名单外自绘形状：%d**（必须为 0）" % len(bad), "",
                 "| 类别 | 数量 |", "|---|---|"]
        for k in sorted(counts):
            lines.append("| %s | %d |" % (k, counts[k]))
        if bad:
            lines += ["", "## 违规明细", "", "| 页 | 类别 | 对象名 |", "|---|---|---|"]
            lines += ["| %d | %s | %s |" % b for b in bad]
        with open(md_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        print("saved", md_path)
    return len(bad)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    tgt = sys.argv[1]
    src, manual, md = None, None, None
    allow_pics = False
    argv = sys.argv[2:]
    for i, v in enumerate(argv):
        if v == "--source" and i + 1 < len(argv):
            src = argv[i + 1]
        elif v == "--assets" and i + 1 < len(argv):
            manual = argv[i + 1]
        elif v == "--md" and i + 1 < len(argv):
            md = argv[i + 1]
        elif v == "--allow-pics":
            allow_pics = True
    if src:
        assets = harvest_assets(src)
        print("源资产白名单：%d 个" % len(assets))
    elif manual:
        assets = set(x.strip() for x in manual.split(",") if x.strip())
    else:
        raise SystemExit("需要 --source <src.pptx> 或 --assets a,b,c")
    if allow_pics:
        print("（--allow-pics 已开：非白名单图片按「论文内容图」放行 —— 查 deck 时用）")
    else:
        print("（--allow-pics 未开：图片名字不在源白名单里即违规 —— 查骨架时必须这样）")
    n = scan(tgt, assets, md, allow_pics)
    raise SystemExit(0 if n == 0 else 1)
