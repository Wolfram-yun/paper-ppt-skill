# -*- coding: utf-8 -*-
"""裁切质控：一次性回答三个问题，避免"看着对其实错"。

  ① 空白留边   crop 内非白内容的实测包围盒，距四边各留了多少空白
  ② 内容被切   每条切边「现切线的墨量」vs「±TOL 内最好那根线的墨量」
               现切脏 + 最好也脏  -> 此处根本没有干净分割线（必须合并）
               现切脏 + 最好干净  -> 只是切错了线（挪一下就行）
  ③ 关联割裂   边界两侧同一位置是否连续有墨（竖线/箭头/图例被切断）

输入 JSON（自己按需生成，不要依赖上游工具的私有格式）：
{
  "figures": [
    {"fig": 1, "page": 3, "region": [36, 44, 563, 516],
     "panels": {"fig1-a": [36, 44, 563, 100.3], "fig1-b": [36, 100.3, 563, 188.8]}}
  ]
}

用法：
  python crop_qc.py boxes.json <paper.pdf> [--dpi 200] [--tol 11] [--pad 2]

判读阈值（可按刊物调）：
  空白 > 20%  -> 图里"空"了一大块，该裁
  现切线墨量 > 0.03 -> 切在实体上
  最好线墨量 > 0.02 -> 无干净分割线，只能合并
"""
import sys, os, json, argparse
import numpy as np
import pymupdf

RAMP = " .:-=+*#%@"


def inked(pix, thr=246):
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    return arr[:, :, :3].min(axis=2) < thr


def run(cfg, pdf, dpi=300, tol=11.0, pad=2.0):
    sc = dpi / 72.0
    doc = pymupdf.open(pdf)
    rows = []
    for f in cfg["figures"]:
        page = doc[f["page"] - 1]
        fx0, fy0, fx1, fy1 = f["region"]
        ox, oy = fx0 - 4, fy0 - 6
        pix = page.get_pixmap(dpi=dpi, clip=pymupdf.Rect(ox, oy, fx1 + 4, fy1 + 6))
        mask = inked(pix)
        H, W = mask.shape
        side = int(round(tol * sc))

        def P(v, o):
            return int(round((v - o) * sc))

        for name, nb in f["panels"].items():
            x0, y0, x1, y1 = P(nb[0], ox), P(nb[1], oy), P(nb[2], ox), P(nb[3], oy)
            x0, x1 = max(0, min(W - 1, x0)), max(0, min(W - 1, x1))
            y0, y1 = max(0, min(H - 1, y0)), max(0, min(H - 1, y1))
            sub = mask[y0:y1 + 1, x0:x1 + 1]
            if sub.size == 0:
                continue
            # ---- ① 空白留边
            rr = sub.mean(axis=1) > 0.004
            cc = sub.mean(axis=0) > 0.004
            if not rr.any():
                rows.append(dict(name=name, blank=1.0, edges=[], ideal=None, cross=0, run=0))
                continue
            iy0, iy1 = int(np.argmax(rr)), int(len(rr) - 1 - np.argmax(rr[::-1]))
            ix0, ix1 = int(np.argmax(cc)), int(len(cc) - 1 - np.argmax(cc[::-1]))
            bh, bw = sub.shape
            area = 1.0 - ((iy1 - iy0 + 1) * (ix1 - ix0 + 1)) / float(bh * bw)
            margins = (iy0 / sc, (bh - 1 - iy1) / sc, ix0 / sc, (bw - 1 - ix1) / sc)
            ideal = [round(nb[0] + ix0 / sc - pad, 1), round(nb[1] + iy0 / sc - pad, 1),
                     round(nb[0] + ix1 / sc + pad, 1), round(nb[1] + iy1 / sc + pad, 1)]

            # ---- ② 每条边的墨量（现切线 / 最好可达）
            edges = []
            lo, hi = max(0, y0 - side), min(H - 1, y1 + side)
            rf = mask[lo:hi + 1, x0:x1 + 1].mean(axis=1)
            lo2, hi2 = max(0, x0 - side), min(W - 1, x1 + side)
            cf = mask[y0:y1 + 1, lo2:hi2 + 1].mean(axis=0)
            for lbl, vec, idx in (("上", rf, y0 - lo), ("下", rf, y1 - lo),
                                  ("左", cf, x0 - lo2), ("右", cf, x1 - lo2)):
                if not (0 <= idx < len(vec)):
                    continue
                a, b = max(0, idx - side), min(len(vec) - 1, idx + side)
                best = float(vec[a:b + 1].min()) if b >= a else 1.0
                edges.append((lbl, float(vec[idx]), best))
            # ---- ③ 跨边界连绵：在上/下边界外侧是否还有墨
            cross = 0
            for yc, sign in ((y0, -1), (y1, 1)):
                a0, a1 = yc - 4, yc
                b0, b1 = yc + 1, yc + 5
                if a0 < 0 or b1 >= H:
                    continue
                u = mask[a0:a1, x0:x1 + 1].mean(axis=0) > 0.5
                d = mask[b0:b1, x0:x1 + 1].mean(axis=0) > 0.5
                both = u & d
                r = best_r = 0
                for v in both:
                    r = r + 1 if v else 0
                    best_r = max(best_r, r)
                cross = max(cross, int(both.sum()))
                if best_r >= 6:
                    pass
            rows.append(dict(name=name, blank=area, edges=edges, ideal=ideal,
                             cross=cross, margins=margins))

    print("=" * 96)
    print("① 空白留边（crop 内实测内容 bbox 距四边的空白，%d dpi）" % dpi)
    print("=" * 96)
    print("%-12s %9s %8s %8s %8s %8s" % ("panel", "空白占比", "上", "下", "左", "右"))
    bad_blank = 0
    for r in sorted(rows, key=lambda r: -r["blank"]):
        if "margins" not in r:
            continue
        if r["blank"] > 0.20:
            bad_blank += 1
        mt, mb, ml, mr = r["margins"]
        flag = "  ← 空白过大" if r["blank"] > 0.20 else ""
        print("%-12s %8.1f%% %8.1f %8.1f %8.1f %8.1f%s"
              % (r["name"], r["blank"] * 100, mt, mb, ml, mr, flag))
    print("→ %d 个面板空白 >20%%" % bad_blank)

    print()
    print("=" * 96)
    print("② 切边墨量：现切线 vs ±%.0fpt 内最好那根线" % tol)
    print("=" * 96)
    hard, wrong = [], []
    for r in rows:
        for lbl, cur, best in r.get("edges", []):
            if best > 0.02:
                hard.append((r["name"], lbl, cur, best))
                print("   %-12s %s边  现切 %.3f  最好 %.3f   ❌ 无干净分割线"
                      % (r["name"], lbl, cur, best))
            elif cur > 0.03:
                wrong.append((r["name"], lbl, cur, best))
                print("   %-12s %s边  现切 %.3f  最好 %.3f   ⚠️ 切错线，挪到 %.3f 即可"
                      % (r["name"], lbl, cur, best, best))
    print("→ 无干净分割线 %d 条（必须合并）；切错线 %d 条（挪一下即可）" % (len(hard), len(wrong)))
    if hard:
        print("   涉及面板：", sorted({h[0] for h in hard}))

    print()
    print("=" * 96)
    print("③ 跨边界连绵（该边外侧仍有墨 → 可能与邻面板连成一片）")
    print("=" * 96)
    for r in rows:
        if r.get("cross", 0) >= 20:
            print("   %-12s 跨边界墨列 %d" % (r["name"], r["cross"]))

    print()
    print("=" * 96)
    print("④ 建议框（实测内容 + %.1fpt 安全边距）—— 与现行框的差" % pad)
    print("=" * 96)
    for r in rows:
        if not r.get("ideal"):
            continue
        print("   %-12s -> %s" % (r["name"], r["ideal"]))


def run_manifest(manifest):
    from PIL import Image
    print("=" * 84)
    print("① Manifest 裁切质控（srcRect 与独立裁图，直接量像素白边与边缘墨量）")
    print("=" * 84)
    print("%-18s %-11s %8s %9s %9s %9s" % ("panel", "mode", "aspect", "空白占比", "最大边墨", "状态"))
    bad_n = 0
    for name, info in manifest.items():
        path = info["path"]
        crop = info.get("crop")
        with Image.open(path) as im:
            rgb = im.convert("RGB")
            W, H = rgb.size
            if crop:
                cl, ct, cr, cb = crop
                x0 = max(0, int(round(cl * W)))
                y0 = max(0, int(round(ct * H)))
                x1 = min(W, int(round((1.0 - cr) * W)))
                y1 = min(H, int(round((1.0 - cb) * H)))
                sub_im = rgb.crop((x0, y0, max(x0 + 2, x1), max(y0 + 2, y1)))
            else:
                sub_im = rgb
            arr = np.asarray(sub_im)
        mask = arr.min(axis=2) < 246
        rr = mask.mean(axis=1) > 0.004
        cc = mask.mean(axis=0) > 0.004
        if not rr.any():
            blank = 1.0
            edge_max = 0.0
        else:
            iy0, iy1 = int(np.argmax(rr)), int(len(rr) - 1 - np.argmax(rr[::-1]))
            ix0, ix1 = int(np.argmax(cc)), int(len(cc) - 1 - np.argmax(cc[::-1]))
            bh, bw = mask.shape
            blank = 1.0 - ((iy1 - iy0 + 1) * (ix1 - ix0 + 1)) / float(bh * bw)
            edge_max = float(max(
                mask[0, :].mean(), mask[-1, :].mean(),
                mask[:, 0].mean(), mask[:, -1].mean(),
            ))
        status = "OK"
        if blank > 0.25:
            status = "WARN(空白>25%)"
            bad_n += 1
        elif edge_max > 0.08:
            status = "CHECK(边有墨/照片正常)"
        print("%-18s %-11s %8.2f %8.1f%% %9.3f %s" % (
            name, info.get("mode", "?"), float(info.get("aspect", 0)),
            blank * 100, edge_max, status
        ))
    print("→ 共 %d 个面板，空白过大告警 %d 个" % (len(manifest), bad_n))


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Crop QC for boxes.json+PDF or assets/manifest.json.")
    ap.add_argument("boxes", nargs="?", help="boxes.json path (or omit when using --manifest)")
    ap.add_argument("pdf", nargs="?", help="paper.pdf path (required with boxes.json)")
    ap.add_argument("--manifest", default=None, help="Path to assets/manifest.json for hybrid QC.")
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--tol", type=float, default=11.0)
    ap.add_argument("--pad", type=float, default=2.0)
    a = ap.parse_args()
    if a.manifest:
        run_manifest(json.load(open(a.manifest, encoding="utf-8")))
    else:
        if not a.boxes or not a.pdf:
            ap.error("Need <boxes.json> <paper.pdf>, or --manifest <manifest.json>.")
        run(json.load(open(a.boxes, encoding="utf-8")), a.pdf, a.dpi, a.tol, a.pad)
