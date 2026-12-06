#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""paper-ppt 改完之后的机械自检。防止「文档改了、脚本废了」。

检查 7 项：
  1. SKILL.md 有合法 front-matter，且 name / description / version 齐全
  2. name 与目录名一致
  3. description 长度与触发词覆盖（太短会叫不出来）
  4. 正文里提到的 scripts/xxx.py、_meta/xxx.py 全部真实存在
  5. 所有 .py 能通过 py_compile
  6. CHANGELOG.md 存在，且首条版本号 == front-matter 的 version
  7. git 工作区状态（有未存档改动只提醒，不算失败）

用法： python _meta/selfcheck.py
退出码：全绿 0，有 FAIL 1
"""

import re
import subprocess
import os
import sys
import tempfile
import py_compile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL = ROOT / "SKILL.md"
CHANGELOG = ROOT / "CHANGELOG.md"

results = []


def check(name, ok, detail="", fatal=True):
    results.append((name, ok, detail, fatal))
    print(f"[{len(results)}] {name:<34}{'PASS' if ok else ('FAIL' if fatal else 'WARN')}"
          + (f"  {detail}" if detail else ""))


def parse_front_matter(text):
    m = re.match(r"^---\r?\n(.*?)\r?\n---\r?\n", text, re.S)
    if not m:
        return None, text
    body = m.group(1)
    fm = {}
    for line in body.splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        mm = re.match(r"^([A-Za-z_][\w-]*):\s*(.*)$", line)
        if mm:
            fm[mm.group(1)] = mm.group(2).strip().strip('"').strip("'")
    return fm, text[m.end():]


def main():
    if not SKILL.exists():
        print(f"找不到 {SKILL}")
        return 1
    text = SKILL.read_text(encoding="utf-8")
    fm, body = parse_front_matter(text)

    # 1 front-matter
    if fm is None:
        check("front-matter 存在且可解析", False, "缺少 --- ... --- 头")
        return 1
    missing = [k for k in ("name", "description", "version") if not fm.get(k)]
    check("front-matter 必备字段", not missing,
          "" if not missing else "缺 " + "、".join(missing))

    # 2 name == 目录名
    check("name 与目录名一致", fm.get("name") == ROOT.name,
          f"name={fm.get('name')} dir={ROOT.name}")

    # 3 description 覆盖度
    desc = fm.get("description", "")
    need = ["组会", "汇报", "ppt"]
    low = desc.lower()
    hit = [w for w in need if w in low]
    check("description 触发词覆盖", len(hit) >= 2,
          f"{len(desc)} 字，命中 {hit}")

    # 4 正文引用路径存在
    refs = sorted(set(re.findall(r"((?:scripts|_meta)/[\w.\-]+\.py|references/[\w.\-]+\.md)", body)))
    broken = [r for r in refs if not (ROOT / r).exists()]
    check("正文引用的脚本与手册都存在", not broken,
          f"共 {len(refs)} 个" + ("" if not broken else "，缺 " + "、".join(broken)))

    # 4b 轻量路由行数门禁 & 禁 <agent_config> 路径硬编码
    line_cnt = len(text.splitlines())
    check("SKILL.md 轻量路由行数 (<=200)", line_cnt <= 200, f"共 {line_cnt} 行")
    bad_wb = []
    for p in [SKILL] + sorted((ROOT / "references").glob("*.md")) + sorted((ROOT / "scripts").glob("*.py")):
        if "_PRIVATE_LOCAL_PATH_" in p.read_text(encoding="utf-8", errors="ignore"):
            bad_wb.append(p.relative_to(ROOT).as_posix())
    check("无私有本机硬编码路径", not bad_wb,
          "干净" if not bad_wb else "发现于 " + "、".join(bad_wb))

    # 5 全部脚本可编译
    bad = []
    for p in sorted(ROOT.rglob("*.py")):
        if ".git" in p.parts:
            continue
        try:
            with tempfile.TemporaryDirectory() as td:
                py_compile.compile(str(p), cfile=str(Path(td) / "x.pyc"), doraise=True)
        except Exception as e:
            bad.append(f"{p.relative_to(ROOT).as_posix()}: {e.__class__.__name__}")
    n_py = len([p for p in ROOT.rglob("*.py") if ".git" not in p.parts])
    check("脚本 py_compile", not bad, f"{n_py} 个" + ("" if not bad else "，坏 " + "、".join(bad)))

    # 6 CHANGELOG 首条版本
    if not CHANGELOG.exists():
        check("CHANGELOG 存在且版本对齐", False, "缺 CHANGELOG.md")
    else:
        cl = CHANGELOG.read_text(encoding="utf-8")
        m = re.search(r"^##+\s*v?([0-9][\w.\-]*)", cl, re.M)
        cl_v = m.group(1) if m else None
        check("CHANGELOG 存在且版本对齐", cl_v == fm.get("version"),
              f"CHANGELOG 首条={cl_v} / front-matter={fm.get('version')}")

    # 7 git 状态（非致命）
    r = subprocess.run(["git", "-C", str(ROOT), "status", "--porcelain"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    dirty = r.stdout.strip()
    check("git 工作区干净", not dirty,
          "干净" if not dirty else f"{len(dirty.splitlines())} 个文件未存档", fatal=False)

    n_fail = sum(1 for _, ok, _, fatal in results if not ok and fatal)
    n_warn = sum(1 for _, ok, _, fatal in results if not ok and not fatal)
    print(f"\n结论：{len(results) - n_fail - n_warn} 项通过 / {n_fail} 项失败 / {n_warn} 项提醒")
    return 1 if n_fail else 0


if __name__ == "__main__":
    sys.exit(main())
