#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""paper-ppt 技能自身的版本管理：存档 / 列出 / 回滚 / 看差异。

设计原则
--------
1. 回滚 = 生成一个**新 commit**，其内容等于目标版本。不用 reset --hard，
   所以历史永不丢，「回滚」这个动作本身也可以再回滚回去。
2. 版本号只认 SKILL.md front-matter 里的 `version:`，tag 自动跟随（v2.0 / v2.1）。
3. 存档前若工作区不干净，先自动留档，避免改动无处可查。

用法（工作目录随意，脚本自己定位技能根）
----
  python _meta/ver.py list                 列出所有版本
  python _meta/ver.py status               当前版本 + 有没有未存档改动
  python _meta/ver.py save "改了什么"       存档（自动打 tag）
  python _meta/ver.py rollback 2.0         回到 v2.0
  python _meta/ver.py rollback prev        回上一个版本
  python _meta/ver.py diff 2.0             与 v2.0 比，看改了哪些文件
  python _meta/ver.py diff 2.0 --patch     看逐行差异
"""

import argparse
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL = ROOT / "SKILL.md"


# ---------- git 底座 ----------

def git(*args, check=True):
    r = subprocess.run(["git", "-C", str(ROOT), *args],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if check and r.returncode != 0:
        sys.exit(f"[git {' '.join(args)}] 失败：\n{r.stdout}{r.stderr}")
    return r.stdout.strip()


def is_dirty():
    return bool(git("status", "--porcelain"))


def head_sha():
    return git("rev-parse", "--short", "HEAD")


# ---------- 版本号 ----------

def read_version():
    """从 SKILL.md 的 YAML front-matter 读 version:"""
    text = SKILL.read_text(encoding="utf-8")
    m = re.match(r"^---\n(.*?)\n---", text, re.S)
    if not m:
        sys.exit("SKILL.md 没有 front-matter（--- ... ---）")
    v = re.search(r"^version:\s*([0-9][0-9A-Za-z.\-]*)", m.group(1), re.M)
    return v.group(1) if v else None


def tags_desc():
    out = git("tag", "-l", "v*", "--sort=-v:refname")
    return [t for t in out.splitlines() if t.strip()]


def tag_exists(name):
    return git("tag", "-l", name) != ""


def resolve_ref(ref):
    """把 2.0 / v2.0 / prev / 上一版 解析成真正的 git ref"""
    if ref in ("prev", "上一版", "上一个版本", "^"):
        ts = tags_desc()
        cur = read_version()
        cur_tag = f"v{cur}" if cur else None
        if not ts:
            sys.exit("还没打过任何版本标签，没有上一版可回。")
        if cur_tag in ts:
            i = ts.index(cur_tag)
            if i + 1 < len(ts):
                return ts[i + 1]
            sys.exit(f"{cur_tag} 已是最早的版本（{ts[-1]}），没有更早的了。")
        return ts[0]
    if ref in ("baseline", "import", "原点"):
        return "import-baseline"
    for cand in (ref, f"v{ref}"):
        if tag_exists(cand):
            return cand
    if git("rev-parse", "--verify", f"{ref}^{{commit}}", check=False):
        return ref
    sys.exit(f"找不到版本：{ref}\n已有的标签：" + "、".join(tags_desc()))


# ---------- 四条命令 ----------

def cmd_list(_):
    ts = tags_desc()
    if not ts:
        print("（还没有打版本标签）")
    else:
        print(f"{'版本':<10}{'日期':<12}{'说明'}")
        print("-" * 70)
        for t in ts:
            date = git("log", "-1", "--format=%ad", "--date=short", t)
            msg = git("tag", "-l", "--format=%(contents:subject)", t).strip() or "-"
            print(f"{t:<10}{date:<12}{msg}")
    print(f"\nimport-baseline : {git('log', '-1', '--format=%ad %h', 'import-baseline', check=False) or '(无)'}")
    print(f"当前 HEAD       : {head_sha()}")
    print(f"当前版本号      : {read_version() or '(未写 version)'}")


def cmd_status(_):
    print(f"技能目录 : {ROOT}")
    print(f"版本号   : {read_version() or '(未写 version)'}")
    print(f"HEAD     : {head_sha()}")
    d = git("status", "--porcelain")
    print("工作区   : " + ("干净" if not d else "有未存档改动：\n" + d))


def cmd_save(a):
    msg = a.message
    dirty = is_dirty()
    if dirty:
        git("add", "-A")
        git("commit", "-m", msg)
        print(f"已存档 commit {head_sha()}：{msg}")
    else:
        print("工作区干净，没有新改动需要存档。")

    v = read_version()
    if v:
        t = f"v{v}"
        if not tag_exists(t):
            git("tag", "-a", t, "-m", msg)
            print(f"已打标签 {t}")
        else:
            print(f"标签 {t} 已存在，未覆盖（要升版本先改 SKILL.md 的 version:）")
    else:
        print("警告：SKILL.md 没写 version:，只存档不打标签。")


def cmd_diff(a):
    ref = resolve_ref(a.ref) if a.ref else "HEAD"
    print(f"=== 与 {ref} 相比，文件级变化 ===")
    stat = git("diff", ref, "--stat")
    print(stat or "（无差异）")
    if a.patch:
        print(f"\n=== 与 {ref} 的逐行差异 ===")
        print(git("diff", ref) or "（无差异）")


def cmd_rollback(a):
    target = resolve_ref(a.ref)
    before = head_sha()

    if is_dirty():
        git("add", "-A")
        git("commit", "-m", f"wip: 回滚到 {target} 之前自动存档（原 HEAD {before}）")
        print(f"回滚前已自动存档当前改动（{head_sha()}）")

    # 让 index 变成目标版本的树，再展开到工作区
    git("read-tree", target)
    git("checkout-index", "-a", "-f")

    # 删掉目标版本里没有、但工作区里存在的文件（跳过 .git）
    # 版本装置本身不参与回滚：否则回到 baseline 会把 ver.py 自己删掉，再也回不来
    PROTECT_FILES = {".gitignore", "CHANGELOG.md"}
    PROTECT_DIRS = {"_meta"}
    indexed = set(git("ls-files").splitlines())
    removed = []
    for p in sorted(ROOT.rglob("*")):
        if p.is_dir() or ".git" in p.parts:
            continue
        rel = p.relative_to(ROOT).as_posix()
        if rel in PROTECT_FILES or rel.split("/")[0] in PROTECT_DIRS:
            continue
        if rel not in indexed:
            p.unlink()
            removed.append(rel)

    git("add", "-A")
    if not git("status", "--porcelain").strip():
        print(f"当前内容已经等于 {target}，无需回滚（未生成新提交）。")
        return
    git("commit", "-m", f"rollback: 整目录回到 {target}（原 HEAD {before}）")
    after = head_sha()

    print(f"已回到 {target} 的内容，生成新 commit {after}")
    print("版本装置（CHANGELOG.md / _meta/ / .gitignore）不参与回滚，已保留。")
    if removed:
        print("同时删除了该版本不存在的文件：" + "、".join(removed))
    print(f"\n反悔就执行：python _meta/ver.py rollback {before}")


# ---------- 入口 ----------

def main():
    ap = argparse.ArgumentParser(description="paper-ppt 版本管理")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list", help="列出所有版本").set_defaults(fn=cmd_list)
    sub.add_parser("status", help="当前版本与改动状态").set_defaults(fn=cmd_status)

    p = sub.add_parser("save", help="存档并打标签")
    p.add_argument("message", help="这次改了什么，一句话")
    p.set_defaults(fn=cmd_save)

    p = sub.add_parser("diff", help="与某个版本比较")
    p.add_argument("ref", nargs="?", help="版本，如 2.0；留空则与上次提交比")
    p.add_argument("--patch", action="store_true", help="显示逐行差异")
    p.set_defaults(fn=cmd_diff)

    p = sub.add_parser("rollback", help="整目录回到某个版本")
    p.add_argument("ref", help="版本（2.0 / v2.0 / prev / baseline）")
    p.set_defaults(fn=cmd_rollback)

    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
