#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
把"新踩到的坑"规范化写进 rules/02-反复踩坑清单.md，并（默认）自动提交推送。

用法：
  python scripts/pitfall.py --list
  python scripts/pitfall.py --cat 版式 --title "行高塌陷" \
      --wrong "只改 trHeight 不写 hRule" --right "同时写 hRule=atLeast"
  python scripts/pitfall.py ... --dry        # 只看会插到哪，不写
  python scripts/pitfall.py ... --no-push    # 写并提交，但不推送

为什么要有它：
  "每次踩到先修再推"靠人自觉会走样。固定成一条命令，格式、位置、提交、推送全部收敛，
  一次调用 = 一条教训入库。日期不进正文（保持清单风格统一），由 commit message 承载。
"""
from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
RULES = REPO / "rules" / "02-反复踩坑清单.md"

# 分组：短名 / 关键词 -> 文件里的二级标题前缀
GROUPS = [
    ("流程", "## 一、工作流程"),
    ("版式", "## 二、版式 / 格式"),
    ("结构", "## 三、结构 / 分页"),
    ("内容", "## 四、内容 / 措辞"),
    ("技术", "## 五、技术实现"),
]

# 便携版 git 兜底（本机 git 可能不在 PATH）
GIT_FALLBACK = Path(
    r"F:/LenovoSoftstore/Install/WorkBuddy/resources/vendor/PortableGit/cmd/git.exe"
)


def git_bin() -> str:
    from shutil import which

    g = which("git")
    if g:
        return g
    if GIT_FALLBACK.exists():
        return str(GIT_FALLBACK)
    sys.exit("找不到 git 可执行文件")


def run_git(*args: str) -> subprocess.CompletedProcess:
    """调 git，并显式禁用代理（本机存在注入的不可用代理，会返回 502）。"""
    env = dict(os.environ)
    for k in ("HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY",
              "http_proxy", "https_proxy", "all_proxy"):
        env.pop(k, None)
    env["GIT_TERMINAL_PROMPT"] = "0"
    cmd = [git_bin(), "-c", "http.proxy=", "-c", "https.proxy=",
           "-c", "http.version=HTTP/1.1", *args]
    return subprocess.run(cmd, cwd=REPO, capture_output=True, text=True,
                          encoding="utf-8", errors="replace", env=env)


def read_lines() -> list[str]:
    if not RULES.exists():
        sys.exit(f"清单不存在：{RULES}")
    return RULES.read_text(encoding="utf-8").splitlines()


def group_bounds(lines: list[str], header: str) -> tuple[int, int]:
    """返回分组正文的 [start, end) 行索引（start 为标题下一行）。"""
    for i, ln in enumerate(lines):
        if ln.strip().startswith(header):
            end = len(lines)
            for j in range(i + 1, len(lines)):
                if lines[j].startswith("## "):
                    end = j
                    break
            return i + 1, end
    sys.exit(f"找不到分组：{header}")


def pick_group(cat: str) -> tuple[str, str]:
    c = cat.strip()
    for short, header in GROUPS:
        if c == short or c in short or short in c or c in header:
            return short, header
    sys.exit("分组只支持：" + " / ".join(s for s, _ in GROUPS))


def summarize(lines: list[str]) -> None:
    print("=== 各分组条目数 ===")
    total = 0
    for short, header in GROUPS:
        s, e = group_bounds(lines, header)
        n = sum(1 for ln in lines[s:e] if ln.startswith("- "))
        total += n
        print(f"  {short:4s} {n:3d} 条")
    print(f"  合计 {total} 条")


def main() -> None:
    ap = argparse.ArgumentParser(description="规范化追加踩坑条目并推送")
    ap.add_argument("--cat", help="分组：流程/版式/结构/内容/技术")
    ap.add_argument("--title", help="一句话问题现象，如『行高塌陷』")
    ap.add_argument("--wrong", help="错误做法")
    ap.add_argument("--right", help="正确做法")
    ap.add_argument("--list", action="store_true", help="只统计各分组条数")
    ap.add_argument("--dry", action="store_true", help="不写文件，只显示插入位置")
    ap.add_argument("--no-push", action="store_true", help="写并提交，不推送")
    args = ap.parse_args()

    lines = read_lines()

    if args.list:
        summarize(lines)
        return

    if not all([args.cat, args.title, args.wrong, args.right]):
        ap.error("需要同时提供 --cat --title --wrong --right（或用 --list）")

    short, header = pick_group(args.cat)
    start, end = group_bounds(lines, header)

    # 去重：标题已存在就不重复记
    for ln in lines[start:end]:
        if ln.startswith("- ") and args.title.strip() in ln:
            sys.exit(f"该分组已有含『{args.title}』的条目，未重复添加")

    # 归一化：去掉尾部标点，统一句式
    t = args.title.strip().rstrip("。.：:")
    w = args.wrong.strip().rstrip("。.")
    r = args.right.strip().rstrip("。.")
    entry = f"- **{t}**。错误：{w}。正确：{r}。"

    # 插到分组内最后一条 "- " 之后；若分组为空，插在标题下一行
    insert_at = start
    for i in range(start, end):
        if lines[i].startswith("- "):
            insert_at = i + 1
    # 跳过条目之间可能的空行，保证紧贴最后一条
    while insert_at < end and lines[insert_at].strip() == "":
        insert_at += 1
    # 若尾部是空行，则回退到它们之前
    if insert_at == end:
        insert_at = end
        while insert_at - 1 >= start and lines[insert_at - 1].strip() == "":
            insert_at -= 1

    print(f"分组：{short}（{header}）")
    print(f"插入位置：第 {insert_at + 1} 行")
    print(f"新条目：{entry}")

    if args.dry:
        print("\n[dry] 未写入。")
        return

    lines.insert(insert_at, entry)
    RULES.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("已写入清单。")

    # 提交
    author = ["-c", "user.name=liujunjie0514",
              "-c", "user.email=liujunjie0514@users.noreply.github.com"]
    run_git(*author, "add", "rules/02-反复踩坑清单.md")
    msg = f"fix(pitfall): {t}\n\n错误：{w}\n正确：{r}\n分组：{short}"
    cp = run_git(*author, "commit", "-m", msg)
    print((cp.stdout or cp.stderr).strip().splitlines()[0] if (cp.stdout or cp.stderr) else "commit 无输出")

    if args.no_push:
        print("已提交，未推送（--no-push）。")
        return

    for attempt in range(1, 4):
        cp = run_git("push", "origin", "main")
        out = (cp.stdout + cp.stderr).strip()
        if cp.returncode == 0:
            print(f"已推送（第 {attempt} 次尝试）")
            return
        tail = out.splitlines()[-1] if out else ""
        print(f"推送失败（第 {attempt} 次）：{tail}")
    print("三次推送均失败：本地已提交，稍后手动 `git push` 即可。")
    sys.exit(2)


if __name__ == "__main__":
    main()
