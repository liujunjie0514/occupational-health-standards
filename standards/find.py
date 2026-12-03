# -*- coding: utf-8 -*-
"""
标准与法规检索：查仓库里有没有这份文件、没有的话在共享盘哪个位置。

用法：
    python standards/find.py 噪声
    python standards/find.py GBZ 188
    python standards/find.py 苯 --in-repo      # 只看已入仓库的
"""
import argparse
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SHARE = r"\\192.168.10.42\1法律法规标准等（可能更新不及时，以薄电脑上的为准）"


def load():
    p = HERE / "index.json"
    if not p.exists():
        print("缺少 index.json，请先运行 gen_index.py", file=sys.stderr)
        sys.exit(1)
    return json.loads(p.read_text(encoding="utf-8"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("kw", nargs="+", help="关键词，多个词按“与”匹配")
    ap.add_argument("--in-repo", action="store_true", help="只看已入仓库的")
    ap.add_argument("--limit", type=int, default=40)
    a = ap.parse_args()
    kws = [k.upper() for k in a.kw]

    rows = load()
    hit = []
    for r in rows:
        blob = (r["name"] + " " + (r["cat"] or "") + " " + r["origin"]).upper()
        if all(k in blob for k in kws):
            hit.append(r)
    if a.in_repo:
        hit = [r for r in hit if r["in_repo"]]

    if not hit:
        print("未找到。可减少关键词或换个简称试试（如 GBZ188 / 噪声 / 粉尘）。")
        return

    hit.sort(key=lambda r: (not r["in_repo"], r["name"]))
    print(f"命中 {len(hit)} 份，前 {min(len(hit), a.limit)} 条：\n")
    for r in hit[: a.limit]:
        size = f"{r['size']/1048576:.1f}MB" if r["size"] >= 1048576 else f"{r['size']//1024}KB"
        if r["in_repo"]:
            print(f"  [仓库] {size:>7}  {r['path']}")
        else:
            print(f"  [共享盘] {size:>7}  {r['name']}")
            print(f"            {SHARE}\\{r['origin'].replace('/', chr(92))}")
    if len(hit) > a.limit:
        print(f"\n…… 还有 {len(hit)-a.limit} 条，加大 --limit 或细化关键词。")


if __name__ == "__main__":
    main()
