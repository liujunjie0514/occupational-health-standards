#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""item_lookup.py - 检测项目 / 依据 / 采样参数查询（项目清单库）.

数据源: skill/assets/data/items.json（由 scripts/import_item_list.py 从「项目清单.xls」生成）

用法:
    python scripts/item_lookup.py 苯                 # 按项目名模糊查
    python scripts/item_lookup.py 300.66             # 按标准编号查
    python scripts/item_lookup.py --lab 色谱          # 列出某实验室全部项目
    python scripts/item_lookup.py --list-labs        # 实验室分组与条数
    python scripts/item_lookup.py --limits           # 列出所有有 PC-TWA/STEL/MAC 的项目
    python scripts/item_lookup.py 苯 --full          # 附带源表完整依据串

查不到时给出明确处置口径：该因素不在所内已开检清单，方案/报告不得直接出数。
"""
import argparse
import json
import sys
from pathlib import Path

_HERE = Path(__file__).resolve().parent
_CANDIDATES = [
    _HERE.parent / "assets" / "data",
    _HERE.parent / "skill" / "assets" / "data",
]
DATA_DIR = next((p for p in _CANDIDATES if p.is_dir()), _CANDIDATES[0])


def load():
    p = DATA_DIR / "items.json"
    if p.exists():
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    # items.json 是本地缓存（不入库）；缺了就地从 项目清单.md 解析
    md = DATA_DIR / "项目清单.md"
    if md.exists():
        sys.path.insert(0, str(_HERE))
        from import_item_list import parse_md

        items = parse_md(md)
        labs = []
        for it in items:
            if it["lab"] not in labs:
                labs.append(it["lab"])
        return {"meta": {"source": "项目清单.md", "updated": "-", "count": len(items),
                         "labs": labs, "skipped": [], "dup_names": []}, "items": items}
    print(f"[ERROR] 既没有 {p}，也没有 {md}；先跑 scripts/import_item_list.py", file=sys.stderr)
    sys.exit(1)


def score(q, it):
    q = q.strip().lower()
    name = it["name"].lower()
    if q == name:
        return 5
    if q == it["std_no"].lower():
        return 4
    if name.startswith(q):
        return 3
    if q in name:
        return 2
    if q in it["std_no"].lower() or q in it["method_name"].lower():
        return 2
    return 0


def lim(it):
    out = []
    for k, lab in (("mac", "MAC"), ("twa", "PC-TWA"), ("stel", "PC-STEL")):
        v = it.get(k, "")
        if v and v not in ("—", "-", "–", "——"):
            out.append(f"{lab}={v}")
    return "  ".join(out) or "—"


def show(it, full=False):
    print(f"■ {it['name']}   [{it['lab']}]")
    basis = it["std_no"]
    if it["method_name"]:
        sec = f"{it['method_sec']} " if it["method_sec"] else ""
        basis += f"  {sec}{it['method_name']}"
    print(f"    依据: {basis}")
    print(f"    收集器: {it['collector'] or '—'}   流量: {it['flow'] or '—'} L/min   保存: {it['storage'] or '—'}")
    print(f"    限值: {lim(it)}")
    if it["max_ratio"] not in ("", "—", "-"):
        print(f"    最大倍数: {it['max_ratio']}")
    if it["note"]:
        print(f"    备注: {it['note']}")
    if full:
        print(f"    源表原串: {it['std_full']}")


def main():
    ap = argparse.ArgumentParser(description="检测项目 / 依据 / 采样参数查询")
    ap.add_argument("query", nargs="?", help="项目名或标准编号（模糊）")
    ap.add_argument("--lab", help="按实验室过滤/列出，如 色谱、光谱、化分、粉尘、仪器")
    ap.add_argument("--list-labs", action="store_true", help="列出实验室分组与条数")
    ap.add_argument("--limits", action="store_true", help="列出所有带限值的项目")
    ap.add_argument("--full", action="store_true", help="附带源表完整依据串")
    ap.add_argument("--max", type=int, default=10, help="最多显示条数（默认 10）")
    args = ap.parse_args()

    d = load()
    items, meta = d["items"], d["meta"]

    if args.list_labs:
        print(f"== 检测项目清单：{meta['count']} 条（导入 {meta['updated']}）==")
        for lab in meta["labs"]:
            n = sum(1 for x in items if x["lab"] == lab)
            print(f"  {lab or '（空）':4} {n:3} 项")
        return

    if args.limits:
        hits = [x for x in items if lim(x) != "—"]
        hits.sort(key=lambda x: (x["lab"], x["name"]))
        print(f"== 带限值的检测项目：{len(hits)} 条（mg/m³）==")
        for it in hits:
            print(f"  [{it['lab']}] {it['name']:22} {lim(it)}")
        return

    if args.lab:
        group = [x for x in items if args.lab in x["lab"]]
        if not group:
            print(f"[lab] 没有匹配 '{args.lab}' 的实验室；用 --list-labs 看分组")
            return
        print(f"== {args.lab}：{len(group)} 项 ==")
        if not args.query:
            for it in group:
                print(f"  {it['name']:24} {it['std_no']}")
            return
        items = group

    if not args.query:
        ap.error("需要一个查询词，或用 --lab/--list-labs/--limits")

    scored = [(score(args.query, it), it) for it in items]
    hits = [it for s, it in sorted(scored, key=lambda x: -x[0]) if s]
    if not hits:
        print(f"[未收录] 「{args.query}」不在所内检测项目清单（{meta['count']} 项）中。")
        print("  处置口径：不得在方案/报告中直接安排该项目或出数；")
        print("  如项目确实涉及，按『未开检/需外委』在方案与报告中注明，或先确认新增方法。")
        print("  可换关键词（因素名/标准号后缀）重试，或 python scripts/item_lookup.py --lab 色谱 看近似项。")
        return

    print(f"== 命中 {len(hits)} 条（清单共 {meta['count']} 条）==")
    for it in hits[: args.max]:
        show(it, args.full)
        print()
    if len(hits) > args.max:
        print(f"…… 还有 {len(hits) - args.max} 条，用 --max 调整")


if __name__ == "__main__":
    main()
