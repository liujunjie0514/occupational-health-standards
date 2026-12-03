#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""oel_lookup.py - 职业卫生限值/方法查询工具.

用法:
    python oel_lookup.py 苯                 # 化学有害因素限值(默认)
    python oel_lookup.py 矽尘 --dust        # 粉尘限值(总尘/呼尘)
    python oel_lookup.py 噪声 --physical    # 物理因素限值+测量方法+记录表
    python oel_lookup.py 苯 --method        # 所内是否已开检(作业指导书)
    python oel_lookup.py 苯 --all           # 以上全部
    python oel_lookup.py --list-physical    # 列出全部物理因素条目
    python oel_lookup.py --list-regulations # 列出现行法规标准清单
"""
import argparse
import json
import sys
from pathlib import Path

_HERE = Path(__file__).resolve().parent
# 兼容两种布局：技能包 <skill>/scripts -> <skill>/assets/data
#              仓库   <repo>/scripts  -> <repo>/skill/assets/data
_CANDIDATES = [
    _HERE.parent / "assets" / "data",
    _HERE.parent / "skill" / "assets" / "data",
]
DATA_DIR = next((p for p in _CANDIDATES if p.is_dir()), _CANDIDATES[0])


def load(name):
    p = DATA_DIR / name
    if not p.exists():
        print(f"[ERROR] data file not found: {p}", file=sys.stderr)
        return None
    with open(p, encoding="utf-8") as f:
        return json.load(f)


def match_score(query, name):
    q = query.strip().lower()
    n = name.strip().lower()
    if q == n:
        return 3
    if q in n:
        return 2
    # 去掉常见括号/备注后再比
    core = n.split("(")[0].split("（")[0].strip()
    if q in core or core in q:
        return 1
    return 0


def find(items, query, key="name"):
    scored = []
    for it in items:
        s = match_score(query, it.get(key, ""))
        if s:
            scored.append((s, it))
    scored.sort(key=lambda x: -x[0])
    return [it for _, it in scored]


def fmt(v, unit=""):
    if v is None:
        return "-"
    return f"{v}{unit}"


def query_chemical(query, all_mode=False):
    d = load("chemical_oels.json")
    if not d:
        return
    hits = find(d["items"], query)
    if not hits:
        print(f"[chemical] no match for '{query}' in GBZ 2.1-2019 chemical list")
        return
    print(f"== GBZ 2.1-2019 chemical OEL (source: {d['source']}) ==")
    for it in hits[:8]:
        print(f"  {it['name']}  EN={it.get('en','')}  CAS={it.get('cas','')}")
        print(f"    MAC={fmt(it.get('mac'),' mg/m3')}  TWA={fmt(it.get('twa'),' mg/m3')}  STEL={fmt(it.get('stel'),' mg/m3')}")
        if it.get("effect"):
            print(f"    health effect: {it['effect']}")
        if it.get("remark") and it["remark"] not in ("-", "—", ""):
            print(f"    remark: {it['remark']}")


def query_dust(query):
    d = load("dust_oels.json")
    if not d:
        return
    hits = find(d["items"], query)
    if not hits:
        print(f"[dust] no match for '{query}'")
        return
    print(f"== dust OEL (source: {d['source']}) ==")
    for it in hits[:8]:
        print(f"  {it['name']}  EN={it.get('en','')}")
        print(f"    total dust={fmt(it.get('total'),' mg/m3')}  respirable dust={fmt(it.get('resp'),' mg/m3')}")
        if it.get("remark") and it["remark"] not in ("-", "—", ""):
            print(f"    remark: {it['remark']}")


def query_physical(query):
    d = load("physical_oels.json")
    if not d:
        return
    if query is None:
        print(f"== GBZ 2.2-2007 physical factors ({len(d['items'])} items) ==")
        for it in d["items"]:
            print(f"  {it['name']} [{it.get('unit','')}] {it.get('limit','')[:60]}")
        return
    hits = find(d["items"], query)
    if not hits:
        print(f"[physical] no match for '{query}'")
        return
    print(f"== physical factor OEL (source: {d['source']}) ==")
    for it in hits[:5]:
        print(f"  {it['name']} [{it.get('unit','')}]")
        print(f"    limit: {it.get('limit','')}")
        if it.get("method"):
            print(f"    method: {it['method']}")
        if it.get("records"):
            print(f"    record forms: {'; '.join(it['records'])}")
        if it.get("note"):
            print(f"    note: {it['note']}")


def query_method(query):
    d = load("methods.json")
    if not d:
        return
    hits = find(d["items"], query)
    if not hits:
        print(f"[method] '{query}' NOT in institute capability list ({d.get('count')} items) - do not issue data, note outsource/not-tested reason in plan")
        return
    print(f"== institute methods (source: {d['source']}) ==")
    for it in hits[:8]:
        print(f"  {it['name']}  cat={it.get('cat','')}  sub={it.get('sub','')}")
        print(f"    SOP: {it.get('path','')}")


def query_regulations(query=None):
    d = load("regulations.json")
    if not d:
        return
    items = d["items"]
    if query:
        items = find(items, query, key="name") or [x for x in items if query in x.get("name", "")]
    print(f"== regulations & standards (updated {d.get('updated')}) ==")
    for it in items:
        print(f"  [{it.get('cat','')}] {it.get('name','')}  {it.get('no','')}  {it.get('date','')}  local={it.get('local','-')}")


def main():
    ap = argparse.ArgumentParser(description="Occupational health OEL/method lookup")
    ap.add_argument("query", nargs="?", help="factor name (Chinese, fuzzy match)")
    ap.add_argument("--dust", action="store_true", help="query dust OEL (total/respirable)")
    ap.add_argument("--physical", action="store_true", help="query physical factor OEL; if query omitted, list all")
    ap.add_argument("--method", action="store_true", help="check institute capability (SOP index)")
    ap.add_argument("--all", action="store_true", help="query chemical+dust+physical+method together")
    ap.add_argument("--list-physical", action="store_true", help="list all physical factors")
    ap.add_argument("--list-regulations", action="store_true", help="list regulations & standards")
    args = ap.parse_args()

    if args.list_physical:
        query_physical(None)
        return
    if args.list_regulations:
        query_regulations()
        return
    if not args.query:
        ap.error("query is required unless --list-physical/--list-regulations")

    q = args.query
    if args.all:
        query_chemical(q)
        query_dust(q)
        query_physical(q)
        query_method(q)
        return
    if args.dust:
        query_dust(q)
    elif args.physical:
        query_physical(q)
    elif args.method:
        query_method(q)
    else:
        query_chemical(q)
        query_dust(q)
        query_physical(q)
        query_method(q)


if __name__ == "__main__":
    main()
