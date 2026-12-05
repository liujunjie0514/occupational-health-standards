#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""import_item_list.py - 从「项目清单.xls」重建检测项目库.

源表: D:/桌面/实验记录/公式/项目清单.xls 的「项目清单」工作表
（164 行 = 表头 + 163 条；其中 1 条项目名为空的不完整记录会被跳过）

产出两个文件（与 oel_lookup.py 共用同一数据目录）:
    <data>/items.json    机器查询用（scripts/item_lookup.py）
    <data>/项目清单.md    人读速查表（按实验室分节）

用法:
    python scripts/import_item_list.py
    python scripts/import_item_list.py --src "D:/桌面/实验记录/公式/项目清单.xls"
    python scripts/import_item_list.py --dry     # 只打印统计，不写文件
"""
import argparse
import json
import re
import sys
from datetime import date
from pathlib import Path

_HERE = Path(__file__).resolve().parent
_CANDIDATES = [
    _HERE.parent / "assets" / "data",
    _HERE.parent / "skill" / "assets" / "data",
]
DATA_DIR = next((p for p in _CANDIDATES if p.is_dir()), _CANDIDATES[0])
DEFAULT_SRC = Path("D:/桌面/实验记录/公式/项目清单.xls")
# 仓库内源表副本（优先）：skill/assets/data/src/项目清单.xls
REPO_SRC = DATA_DIR / "src" / "项目清单.xls"

# 标准编号: GBZ/T 300.6-2017 / GBZ/T192.2-2007 / GB/T 16758-2008 / DB12/T 798-2018 / DB12/T798-2018
NO_RE = re.compile(r"^([A-Za-z][A-Za-z0-9/\.]*\s*[\d\.]+\s*[—\-–－]\s*\d{4})\s*(.*)$")
SEC_RE = re.compile(r"^(\d{1,3}(?:\.\d+)?)\s+(.+)$")
DASH = str.maketrans({"—": "-", "–": "-", "－": "-"})


def norm_no(s):
    return re.sub(r"\s+", "", s.translate(DASH))


def num(v):
    """单元格值 -> 原样字符串（整数不显示 .0）；'—' 等原样保留。"""
    if v is None:
        return ""
    if isinstance(v, float):
        return str(int(v)) if v == int(v) else repr(v)
    s = str(v).strip()
    return s


def clean_pub(t):
    """书名号后没有标准编号时，剔掉出版社/编者信息，留下方法名。"""
    for sep in ("）", ")"):
        i = t.rfind(sep)
        if i >= 0 and t[i + 1:].strip():
            return t[i + 1:].strip()
    parts = re.split(r"\s{2,}|\u3000{2,}", t)
    return parts[-1].strip() if parts else t


def split_basis(book_part, tail):
    """把「《书名》编号  方法号 方法名」拆成 book / std_no / method_sec / method_name。"""
    no, sec, method = "", "", ""
    t = tail.strip()
    if t.upper().startswith("NIOSH-"):
        m = re.match(r"^(NIOSH-\d+)\s*(.*)$", t, re.I)
        no, t = m.group(1), m.group(2).strip()
    else:
        m = NO_RE.match(t)
        if m:
            no, t = m.group(1), m.group(2).strip()
    if no:
        ms = SEC_RE.match(t)
        if ms:
            sec, method = ms.group(1), ms.group(2).strip()
        else:
            method = t
    elif t:
        method = clean_pub(t)
    return book_part, norm_no(no) if no else "", sec, method


def load_rows(src):
    import xlrd  # 局部导入，--help 时不强依赖
    wb = xlrd.open_workbook(str(src))
    sh = wb.sheet_by_name("项目清单")
    items, skipped = [], []
    for r in range(1, sh.nrows):
        row = [num(sh.cell_value(r, c)) for c in range(12)]
        lab, basis, name, no = row[0], row[1], row[2], row[3]
        if not name:
            skipped.append({"row": r + 1, "lab": lab, "basis": basis})
            continue
        book, tail = "", basis
        if "》" in basis:
            i = basis.rfind("》")
            book, tail = basis[1:i], basis[i + 1:]
        elif basis.startswith("《"):
            book = basis[1:]
            tail = ""
        b, n2, sec, method = split_basis(book, tail)
        # D 列优先；若 D 列除编号外还挂着「附录A：…」之类说明，编号取前缀，说明并入方法
        no_final, no_extra = no.strip(), ""
        m = NO_RE.match(no.strip())
        if m:
            no_final, no_extra = norm_no(m.group(1)), m.group(2).strip()
        if no_extra and no_extra not in method:
            method = method or no_extra
        if not no_final:
            no_final = n2
        items.append({
            "lab": lab,
            "name": name,
            "std_no": no_final,
            "std_no_src": no,
            "book": b.strip(),
            "method_sec": sec,
            "method_name": method,
            "collector": row[4],
            "storage": row[5],
            "flow": row[6],
            "twa": row[7],
            "stel": row[8],
            "mac": row[9],
            "max_ratio": row[10],
            "note": row[11],
            "std_full": basis,
        })
    return items, skipped, sh.nrows - 1


def basis_text(it):
    if not it["method_name"]:
        return it["std_no"]
    sec = f"{it['method_sec']} " if it["method_sec"] else ""
    return f"{it['std_no']} {sec}{it['method_name']}"


def limit_text(it):
    parts = []
    for k, label in (("mac", "MAC"), ("twa", "PC-TWA"), ("stel", "PC-STEL")):
        v = it[k]
        if v and v not in ("—", "-", "–"):
            parts.append(f"{label} {v}")
    return " / ".join(parts) if parts else "—"


def write_md(items, meta, out):
    order = [l for l in meta["labs"]]
    lines = [
        "# 检测项目清单（项目清单.xls 全量）",
        "",
        f"> 源表：`项目清单.xls` /「项目清单」工作表，{meta['count']} 条，导入日期 {meta['updated']}。",
        "> 本表由 `scripts/import_item_list.py` 自动生成，**不要手改**——源表更新后重跑脚本即可。",
        "",
        "限值单位：mg/m³（粉尘、化学）；`—` 表示该物质无此限值或不适用。",
        "",
        "| 实验室 | 条数 |",
        "|---|---|",
    ]
    for lab in order:
        n = sum(1 for x in items if x["lab"] == lab)
        lines.append(f"| {lab or '（空）'} | {n} |")
    lines.append("")
    for lab in order:
        group = [x for x in items if x["lab"] == lab]
        if not group:
            continue
        lines += [
            f"## {lab or '（实验室未填）'}（{len(group)} 项）",
            "",
            "| 检测项目 | 依据（编号+方法） | 采样流量 L/min | 空气收集器 | 保存期限 | 限值 | 备注 |",
            "|---|---|---|---|---|---|---|",
        ]
        for it in group:
            note = it["note"] or ""
            lines.append(
                "| {name} | {basis} | {flow} | {col} | {sto} | {lim} | {note} |".format(
                    name=it["name"], basis=basis_text(it), flow=it["flow"] or "—",
                    col=it["collector"] or "—", sto=it["storage"] or "—",
                    lim=limit_text(it), note=note,
                )
            )
        lines.append("")
    if meta["skipped"]:
        lines += ["## 源表不完整记录（已跳过）", ""]
        for s in meta["skipped"]:
            lines.append(f"- 第 {s['row']} 行：实验室={s['lab'] or '空'}，项目名称为空，依据={s['basis'][:60]}")
        lines.append("")
    if meta["dup_names"]:
        lines += ["## 同名不同依据（查询时注意按编号或实验室区分）", ""]
        for name, cnt in meta["dup_names"]:
            lines.append(f"- {name}（{cnt} 条）")
        lines.append("")
    out.write_text("\n".join(lines), encoding="utf-8")


def parse_md(path):
    """从 项目清单.md 反向解析出 items。

    xls 不在手边时（换机器、源表丢失）用这条路重建 items.json：
    依据/收集器/流量/保存期限/限值/备注都能复原，仅缺源表原串与「最大倍数」。
    """
    lab, items = "", []
    for raw in Path(path).read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        m = re.match(r"^## (.+?)（\d+ 项）$", line)
        if m:
            lab = m.group(1).strip()
            lab = "" if lab.startswith("（实验室未填") else lab
            continue
        if not line.startswith("|") or line.startswith("|---") or "检测项目" in line:
            continue
        cells = [c.strip() for c in line.strip("|").split("|")]
        if len(cells) < 7:
            continue
        name, basis, flow, col, sto, lim, note = cells[:7]
        no, sec, method = "", "", ""
        mb = re.match(r"^(\S+)\s*(.*)$", basis)
        if mb:
            no, tail = mb.group(1), mb.group(2).strip()
            ms = SEC_RE.match(tail)
            if ms:
                sec, method = ms.group(1), ms.group(2)
            else:
                method = tail
        mac = twa = stel = ""
        for part in lim.split("/"):
            p = part.strip()
            for k, field in (("MAC", "mac"), ("PC-TWA", "twa"), ("PC-STEL", "stel")):
                if p.startswith(k):
                    v = p[len(k):].strip()
                    if field == "mac":
                        mac = v
                    elif field == "twa":
                        twa = v
                    else:
                        stel = v
        items.append({
            "lab": lab, "name": name, "std_no": no, "std_no_src": no, "book": "",
            "method_sec": sec, "method_name": "" if method in ("", "—") else method,
            "collector": "" if col == "—" else col,
            "storage": "" if sto == "—" else sto,
            "flow": "" if flow == "—" else flow,
            "twa": twa, "stel": stel, "mac": mac, "max_ratio": "",
            "note": note, "std_full": basis,
        })
    return items


def main():
    ap = argparse.ArgumentParser(description="rebuild item library from 项目清单.xls")
    ap.add_argument("--src", default=None, help="源 xls 路径（默认：仓库副本 > 桌面原表）")
    ap.add_argument("--from-md", action="store_true", help="从 项目清单.md 反向重建（xls 不在手边时）")
    ap.add_argument("--dry", action="store_true", help="只打印统计，不写文件")
    args = ap.parse_args()

    if args.from_md:
        src = DATA_DIR / "项目清单.md"
        if not src.exists():
            print(f"[ERROR] 源文件不存在: {src}", file=sys.stderr)
            sys.exit(1)
        items = parse_md(src)
        skipped, total = [], len(items)
    else:
        src = Path(args.src) if args.src else (REPO_SRC if REPO_SRC.exists() else DEFAULT_SRC)
        if not src.exists():
            print(f"[ERROR] 源文件不存在: {src}", file=sys.stderr)
            sys.exit(1)
        items, skipped, total = load_rows(src)
    labs = []
    for it in items:
        if it["lab"] not in labs:
            labs.append(it["lab"])

    seen = {}
    for it in items:
        seen[it["name"]] = seen.get(it["name"], 0) + 1
    dup = sorted([(k, v) for k, v in seen.items() if v > 1], key=lambda x: -x[1])

    meta = {
        "source": "项目清单.xls / 项目清单",
        "updated": date.today().isoformat(),
        "count": len(items),
        "labs": labs,
        "skipped": skipped,
        "dup_names": dup,
    }
    print(f"源表数据行 {total}，入库 {len(items)}，跳过 {len(skipped)}")
    for lab in labs:
        print(f"  {lab or '（空）':4} {sum(1 for x in items if x['lab'] == lab):3} 项")
    if dup:
        print("同名多依据：" + "; ".join(f"{k}×{v}" for k, v in dup))
    if args.dry:
        return

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    (DATA_DIR / "items.json").write_text(
        json.dumps({"meta": meta, "items": items}, ensure_ascii=False, indent=1),
        encoding="utf-8",
    )
    write_md(items, meta, DATA_DIR / "项目清单.md")
    print(f"写入 {DATA_DIR / 'items.json'}")
    print(f"写入 {DATA_DIR / '项目清单.md'}")


if __name__ == "__main__":
    main()
