#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx_table_utils.py - docx table utilities for occupational health records.

python-docx + lxml schema-aware helpers for the institute record forms:
borders, uniform row heights, portrait A4, row cloning, template-safe filling.

Typical use:
    from docx import Document
    from docx_table_utils import (set_table_borders, set_row_height,
        set_portrait, clone_row, fill_row, read_table_structure)
"""
import copy
from docx.shared import Pt, Twips
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


# ---------------------------------------------------------------- borders

def set_table_borders(table, sz=4, color="000000"):
    """Apply full single-line borders to every cell of a table."""
    tblPr = table._tbl.tblPr
    # remove existing borders element if any
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(_el("w:" + edge, val="single", sz=sz, space=0, color=color))
    tblPr.append(borders)
    # cell-level borders for safety (Word sometimes ignores tblBorders on merged cells)
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            for old in tcPr.findall(qn("w:tcBorders")):
                tcPr.remove(old)
            tc_borders = OxmlElement("w:tcBorders")
            for edge in ("top", "left", "bottom", "right"):
                tc_borders.append(_el("w:" + edge, val="single", sz=sz, space=0, color=color))
            tcPr.append(tc_borders)


def set_doc_borders(doc, sz=4, color="000000"):
    """Apply borders to every table in the document."""
    for t in doc.tables:
        set_table_borders(t, sz=sz, color=color)


# ---------------------------------------------------------------- row height

def set_row_height(row, twips=340, rule="atLeast"):
    """Set row height in twips (340 ~ 0.6cm). rule: atLeast|exact|auto.

    Use the SAME twips for data rows and blank rows to keep uniform look.
    """
    trPr = row._tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    trPr.append(_el("w:trHeight", val=twips, hRule=rule))


def unify_row_heights(table, twips=340, rule="atLeast"):
    """Apply one height to all rows of a table (uniform data/blank rows)."""
    for row in table.rows:
        set_row_height(row, twips, rule)


# ---------------------------------------------------------------- page setup

def set_portrait(section, top_cm=2.0, bottom_cm=2.0, left_cm=2.2, right_cm=2.2):
    """Force portrait A4 with standard margins."""
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Twips(11906)   # 21.0 cm
    section.page_height = Twips(16838)  # 29.7 cm
    section.top_margin = Pt(top_cm * 28.35)
    section.bottom_margin = Pt(bottom_cm * 28.35)
    section.left_margin = Pt(left_cm * 28.35)
    section.right_margin = Pt(right_cm * 28.35)


def set_doc_portrait(doc, **kw):
    for s in doc.sections:
        set_portrait(s, **kw)


# ---------------------------------------------------------------- rows

def clone_row(table, src_idx=-1):
    """Deep-copy a row (usually a blank template row) and append to table.

    Returns the new (appended) row object. Cell texts are cleared.
    """
    src = table.rows[src_idx]
    new_tr = copy.deepcopy(src._tr)
    table._tbl.append(new_tr)
    from docx.table import _Row
    new_row = _Row(new_tr, table)
    for cell in new_row.cells:
        for p in cell.paragraphs:
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
    return new_row


def fill_row(row, values, keep_merged=True):
    """Fill a row with a list of values (strings). Merged cells are skipped
    automatically: a horizontally merged cell maps to one grid column.

    If len(values) < len(row.cells) remaining cells are left untouched;
    if longer, extra values are ignored.
    """
    cells = row.cells
    seen = set()
    for i, cell in enumerate(cells):
        if id(cell._tc) in seen:  # merged duplicate
            continue
        seen.add(id(cell._tc))
        if i < len(values):
            set_cell_text(cell, values[i])
    return row


def set_cell_text(cell, text, bold=None, size=None, align=None):
    """Replace cell text, keeping first paragraph/run formatting."""
    text = "" if text is None else str(text)
    p = cell.paragraphs[0]
    # remove extra paragraphs
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        target = runs[0]
    else:
        target = p.add_run(text)
    if bold is not None:
        target.bold = bold
    if size is not None:
        target.font.size = Pt(size)
    if align is not None:
        p.alignment = align


# ---------------------------------------------------------------- inspection

def read_table_structure(table, max_rows=6):
    """Return a printable structure report of a template table:
    header rows, column names, merged-cell map. Use BEFORE filling to
    verify the template layout (column count, names, merges)."""
    lines = [f"table: {len(table.rows)} rows x {len(table.columns)} grid cols"]
    for ri, row in enumerate(table.rows[:max_rows]):
        texts = []
        for c in row.cells:
            t = c.text.strip().replace("\n", "\\n")
            texts.append(t[:20])
        # collapse consecutive duplicates (merged cells)
        collapsed = []
        for t in texts:
            if not collapsed or collapsed[-1] != t:
                collapsed.append(t)
        lines.append(f"  r{ri}: {' | '.join(collapsed)}")
    return "\n".join(lines)


def col_header_names(table, header_row_idx=1):
    """Get logical column names from a header row (merged cells counted once)."""
    row = table.rows[header_row_idx]
    names, seen = [], set()
    for c in row.cells:
        if id(c._tc) in seen:
            continue
        seen.add(id(c._tc))
        names.append(c.text.strip().replace("\n", " "))
    return names


if __name__ == "__main__":
    # smoke test
    from docx import Document
    doc = Document()
    doc.add_heading("smoke test", 0)
    t = doc.add_table(rows=3, cols=4)
    t.rows[0].cells[0].text = "h1"
    fill_row(t.rows[1], ["a", "b", "c", "d"])
    clone_row(t, -1)
    set_doc_borders(doc)
    unify_row_heights(t, 340)
    set_doc_portrait(doc)
    out = "smoke_test.docx"
    doc.save(out)
    print("saved", out, "- OK")
