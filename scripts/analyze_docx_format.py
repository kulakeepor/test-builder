#!/usr/bin/env python3
"""Analyze a reference .docx and output its font/format spec for style migration.

Why this script exists
----------------------
Users often provide a reference exam document and ask "match its font and format".
This script reads that reference and emits a JSON style spec that the renderer
can apply, so the new paper inherits the reference's typography instead of
inventing a new style.

The spec is deliberately *descriptive*: it reports what the reference actually
uses. The agent then decides how to map each role (title, part header, question,
options, instruction, answer) onto the reference's observed sizes.

Usage
-----
python3 analyze_docx_format.py reference.docx [--json out.json]

Output keys
-----------
- default_font / default_size_pt      : Normal style font
- east_asia_font                      : w:eastAsia of Normal style
- observed                            : per-size histogram of bold/italic runs
- roles (best-effort, by position)    : title, subtitle, part_header, question,
                                        options, instruction, answer_line
- tables                              : count, style names
"""

import argparse
import json
import os
import sys
from collections import Counter


def pt_of(size_emu):
    if size_emu is None:
        return None
    return round(size_emu / 12700, 1)  # EMU -> pt


def read_docx(path):
    from docx import Document
    return Document(path)


def analyze(path):
    doc = read_docx(path)

    # Default style
    normal = doc.styles["Normal"]
    east_asia = None
    try:
        rPr = normal.element.get_or_add_rPr()
        from docx.oxml.ns import qn
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            east_asia = rFonts.get(qn("w:eastAsia"))
    except Exception:
        pass

    spec = {
        "default_font": normal.font.name,
        "default_size_pt": pt_of(normal.font.size),
        "east_asia_font": east_asia,
        "page": {},
        "observed": {},
        "roles": {},
        "tables": {"count": len(doc.tables)},
    }

    # Page margins from sectPr
    try:
        sect = doc.sections[0]
        spec["page"] = {
            "left_cm": round(sect.left_margin.cm, 2),
            "right_cm": round(sect.right_margin.cm, 2),
            "top_cm": round(sect.top_margin.cm, 2),
            "bottom_cm": round(sect.bottom_margin.cm, 2),
        }
    except Exception:
        pass

    # Histogram of (size_pt, bold, italic) for non-empty paragraphs
    hist = Counter()
    for p in doc.paragraphs:
        if not p.text.strip():
            continue
        r = p.runs[0] if p.runs else None
        if r is None:
            continue
        key = (pt_of(r.font.size), bool(r.font.bold), bool(r.font.italic))
        hist[key] += 1
    spec["observed"] = {
        f"{s}pt bold={b} italic={i}": n for (s, b, i), n in hist.most_common(15)
    }

    # Best-effort role detection by position and content
    texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    if texts:
        first = doc.paragraphs[texts.index(texts[0])]
        spec["roles"]["title"] = _role(first)
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        if t.lower().startswith("part ") or t.lower().startswith("section"):
            spec["roles"]["part_header"] = _role(p)
        elif re_full_question(t):
            spec["roles"]["question"] = _role(p)
        elif t.lower().startswith(("name", "姓名")) or "score" in t.lower():
            spec["roles"]["name_line"] = _role(p)
    # instruction = italic run paragraph
    for p in doc.paragraphs:
        if p.runs and p.runs[0].font.italic and len(p.text) > 40:
            spec["roles"]["instruction"] = _role(p)
            break

    return spec


def re_full_question(t):
    import re
    return bool(re.match(r"^\d+[\.、．]", t)) or bool(re.match(r"^第\s*\d+\s*题", t))


def _role(p):
    r = p.runs[0] if p.runs else None
    return {
        "text_prefix": p.text[:40],
        "font": r.font.name if r else None,
        "size_pt": pt_of(r.font.size) if r else None,
        "bold": bool(r.font.bold) if r else None,
        "italic": bool(r.font.italic) if r else None,
        "align": str(p.alignment) if p.alignment else None,
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--json", help="write JSON to this file")
    args = ap.parse_args()

    spec = analyze(args.docx)
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(spec, f, ensure_ascii=False, indent=2)
        print(f"wrote {args.json}")
    else:
        print(json.dumps(spec, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
