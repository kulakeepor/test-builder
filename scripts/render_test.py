#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""test-builder 渲染器：spec.json -> 试卷.docx + 参考答案.docx

用法:
    python3 render_test.py --spec spec.json [--out 输出目录]

spec.json 结构见同目录 spec_template.json。
样式为 Blue 确认的试卷样式（Calibri+宋体、深蓝分部标题、红色答案），如需调整改下面的常量。
"""
import argparse
import json
import os

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---- 样式常量（Blue 已确认喜欢，勿轻易改）----
BODY_FONT, EAST_ASIA = "Calibri", "宋体"
BODY_SIZE = 11
TITLE_SIZE, SUBTITLE_SIZE, PART_SIZE = 16, 11, 12
BLUE = RGBColor(0x1F, 0x4E, 0x79)
GRAY = RGBColor(0x40, 0x40, 0x40)
RED = RGBColor(0xC0, 0x00, 0x00)
TWO_COL_MAX_CHARS = 34          # 选项全部 <=34 字符才用双栏
TAB_STOP_CM = 9.2               # 双栏选项制表位；2026-08-18 从 8.2 加宽（Blue 手动调过间距）
OPTION_INDENT_CM = 0.9


def _setup_styles(doc):
    st = doc.styles["Normal"]
    st.font.name = BODY_FONT
    st.font.size = Pt(BODY_SIZE)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), EAST_ASIA)
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.2)


def _para(doc, text="", bold=False, size=BODY_SIZE, align=None, space_after=4,
          indent=None, color=None, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    if indent is not None:
        p.paragraph_format.left_indent = Cm(indent)
    r = p.add_run(text)
    r.bold, r.italic = bold, italic
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    return p


def _add_options(doc, opts):
    two_col = all(len(t) <= TWO_COL_MAX_CHARS for _, t in opts)
    if two_col:
        for idx in (0, 1):
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.space_after = Pt(1)
            pf.left_indent = Cm(OPTION_INDENT_CM)
            pf.tab_stops.add_tab_stop(Cm(TAB_STOP_CM))
            pair = opts[idx + 2]
            p.add_run(f"{opts[idx][0]}. {opts[idx][1]}\t{pair[0]}. {pair[1]}")
    else:
        for letter, text in opts:
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.space_after = Pt(1)
            pf.left_indent = Cm(OPTION_INDENT_CM)
            p.add_run(f"{letter}. {text}")
    doc.paragraphs[-1].paragraph_format.space_after = Pt(8)


def _add_question(doc, num, stem, opts):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(2)
    pf.left_indent = Cm(OPTION_INDENT_CM)
    pf.first_line_indent = Cm(-OPTION_INDENT_CM)
    p.add_run(f"{num}. ").bold = True
    p.add_run(stem)
    _add_options(doc, opts)


def _add_table(doc, headers, rows, caption=None):
    if caption:
        _para(doc, caption, bold=True, size=10, space_after=2)
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(headers):
        cell = t.rows[0].cells[j]
        cell.text = h
        for pr in cell.paragraphs:
            pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in pr.runs:
                r.bold = True
    for i, row in enumerate(rows, start=1):
        for j, v in enumerate(row):
            cell = t.rows[i].cells[j]
            cell.text = v
            for pr in cell.paragraphs:
                pr.alignment = (WD_ALIGN_PARAGRAPH.LEFT if j == 0
                                else WD_ALIGN_PARAGRAPH.CENTER)
            if j == 0:
                for pr in cell.paragraphs:
                    for r in pr.runs:
                        r.bold = True
    _para(doc, "", space_after=2)


def _add_answer_grid(doc, nums, filled=None, per_row=10):
    """答题表格：每 per_row 题一条带（题号行 + 答案行）。
    filled=None 时空白供学生填写；filled={num: 字母} 时填入红色加粗答案。"""
    bands = [nums[i:i + per_row] for i in range(0, len(nums), per_row)]
    t = doc.add_table(rows=2 * len(bands), cols=per_row + 1)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    label_w, col_w = Cm(1.8), Cm(1.5)

    def _style(cell, bold=False, red=False):
        for pr in cell.paragraphs:
            pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in pr.runs:
                r.bold = bold
                if red:
                    r.font.color.rgb = RED

    for bi, band in enumerate(bands):
        hr, vr = t.rows[bi * 2], t.rows[bi * 2 + 1]   # 题号行 / 答案行
        vr.height = Cm(0.75)
        vr.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for j in range(per_row + 1):
            hr.cells[j].width = vr.cells[j].width = label_w if j == 0 else col_w
        hr.cells[0].text, vr.cells[0].text = "题号", "答案"
        _style(hr.cells[0], bold=True)
        _style(vr.cells[0], bold=True)
        for j, n in enumerate(band, start=1):
            hr.cells[j].text = str(n)
            _style(hr.cells[j])
            if filled and n in filled:
                vr.cells[j].text = filled[n]
                _style(vr.cells[j], bold=True, red=True)
            else:
                _style(vr.cells[j])
    _para(doc, "", space_after=4)
    return t


def _render_block(doc, block):
    kind = block["type"]
    if kind == "question":
        _add_question(doc, block["num"], block["stem"],
                      [(o[0], o[1]) for o in block["options"]])
    elif kind == "leadin":
        _para(doc, block["text"], italic=True, size=10, space_after=4, color=GRAY)
    elif kind == "table":
        _add_table(doc, block["headers"], block["rows"], block.get("caption"))
    elif kind == "image":
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(block["path"], width=Cm(block.get("width_cm", 11.5)))
        p.paragraph_format.space_after = Pt(6)
    elif kind == "note":
        _para(doc, block["text"], size=block.get("size", 10),
              italic=block.get("italic", True), color=GRAY, space_after=6)
    else:
        raise ValueError(f"unknown block type: {kind}")


def build_test(spec, out_dir):
    t = spec["test"]
    doc = Document()
    _setup_styles(doc)
    _para(doc, t["title"], bold=True, size=TITLE_SIZE,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    if t.get("subtitle"):
        _para(doc, t["subtitle"], size=SUBTITLE_SIZE,
              align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10, color=GRAY)
    if t.get("info_line"):
        _para(doc, t["info_line"], space_after=8)
    if t.get("instructions"):
        _para(doc, t["instructions"], size=10, italic=True, color=GRAY, space_after=10)
    if t.get("answer_grid"):
        ag = t["answer_grid"]
        if ag.get("caption"):
            _para(doc, ag["caption"], bold=True, size=11, space_after=3)
        _add_answer_grid(doc, list(range(ag["first"], ag["last"] + 1)),
                         per_row=ag.get("per_row", 10))
    for part in t["parts"]:
        _para(doc, part["title"], bold=True, size=PART_SIZE, space_after=6, color=BLUE)
        for block in part["blocks"]:
            _render_block(doc, block)
    path = os.path.join(out_dir, t["filename"])
    doc.save(path)
    return path


def build_answers(spec, out_dir):
    a = spec["answers"]
    doc = Document()
    _setup_styles(doc)
    _para(doc, a["title"], bold=True, size=15,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    cur_part = -1
    for e in a["entries"]:
        if e.get("part", -1) != cur_part:
            cur_part = e.get("part", -1)
            if cur_part >= 0 and a.get("parts") and cur_part < len(a["parts"]):
                _para(doc, a["parts"][cur_part], bold=True, size=PART_SIZE,
                      space_after=6, color=BLUE)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        p.add_run(f"第 {e['num']} 题").bold = True
        src = f"（{e['source']}）" if e.get("source") else ""
        p.add_run(f"{src}　答案：")
        r = p.add_run(e["answer"])
        r.bold = True
        r.font.color.rgb = RED
        if e.get("explanation"):
            _para(doc, e["explanation"], size=10.5, indent=0.75,
                  space_after=7, color=GRAY)
    nums = sorted(e["num"] for e in a["entries"])
    _para(doc, "", space_after=2)
    _para(doc, "答案速查表 Answer Key Summary", bold=True, space_after=3)
    _add_answer_grid(doc, nums, filled={e["num"]: e["answer"] for e in a["entries"]},
                     per_row=a.get("per_row", 10))
    if a.get("interpretation"):
        _para(doc, "结果解读（供教师参考）", bold=True, size=PART_SIZE,
              space_after=4, color=BLUE)
        for line in a["interpretation"]:
            _para(doc, line, size=10.5, space_after=3)
    path = os.path.join(out_dir, a["filename"])
    doc.save(path)
    return path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    with open(args.spec, encoding="utf-8") as f:
        spec = json.load(f)
    spec_dir = os.path.dirname(os.path.abspath(args.spec))
    out_dir = args.out or spec.get("output_dir") or spec_dir
    os.makedirs(out_dir, exist_ok=True)
    # image.path 相对路径按 spec 所在目录解析（相对 CWD 会踩坑）
    for part in spec.get("test", {}).get("parts", []):
        for b in part.get("blocks", []):
            if b.get("type") == "image" and not os.path.isabs(b["path"]):
                b["path"] = os.path.join(spec_dir, b["path"])
    p1 = build_test(spec, out_dir)
    p2 = build_answers(spec, out_dir)
    print(f"OK 已生成:\n  {p1}\n  {p2}")


if __name__ == "__main__":
    main()
