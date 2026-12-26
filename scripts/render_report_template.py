#!/usr/bin/env python3
"""Render a replicated Word course-attainment report from the bundled 2026.12.24 template.

Supports:
- 10-column 2026.12.24 Table 4 (with syllabus course_share %, normalized objective weight,
  assessment_max, objective target_score, average actual, item attainment, objective final
  attainment + formula, barrel-theory MIN footer, and automatic 注释1 for shared total scores)
  as well as backward compatibility with 8-column templates.
- Dual-mode Section 3 Table 3:
  - ``exam`` mode (13 columns): 期末考试题型分布表
  - ``task`` mode (9 columns): 期末考试考核任务分布表（大作业/非笔试课程）
- Configurable ``attainment_decimals``: default ``2`` (matching 2026.12.24 samples),
  optional ``3``.
- Barrel-theory ``min`` (default) and legacy ``weighted`` aggregation.
- Zero-external-link native Word bar chart with adaptive 0..1.0 y-axis and data labels.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import zipfile
from copy import deepcopy
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = SKILL_ROOT / "templates" / "课程目标达成评价报告_空模板.docx"
DEFAULT_REQUIRE_EXPLICIT_INSTITUTION = True

CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"c": CHART_NS}
ASSESSMENT_FORM_NOTE = "（符合的打√，包含过程性考核和期末考核的主要形式）"
MULTI_CLASS_NOTE = "注：同一门课程有多个教学班，只需撰写一份课程达成度评价报告，由课程负责人组织任课教师共同完成。"

TABLE3_TASK_WIDTHS = [880, 2400, 680, 2150, 680, 2150, 680, 2172, 680]  # sum = 12472 dxa
TABLE4_10COL_WIDTHS = [920, 2180, 1480, 800, 880, 780, 860, 880, 1092, 2600]  # sum = 12472 dxa


def fmt(value: float, digits: int = 2) -> str:
    return f"{float(value):.{digits}f}"


def fmt_att(value: float, decimals: int = 2) -> str:
    return f"{float(value):.{decimals}f}"


def pct_fixed1(value: float) -> str:
    return f"{float(value) * 100:.1f}%"


def pct_compact(value: float, digits: int = 2) -> str:
    percent = float(value) * 100
    if abs(percent - round(percent)) < 10 ** (-digits):
        return f"{int(round(percent))}%"
    return f"{percent:.{digits}f}%"


def pct_display(value: float, attainment_decimals: int = 2) -> str:
    if attainment_decimals == 2:
        return pct_fixed1(value)
    return pct_compact(value, 2)


def compact(value: float, digits: int = 2) -> str:
    rounded = round(float(value), digits)
    if abs(rounded - round(rounded)) < 10 ** (-digits):
        return str(int(round(rounded)))
    return f"{rounded:.{digits}f}"


def load_json(path: Path | None) -> dict[str, Any]:
    if path is None:
        return {}
    if not path.exists():
        raise FileNotFoundError(path)
    return json.loads(path.read_text(encoding="utf-8"))


def deep_get(data: dict[str, Any], *keys: str, default: Any = "") -> Any:
    for key in keys:
        if key in data and data[key] not in (None, ""):
            return data[key]
    return default


def delete_row(table, row_index: int) -> None:
    row = table.rows[row_index]
    row._tr.getparent().remove(row._tr)


def clone_row_before(table, before_index: int, source_index: int) -> None:
    clone = deepcopy(table.rows[source_index]._tr)
    table.rows[before_index]._tr.addprevious(clone)


def clone_row_at_end(table, source_index: int) -> None:
    clone = deepcopy(table.rows[source_index]._tr)
    table._tbl.append(clone)


def clear_paragraph_runs(paragraph) -> None:
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def first_run_rpr(paragraph):
    for r in paragraph._p.findall(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            return deepcopy(rpr)
    return None


def make_run_element(text: str, *, font_name: str = "宋体", size_pt: float = 10.5, bold: bool = False):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), font_name)
    rpr.append(rfonts)
    if bold:
        rpr.append(OxmlElement("w:b"))
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(round(size_pt * 2))))
    rpr.append(sz)
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), str(int(round(size_pt * 2))))
    rpr.append(szcs)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    return r


def make_cell_element(
    text: str,
    *,
    width_dxa: int,
    align: str = "center",
    size_pt: float = 9.5,
    bold: bool = False,
    grid_span: int = 1,
    v_merge: str | None = None,
):
    tc = OxmlElement("w:tc")
    tc_pr = OxmlElement("w:tcPr")
    tc_w = OxmlElement("w:tcW")
    tc_w.set(qn("w:w"), str(width_dxa))
    tc_w.set(qn("w:type"), "dxa")
    tc_pr.append(tc_w)
    if grid_span > 1:
        gs = OxmlElement("w:gridSpan")
        gs.set(qn("w:val"), str(grid_span))
        tc_pr.append(gs)
    if v_merge is not None:
        vm = OxmlElement("w:vMerge")
        if v_merge == "restart":
            vm.set(qn("w:val"), "restart")
        tc_pr.append(vm)
    va = OxmlElement("w:vAlign")
    va.set(qn("w:val"), "center")
    tc_pr.append(va)
    tc.append(tc_pr)

    for line in str(text).split("\n"):
        p = OxmlElement("w:p")
        p_pr = OxmlElement("w:pPr")
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:before"), "20")
        spacing.set(qn("w:after"), "20")
        spacing.set(qn("w:line"), "240")
        spacing.set(qn("w:lineRule"), "auto")
        p_pr.append(spacing)
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), align)
        p_pr.append(jc)
        p.append(p_pr)
        if line:
            p.append(make_run_element(line, size_pt=size_pt, bold=bold))
        tc.append(p)
    return tc


def set_cell(table, row: int, col: int, text: Any) -> None:
    cell = table.cell(row, col)
    value = "" if text is None else str(text)
    p0 = cell.paragraphs[0]
    ppr_copy = deepcopy(p0._p.pPr) if p0._p.pPr is not None else None
    rpr_copy = first_run_rpr(p0)
    for extra in list(cell._tc.findall(qn("w:p")))[1:]:
        cell._tc.remove(extra)
    clear_paragraph_runs(p0)
    if ppr_copy is not None:
        if p0._p.pPr is not None:
            p0._p.remove(p0._p.pPr)
        p0._p.insert(0, ppr_copy)
    lines = value.split("\n")
    for idx, line in enumerate(lines):
        if idx > 0:
            p0.add_run().add_break()
        run = p0.add_run(line)
        if rpr_copy is not None:
            run._r.insert(0, deepcopy(rpr_copy))


def set_cell_align_and_size(cell, *, align: str | None = None, size_pt: float | None = None, bold: bool | None = None) -> None:
    for p in cell.paragraphs:
        if align is not None:
            ppr = p._p.pPr
            if ppr is None:
                ppr = OxmlElement("w:pPr")
                p._p.insert(0, ppr)
            jc = ppr.find(qn("w:jc"))
            if jc is None:
                jc = OxmlElement("w:jc")
                ppr.append(jc)
            jc.set(qn("w:val"), align)
        for run in p.runs:
            if size_pt is not None:
                run.font.size = Pt(size_pt)
            if bold is not None:
                run.bold = bold


def set_cell_with_bold_prefix(cell, prefix: str, body: str, *, align: str = "left", size_pt: float = 10.5) -> None:
    p0 = cell.paragraphs[0]
    ppr_copy = deepcopy(p0._p.pPr) if p0._p.pPr is not None else None
    for extra in list(cell._tc.findall(qn("w:p")))[1:]:
        cell._tc.remove(extra)
    clear_paragraph_runs(p0)
    if ppr_copy is not None:
        if p0._p.pPr is not None:
            p0._p.remove(p0._p.pPr)
        p0._p.insert(0, ppr_copy)
    ppr = p0._p.pPr
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p0._p.insert(0, ppr)
    jc = ppr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        ppr.append(jc)
    jc.set(qn("w:val"), align)

    if prefix:
        r_pre = p0.add_run(prefix)
        r_pre.bold = True
        r_pre.font.size = Pt(size_pt)
    if body:
        lines = str(body).split("\n")
        for idx, line in enumerate(lines):
            if idx == 0:
                r_body = p0.add_run(line)
                r_body.bold = False
                r_body.font.size = Pt(size_pt)
            else:
                new_p = cell.add_paragraph()
                if ppr_copy is not None:
                    new_p._p.insert(0, deepcopy(ppr_copy))
                np_pr = new_p._p.pPr
                if np_pr is None:
                    np_pr = OxmlElement("w:pPr")
                    new_p._p.insert(0, np_pr)
                njc = np_pr.find(qn("w:jc"))
                if njc is None:
                    njc = OxmlElement("w:jc")
                    np_pr.append(njc)
                njc.set(qn("w:val"), align)
                r_line = new_p.add_run(line)
                r_line.bold = False
                r_line.font.size = Pt(size_pt)


def fix_table0_column_widths(table) -> None:
    tbl = table._tbl
    tbl_grid = tbl.find(qn("w:tblGrid"))
    if tbl_grid is None:
        return
    grid_cols = tbl_grid.findall(qn("w:gridCol"))
    if len(grid_cols) != 8:
        return
    widths = [int(gc.get(qn("w:w")) or 0) for gc in grid_cols]
    if widths[5] < 1400 and widths[6] - (1420 - widths[5]) >= 1000:
        delta = 1420 - widths[5]
        new_widths = list(widths)
        new_widths[5] += delta
        new_widths[6] -= delta
        for gc, w in zip(grid_cols, new_widths):
            gc.set(qn("w:w"), str(w))
        for tr in tbl.findall(qn("w:tr")):
            col_idx = 0
            for tc in tr.findall(qn("w:tc")):
                tc_pr = tc.find(qn("w:tcPr"))
                gs_el = tc_pr.find(qn("w:gridSpan")) if tc_pr is not None else None
                span = int(gs_el.get(qn("w:val"))) if gs_el is not None else 1
                tc_width = sum(new_widths[col_idx : col_idx + span])
                if tc_pr is not None:
                    tc_w = tc_pr.find(qn("w:tcW"))
                    if tc_w is not None:
                        tc_w.set(qn("w:w"), str(tc_width))
                col_idx += span
    tbl_pr = tbl.find(qn("w:tblPr"))
    if tbl_pr is not None:
        layout = tbl_pr.find(qn("w:tblLayout"))
        if layout is None:
            layout = OxmlElement("w:tblLayout")
            tbl_pr.append(layout)
        layout.set(qn("w:type"), "fixed")


def normalize_section5_tables(table4, table5, *, col0_width: int = 1600) -> None:
    """Convert Table 4 from floating to inline fixed layout and lock Table 5 proportions."""
    tbl4 = table4._tbl
    pr4 = tbl4.find(qn("w:tblPr"))
    if pr4 is not None:
        for tag in ("w:tblpPr", "w:tblOverlap"):
            node = pr4.find(qn(tag))
            if node is not None:
                pr4.remove(node)
        tbl_w = pr4.find(qn("w:tblW"))
        if tbl_w is None:
            tbl_w = OxmlElement("w:tblW")
            pr4.append(tbl_w)
        tbl_w.set(qn("w:w"), "8280")
        tbl_w.set(qn("w:type"), "dxa")
        jc = pr4.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            pr4.append(jc)
        jc.set(qn("w:val"), "center")
        layout = pr4.find(qn("w:tblLayout"))
        if layout is None:
            layout = OxmlElement("w:tblLayout")
            pr4.append(layout)
        layout.set(qn("w:type"), "fixed")
        cell_mar = pr4.find(qn("w:tblCellMar"))
        if cell_mar is not None:
            for side, val in (("top", "60"), ("bottom", "60")):
                el = cell_mar.find(qn(f"w:{side}"))
                if el is not None:
                    el.set(qn("w:w"), val)
    for tr in tbl4.findall(qn("w:tr")):
        tr_pr = tr.find(qn("w:trPr"))
        if tr_pr is None:
            tr_pr = OxmlElement("w:trPr")
            tr.insert(0, tr_pr)
        if tr_pr.find(qn("w:cantSplit")) is None:
            tr_pr.append(OxmlElement("w:cantSplit"))

    tbl5 = table5._tbl
    total5 = 8237
    new_w5 = [col0_width, total5 - col0_width]
    pr5 = tbl5.find(qn("w:tblPr"))
    if pr5 is not None:
        for tag in ("w:tblpPr", "w:tblOverlap"):
            node = pr5.find(qn(tag))
            if node is not None:
                pr5.remove(node)
        tbl_w = pr5.find(qn("w:tblW"))
        if tbl_w is None:
            tbl_w = OxmlElement("w:tblW")
            pr5.append(tbl_w)
        tbl_w.set(qn("w:w"), str(total5))
        tbl_w.set(qn("w:type"), "dxa")
        jc = pr5.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            pr5.append(jc)
        jc.set(qn("w:val"), "center")
        layout = pr5.find(qn("w:tblLayout"))
        if layout is None:
            layout = OxmlElement("w:tblLayout")
            pr5.append(layout)
        layout.set(qn("w:type"), "fixed")
        cell_mar = pr5.find(qn("w:tblCellMar"))
        if cell_mar is not None:
            for side, val in (("top", "60"), ("bottom", "60")):
                el = cell_mar.find(qn(f"w:{side}"))
                if el is not None:
                    el.set(qn("w:w"), val)

    grid5 = tbl5.find(qn("w:tblGrid"))
    if grid5 is not None:
        gcs = grid5.findall(qn("w:gridCol"))
        if len(gcs) == 2:
            for gc, w in zip(gcs, new_w5):
                gc.set(qn("w:w"), str(w))

    for tr in tbl5.findall(qn("w:tr")):
        tr_pr = tr.find(qn("w:trPr"))
        if tr_pr is None:
            tr_pr = OxmlElement("w:trPr")
            tr.insert(0, tr_pr)
        if tr_pr.find(qn("w:cantSplit")) is None:
            tr_pr.append(OxmlElement("w:cantSplit"))
        tr_h = tr_pr.find(qn("w:trHeight"))
        if tr_h is not None:
            tr_h.set(qn("w:hRule"), "atLeast")
        tcs = tr.findall(qn("w:tc"))
        for ci, tc in enumerate(tcs[:2]):
            tc_pr = tc.find(qn("w:tcPr"))
            if tc_pr is None:
                tc_pr = OxmlElement("w:tcPr")
                tc.insert(0, tc_pr)
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(new_w5[ci]))
            tc_w.set(qn("w:type"), "dxa")
            va = tc_pr.find(qn("w:vAlign"))
            if va is None:
                va = OxmlElement("w:vAlign")
                tc_pr.append(va)
            va.set(qn("w:val"), "center")


def append_text_with_breaks(paragraph, text: str, *, underline: bool = False, rpr_template=None) -> None:
    parts = str(text).split("\n")
    for idx, part in enumerate(parts):
        if idx:
            paragraph.add_run().add_break()
        if not part:
            continue
        run = paragraph.add_run(part)
        if rpr_template is not None:
            run._r.insert(0, deepcopy(rpr_template))
        if underline:
            run.underline = True


def semester_cn(value: str) -> str:
    mapping = {"1": "一", "2": "二", "一": "一", "二": "二"}
    return mapping.get(str(value).strip(), str(value).strip())


def find_paragraph(doc: Document, predicate):
    for para in doc.paragraphs:
        if predicate(para):
            return para
    return None


def report_title(course: dict[str, Any], report: dict[str, Any], existing_title: str = "") -> str:
    if report.get("report_title"):
        return str(report["report_title"]).strip()
    institution = str(
        deep_get(
            report,
            "institution_name",
            "school_name",
            "university_name",
            default=course.get("institution_name", course.get("school_name", course.get("university_name", ""))),
        )
    ).strip()
    if institution:
        return f"{institution}课程目标达成评价报告"
    if not DEFAULT_REQUIRE_EXPLICIT_INSTITUTION and existing_title.strip():
        return existing_title.strip()
    return "课程目标达成评价报告"


def write_title_paragraph(doc: Document, course: dict[str, Any], report: dict[str, Any]) -> None:
    para = find_paragraph(doc, lambda p: "课程目标达成评价报告" in p.text)
    if para is None and doc.paragraphs:
        para = doc.paragraphs[0]
    if para is None:
        return
    rpr = first_run_rpr(para)
    title = report_title(course, report, para.text)
    clear_paragraph_runs(para)
    run = para.add_run(title)
    if rpr is not None:
        run._r.insert(0, deepcopy(rpr))


def write_term_paragraph(doc: Document, course: dict[str, Any], report: dict[str, Any]) -> None:
    para = find_paragraph(doc, lambda p: "学年第" in p.text and "学期" in p.text)
    if para is None:
        return
    if report.get("term_line"):
        text = str(report["term_line"])
    else:
        term = str(course.get("term", "")).strip()
        match = re.match(r"(\d{4})\D+(\d{4})\D*([12一二])?", term)
        if match:
            start, end, semester = match.groups()
            sem_text = semester_cn(semester or course.get("semester", ""))
            clear_paragraph_runs(para)
            segments = [
                ("  20", False),
                (f" {start[2:]} ", True),
                (" — 20", False),
                (f" {end[2:]} ", True),
                (" 学年第", False),
                (f" {sem_text} ", True),
                ("学期", False),
            ]
            for seg_text, is_u in segments:
                run = para.add_run(seg_text)
                run.font.size = Pt(12)
                if is_u:
                    run.underline = True
            return
        text = str(report.get("school_year_text") or term or "          学年第    学期")

    match = re.search(r"20\s*(\d{2})\s*[—-]\s*20\s*(\d{2}).*?学年第\s*([一二12])\s*学期", text)
    clear_paragraph_runs(para)
    if match:
        s2, e2, sem = match.groups()
        segments = [
            ("  20", False),
            (f" {s2} ", True),
            (" — 20", False),
            (f" {e2} ", True),
            (" 学年第", False),
            (f" {semester_cn(sem)} ", True),
            ("学期", False),
        ]
        for seg_text, is_u in segments:
            run = para.add_run(seg_text)
            run.font.size = Pt(12)
            if is_u:
                run.underline = True
        return
    run = para.add_run(text)
    run.font.size = Pt(12)
    run.underline = True


def write_course_category_paragraph(doc: Document, report: dict[str, Any]) -> None:
    para = find_paragraph(doc, lambda p: p.text.strip().startswith("课程类别"))
    if para is None:
        return
    category = str(report.get("course_category", "")).strip()
    options = ["学科专业必修", "专业选修", "通识必修", "通识选修"]
    clear_paragraph_runs(para)
    r_lbl = para.add_run("课程类别√：")
    r_lbl.font.size = Pt(12)
    r_lbl.underline = True
    option_text = " ".join(f"{option}（{'√' if category == option else ' '}）" for option in options)
    r_opts = para.add_run(option_text)
    r_opts.font.size = Pt(10.5)
    r_opts.underline = True


def assessment_form_text(report: dict[str, Any]) -> str:
    default = (
        "闭卷笔试（ ）  开卷笔试（ ）  实验操作（ ） 课程设计（ ）\n"
        "调查报告（ ）  课程论文（ ）  案例分析（ ） 技术演示（ ）   \n"
        "艺术创作（ ）  表演（ ）  体测（ ） 其他（ ）【考核形式说明】\n"
        f"{ASSESSMENT_FORM_NOTE}"
    )
    text = str(report.get("assessment_form_text", default)).replace(
        "【考核形式说明】", str(report.get("assessment_other", ""))
    )
    if "符合的打√" not in text:
        text = text.rstrip("\n") + "\n" + ASSESSMENT_FORM_NOTE
    return text


def write_assessment_form_cell(cell, report: dict[str, Any]) -> None:
    text = assessment_form_text(report)
    p0 = cell.paragraphs[0]
    ppr_copy = deepcopy(p0._p.pPr) if p0._p.pPr is not None else None
    rpr_copy = first_run_rpr(p0)
    for extra in list(cell._tc.findall(qn("w:p")))[1:]:
        cell._tc.remove(extra)
    clear_paragraph_runs(p0)
    if ppr_copy is not None:
        if p0._p.pPr is not None:
            p0._p.remove(p0._p.pPr)
        p0._p.insert(0, ppr_copy)

    lines = text.split("\n")
    for idx, line in enumerate(lines):
        para = p0 if idx == 0 else cell.add_paragraph()
        if idx > 0 and ppr_copy is not None:
            para._p.insert(0, deepcopy(ppr_copy))
        match = re.match(r"(.*其他（[ √]?）)(.*)$", line)
        if match and match.group(2).strip():
            prefix, fill = match.groups()
            fill_match = re.match(r"(\s*)(.*?)(\s*)$", fill)
            leading, fill_core, trailing = fill_match.groups() if fill_match else ("", fill, "")
            append_text_with_breaks(para, prefix + leading, rpr_template=rpr_copy)
            if fill_core:
                append_text_with_breaks(para, fill_core, underline=True, rpr_template=rpr_copy)
            if trailing:
                append_text_with_breaks(para, trailing, rpr_template=rpr_copy)
        else:
            append_text_with_breaks(para, line, rpr_template=rpr_copy)


def paragraph_has_drawing(paragraph) -> bool:
    return bool(paragraph._p.findall(".//" + qn("w:drawing")))


def remove_empty_paragraphs_before(paragraph) -> None:
    """Remove empty spacer paragraphs immediately before a page-break paragraph,
    never touching any paragraph that carries a section break or drawing."""
    el = paragraph._p
    while True:
        prev = el.getprevious()
        if prev is None or prev.tag != qn("w:p"):
            break
        p_pr = prev.find(qn("w:pPr"))
        if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
            break
        if prev.findall(".//" + qn("w:drawing")):
            break
        text = "".join(t.text or "" for t in prev.findall(".//" + qn("w:t"))).strip()
        if text:
            break
        prev.getparent().remove(prev)


def apply_pagination_rules(doc: Document) -> None:
    for idx, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if text == "四、课程目标达成评价结果":
            remove_empty_paragraphs_before(paragraph)
            paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.keep_with_next = True
            paragraph.paragraph_format.keep_together = True
        elif text in ("课程考核成绩评价结果", "课程目标期末考试考核任务分布表"):
            paragraph.paragraph_format.keep_with_next = True
            paragraph.paragraph_format.keep_together = True
        elif text in (
            "五、课程总结与改进措施",
            "（一）课程考核成绩评价分析",
            "（二）针对上一次考核存在的问题采取的改进措施及效果",
        ):
            paragraph.paragraph_format.keep_with_next = True
            paragraph.paragraph_format.keep_together = True
        elif text.startswith("图1") and "课程目标达成评价值" in text:
            paragraph.paragraph_format.keep_together = True
            for candidate in reversed(doc.paragraphs[:idx]):
                if paragraph_has_drawing(candidate):
                    remove_empty_paragraphs_before(candidate)
                    candidate.paragraph_format.page_break_before = True
                    candidate.paragraph_format.keep_with_next = True
                    candidate.paragraph_format.keep_together = True
                    break


def clear_table_vertical_merges(table, *, start_row: int = 0, end_row: int | None = None) -> None:
    rows = table._tbl.tr_lst
    stop = len(rows) if end_row is None else end_row
    for tr in rows[start_row:stop]:
        for tc in tr.tc_lst:
            tc_pr = tc.tcPr
            if tc_pr is None:
                continue
            for v_merge in list(tc_pr.findall(qn("w:vMerge"))):
                tc_pr.remove(v_merge)


def merge_vertical_block(table, start_row: int, end_row: int, col: int, text: Any) -> None:
    if end_row > start_row:
        table.cell(start_row, col).merge(table.cell(end_row, col))
    set_cell(table, start_row, col, text)


def ensure_simple_body_rows(table, target_rows: int, *, header_rows: int = 1) -> None:
    while len(table.rows) < target_rows:
        clone_row_at_end(table, max(header_rows, len(table.rows) - 1))
    while len(table.rows) > target_rows:
        delete_row(table, len(table.rows) - 1)


def ensure_rows_before_summary(table, target_rows: int, *, header_rows: int = 1) -> None:
    while len(table.rows) < target_rows:
        clone_row_before(table, len(table.rows) - 1, max(header_rows, len(table.rows) - 2))
    while len(table.rows) > target_rows:
        delete_row(table, len(table.rows) - 2)


def objective_title(objective: dict[str, Any], index: int) -> str:
    text = str(objective.get("name") or objective.get("title") or f"课程目标{index}")
    return re.sub(r"^(?:课程)?目标\s*\d+[：:]\s*", "", text)


def assigned_points(objective: dict[str, Any]) -> float:
    if "assigned_points" in objective and objective["assigned_points"] is not None:
        return float(objective["assigned_points"])
    if "expected_points" in objective and objective["expected_points"] is not None:
        return float(objective["expected_points"])
    if objective.get("target_weight") is not None:
        return float(objective["target_weight"]) * 100
    evidences = objective.get("evidence", [])
    if evidences:
        return sum(float(e.get("evidence_weight", 0)) * float(e.get("target_score", 0)) for e in evidences)
    return 0.0


def objective_summary(check: dict[str, Any]) -> dict[str, Any]:
    summary = check.get("grade_summary", {})
    if not summary:
        raise ValueError("attainment check JSON must contain grade_summary")
    return summary


def resolve_overall_method(config: dict[str, Any], check: dict[str, Any], override: str | None = None) -> str:
    raw = (
        override
        or check.get("overall_method")
        or check.get("grade_summary", {}).get("overall_method")
        or config.get("overall_method")
        or "min"
    )
    method = str(raw).strip().lower()
    if method not in {"min", "weighted"}:
        raise ValueError(f"unsupported overall_method: {method!r}")
    return method


def resolve_attainment_decimals(config: dict[str, Any], check: dict[str, Any], override: int | None = None) -> int:
    raw = (
        override
        if override is not None
        else check.get("attainment_decimals")
        or check.get("grade_summary", {}).get("attainment_decimals")
        or config.get("attainment_decimals")
        or 2
    )
    decimals = int(raw)
    if decimals not in (2, 3):
        raise ValueError(f"unsupported attainment_decimals: {decimals!r}")
    return decimals


def resolve_table3_mode(config: dict[str, Any], report: dict[str, Any], override: str | None = None) -> str:
    raw = str(override or report.get("table3_mode") or config.get("table3_mode") or "auto").strip().lower()
    if raw in ("exam", "task"):
        return raw
    if config.get("exam_question_types") or report.get("exam_question_types"):
        return "exam"
    objectives = config.get("objectives", [])
    has_exam = any(obj.get("exam_items") for obj in objectives)
    has_subtasks = any(obj.get("subtasks") or obj.get("assessment_subtasks") or obj.get("task_subtasks") for obj in objectives)
    if has_exam:
        return "exam"
    if has_subtasks:
        return "task"
    return "exam"


def expected_values(objectives: list[dict[str, Any]], report: dict[str, Any]) -> list[float]:
    if "expected_values" in report:
        values = report["expected_values"]
        if isinstance(values, dict):
            return [
                float(values.get(obj["id"], values.get(str(i + 1), report.get("expected_value", 0.7))))
                for i, obj in enumerate(objectives)
            ]
        return [float(v) for v in values]
    default = float(report.get("expected_value", 0.7))
    return [float(obj.get("expected_value", obj.get("expected_attainment", default))) for obj in objectives]


def evidence_source_text(objective: dict[str, Any], report: dict[str, Any]) -> str:
    sources = report.get("evidence_sources", {})
    if isinstance(sources, dict) and objective.get("id") in sources:
        value = sources[objective["id"]]
        if isinstance(value, list):
            return "\n".join(str(item) for item in value)
        return str(value)
    lines = []
    for idx, evidence in enumerate(objective.get("evidence", []), start=1):
        note = evidence.get("source_note") or evidence.get("label") or evidence.get("id", "评价依据")
        lines.append(f"{idx}.{evidence.get('label', evidence.get('id', '评价依据'))}：{note}")
    return "\n".join(lines)


def objective_weight_formula(objective: dict[str, Any]) -> str:
    terms = []
    for evidence in objective.get("evidence", []):
        weight = float(evidence.get("evidence_weight", 0))
        target = float(evidence.get("target_score", 0))
        terms.append(f"{pct_compact(weight, 2)}×{compact(target)}")
    tw = float(objective["target_weight"]) if objective.get("target_weight") is not None else assigned_points(objective) / 100.0
    return f"({' + '.join(terms)})/100={pct_compact(tw, 2)}"


def extract_exam_items(objective: dict[str, Any]) -> list[dict[str, Any]]:
    raw_items = (
        objective.get("exam_items")
        or objective.get("subtasks")
        or objective.get("assessment_subtasks")
        or objective.get("task_subtasks")
        or objective.get("exam_subtasks")
    )
    result: list[dict[str, Any]] = []
    if raw_items:
        for item in raw_items:
            if isinstance(item, dict):
                item_type = str(item.get("type") or "").strip()
                item_name = str(item.get("name") or item.get("label") or item.get("task") or "").strip()
                q_no = str(item.get("question_no") or item.get("questions") or item.get("items") or item_name or "").strip()
                score = float(item.get("score", item.get("points", 0)))
                slot = item.get("slot")
                result.append({"type": item_type, "name": item_name, "question_no": q_no, "score": score, "slot": slot})
            elif isinstance(item, (list, tuple)) and len(item) >= 2:
                result.append({"type": "", "name": str(item[0]), "question_no": str(item[0]), "score": float(item[1]), "slot": None})
        return result
    evidences = objective.get("evidence", [])
    for ev in evidences:
        label = str(ev.get("label", ev.get("id", "评价依据")))
        score = float(ev.get("target_score", ev.get("assigned_points", 0)))
        result.append({"type": label, "name": label, "question_no": label, "score": score, "slot": None})
    return result


def table3_task(objective: dict[str, Any], used_types: list[str] | None = None, *, for_task_mode: bool = False, obj_idx: int = 1) -> str:
    explicit = objective.get("assessment_task") or objective.get("exam_task") or objective.get("task")
    if explicit:
        return str(explicit)
    if for_task_mode:
        return f"课程目标{obj_idx}：\n{objective_title(objective, obj_idx)}"
    if used_types:
        return "、".join(used_types)
    return "期末考核"


def objective_analysis(
    objective: dict[str, Any],
    obj_summary: dict[str, Any],
    expected: float,
    report: dict[str, Any],
    index: int,
    *,
    attainment_decimals: int = 2,
) -> tuple[str, str, str]:
    analyses = report.get("objective_analysis", {})
    if isinstance(analyses, dict):
        row = analyses.get(objective.get("id")) or analyses.get(str(index))
        if isinstance(row, dict):
            return (
                str(row.get("description", row.get("attainment", ""))),
                str(row.get("problem", row.get("problems", ""))),
                str(row.get("improvement", row.get("recommendation", ""))),
            )
    attainment = float(obj_summary["objective_attainment"])
    status = "大于期望值" if attainment > expected else ("达到期望值" if abs(attainment - expected) < 1e-6 else "低于期望值")
    verdict = "目标达成" if attainment >= expected else "目标未达成"
    evidence = obj_summary.get("evidence", [])
    weakest = min(evidence, key=lambda item: float(item.get("attainment", 0))) if evidence else {"label": "相关考核环节"}
    description = f"课程目标{index}达成度为{fmt_att(attainment, attainment_decimals)}，{status}{fmt(expected, 2)}，{verdict}。"
    problem = f"学生在{weakest.get('label', '相关考核环节')}方面的掌握程度相对薄弱，综合应用与细节把握仍需加强。"
    improvement = f"后续教学中针对{weakest.get('label', '薄弱环节')}增加课堂案例拆解、阶梯式练习与过程性反馈指导。"
    return description, problem, improvement


def previous_improvements(report: dict[str, Any]) -> list[tuple[str, str, str]]:
    items = report.get("previous_improvements") or []
    result = []
    for idx, item in enumerate(items, start=1):
        if isinstance(item, dict):
            result.append(
                (
                    str(item.get("problem", f"问题{idx}：上一次考核存在的问题")),
                    str(item.get("measure", item.get("improvement", f"改进措施{idx}：针对问题{idx}采取的教学改进措施"))),
                    str(item.get("effect", f"成效{idx}：问题{idx}教学改进措施的实施效果")),
                )
            )
    if result:
        return result
    return [
        (
            "问题1：核心概念理解与基础训练薄弱",
            "改进措施1：增设课前预习自测清单与课堂典型例题精讲，围绕高频失分知识点布置阶段性巩固练习并及时讲评。",
            "成效1：学生课堂参与度与基础题型正确率有所提升，阶段作业完成质量较上一轮考核更加稳定。",
        ),
        (
            "问题2：综合应用题分析深度不足",
            "改进措施2：将综合考核任务拆解为过程性阶段练习，增加课堂实操演示、专题研讨与期中阶段性反馈指导。",
            "成效2：学生综合任务的规范性与分析完整性明显改善，独立解决复杂问题的能力进一步提高。",
        ),
    ]


def ensure_multi_class_note(doc: Document) -> None:
    if any("同一门课程有多个教学班" in p.text for p in doc.paragraphs):
        return
    t0_el = doc.tables[0]._tbl
    p = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "60")
    spacing.set(qn("w:after"), "60")
    p_pr.append(spacing)
    p.append(p_pr)
    p.append(make_run_element(MULTI_CLASS_NOTE, size_pt=10.5, bold=False))
    t0_el.addnext(p)


def fill_basic_table(
    doc: Document,
    course: dict[str, Any],
    report: dict[str, Any],
    objectives: list[dict[str, Any]],
    expected: list[float],
) -> None:
    write_title_paragraph(doc, course, report)
    write_term_paragraph(doc, course, report)
    write_course_category_paragraph(doc, report)

    table = doc.tables[0]
    fix_table0_column_widths(table)
    set_cell(table, 0, 2, deep_get(report, "open_unit", "department", default=course.get("department", course.get("open_unit", ""))))
    set_cell(table, 0, 6, deep_get(report, "teaching_office", "major", default=course.get("teaching_office", course.get("major", ""))))
    set_cell(table, 1, 2, course.get("name", ""))
    set_cell(table, 1, 6, course.get("teacher", ""))
    set_cell(table, 2, 2, course.get("classes", course.get("class", "")))
    write_assessment_form_cell(table.cell(3, 1), report)
    set_cell(table, 4, 2, deep_get(report, "selected_count", default=course.get("selected_count", "")))
    set_cell(table, 4, 4, deep_get(report, "evaluated_count", default=course.get("evaluated_count", "")))
    if len(set(expected)) == 1:
        expected_text = fmt(expected[0], 2)
    else:
        expected_text = "\n".join(fmt(v, 2) for v in expected)
    set_cell(table, 4, 7, expected_text)
    if len(set(expected)) > 1:
        set_cell_align_and_size(table.cell(4, 7), align="center", size_pt=10.5)
    set_cell(table, 5, 2, report.get("responsible_person", course.get("teacher", "")))
    set_cell(table, 5, 4, report.get("participants", course.get("teacher", "")))
    ensure_multi_class_note(doc)


def fill_objective_method_table(doc: Document, objectives: list[dict[str, Any]]) -> None:
    table = doc.tables[1]
    ensure_simple_body_rows(table, len(objectives) + 1)
    # Prevent mid-row splitting across pages and repeat header row on page break
    for r_idx, tr in enumerate(table._tbl.findall(qn("w:tr"))):
        tr_pr = tr.find(qn("w:trPr"))
        if tr_pr is None:
            tr_pr = OxmlElement("w:trPr")
            tr.insert(0, tr_pr)
        if tr_pr.find(qn("w:cantSplit")) is None:
            tr_pr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0 and tr_pr.find(qn("w:tblHeader")) is None:
            tr_pr.append(OxmlElement("w:tblHeader"))
    for idx, objective in enumerate(objectives, start=1):
        set_cell_with_bold_prefix(table.cell(idx, 0), f"课程目标{idx}：", objective_title(objective, idx), align="left", size_pt=10.5)
        grad_text = str(objective.get("graduation_requirement", "")).strip()
        grad_match = re.match(r"^(毕业要求[^：:]*[：:])(.*)$", grad_text, flags=re.S)
        if grad_match:
            set_cell_with_bold_prefix(table.cell(idx, 1), grad_match.group(1), grad_match.group(2), align="left", size_pt=10.5)
        else:
            set_cell_with_bold_prefix(table.cell(idx, 1), "", grad_text, align="left", size_pt=10.5)
        content = objective.get("assessment_content") or objective.get("content") or f"围绕课程目标{idx}开展相关教学内容与考核。"
        method = objective.get("assessment_method") or "\n".join(str(e.get("label", e.get("id", ""))) for e in objective.get("evidence", []))
        set_cell_with_bold_prefix(table.cell(idx, 2), "", str(content), align="left", size_pt=10.5)
        set_cell_with_bold_prefix(table.cell(idx, 3), "", str(method), align="center", size_pt=10.5)


def compute_table3_widths(num_pairs: int, *, mode: str) -> list[int]:
    """Compute exact fixed column widths totaling 12472 dxa for any number of pairs."""
    total_w = 12472
    if mode == "task" and num_pairs == 3:
        return list(TABLE3_TASK_WIDTHS)
    base_left = [800, 1800, 640] if mode == "task" else [760, 1180, 680]
    rem = total_w - sum(base_left)
    score_w = max(520, min(680, int(rem / (num_pairs * 3))))
    name_w = (rem - score_w * num_pairs) // num_pairs
    widths = list(base_left)
    for i in range(num_pairs):
        w_n = name_w
        if i == num_pairs - 1:
            w_n = total_w - sum(widths) - score_w
        widths.extend([w_n, score_w])
    return widths


def build_exam_mode_table3_element(
    col_types: list[str],
    objectives: list[dict[str, Any]],
    all_items: list[list[dict[str, Any]]],
    *,
    has_typed_items: bool,
    explicit_types: Any,
):
    """Build a dynamic fixed-layout exam-distribution Table 3 for >5 question types."""
    num_pairs = max(5, len(col_types))
    widths = compute_table3_widths(num_pairs, mode="exam")
    total_w = sum(widths)

    tbl = OxmlElement("w:tbl")
    tbl_pr = OxmlElement("w:tblPr")
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(total_w))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tbl_pr.append(jc)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000")
        borders.append(b)
    tbl_pr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)
    cell_mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", "40"), ("bottom", "40"), ("left", "50"), ("right", "50")):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), val)
        m.set(qn("w:type"), "dxa")
        cell_mar.append(m)
    tbl_pr.append(cell_mar)
    tbl.append(tbl_pr)

    tbl_grid = OxmlElement("w:tblGrid")
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        tbl_grid.append(gc)
    tbl.append(tbl_grid)

    # Row 0
    tr0 = OxmlElement("w:tr")
    tr0_pr = OxmlElement("w:trPr")
    tr0_pr.append(OxmlElement("w:cantSplit"))
    tr0_pr.append(OxmlElement("w:tblHeader"))
    tr0.append(tr0_pr)
    for ci, lbl in enumerate(["目标", "考核题型", "考分分布"]):
        tr0.append(make_cell_element(lbl, width_dxa=widths[ci], align="center", size_pt=9.5, bold=True, v_merge="restart"))
    for p_idx in range(num_pairs):
        hdr = col_types[p_idx] if p_idx < len(col_types) else ""
        pw = widths[3 + p_idx * 2] + widths[4 + p_idx * 2]
        tr0.append(make_cell_element(hdr, width_dxa=pw, align="center", size_pt=9.0, bold=True, grid_span=2))
    tbl.append(tr0)

    # Row 1
    tr1 = OxmlElement("w:tr")
    tr1_pr = OxmlElement("w:trPr")
    tr1_pr.append(OxmlElement("w:cantSplit"))
    tr1_pr.append(OxmlElement("w:tblHeader"))
    tr1.append(tr1_pr)
    for ci in range(3):
        tr1.append(make_cell_element("", width_dxa=widths[ci], v_merge="continue"))
    for p_idx in range(num_pairs):
        tr1.append(make_cell_element("题号", width_dxa=widths[3 + p_idx * 2], align="center", size_pt=9.0, bold=True))
        tr1.append(make_cell_element("分值", width_dxa=widths[4 + p_idx * 2], align="center", size_pt=9.0, bold=True))
    tbl.append(tr1)

    col_totals = [0.0] * num_pairs
    grand_total = 0.0
    for obj_idx, (objective, items) in enumerate(zip(objectives, all_items), start=1):
        slot_q: list[list[str]] = [[] for _ in range(num_pairs)]
        slot_s: list[float] = [0.0] * num_pairs
        used_types: list[str] = []
        if has_typed_items or (isinstance(explicit_types, list) and explicit_types):
            for it in items:
                t = it["type"]
                if t in col_types:
                    slot = col_types.index(t)
                else:
                    continue
                if t and t not in used_types:
                    used_types.append(t)
                if it["question_no"]:
                    slot_q[slot].append(it["question_no"])
                slot_s[slot] += it["score"]
        else:
            for slot, it in enumerate(items[:num_pairs]):
                if it["name"] and it["name"] not in used_types:
                    used_types.append(it["name"])
                slot_q[slot].append(it["question_no"] or it["name"])
                slot_s[slot] += it["score"]

        row_score = float(objective["task_score"]) if objective.get("task_score") is not None else sum(slot_s)
        grand_total += row_score
        tr = OxmlElement("w:tr")
        tr_pr = OxmlElement("w:trPr")
        tr_pr.append(OxmlElement("w:cantSplit"))
        tr.append(tr_pr)
        tr.append(make_cell_element(f"课程目标{obj_idx}", width_dxa=widths[0], align="center", size_pt=9.5))
        tr.append(make_cell_element(table3_task(objective, used_types), width_dxa=widths[1], align="center", size_pt=9.0))
        tr.append(make_cell_element(compact(row_score), width_dxa=widths[2], align="center", size_pt=9.5))
        for p_idx in range(num_pairs):
            if slot_q[p_idx] or slot_s[p_idx] > 0:
                tr.append(make_cell_element("\n".join(slot_q[p_idx]), width_dxa=widths[3 + p_idx * 2], align="center", size_pt=9.0))
                tr.append(make_cell_element(compact(slot_s[p_idx]), width_dxa=widths[4 + p_idx * 2], align="center", size_pt=9.0))
                col_totals[p_idx] += slot_s[p_idx]
            else:
                tr.append(make_cell_element("", width_dxa=widths[3 + p_idx * 2], align="center", size_pt=9.0))
                tr.append(make_cell_element("", width_dxa=widths[4 + p_idx * 2], align="center", size_pt=9.0))
        tbl.append(tr)

    tr_tot = OxmlElement("w:tr")
    tr_tot_pr = OxmlElement("w:trPr")
    tr_tot_pr.append(OxmlElement("w:cantSplit"))
    tr_tot.append(tr_tot_pr)
    tr_tot.append(make_cell_element("合计", width_dxa=widths[0] + widths[1], align="center", size_pt=9.5, bold=True, grid_span=2))
    tr_tot.append(make_cell_element(compact(grand_total), width_dxa=widths[2], align="center", size_pt=9.5, bold=True))
    for p_idx in range(num_pairs):
        tr_tot.append(make_cell_element("", width_dxa=widths[3 + p_idx * 2], align="center", size_pt=9.0))
        tr_tot.append(
            make_cell_element(
                compact(col_totals[p_idx]) if col_totals[p_idx] > 0 else "",
                width_dxa=widths[4 + p_idx * 2],
                align="center",
                size_pt=9.5,
                bold=True,
            )
        )
    tbl.append(tr_tot)
    return tbl


def build_task_mode_table3_element(
    config: dict[str, Any],
    report: dict[str, Any],
    objectives: list[dict[str, Any]],
):
    """Build a fixed-layout 2026.12.24 task-distribution Table 3 (9 cols for <=3 subtasks,
    expanding dynamically to 3 + 2*K cols when >3 subtasks are supplied)."""
    explicit_headers = config.get("task_subtask_headers") or report.get("task_subtask_headers") or []
    all_items = [extract_exam_items(obj) for obj in objectives]
    max_slot = max(
        [3, len(explicit_headers)]
        + [int(it["slot"]) for items in all_items for it in items if it.get("slot") is not None]
        + [len(items) for items in all_items]
    )
    subtask_headers = [str(h).strip() for h in explicit_headers]
    while len(subtask_headers) < max_slot:
        subtask_headers.append(f"子任务{len(subtask_headers) + 1}")
    num_slots = len(subtask_headers)
    widths = compute_table3_widths(num_slots, mode="task")

    tbl = OxmlElement("w:tbl")
    total_w = sum(widths)

    tbl_pr = OxmlElement("w:tblPr")
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(total_w))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tbl_pr.append(jc)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000")
        borders.append(b)
    tbl_pr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)
    cell_mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", "50"), ("bottom", "50"), ("left", "60"), ("right", "60")):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), val)
        m.set(qn("w:type"), "dxa")
        cell_mar.append(m)
    tbl_pr.append(cell_mar)
    tbl.append(tbl_pr)

    tbl_grid = OxmlElement("w:tblGrid")
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        tbl_grid.append(gc)
    tbl.append(tbl_grid)

    # Row 0: top header
    tr0 = OxmlElement("w:tr")
    tr0_pr = OxmlElement("w:trPr")
    tr0_pr.append(OxmlElement("w:cantSplit"))
    tr0_pr.append(OxmlElement("w:tblHeader"))
    tr0.append(tr0_pr)
    tr0.append(make_cell_element("目标", width_dxa=widths[0], align="center", size_pt=10.0, bold=True, v_merge="restart"))
    tr0.append(make_cell_element("考核任务", width_dxa=widths[1], align="center", size_pt=10.0, bold=True, v_merge="restart"))
    tr0.append(make_cell_element("考分分布", width_dxa=widths[2], align="center", size_pt=10.0, bold=True, v_merge="restart"))
    for s_idx, hdr in enumerate(subtask_headers):
        pair_w = widths[3 + s_idx * 2] + widths[4 + s_idx * 2]
        tr0.append(make_cell_element(hdr, width_dxa=pair_w, align="center", size_pt=9.5, bold=True, grid_span=2))
    tbl.append(tr0)

    # Row 1: sub-header
    tr1 = OxmlElement("w:tr")
    tr1_pr = OxmlElement("w:trPr")
    tr1_pr.append(OxmlElement("w:cantSplit"))
    tr1_pr.append(OxmlElement("w:tblHeader"))
    tr1.append(tr1_pr)
    for ci in range(3):
        tr1.append(make_cell_element("", width_dxa=widths[ci], v_merge="continue"))
    for s_idx in range(num_slots):
        l_name = "名称" if s_idx == 0 else "题号/名称"
        tr1.append(make_cell_element(l_name, width_dxa=widths[3 + s_idx * 2], align="center", size_pt=9.5, bold=True))
        tr1.append(make_cell_element("分值", width_dxa=widths[4 + s_idx * 2], align="center", size_pt=9.5, bold=True))
    tbl.append(tr1)

    slot_totals = [0.0] * num_slots
    grand_total = 0.0
    for obj_idx, (objective, items) in enumerate(zip(objectives, all_items), start=1):
        slots_text: list[list[str]] = [[] for _ in range(num_slots)]
        slots_score = [0.0] * num_slots
        next_free = 0
        for it in items:
            if it.get("slot") is not None:
                slot_idx = max(0, min(num_slots - 1, int(it["slot"]) - 1))
            elif it.get("type") in subtask_headers:
                slot_idx = subtask_headers.index(it["type"])
            else:
                slot_idx = min(next_free, num_slots - 1)
                next_free += 1
            desc = it["name"] or it["question_no"] or it["type"]
            if desc:
                slots_text[slot_idx].append(desc)
            slots_score[slot_idx] += float(it["score"])

        row_score = float(objective["task_score"]) if objective.get("task_score") is not None else sum(slots_score)
        grand_total += row_score

        tr = OxmlElement("w:tr")
        tr_pr = OxmlElement("w:trPr")
        tr_pr.append(OxmlElement("w:cantSplit"))
        tr.append(tr_pr)
        tr.append(make_cell_element(f"课程目标{obj_idx}", width_dxa=widths[0], align="center", size_pt=9.5))
        tr.append(
            make_cell_element(
                table3_task(objective, for_task_mode=True, obj_idx=obj_idx),
                width_dxa=widths[1],
                align="left",
                size_pt=9.0,
            )
        )
        tr.append(make_cell_element(compact(row_score), width_dxa=widths[2], align="center", size_pt=9.5))
        for s_idx in range(num_slots):
            txt = "\n".join(slots_text[s_idx])
            sc = compact(slots_score[s_idx]) if slots_score[s_idx] > 0 else ""
            if slots_score[s_idx] > 0:
                slot_totals[s_idx] += slots_score[s_idx]
            tr.append(make_cell_element(txt, width_dxa=widths[3 + s_idx * 2], align="left", size_pt=9.0))
            tr.append(make_cell_element(sc, width_dxa=widths[4 + s_idx * 2], align="center", size_pt=9.5))
        tbl.append(tr)

    # Total row
    tr_tot = OxmlElement("w:tr")
    tr_tot_pr = OxmlElement("w:trPr")
    tr_tot_pr.append(OxmlElement("w:cantSplit"))
    tr_tot.append(tr_tot_pr)
    tr_tot.append(make_cell_element("合计", width_dxa=widths[0] + widths[1], align="center", size_pt=9.5, bold=True, grid_span=2))
    tr_tot.append(make_cell_element(compact(grand_total), width_dxa=widths[2], align="center", size_pt=9.5, bold=True))
    for s_idx in range(num_slots):
        tr_tot.append(make_cell_element("", width_dxa=widths[3 + s_idx * 2], align="center", size_pt=9.5))
        tr_tot.append(
            make_cell_element(
                compact(slot_totals[s_idx]) if slot_totals[s_idx] > 0 else "",
                width_dxa=widths[4 + s_idx * 2],
                align="center",
                size_pt=9.5,
                bold=True,
            )
        )
    tbl.append(tr_tot)
    return tbl


def fill_task_distribution_table(
    doc: Document,
    config: dict[str, Any],
    report: dict[str, Any],
    objectives: list[dict[str, Any]],
    *,
    table3_mode: str,
) -> None:
    # Update Section 3 heading according to mode
    sec3_para = find_paragraph(doc, lambda p: p.text.strip().startswith("三、课程目标期末考试"))
    if table3_mode == "task":
        if sec3_para is not None:
            rpr = first_run_rpr(sec3_para)
            clear_paragraph_runs(sec3_para)
            run = sec3_para.add_run("三、课程目标期末考试考核任务分布")
            if rpr is not None:
                run._r.insert(0, deepcopy(rpr))
        t2_el = doc.tables[2]._tbl
        if not any(p.text.strip() == "课程目标期末考试考核任务分布表" for p in doc.paragraphs):
            cap_p = OxmlElement("w:p")
            p_pr = OxmlElement("w:pPr")
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            p_pr.append(jc)
            p_pr.append(OxmlElement("w:keepNext"))
            cap_p.append(p_pr)
            cap_p.append(make_run_element("课程目标期末考试考核任务分布表", size_pt=11.0, bold=True))
            t2_el.addprevious(cap_p)
        new_tbl = build_task_mode_table3_element(config, report, objectives)
        t2_el.getparent().replace(t2_el, new_tbl)
        return

    # Exam mode: 13 cols for <=5 question types; dynamic 3 + 2*K cols for >5 question types
    explicit_types = config.get("exam_question_types") or report.get("exam_question_types")
    all_items = [extract_exam_items(obj) for obj in objectives]
    has_typed_items = any(it["type"] for items in all_items for it in items)

    col_types: list[str] = []
    if isinstance(explicit_types, list) and explicit_types:
        col_types = [str(t).strip() for t in explicit_types if str(t).strip()]
    if has_typed_items:
        for items in all_items:
            for it in items:
                t = it["type"]
                if t and t not in col_types:
                    col_types.append(t)
    if not col_types:
        max_subs = max((len(items) for items in all_items), default=0)
        col_types = [f"考核项目{i + 1}" for i in range(max_subs)]

    if len(col_types) > 5:
        t2_el = doc.tables[2]._tbl
        new_tbl = build_exam_mode_table3_element(
            col_types,
            objectives,
            all_items,
            has_typed_items=has_typed_items,
            explicit_types=explicit_types,
        )
        t2_el.getparent().replace(t2_el, new_tbl)
        return

    table = doc.tables[2]
    max_cols = max(len(r.cells) for r in table.rows)
    if max_cols >= 13:
        ensure_rows_before_summary(table, len(objectives) + 3, header_rows=2)
        for pair_idx in range(5):
            header_label = col_types[pair_idx] if pair_idx < len(col_types) else ""
            set_cell(table, 0, 3 + pair_idx * 2, header_label)

        col_totals = [0.0] * 5
        grand_total = 0.0
        for obj_idx, (objective, items) in enumerate(zip(objectives, all_items), start=1):
            row_idx = obj_idx + 1
            slot_q: list[list[str]] = [[] for _ in range(5)]
            slot_s: list[float] = [0.0] * 5
            used_types: list[str] = []

            if has_typed_items or (isinstance(explicit_types, list) and explicit_types):
                for it in items:
                    t = it["type"]
                    if t in col_types:
                        slot = col_types.index(t)
                    else:
                        continue
                    if t and t not in used_types:
                        used_types.append(t)
                    if it["question_no"]:
                        slot_q[slot].append(it["question_no"])
                    slot_s[slot] += it["score"]
            else:
                for slot, it in enumerate(items[:5]):
                    if it["name"] and it["name"] not in used_types:
                        used_types.append(it["name"])
                    slot_q[slot].append(it["question_no"] or it["name"])
                    slot_s[slot] += it["score"]

            row_score = float(objective["task_score"]) if objective.get("task_score") is not None else sum(slot_s)
            grand_total += row_score

            set_cell(table, row_idx, 0, f"课程目标{obj_idx}")
            set_cell(table, row_idx, 1, table3_task(objective, used_types))
            set_cell(table, row_idx, 2, compact(row_score))
            for pair_idx in range(5):
                q_col = 3 + pair_idx * 2
                s_col = q_col + 1
                if slot_q[pair_idx] or slot_s[pair_idx] > 0:
                    set_cell(table, row_idx, q_col, "\n".join(slot_q[pair_idx]))
                    set_cell(table, row_idx, s_col, compact(slot_s[pair_idx]))
                    col_totals[pair_idx] += slot_s[pair_idx]
                else:
                    set_cell(table, row_idx, q_col, "")
                    set_cell(table, row_idx, s_col, "")

        total_row = len(table.rows) - 1
        set_cell(table, total_row, 0, "合计")
        set_cell(table, total_row, 2, compact(grand_total))
        for pair_idx in range(5):
            set_cell(table, total_row, 3 + pair_idx * 2, "")
            set_cell(table, total_row, 4 + pair_idx * 2, compact(col_totals[pair_idx]) if col_totals[pair_idx] > 0 else "")


def build_table4_note_text(grade_summary: dict[str, Any], report: dict[str, Any]) -> str:
    if report.get("table4_note"):
        return str(report["table4_note"]).strip()
    shared = grade_summary.get("shared_assessments") or []
    if not shared:
        return ""
    lines = []
    for idx, item in enumerate(shared, start=1):
        allocs = item.get("allocations") or []
        if len(allocs) <= 1:
            continue
        obj_nums = "、".join(str(a["objective_index"]) for a in allocs)
        scores = "、".join(f"{compact(float(a['target_score']))}分" for a in allocs)
        amax = compact(float(item["assessment_max"]))
        lines.append(
            f"注释{idx}：{item['label']}自身满分为{amax}分且只有一个总评分，"
            f"按课程目标{obj_nums}在该考核方式中的占比比例划分分值，分别为{scores}，"
            f"合计为{amax}分；因各课程目标共用同一总评分，故其达成值相等。"
        )
    return "\n".join(lines)


def fill_attainment_result_table(
    doc: Document,
    objectives: list[dict[str, Any]],
    grade_summary: dict[str, Any],
    report: dict[str, Any],
    *,
    overall_method: str,
    attainment_decimals: int,
) -> None:
    table = doc.tables[3]
    max_cols = max(len(r.cells) for r in table.rows)
    objective_summaries = grade_summary["objectives"]
    overall = float(grade_summary["overall_attainment"])

    if max_cols >= 10:
        # 2026.12.24 10-column layout: Row 0 merged title, Row 1 column headers, body rows, final summary row
        evidence_rows = sum(len(objective.get("evidence", [])) for objective in objectives)
        ensure_rows_before_summary(table, evidence_rows + 3, header_rows=2)
        clear_table_vertical_merges(table, start_row=2, end_row=len(table.rows) - 1)

        if overall_method == "weighted":
            set_cell(table, 1, 0, "课程目标（目标权重）")
        else:
            set_cell(table, 1, 0, "课程目标")
        set_cell_align_and_size(table.cell(1, 0), align="center", size_pt=9.0, bold=True)

        row_idx = 2
        for obj_idx, objective in enumerate(objectives, start=1):
            obj_id = objective["id"]
            obj_summary = objective_summaries[obj_id]
            ev_list = obj_summary.get("evidence", [])
            attainment_terms = [
                f"{pct_display(float(item['evidence_weight']), attainment_decimals)}×{fmt_att(float(item['attainment']), attainment_decimals)}"
                for item in ev_list
            ]
            target_attainment_text = (
                f"{fmt_att(float(obj_summary['objective_attainment']), attainment_decimals)}\n"
                f"（{'+'.join(attainment_terms)}）"
            )
            basis_text = evidence_source_text(objective, report)
            start_row = row_idx
            for ev in ev_list:
                cs = ev.get("course_share")
                cs_text = pct_display(float(cs), attainment_decimals) if cs is not None else "—"
                ew_text = pct_display(float(ev["evidence_weight"]), attainment_decimals)
                amax_text = compact(float(ev.get("assessment_max", ev.get("raw_max", ev["target_score"]))))
                tscore_text = compact(float(ev["target_score"]))
                avg_text = fmt(float(ev["average_actual"]), 2)
                att_text = fmt_att(float(ev["attainment"]), attainment_decimals)

                set_cell(table, row_idx, 2, ev.get("label", ev.get("id", "")))
                set_cell(table, row_idx, 3, cs_text)
                set_cell(table, row_idx, 4, ew_text)
                set_cell(table, row_idx, 5, amax_text)
                set_cell(table, row_idx, 6, tscore_text)
                set_cell(table, row_idx, 7, avg_text)
                set_cell(table, row_idx, 8, att_text)
                for col_i in range(2, 9):
                    set_cell_align_and_size(table.cell(row_idx, col_i), align="center", size_pt=9.5, bold=False)
                row_idx += 1

            end_row = row_idx - 1
            col0_text = (
                f"课程目标{obj_idx}\n{objective_weight_formula(objective)}"
                if overall_method == "weighted"
                else f"课程目标{obj_idx}"
            )
            merge_vertical_block(table, start_row, end_row, 0, col0_text)
            set_cell_align_and_size(table.cell(start_row, 0), align="center", size_pt=9.5, bold=False)
            merge_vertical_block(table, start_row, end_row, 1, basis_text)
            set_cell_align_and_size(table.cell(start_row, 1), align="left", size_pt=9.5, bold=False)
            merge_vertical_block(table, start_row, end_row, 9, target_attainment_text)
            set_cell_align_and_size(table.cell(start_row, 9), align="center", size_pt=9.0, bold=False)

        if overall_method == "weighted":
            overall_formula = " + ".join(
                f"{fmt(float(objective['target_weight']), 2)}×{fmt_att(float(objective_summaries[objective['id']]['objective_attainment']), attainment_decimals)}"
                for objective in objectives
            )
            overall_text = f"整体课程目标达成值（各个目标：目标权重×目标达成评价值之和）={overall_formula}={fmt_att(overall, attainment_decimals)}"
        else:
            overall_text = f"整体课程目标达成值（按照木桶理论，取达成的最小值）={fmt_att(overall, attainment_decimals)}"

        set_cell(table, len(table.rows) - 1, 0, overall_text)
        set_cell_align_and_size(table.cell(len(table.rows) - 1, 0), align="center", size_pt=10.0, bold=True)

        # Insert 注释1 right after Table 3 when applicable
        note_text = build_table4_note_text(grade_summary, report)
        if note_text:
            t3_el = table._tbl
            note_p = OxmlElement("w:p")
            p_pr = OxmlElement("w:pPr")
            spacing = OxmlElement("w:spacing")
            spacing.set(qn("w:before"), "60")
            spacing.set(qn("w:after"), "60")
            p_pr.append(spacing)
            note_p.append(p_pr)
            for idx_l, line in enumerate(note_text.split("\n")):
                if idx_l > 0:
                    br_r = OxmlElement("w:r")
                    br_r.append(OxmlElement("w:br"))
                    note_p.append(br_r)
                note_p.append(make_run_element(line, size_pt=9.5, bold=False))
            t3_el.addnext(note_p)
        return

    # Backward-compatible 8-column Table 4
    evidence_rows = sum(len(objective.get("evidence", [])) for objective in objectives)
    ensure_rows_before_summary(table, evidence_rows + 2, header_rows=1)
    clear_table_vertical_merges(table, start_row=1, end_row=len(table.rows) - 1)

    if overall_method == "weighted":
        set_cell(table, 0, 0, "课程目标（目标权重：各评价依据权重*目标分值之和/100）")
    else:
        set_cell(table, 0, 0, "课程目标")

    row_idx = 1
    for obj_idx, objective in enumerate(objectives, start=1):
        obj_id = objective["id"]
        obj_summary = objective_summaries[obj_id]
        attainment_terms = [
            f"{pct_display(float(item['evidence_weight']), attainment_decimals)}×{fmt_att(float(item['attainment']), attainment_decimals)}"
            for item in obj_summary.get("evidence", [])
        ]
        target_attainment_text = f"{fmt_att(float(obj_summary['objective_attainment']), attainment_decimals)}\n({' + '.join(attainment_terms)})"
        basis_text = evidence_source_text(objective, report)
        start_row = row_idx
        for evidence in obj_summary.get("evidence", []):
            set_cell(table, row_idx, 2, evidence.get("label", evidence.get("id", "")))
            set_cell(table, row_idx, 3, pct_display(float(evidence["evidence_weight"]), attainment_decimals))
            set_cell(table, row_idx, 4, compact(float(evidence["target_score"])))
            set_cell(table, row_idx, 5, fmt(float(evidence["average_actual"]), 2))
            set_cell(table, row_idx, 6, fmt_att(float(evidence["attainment"]), attainment_decimals))
            for col_i in range(2, 7):
                set_cell_align_and_size(table.cell(row_idx, col_i), align="center", size_pt=12, bold=False)
            row_idx += 1
        end_row = row_idx - 1
        col0_text = (
            f"课程目标{obj_idx}\n{objective_weight_formula(objective)}"
            if overall_method == "weighted"
            else f"课程目标{obj_idx}"
        )
        merge_vertical_block(table, start_row, end_row, 0, col0_text)
        set_cell_align_and_size(table.cell(start_row, 0), align="center", size_pt=12, bold=False)
        merge_vertical_block(table, start_row, end_row, 1, basis_text)
        set_cell_align_and_size(table.cell(start_row, 1), align="left", size_pt=12, bold=False)
        merge_vertical_block(table, start_row, end_row, 7, target_attainment_text)
        set_cell_align_and_size(table.cell(start_row, 7), align="center", size_pt=10.5, bold=False)

    if overall_method == "weighted":
        overall_formula = " + ".join(
            f"{fmt(float(objective['target_weight']), 2)}×{fmt_att(float(objective_summaries[objective['id']]['objective_attainment']), attainment_decimals)}"
            for objective in objectives
        )
        overall_text = f"整体课程目标达成值（各个目标：目标权重×目标达成评价值之和）={overall_formula}={fmt_att(overall, attainment_decimals)}"
    else:
        overall_text = f"整体课程目标达成值（按照木桶理论，取达成的最小值）={fmt_att(overall, attainment_decimals)}"

    set_cell(table, len(table.rows) - 1, 0, overall_text)


def fill_analysis_table(
    doc: Document,
    objectives: list[dict[str, Any]],
    grade_summary: dict[str, Any],
    expected: list[float],
    report: dict[str, Any],
    *,
    attainment_decimals: int,
) -> None:
    table = doc.tables[4]
    ensure_simple_body_rows(table, len(objectives) + 1)
    objective_summaries = grade_summary["objectives"]
    for idx, objective in enumerate(objectives, start=1):
        description, problem, improvement = objective_analysis(
            objective,
            objective_summaries[objective["id"]],
            expected[idx - 1],
            report,
            idx,
            attainment_decimals=attainment_decimals,
        )
        set_cell(table, idx, 0, f"课程目标{idx}")
        set_cell(table, idx, 1, description)
        set_cell(table, idx, 2, problem)
        set_cell(table, idx, 3, improvement)


def fill_previous_improvement_table(doc: Document, report: dict[str, Any]) -> None:
    items = previous_improvements(report)
    max_prob_len = max((len(p.strip()) for p, _, _ in items), default=0)
    col0_w = 2150 if max_prob_len > 24 else 1600
    normalize_section5_tables(doc.tables[4], doc.tables[5], col0_width=col0_w)
    table = doc.tables[5]
    target_rows = max(2, len(items) * 2)
    clear_table_vertical_merges(table)
    ensure_simple_body_rows(table, target_rows, header_rows=0)
    normalize_section5_tables(doc.tables[4], table, col0_width=col0_w)
    prob_align = "left" if max_prob_len > 24 else "center"
    prob_size = 10.5 if max_prob_len > 24 else 12.0
    body_size = 10.5 if max_prob_len > 24 else 12.0
    for idx, (problem, measure, effect) in enumerate(items, start=1):
        row = (idx - 1) * 2
        merge_vertical_block(table, row, row + 1, 0, problem)
        set_cell_align_and_size(table.cell(row, 0), align=prob_align, size_pt=prob_size, bold=False)
        set_cell(table, row, 1, measure)
        set_cell_align_and_size(table.cell(row, 1), align="left", size_pt=body_size, bold=False)
        # Keep each merged Problem+Measure row glued with its Effect row on the same page
        for col_i in (0, 1):
            for p in table.cell(row, col_i).paragraphs:
                p.paragraph_format.keep_with_next = True
        set_cell(table, row + 1, 1, effect)
        set_cell_align_and_size(table.cell(row + 1, 1), align="left", size_pt=body_size, bold=False)


def set_cache_points(cache, values: list[str], *, format_code: str | None = None) -> None:
    if format_code is not None:
        fc = cache.find(f"{{{CHART_NS}}}formatCode")
        if fc is None:
            fc = etree.Element(f"{{{CHART_NS}}}formatCode")
            cache.insert(0, fc)
        fc.text = format_code
    for child in list(cache):
        if child.tag in {f"{{{CHART_NS}}}ptCount", f"{{{CHART_NS}}}pt"}:
            cache.remove(child)
    pt_count = etree.SubElement(cache, f"{{{CHART_NS}}}ptCount")
    pt_count.set("val", str(len(values)))
    for idx, value in enumerate(values):
        pt = etree.SubElement(cache, f"{{{CHART_NS}}}pt")
        pt.set("idx", str(idx))
        v = etree.SubElement(pt, f"{{{CHART_NS}}}v")
        v.text = value


def patch_chart_xml(
    xml_bytes: bytes,
    categories: list[str],
    attainments: list[float],
    expected: list[float],
    *,
    attainment_decimals: int = 2,
) -> bytes:
    root = etree.fromstring(xml_bytes)
    for external_data in root.xpath(".//c:externalData", namespaces=NS):
        external_data.getparent().remove(external_data)

    # Ensure y-axis covers 0..1.0 cleanly (never clipped at 0.65..0.85)
    for scaling in root.xpath(".//c:valAx/c:scaling", namespaces=NS):
        for tag in ("min", "max"):
            el = scaling.find(f"{{{CHART_NS}}}{tag}")
            if el is None:
                el = etree.SubElement(scaling, f"{{{CHART_NS}}}{tag}")
            el.set("val", "0" if tag == "min" else "1.0")

    att_fmt = "0.000" if attainment_decimals == 3 else "0.00"
    series_names = ["达成度", "期望值"]
    series_values = [[fmt_att(value, attainment_decimals) for value in attainments], [fmt(value, 2) for value in expected]]
    series_formats = [att_fmt, "0.00"]
    last_row = len(categories) + 1
    cat_ref = f"柱状图!$A$2:$A${last_row}"
    val_refs = [f"柱状图!$B$2:$B${last_row}", f"柱状图!$C$2:$C${last_row}"]

    for idx, ser in enumerate(root.xpath(".//c:ser", namespaces=NS)):
        str_cache = ser.find(".//c:tx//c:strCache", namespaces=NS)
        if str_cache is not None:
            set_cache_points(str_cache, [series_names[idx] if idx < len(series_names) else f"系列{idx + 1}"])
        cat_f = ser.find(".//c:cat//c:f", namespaces=NS)
        if cat_f is not None:
            cat_f.text = cat_ref
        cat_cache = ser.find(".//c:cat//c:strCache", namespaces=NS)
        if cat_cache is not None:
            set_cache_points(cat_cache, categories)
        val_f = ser.find(".//c:val//c:f", namespaces=NS)
        if val_f is not None and idx < len(val_refs):
            val_f.text = val_refs[idx]
        num_cache = ser.find(".//c:val//c:numCache", namespaces=NS)
        if num_cache is not None:
            set_cache_points(
                num_cache,
                series_values[idx] if idx < len(series_values) else [fmt_att(0.0, attainment_decimals)] * len(categories),
                format_code=series_formats[idx] if idx < len(series_formats) else att_fmt,
            )

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def patch_chart_rels(xml_bytes: bytes) -> bytes:
    root = etree.fromstring(xml_bytes)
    for rel in list(root):
        rel_type = rel.get("Type", "")
        target_mode = rel.get("TargetMode", "")
        if "oleObject" in rel_type or target_mode == "External":
            root.remove(rel)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def replace_zip_parts(docx_path: Path, replacements: dict[str, bytes]) -> None:
    temp_path = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in replacements:
                data = replacements[item.filename]
            zout.writestr(item, data)
    temp_path.replace(docx_path)


def patch_package(
    docx_path: Path,
    detail_image: Path | None,
    categories: list[str],
    attainments: list[float],
    expected: list[float],
    *,
    attainment_decimals: int = 2,
) -> None:
    replacements: dict[str, bytes] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        if "word/charts/chart1.xml" in names:
            replacements["word/charts/chart1.xml"] = patch_chart_xml(
                zf.read("word/charts/chart1.xml"),
                categories,
                attainments,
                expected,
                attainment_decimals=attainment_decimals,
            )
        if "word/charts/_rels/chart1.xml.rels" in names:
            replacements["word/charts/_rels/chart1.xml.rels"] = patch_chart_rels(
                zf.read("word/charts/_rels/chart1.xml.rels")
            )
        if detail_image is not None:
            image_names = [n for n in zf.namelist() if n.startswith("word/media/") and n.lower().endswith(".png")]
            if image_names:
                replacements[image_names[0]] = detail_image.read_bytes()
    if replacements:
        replace_zip_parts(docx_path, replacements)


def document_xml(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return zf.read("word/document.xml").decode("utf-8", errors="ignore")


def render_report(
    *,
    config: dict[str, Any],
    check: dict[str, Any],
    metadata: dict[str, Any],
    template: Path,
    detail_image: Path | None,
    output: Path,
    overall_method: str | None = None,
    attainment_decimals: int | None = None,
    table3_mode: str | None = None,
) -> None:
    if not template.exists():
        raise FileNotFoundError(template)
    if detail_image is not None and not detail_image.exists():
        raise FileNotFoundError(detail_image)

    course = config.get("course", {})
    objectives = config.get("objectives", [])
    if not objectives:
        raise ValueError("config must contain at least one objective")
    if check.get("warnings"):
        raise ValueError(f"attainment check still has warnings: {check['warnings']}")
    summary = objective_summary(check)
    method = resolve_overall_method(config, check, overall_method)
    decimals = resolve_attainment_decimals(config, check, attainment_decimals)
    report = {**config.get("report", {}), **metadata.get("report", {}), **metadata}
    t3_mode = resolve_table3_mode(config, report, table3_mode)
    expected = expected_values(objectives, report)
    if len(expected) != len(objectives):
        raise ValueError("expected_values length must match objectives length")

    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, output)
    doc = Document(output)
    fill_basic_table(doc, course, report, objectives, expected)
    fill_objective_method_table(doc, objectives)
    fill_task_distribution_table(doc, config, report, objectives, table3_mode=t3_mode)
    fill_attainment_result_table(
        doc,
        objectives,
        summary,
        report,
        overall_method=method,
        attainment_decimals=decimals,
    )
    fill_analysis_table(doc, objectives, summary, expected, report, attainment_decimals=decimals)
    fill_previous_improvement_table(doc, report)
    apply_pagination_rules(doc)

    title_str = report_title(course, report, doc.paragraphs[0].text if doc.paragraphs else "")
    doc.core_properties.title = f"{course.get('name', '')}{title_str}"
    doc.core_properties.subject = "course-attainment-report"
    doc.core_properties.author = str(course.get("teacher", ""))
    doc.core_properties.last_modified_by = ""
    doc.save(output)

    categories = [f"课程目标{idx}" for idx in range(1, len(objectives) + 1)]
    attainments = [float(summary["objectives"][obj["id"]]["objective_attainment"]) for obj in objectives]
    patch_package(output, detail_image, categories, attainments, expected, attainment_decimals=decimals)

    xml = document_xml(output)
    placeholders = re.findall(r"【[^】]+】", xml)
    if placeholders:
        raise ValueError(f"rendered report still contains placeholders: {sorted(set(placeholders))}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=Path, help="course attainment config JSON")
    parser.add_argument("--check-json", required=True, type=Path, help="attainment_check.json generated by check_attainment_config.py")
    parser.add_argument("--detail-image", type=Path, help="optional PNG screenshot of Excel detail sheet (legacy 4-section templates only)")
    parser.add_argument("--output", required=True, type=Path, help="output .docx")
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="Word template .docx")
    parser.add_argument("--metadata", type=Path, help="optional report metadata JSON")
    parser.add_argument(
        "--overall-method",
        choices=["min", "weighted"],
        help="override overall attainment method (default: from check JSON / config / 'min')",
    )
    parser.add_argument(
        "--attainment-decimals",
        type=int,
        choices=[2, 3],
        help="override display decimal places for attainment values (default: 2)",
    )
    parser.add_argument(
        "--table3-mode",
        choices=["auto", "exam", "task"],
        help="Section 3 Table 3 layout: auto, exam (13-col), or task (9-col)",
    )
    args = parser.parse_args()

    render_report(
        config=load_json(args.config),
        check=load_json(args.check_json),
        metadata=load_json(args.metadata),
        template=args.template,
        detail_image=args.detail_image,
        output=args.output,
        overall_method=args.overall_method,
        attainment_decimals=args.attainment_decimals,
        table3_mode=args.table3_mode,
    )
    print(args.output)


if __name__ == "__main__":
    main()
