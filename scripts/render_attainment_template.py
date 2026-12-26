#!/usr/bin/env python3
"""Render the 2026.12.24 optimized course attainment Excel workbook.

Layout follows the 2026.12.24 OBE optimized structure:
- Sheet 1 (``达成度计算``):
  - Top summary header (rows 1-9 for 1-5 objectives; expands dynamically for 6+):
    - Left panel (A1:C9): course title + per-objective final attainment + overall
      attainment (barrel-theory MIN by default, or weighted sum) + pass check.
    - Right panel (D1:LastCol9): columns grouped by assessment method (e.g. 平时成绩 /
      实验成绩 / 期末考试 or 期末大作业), showing assessment group, sub-item, target
      objective, syllabus course share (%), normalized within-objective weight,
      assessment full score, objective allocated score, actual average score, and
      item attainment.
  - Row 10: ``序号 | 学号 | 姓名 | 班级 | 分数`` (or ``序号 | 教学班 | 参评人数 | 备注 | 分数``
    in ``class_summary`` mode).
  - Row 11+: student score rows (merges columns horizontally for shared single-score
    assessments like 期末大作业; keeps independent columns for split exam question types).
- Sheet 2 (``柱状图``):
  - Summary table referencing ``达成度计算`` + native clustered BarChart with data labels.
- Optional Sheet 3 (``达成评价结果``, via ``--include-result-sheet``):
  - 10-column Table 4 mirror matching ``四、课程目标达成评价结果（通用版）``.

By default writes **live Excel formulas** so supervisors/auditors can inspect every
calculation step; pass ``--values-only`` to output a zero-formula numeric workbook.
"""

from __future__ import annotations

import argparse
import json
from copy import copy
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from check_attainment_config import (
    CLASS_COUNT_COLUMNS,
    CLASS_NAME_COLUMNS,
    VALID_GRADE_MODES,
    VALID_OVERALL_METHODS,
    build_shared_assessment_notes,
    calculate_grades,
    detect_grade_mode,
    find_first_value,
    load_config,
    parse_number,
    read_grades,
    resolve_attainment_decimals,
    resolve_overall_method,
    validate_config,
)


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = SKILL_ROOT / "templates" / "课程目标达成值计算及分数明细_空模板.xlsx"

FONT_FAMILY = "宋体"
TITLE_FILL = PatternFill("solid", fgColor="D9EAF7")
SUBHEADER_FILL = PatternFill("solid", fgColor="EDF4FB")
METRIC_LABEL_FILL = PatternFill("solid", fgColor="F5F7FA")
SUMMARY_HIGHLIGHT_FILL = PatternFill("solid", fgColor="FFF2CC")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

PEACH_DATA_FILL = PatternFill("solid", fgColor="FCE4D6")

OBJECTIVE_FILLS = [
    PatternFill("solid", fgColor="FCE4D6"),
    PatternFill("solid", fgColor="DDEBF7"),
    PatternFill("solid", fgColor="E2EFDA"),
    PatternFill("solid", fgColor="EAE2F8"),
    PatternFill("solid", fgColor="DAEEF3"),
    PatternFill("solid", fgColor="F2DCDB"),
]

THIN_BORDER = Border(
    left=Side(style="thin", color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    bottom=Side(style="thin", color="000000"),
)


def rounded(value: float | None, digits: int = 2) -> float | None:
    if value is None:
        return None
    return round(float(value), digits)


def compact_number(value: float, digits: int = 2, *, exact: bool = False) -> tuple[int | float, str]:
    fv = float(value)
    rv = round(fv, digits)
    if abs(fv - round(fv)) < 10 ** (-digits - 2):
        return int(round(fv)), "0"
    if abs(rv - round(rv)) < 10 ** (-digits):
        return (fv if exact else int(round(rv))), "0"
    return (fv if exact else rv), "0." + "0" * digits


def attainment_num_fmt(decimals: int) -> str:
    return "0.000" if decimals == 3 else "0.00"


def percent_num_fmt(value: float | None = None, *, decimals: int = 2) -> str:
    if decimals == 2:
        return "0.0%"
    if value is not None:
        p = float(value) * 100
        if abs(p - round(p)) < 1e-4:
            return "0%"
    return "0.00%"


def objective_fill(obj_index_zero_based: int) -> PatternFill:
    return OBJECTIVE_FILLS[obj_index_zero_based % len(OBJECTIVE_FILLS)]


def write_cell(
    ws,
    row: int,
    col: int,
    value: Any,
    *,
    bold: bool = False,
    size: int = 10,
    fill: PatternFill | None = None,
    number_format: str | None = None,
    align: str = "center",
    font_color: str | None = None,
) -> None:
    cell = ws.cell(row, col, value)
    cell.border = copy(THIN_BORDER)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.font = Font(name=FONT_FAMILY, size=size, bold=bold, color=font_color)
    if fill is not None:
        cell.fill = copy(fill)
    if number_format:
        cell.number_format = number_format


def apply_border_and_fill(
    ws,
    min_row: int,
    max_row: int,
    min_col: int,
    max_col: int,
    *,
    fill: PatternFill | None = None,
) -> None:
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.border = copy(THIN_BORDER)
            if fill is not None:
                cell.fill = copy(fill)


def build_column_plan(
    objectives: list[dict[str, Any]],
    grade_summary: dict[str, Any] | None,
    config: dict[str, Any],
) -> list[dict[str, Any]]:
    """Order assessment columns by assessment_group (process first, final last) with
    shared single-score items grouped contiguously so student cells can merge cleanly."""
    flat: list[dict[str, Any]] = []
    obj_summary_map = (grade_summary or {}).get("objectives", {})
    for obj_idx, obj in enumerate(objectives, start=1):
        obj_id = obj["id"]
        ev_summaries = obj_summary_map.get(obj_id, {}).get("evidence", [])
        for ev_idx, ev in enumerate(obj["evidence"]):
            ev_sum = ev_summaries[ev_idx] if ev_idx < len(ev_summaries) else {}
            flat.append(
                {
                    "obj_idx": obj_idx,
                    "obj_id": obj_id,
                    "ev_idx": ev_idx,
                    "evidence": ev,
                    "summary": ev_sum,
                    "group": str(ev.get("assessment_group") or "平时成绩"),
                    "shared_key": ev.get("shared_score_key"),
                }
            )

    explicit_order = config.get("excel_group_order")
    if isinstance(explicit_order, list) and explicit_order:
        group_order = [str(g).strip() for g in explicit_order]
        for item in flat:
            if item["group"] not in group_order:
                group_order.append(item["group"])
    else:
        seen_non_final: list[str] = []
        seen_final: list[str] = []
        for item in flat:
            g = item["group"]
            if "期末" in g:
                if g not in seen_final:
                    seen_final.append(g)
            else:
                if g not in seen_non_final:
                    seen_non_final.append(g)
        group_order = seen_non_final + seen_final

    ordered: list[dict[str, Any]] = []
    for g in group_order:
        group_items = [it for it in flat if it["group"] == g]
        # Place non-shared items first in appearance order, then each shared_key block contiguously
        non_shared = [it for it in group_items if not it["shared_key"]]
        shared_keys: list[str] = []
        for it in group_items:
            sk = it["shared_key"]
            if sk and sk not in shared_keys:
                shared_keys.append(sk)
        ordered.extend(non_shared)
        for sk in shared_keys:
            ordered.extend([it for it in group_items if it["shared_key"] == sk])

    # Assign 1-based Excel columns starting at Col E (col 5)
    for offset, item in enumerate(ordered):
        col = 5 + offset
        item["col"] = col
        item["col_letter"] = get_column_letter(col)

    return ordered


def contiguous_spans(items: list[dict[str, Any]], key_fn) -> list[tuple[Any, int, int, list[dict[str, Any]]]]:
    spans: list[tuple[Any, int, int, list[dict[str, Any]]]] = []
    if not items:
        return spans
    cur_key = key_fn(items[0])
    cur_group = [items[0]]
    for item in items[1:]:
        k = key_fn(item)
        if k == cur_key:
            cur_group.append(item)
        else:
            spans.append((cur_key, cur_group[0]["col"], cur_group[-1]["col"], cur_group))
            cur_key = k
            cur_group = [item]
    spans.append((cur_key, cur_group[0]["col"], cur_group[-1]["col"], cur_group))
    return spans


def write_calculation_sheet(
    ws,
    *,
    config: dict[str, Any],
    objectives: list[dict[str, Any]],
    grade_rows: list[dict[str, str]],
    grade_summary: dict[str, Any] | None,
    overall_method: str,
    grade_mode: str,
    default_expected: float,
    attainment_decimals: int,
    live_formulas: bool,
    blank_student_rows: int = 0,
) -> dict[str, Any]:
    if not objectives:
        raise ValueError("至少需要 1 个课程目标，不能生成空达成度计算表。")

    plan = build_column_plan(objectives, grade_summary, config)
    last_col = max(5 + len(plan) - 1, 5)
    att_fmt = attainment_num_fmt(attainment_decimals)
    has_course_share = all(obj.get("course_share_sum") is not None for obj in objectives)

    num_objs = len(objectives)
    # Keep student header at exact Row 10 (data starting at Row 11) for 1..5 objectives,
    # matching the 2026.12.24 BIM & Steel Structure official templates.
    if num_objs <= 5:
        student_header_row = 10
    else:
        student_header_row = 6 + num_objs
    data_start_row = student_header_row + 1
    row_count = len(grade_rows) if grade_rows else blank_student_rows
    data_end_row = data_start_row + max(row_count, 1) - 1

    # --- Left Panel (Cols A-C): Title + Objective Final Attainments + Overall ---
    course = config.get("course", {})
    course_name = str(course.get("name") or "").strip()
    title_text = f"《{course_name}》\n课程目标达成值计算\n及分数明细" if course_name else "课程目标达成值计算\n及分数明细"
    ws.merge_cells("A1:C2")
    write_cell(ws, 1, 1, title_text, bold=True, size=11, fill=TITLE_FILL)
    apply_border_and_fill(ws, 1, 2, 1, 3, fill=TITLE_FILL)

    ws.merge_cells("A3:C3")
    write_cell(ws, 3, 1, "课程目标最终达成值", bold=True, size=10, fill=SUBHEADER_FILL)
    apply_border_and_fill(ws, 3, 3, 1, 3, fill=SUBHEADER_FILL)

    # Map each objective id -> list of column letters in `plan`
    obj_col_letters: dict[str, list[str]] = {obj["id"]: [] for obj in objectives}
    for item in plan:
        obj_col_letters[item["obj_id"]].append(item["col_letter"])

    # Determine row bands for left panel (rows 4 .. student_header_row - 1)
    obj_summary_rows: dict[str, int] = {}
    obj_expected_list: list[float] = []
    for obj in objectives:
        exp_val = parse_number(
            obj.get("expected_attainment", obj.get("expected_value", default_expected)),
            "expected_attainment",
        )
        obj_expected_list.append(exp_val)

    obj_row_spans: list[tuple[int, int]] = []
    if num_objs == 1:
        obj_row_spans = [(4, 5)]
        overall_span = (6, 7)
        expected_row_idx: int | None = 8
        pass_row_idx: int | None = 9
    elif num_objs == 2:
        obj_row_spans = [(4, 5), (6, 7)]
        overall_span = (8, 8)
        expected_row_idx = None
        pass_row_idx = 9
    elif num_objs == 3:
        obj_row_spans = [(4, 4), (5, 5), (6, 6)]
        overall_span = (7, 7)
        expected_row_idx = 8
        pass_row_idx = 9
    elif num_objs == 4:
        obj_row_spans = [(4, 4), (5, 5), (6, 6), (7, 7)]
        overall_span = (8, 8)
        expected_row_idx = None
        pass_row_idx = 9
    elif num_objs == 5:
        obj_row_spans = [(4, 4), (5, 5), (6, 6), (7, 7), (8, 8)]
        overall_span = (9, 9)
        expected_row_idx = None
        pass_row_idx = None
    else:
        obj_row_spans = [(4 + i, 4 + i) for i in range(num_objs)]
        overall_span = (4 + num_objs, 4 + num_objs)
        expected_row_idx = None
        pass_row_idx = 5 + num_objs

    obj_summary_map = (grade_summary or {}).get("objectives", {})
    for idx, (obj, (r1, r2)) in enumerate(zip(objectives, obj_row_spans), start=1):
        obj_id = obj["id"]
        obj_summary_rows[obj_id] = r1
        fill = objective_fill(idx - 1)
        ws.merge_cells(start_row=r1, start_column=1, end_row=r2, end_column=2)
        if r2 > r1:
            ws.merge_cells(start_row=r1, start_column=3, end_row=r2, end_column=3)
        apply_border_and_fill(ws, r1, r2, 1, 3, fill=fill)
        write_cell(ws, r1, 1, f"课程目标{idx}", bold=True, size=10, fill=fill)

        cols = obj_col_letters[obj_id]
        if live_formulas and cols:
            formula = "=" + "+".join(f"{cl}9*{cl}5" for cl in cols)
            write_cell(ws, r1, 3, formula, bold=True, size=10, fill=fill, number_format=att_fmt)
        else:
            val = obj_summary_map.get(obj_id, {}).get("objective_attainment", 0.0)
            write_cell(ws, r1, 3, rounded(val, attainment_decimals), bold=True, size=10, fill=fill, number_format=att_fmt)

    # Overall attainment row (barrel theory MIN or legacy weighted)
    ov_r1, ov_r2 = overall_span
    ws.merge_cells(start_row=ov_r1, start_column=1, end_row=ov_r2, end_column=2)
    if ov_r2 > ov_r1:
        ws.merge_cells(start_row=ov_r1, start_column=3, end_row=ov_r2, end_column=3)
    apply_border_and_fill(ws, ov_r1, ov_r2, 1, 3, fill=SUMMARY_HIGHLIGHT_FILL)
    overall_label = "整体达成值（木桶法）" if overall_method == "min" else "整体达成值（加权法）"
    write_cell(ws, ov_r1, 1, overall_label, bold=True, size=10, fill=SUMMARY_HIGHLIGHT_FILL)

    obj_c_refs = [f"C{obj_summary_rows[obj['id']]}" for obj in objectives]
    if live_formulas:
        if overall_method == "min":
            ov_formula = f"=MIN({','.join(obj_c_refs)})"
        else:
            terms = [
                f"{ref}*{float(obj['target_weight'])}"
                for ref, obj in zip(obj_c_refs, objectives)
            ]
            ov_formula = "=" + "+".join(terms)
        write_cell(ws, ov_r1, 3, ov_formula, bold=True, size=10, fill=SUMMARY_HIGHLIGHT_FILL, number_format=att_fmt)
    else:
        ov_val = (grade_summary or {}).get("overall_attainment", 0.0)
        write_cell(ws, ov_r1, 3, rounded(ov_val, attainment_decimals), bold=True, size=10, fill=SUMMARY_HIGHLIGHT_FILL, number_format=att_fmt)

    if expected_row_idx is not None:
        ws.merge_cells(start_row=expected_row_idx, start_column=1, end_row=expected_row_idx, end_column=2)
        apply_border_and_fill(ws, expected_row_idx, expected_row_idx, 1, 3, fill=METRIC_LABEL_FILL)
        write_cell(ws, expected_row_idx, 1, "课程目标达成期望值", bold=False, size=10, fill=METRIC_LABEL_FILL)
        if len(set(obj_expected_list)) == 1:
            write_cell(ws, expected_row_idx, 3, rounded(obj_expected_list[0], 2), bold=True, size=10, fill=METRIC_LABEL_FILL, number_format="0.00")
        else:
            write_cell(
                ws,
                expected_row_idx,
                3,
                "/".join(f"{v:.2f}" for v in obj_expected_list),
                bold=True,
                size=9,
                fill=METRIC_LABEL_FILL,
            )

    if pass_row_idx is not None:
        ws.merge_cells(start_row=pass_row_idx, start_column=1, end_row=pass_row_idx, end_column=2)
        apply_border_and_fill(ws, pass_row_idx, pass_row_idx, 1, 3, fill=METRIC_LABEL_FILL)
        pass_lbl = "是否达成" if expected_row_idx is not None else f"是否达成（≥{default_expected:.2f}）"
        write_cell(ws, pass_row_idx, 1, pass_lbl, bold=False, size=10, fill=METRIC_LABEL_FILL)
        if live_formulas:
            if overall_method == "min":
                conds = [f"{ref}>={exp:.2f}" for ref, exp in zip(obj_c_refs, obj_expected_list)]
                pass_formula = f'=IF(AND({",".join(conds)}),"是","否")'
            else:
                pass_formula = f'=IF(C{ov_r1}>={default_expected:.2f},"是","否")'
            write_cell(ws, pass_row_idx, 3, pass_formula, bold=True, size=10, fill=METRIC_LABEL_FILL)
        else:
            if overall_method == "min":
                achieved = all(
                    float(obj_summary_map.get(obj["id"], {}).get("objective_attainment", 0.0)) >= exp
                    for obj, exp in zip(objectives, obj_expected_list)
                )
            else:
                achieved = float((grade_summary or {}).get("overall_attainment", 0.0)) >= default_expected
            write_cell(ws, pass_row_idx, 3, "是" if achieved else "否", bold=True, size=10, fill=METRIC_LABEL_FILL)

    # --- Column D (Metric Labels, Rows 1..9) ---
    ws.merge_cells("D1:D2")
    apply_border_and_fill(ws, 1, 2, 4, 4, fill=TITLE_FILL)
    write_cell(ws, 1, 4, "考核方式", bold=True, size=10, fill=TITLE_FILL)

    metric_rows = [
        (3, "课程目标"),
        (4, "各考核方式占比（%）"),
        (5, "该考核方式在课程目标中的权重"),
        (6, "该考核方式自身满分"),
        (7, "该目标在本考核方式中所占的分值"),
        (8, "实际平均得分"),
        (9, "该目标在本考核中的达成值"),
    ]
    for r_num, lbl in metric_rows:
        write_cell(ws, r_num, 4, lbl, bold=(r_num in (3, 9)), size=10, fill=METRIC_LABEL_FILL)

    # If >5 objectives push student_header_row down, fill filler rows cleanly
    if student_header_row > 10:
        for filler_r in range(10, student_header_row):
            ws.merge_cells(start_row=filler_r, start_column=4, end_row=filler_r, end_column=last_col)
            apply_border_and_fill(ws, filler_r, filler_r, 4, last_col, fill=WHITE_FILL)

    # --- Right Panel Header (Cols E..LastCol, Rows 1..9) ---
    # Row 1: assessment_group spans
    for group_name, c1, c2, _ in contiguous_spans(plan, lambda it: it["group"]):
        if c2 > c1:
            ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        apply_border_and_fill(ws, 1, 1, c1, c2, fill=TITLE_FILL)
        write_cell(ws, 1, c1, group_name, bold=True, size=10, fill=TITLE_FILL)

    # Row 2: sub-item labels (merge across shared_score_key spans)
    idx_ptr = 0
    while idx_ptr < len(plan):
        it = plan[idx_ptr]
        sk = it["shared_key"]
        if sk:
            j = idx_ptr
            while j + 1 < len(plan) and plan[j + 1]["shared_key"] == sk and plan[j + 1]["group"] == it["group"]:
                j += 1
            c1, c2 = plan[idx_ptr]["col"], plan[j]["col"]
            sub_lbl = str(it["evidence"].get("sub_label") or it["evidence"].get("label") or sk)
            if c2 > c1:
                ws.merge_cells(start_row=2, start_column=c1, end_row=2, end_column=c2)
            apply_border_and_fill(ws, 2, 2, c1, c2, fill=SUBHEADER_FILL)
            write_cell(ws, 2, c1, sub_lbl, bold=True, size=10, fill=SUBHEADER_FILL)
            idx_ptr = j + 1
        else:
            lbl = str(it["evidence"].get("label") or it["evidence"].get("id") or "")
            write_cell(ws, 2, it["col"], lbl, bold=False, size=10, fill=SUBHEADER_FILL)
            idx_ptr += 1

    # Detect Row 6 (assessment_max) merge blocks:
    # 1) shared_score_key contiguous block; OR
    # 2) contiguous items in the same assessment_group that share the same assessment_max
    #    AND whose target_scores sum to assessment_max (e.g., 期末考试 填空10+单选20+判断10+综合60 = 100).
    r6_anchor: dict[int, str] = {}  # col -> "$<anchor_col>$6"
    r6_merged_spans: list[tuple[int, int, float]] = []
    pos = 0
    while pos < len(plan):
        it = plan[pos]
        if it["shared_key"]:
            j = pos
            while j + 1 < len(plan) and plan[j + 1]["shared_key"] == it["shared_key"]:
                j += 1
            c1, c2 = plan[pos]["col"], plan[j]["col"]
            amax = float(it["evidence"]["assessment_max"])
            r6_merged_spans.append((c1, c2, amax))
            for k in range(pos, j + 1):
                r6_anchor[plan[k]["col"]] = f"${get_column_letter(c1)}$6"
            pos = j + 1
            continue

        # Check non-shared split group (same group, same assessment_max, target_score < assessment_max, sum == assessment_max)
        g = it["group"]
        amax = float(it["evidence"]["assessment_max"])
        if float(it["evidence"]["target_score"]) < amax - 1e-6:
            j = pos
            while (
                j + 1 < len(plan)
                and not plan[j + 1]["shared_key"]
                and plan[j + 1]["group"] == g
                and abs(float(plan[j + 1]["evidence"]["assessment_max"]) - amax) < 1e-6
                and float(plan[j + 1]["evidence"]["target_score"]) < amax - 1e-6
            ):
                j += 1
            seg_sum = sum(float(plan[k]["evidence"]["target_score"]) for k in range(pos, j + 1))
            if j > pos and abs(seg_sum - amax) < 1e-3:
                c1, c2 = plan[pos]["col"], plan[j]["col"]
                r6_merged_spans.append((c1, c2, amax))
                for k in range(pos, j + 1):
                    r6_anchor[plan[k]["col"]] = f"${get_column_letter(c1)}$6"
                pos = j + 1
                continue

        c1 = it["col"]
        r6_merged_spans.append((c1, c1, amax))
        r6_anchor[c1] = f"${get_column_letter(c1)}$6"
        pos += 1

    # Write Row 6 merges & values
    for c1, c2, amax in r6_merged_spans:
        if c2 > c1:
            ws.merge_cells(start_row=6, start_column=c1, end_row=6, end_column=c2)
        apply_border_and_fill(ws, 6, 6, c1, c2, fill=WHITE_FILL)
        val, fmt = compact_number(amax, 2, exact=live_formulas)
        write_cell(ws, 6, c1, val, bold=False, size=10, fill=WHITE_FILL, number_format=fmt)

    # Map shared_score_key -> first column letter for student data formulas
    shared_first_col: dict[str, tuple[int, int, str]] = {}
    pos = 0
    while pos < len(plan):
        sk = plan[pos]["shared_key"]
        if sk:
            j = pos
            while j + 1 < len(plan) and plan[j + 1]["shared_key"] == sk:
                j += 1
            shared_first_col[sk] = (plan[pos]["col"], plan[j]["col"], plan[pos]["col_letter"])
            pos = j + 1
        else:
            pos += 1

    # Write Rows 3, 4, 5, 7, 8, 9 for every column in `plan`
    for item in plan:
        col = item["col"]
        cl = item["col_letter"]
        obj_idx = item["obj_idx"]
        obj_id = item["obj_id"]
        ev = item["evidence"]
        ev_sum = item["summary"]
        fill = objective_fill(obj_idx - 1)

        # Row 3: 课程目标
        write_cell(ws, 3, col, f"目标{obj_idx}", bold=True, size=10, fill=fill)

        # Row 4: 各考核方式占比（%）
        if has_course_share and ev.get("course_share") is not None:
            cs = float(ev["course_share"])
            write_cell(
                ws,
                4,
                col,
                cs,
                bold=False,
                size=10,
                fill=WHITE_FILL,
                number_format=percent_num_fmt(cs, decimals=attainment_decimals),
            )
        else:
            write_cell(ws, 4, col, "—", bold=False, size=10, fill=WHITE_FILL)

        # Row 5: 该考核方式在课程目标中的权重
        ew = float(ev["evidence_weight"])
        ew_fmt = percent_num_fmt(ew, decimals=attainment_decimals)
        if live_formulas and has_course_share:
            denom_expr = "+".join(f"{c}4" for c in obj_col_letters[obj_id])
            write_cell(ws, 5, col, f"={cl}4/({denom_expr})", bold=False, size=10, fill=WHITE_FILL, number_format=ew_fmt)
        else:
            write_cell(ws, 5, col, ew, bold=False, size=10, fill=WHITE_FILL, number_format=ew_fmt)

        # Row 7: 该目标在本考核方式中所占的分值
        t_val, t_fmt = compact_number(float(ev["target_score"]), 2, exact=live_formulas)
        write_cell(ws, 7, col, t_val, bold=False, size=10, fill=WHITE_FILL, number_format=t_fmt)

        # Row 8: 实际平均得分
        if live_formulas:
            sk = item["shared_key"]
            raw_max = float(ev["raw_max"])
            amax = float(ev["assessment_max"])
            t_score = float(ev["target_score"])
            if sk and sk in shared_first_col:
                src_cl = shared_first_col[sk][2]
            else:
                src_cl = cl

            if grade_mode == "class_summary":
                base_avg = (
                    f"SUMPRODUCT($C${data_start_row}:$C${data_end_row},"
                    f"${src_cl}${data_start_row}:${src_cl}${data_end_row})"
                    f"/SUM($C${data_start_row}:$C${data_end_row})"
                )
            else:
                base_avg = f"AVERAGE(${src_cl}${data_start_row}:${src_cl}${data_end_row})"

            raw_max_literal = str(int(round(raw_max))) if abs(raw_max - round(raw_max)) < 1e-6 else f"{raw_max:.12g}"
            if sk and sk in shared_first_col:
                denom_ref = r6_anchor[col] if abs(raw_max - amax) < 1e-6 else raw_max_literal
                r8_formula = f"={base_avg}*{cl}7/{denom_ref}"
            elif abs(raw_max - t_score) < 1e-6:
                r8_formula = f"={base_avg}"
            elif abs(raw_max - amax) < 1e-6:
                r8_formula = f"={base_avg}*{cl}7/{r6_anchor[col]}"
            else:
                r8_formula = f"={base_avg}*{cl}7/{raw_max_literal}"

            write_cell(ws, 8, col, r8_formula, bold=False, size=10, fill=WHITE_FILL, number_format="0.00")
        else:
            avg_act = ev_sum.get("average_actual", 0.0)
            write_cell(ws, 8, col, rounded(avg_act, 2), bold=False, size=10, fill=WHITE_FILL, number_format="0.00")

        # Row 9: 该目标在本考核中的达成值
        if live_formulas:
            write_cell(ws, 9, col, f"={cl}8/{cl}7", bold=True, size=10, fill=fill, number_format=att_fmt)
        else:
            ev_att = ev_sum.get("attainment", 0.0)
            write_cell(ws, 9, col, rounded(ev_att, attainment_decimals), bold=True, size=10, fill=fill, number_format=att_fmt)

    # --- Row 10 (or student_header_row): Student / Class Detail Header ---
    if grade_mode == "class_summary":
        left_headers = ["序号", "教学班", "参评人数", "备注"]
    else:
        left_headers = ["序号", "学号", "姓名", "班级"]
    for ci, lbl in enumerate(left_headers, start=1):
        write_cell(ws, student_header_row, ci, lbl, bold=True, size=10, fill=SUBHEADER_FILL)
    if last_col > 5:
        ws.merge_cells(start_row=student_header_row, start_column=5, end_row=student_header_row, end_column=last_col)
    apply_border_and_fill(ws, student_header_row, student_header_row, 5, last_col, fill=SUBHEADER_FILL)
    write_cell(
        ws,
        student_header_row,
        5,
        "各班平均分" if grade_mode == "class_summary" else "分数",
        bold=True,
        size=10,
        fill=SUBHEADER_FILL,
    )

    # --- Student / Class Data Rows ---
    default_class_label = str(course.get("classes") or course.get("class") or "")
    if grade_rows:
        for offset, row in enumerate(grade_rows):
            r_num = data_start_row + offset
            if grade_mode == "class_summary":
                cls_name = find_first_value(row, CLASS_NAME_COLUMNS) or f"教学班{offset + 1}"
                cnt_raw = find_first_value(row, CLASS_COUNT_COLUMNS) or "0"
                write_cell(ws, r_num, 1, offset + 1, size=10)
                write_cell(ws, r_num, 2, cls_name, size=10)
                write_cell(ws, r_num, 3, int(round(parse_number(cnt_raw, "class_count"))), size=10, number_format="0")
                write_cell(ws, r_num, 4, str(row.get("备注", "")), size=10)
            else:
                sid = row.get("学号") or row.get("student_id") or row.get("id") or ""
                sname = row.get("姓名") or row.get("name") or ""
                scls = find_first_value(row, CLASS_NAME_COLUMNS) or default_class_label
                write_cell(ws, r_num, 1, offset + 1, size=10)
                write_cell(ws, r_num, 2, sid, size=10)
                write_cell(ws, r_num, 3, sname, size=10)
                write_cell(ws, r_num, 4, scls, size=10)

            written_shared: set[str] = set()
            for item in plan:
                col = item["col"]
                sk = item["shared_key"]
                raw_col = item["evidence"].get("raw_column")
                raw_val = parse_number(row.get(raw_col, 0), raw_col or "score") if raw_col and row.get(raw_col) not in (None, "") else 0.0
                if sk and sk in shared_first_col:
                    if sk in written_shared:
                        continue
                    c1, c2, _ = shared_first_col[sk]
                    if c2 > c1:
                        ws.merge_cells(start_row=r_num, start_column=c1, end_row=r_num, end_column=c2)
                    apply_border_and_fill(ws, r_num, r_num, c1, c2)
                    write_cell(ws, r_num, c1, float(raw_val) if live_formulas else rounded(raw_val, 2), size=10, number_format="0.00")
                    written_shared.add(sk)
                else:
                    write_cell(ws, r_num, col, float(raw_val) if live_formulas else rounded(raw_val, 2), size=10, number_format="0.00")
    else:
        # Blank template rows
        for offset in range(blank_student_rows):
            r_num = data_start_row + offset
            write_cell(ws, r_num, 1, offset + 1, size=10)
            write_cell(ws, r_num, 2, "", size=10)
            write_cell(ws, r_num, 3, "", size=10)
            write_cell(ws, r_num, 4, "", size=10)
            written_shared = set()
            for item in plan:
                col = item["col"]
                sk = item["shared_key"]
                if sk and sk in shared_first_col:
                    if sk in written_shared:
                        continue
                    c1, c2, _ = shared_first_col[sk]
                    if c2 > c1:
                        ws.merge_cells(start_row=r_num, start_column=c1, end_row=r_num, end_column=c2)
                    apply_border_and_fill(ws, r_num, r_num, c1, c2)
                    write_cell(ws, r_num, c1, None, size=10, number_format="0.00")
                    written_shared.add(sk)
                else:
                    write_cell(ws, r_num, col, None, size=10, number_format="0.00")

    # --- Sizing, Freeze Panes, Print Setup ---
    ws.freeze_panes = f"E{data_start_row}"
    ws.sheet_view.showGridLines = True
    row_heights = {1: 24, 2: 36, 3: 22, 4: 22, 5: 22, 6: 22, 7: 22, 8: 22, 9: 24, student_header_row: 24}
    for extra_r in range(10, student_header_row):
        row_heights[extra_r] = 22
    for r_num, h in row_heights.items():
        ws.row_dimensions[r_num].height = h

    col_widths = {1: 8, 2: 15, 3: 12, 4: 28}
    for item in plan:
        lbl_len = len(str(item["evidence"].get("label") or ""))
        col_widths[item["col"]] = max(12, min(18, lbl_len + 4))
    for ci, w in col_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.print_area = f"A1:{get_column_letter(last_col)}{data_end_row}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    return {
        "plan": plan,
        "obj_summary_rows": obj_summary_rows,
        "overall_row": ov_r1,
        "data_start_row": data_start_row,
        "data_end_row": data_end_row,
        "last_col": last_col,
    }


def write_chart_sheet(
    ws,
    *,
    objectives: list[dict[str, Any]],
    grade_summary: dict[str, Any] | None,
    obj_summary_rows: dict[str, int],
    default_expected: float,
    attainment_decimals: int,
    live_formulas: bool,
) -> None:
    att_fmt = attainment_num_fmt(attainment_decimals)
    write_cell(ws, 1, 1, "课程目标", bold=True, size=10, fill=TITLE_FILL)
    write_cell(ws, 1, 2, "达成度", bold=True, size=10, fill=TITLE_FILL)
    write_cell(ws, 1, 3, "期望值", bold=True, size=10, fill=TITLE_FILL)

    obj_summary_map = (grade_summary or {}).get("objectives", {})
    for idx, obj in enumerate(objectives, start=1):
        r_num = idx + 1
        obj_id = obj["id"]
        write_cell(ws, r_num, 1, f"课程目标{idx}", size=10)
        if live_formulas:
            src_row = obj_summary_rows[obj_id]
            write_cell(ws, r_num, 2, f"='达成度计算'!C{src_row}", size=10, number_format=att_fmt)
        else:
            val = obj_summary_map.get(obj_id, {}).get("objective_attainment", 0.0)
            write_cell(ws, r_num, 2, rounded(val, attainment_decimals), size=10, number_format=att_fmt)
        exp = parse_number(obj.get("expected_attainment", obj.get("expected_value", default_expected)), "expected_attainment")
        write_cell(ws, r_num, 3, rounded(exp, 2), size=10, number_format="0.00")

    for ci, w in [(1, 16), (2, 14), (3, 14)]:
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 24

    end_row = len(objectives) + 1
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.overlap = -20
    chart.title = "课程目标达成评价值"
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 1.0
    chart.y_axis.number_format = "0.0"
    chart.legend.position = "b"
    chart.width = 18
    chart.height = 10

    data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=end_row)
    cats = Reference(ws, min_col=1, min_row=2, max_row=end_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)

    colors = ["5B9BD5", "ED7D31"]
    for idx, ser in enumerate(chart.series):
        if idx < len(colors):
            ser.graphicalProperties.solidFill = colors[idx]
        ser.dLbls = DataLabelList()
        ser.dLbls.showVal = True

    ws.add_chart(chart, "E2")


def write_result_summary_sheet(
    ws,
    *,
    objectives: list[dict[str, Any]],
    grade_summary: dict[str, Any] | None,
    plan: list[dict[str, Any]] | None,
    obj_summary_rows: dict[str, int] | None,
    overall_row: int | None,
    overall_method: str,
    attainment_decimals: int,
    live_formulas: bool,
    metadata: dict[str, Any] | None = None,
    standalone: bool = False,
) -> None:
    """10-column Table 4 sheet matching 四、课程目标达成评价结果（通用版）.

    When ``standalone=True``, writes self-contained formulas (no cross-sheet links)
    and exact visual styling (white cols A-C, warm peach #FCE4D6 cols D-J, bold text,
    bottom SUM=100.0% verification row and 注释1/2) matching the official 2026.12.24 file.
    """
    att_fmt = attainment_num_fmt(attainment_decimals)
    has_course_share = all(obj.get("course_share_sum") is not None for obj in objectives)
    report_meta = {**(metadata or {}).get("report", {}), **(metadata or {})}
    evidence_sources = report_meta.get("evidence_sources") if isinstance(report_meta.get("evidence_sources"), dict) else {}

    ws.merge_cells("A1:J1")
    write_cell(ws, 1, 1, "四、课程目标达成评价结果", bold=True, size=11, fill=WHITE_FILL, align="left")
    ws.row_dimensions[1].height = 20

    ws.merge_cells("A2:J2")
    write_cell(ws, 2, 1, "课程考核成绩评价结果", bold=True, size=10, fill=WHITE_FILL, align="center")
    apply_border_and_fill(ws, 2, 2, 1, 10, fill=WHITE_FILL)
    ws.row_dimensions[2].height = 22

    headers = [
        "课程目标",
        "评价依据",
        "考核方式",
        "各考核方式占比（%）",
        "该考核方式在课程目标中的权重",
        "该考核方式\n自身满分",
        "该目标在本考核方式中所占的分值",
        "实际平均得分",
        "该考核方式的达成值\n（实得分/目标分值）",
        "课程目标最终达成值\n（各考核方式权重*达成值 之和）",
    ]
    for ci, h in enumerate(headers, start=1):
        write_cell(ws, 3, ci, h, bold=True, size=9, fill=WHITE_FILL)
    ws.row_dimensions[3].height = 42

    plan_map = {(it["obj_id"], it["ev_idx"]): it for it in (plan or [])}
    obj_summary_map = (grade_summary or {}).get("objectives", {})
    use_cross_sheet = live_formulas and (not standalone) and bool(plan_map)

    data_start_r = 4
    r = data_start_r
    obj_j_refs: list[str] = []
    for obj_idx, obj in enumerate(objectives, start=1):
        obj_id = obj["id"]
        start_r = r
        ev_list = obj["evidence"]
        ev_summaries = obj_summary_map.get(obj_id, {}).get("evidence", [])
        if obj_id in evidence_sources:
            src_val = evidence_sources[obj_id]
            basis_text = "\n".join(str(x) for x in src_val) if isinstance(src_val, list) else str(src_val)
        else:
            basis_lines = [
                f"{i}.{ev.get('source_note') or ev.get('label') or ev.get('id', '评价依据')}"
                for i, ev in enumerate(ev_list, start=1)
            ]
            basis_text = "\n".join(basis_lines)
        end_r = start_r + len(ev_list) - 1

        for ev_idx, ev in enumerate(ev_list):
            ev_sum = ev_summaries[ev_idx] if ev_idx < len(ev_summaries) else {}
            p_item = plan_map.get((obj_id, ev_idx))
            cl = p_item["col_letter"] if p_item else None

            write_cell(ws, r, 3, ev.get("label") or ev.get("id") or "", bold=True, size=9, fill=WHITE_FILL)

            if has_course_share and ev.get("course_share") is not None:
                cs = float(ev["course_share"])
                cs_fmt = percent_num_fmt(cs, decimals=attainment_decimals)
                val_cs = f"='达成度计算'!{cl}4" if (use_cross_sheet and cl) else cs
                write_cell(ws, r, 4, val_cs, bold=True, size=9, fill=PEACH_DATA_FILL, number_format=cs_fmt)
            else:
                write_cell(ws, r, 4, "—", bold=True, size=9, fill=PEACH_DATA_FILL)

            ew = float(ev["evidence_weight"])
            ew_fmt = percent_num_fmt(ew, decimals=attainment_decimals)
            if live_formulas and has_course_share:
                if use_cross_sheet and cl:
                    ew_val: Any = f"='达成度计算'!{cl}5"
                else:
                    ew_val = f"=D{r}/SUM($D${start_r}:$D${end_r})"
            else:
                ew_val = ew
            write_cell(ws, r, 5, ew_val, bold=True, size=9, fill=PEACH_DATA_FILL, number_format=ew_fmt)

            amax_v, amax_f = compact_number(float(ev["assessment_max"]), 2, exact=live_formulas)
            write_cell(ws, r, 6, amax_v, bold=True, size=9, fill=PEACH_DATA_FILL, number_format=amax_f)

            ts_v, ts_f = compact_number(float(ev["target_score"]), 2, exact=live_formulas)
            write_cell(ws, r, 7, ts_v, bold=True, size=9, fill=PEACH_DATA_FILL, number_format=ts_f)

            # Keep full floating-point precision in standalone Col H when live_formulas=True
            # (formatted visually as 0.00) so =H/G and =E*I+... match 达成度计算 to 15 decimals.
            if use_cross_sheet and cl:
                avg_val: Any = f"='达成度计算'!{cl}8"
            elif live_formulas:
                avg_val = float(ev_sum.get("average_actual", 0.0))
            else:
                avg_val = rounded(ev_sum.get("average_actual", 0.0), 2)
            write_cell(ws, r, 8, avg_val, bold=True, size=9, fill=PEACH_DATA_FILL, number_format="0.00")

            att_val = f"=H{r}/G{r}" if live_formulas else rounded(ev_sum.get("attainment", 0.0), attainment_decimals)
            write_cell(ws, r, 9, att_val, bold=True, size=9, fill=PEACH_DATA_FILL, number_format=att_fmt)
            ws.row_dimensions[r].height = 24
            r += 1

        if end_r > start_r:
            ws.merge_cells(start_row=start_r, start_column=1, end_row=end_r, end_column=1)
            ws.merge_cells(start_row=start_r, start_column=2, end_row=end_r, end_column=2)
            ws.merge_cells(start_row=start_r, start_column=10, end_row=end_r, end_column=10)
            apply_border_and_fill(ws, start_r, end_r, 1, 2, fill=WHITE_FILL)
            apply_border_and_fill(ws, start_r, end_r, 10, 10, fill=PEACH_DATA_FILL)
        write_cell(ws, start_r, 1, f"课程目标{obj_idx}", bold=True, size=9, fill=WHITE_FILL)
        write_cell(ws, start_r, 2, basis_text, bold=True, size=9, fill=WHITE_FILL, align="left")
        if live_formulas:
            j_formula = "=" + "+".join(f"E{rr}*I{rr}" for rr in range(start_r, end_r + 1))
            write_cell(ws, start_r, 10, j_formula, bold=True, size=9, fill=PEACH_DATA_FILL, number_format=att_fmt)
        else:
            o_att = obj_summary_map.get(obj_id, {}).get("objective_attainment", 0.0)
            write_cell(ws, start_r, 10, rounded(o_att, attainment_decimals), bold=True, size=9, fill=PEACH_DATA_FILL, number_format=att_fmt)
        obj_j_refs.append(f"J{start_r}")

        # Ensure sufficient total row height for multi-line 评价依据 in Col B
        est_lines = sum(max(1, (len(line) + 14) // 15) for line in basis_text.split("\n"))
        needed_h = max(est_lines * 14.5 + 10, len(ev_list) * 24)
        per_row_h = max(24, round(needed_h / len(ev_list), 1))
        for rr in range(start_r, end_r + 1):
            ws.row_dimensions[rr].height = per_row_h

    data_end_r = r - 1

    # Overall attainment summary row
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    apply_border_and_fill(ws, r, r, 1, 10, fill=WHITE_FILL)
    ov_val = (grade_summary or {}).get("overall_attainment", 0.0)
    fmt_str = "0.000" if attainment_decimals == 3 else "0.00"
    prefix = (
        "整体课程目标达成值（按照木桶理论，取达成的最小值）="
        if overall_method == "min"
        else "整体课程目标达成值（按目标权重加权求和）="
    )
    if live_formulas:
        if use_cross_sheet and overall_row is not None:
            ov_expr = f"'达成度计算'!C{overall_row}"
        elif overall_method == "min":
            ov_expr = f"MIN({','.join(obj_j_refs)})"
        else:
            ov_expr = "+".join(f"{ref}*{float(obj['target_weight'])}" for ref, obj in zip(obj_j_refs, objectives))
        write_cell(ws, r, 1, f'="{prefix}"&TEXT({ov_expr},"{fmt_str}")', bold=True, size=10, fill=WHITE_FILL)
    else:
        write_cell(ws, r, 1, f"{prefix}{float(ov_val):.{attainment_decimals}f}", bold=True, size=10, fill=WHITE_FILL)
    ws.row_dimensions[r].height = 24

    # Verification check row: total course_share == 100.0%
    check_r = r + 1
    if has_course_share:
        c_lbl = ws.cell(check_r, 3, "占比合计校核：")
        c_lbl.font = Font(name=FONT_FAMILY, size=9, bold=True)
        c_lbl.alignment = Alignment(horizontal="right", vertical="center")
        c_sum = ws.cell(check_r, 4, f"=SUM(D{data_start_r}:D{data_end_r})" if live_formulas else 1.0)
        c_sum.font = Font(name=FONT_FAMILY, size=9, bold=True)
        c_sum.alignment = Alignment(horizontal="center", vertical="center")
        c_sum.number_format = "0.0%"
        ws.row_dimensions[check_r].height = 20

    # Footnotes (注释1/注释2)
    shared_notes = build_shared_assessment_notes(objectives)
    custom_note = str(report_meta.get("table4_note") or "").strip()
    note_lines: list[str] = []
    if custom_note:
        note_lines.extend(custom_note.split("\n"))
    elif shared_notes:
        for idx_n, sn in enumerate(shared_notes, start=1):
            allocs = sn["allocations"]
            obj_nums = "、".join(str(a["objective_index"]) for a in allocs)
            score_parts = "、".join(f"{compact_number(a['target_score'])[0]}分" for a in allocs)
            amax_str = compact_number(sn["assessment_max"])[0]
            note_lines.append(
                f"注释{idx_n}：{sn['label']}自身满分为{amax_str}分且只有一个总评分，"
                f"按课程目标{obj_nums}在该考核方式中的占比比例划分分值，分别为{score_parts}，"
                f"合计为{amax_str}分；因各课程目标共用同一总评分，故其达成值相等。"
            )
    if note_lines:
        note_r = check_r + 1
        ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=10)
        ncell = ws.cell(note_r, 1, "\n".join(note_lines))
        ncell.font = Font(name=FONT_FAMILY, size=9, bold=False)
        ncell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[note_r].height = 22 * len(note_lines) + 12

    widths = {1: 10, 2: 30, 3: 18, 4: 13, 5: 16, 6: 12, 7: 15, 8: 12, 9: 17, 10: 20}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.sheet_view.showGridLines = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def save_standalone_result_workbook(
    output: Path,
    *,
    course: dict[str, Any],
    objectives: list[dict[str, Any]],
    grade_summary: dict[str, Any] | None,
    overall_method: str,
    attainment_decimals: int,
    live_formulas: bool,
    metadata: dict[str, Any] | None = None,
) -> list[tuple[str, str, str]]:
    wb = Workbook()
    ws = wb.active
    ws.title = "课程目标达成评价结果"
    write_result_summary_sheet(
        ws,
        objectives=objectives,
        grade_summary=grade_summary,
        plan=None,
        obj_summary_rows=None,
        overall_row=None,
        overall_method=overall_method,
        attainment_decimals=attainment_decimals,
        live_formulas=live_formulas,
        metadata=metadata,
        standalone=True,
    )
    course_name = str(course.get("name") or "")
    wb.properties.title = f"{course_name}四、课程目标达成评价结果"
    wb.properties.creator = ""
    wb.properties.lastModifiedBy = ""
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    return workbook_formulas(output)


def workbook_formulas(path: Path) -> list[tuple[str, str, str]]:
    wb = load_workbook(path, data_only=False)
    formulas: list[tuple[str, str, str]] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas.append((ws.title, cell.coordinate, cell.value))
    return formulas


def build_blank_template(output: Path, *, attainment_decimals: int = 2) -> None:
    """Create a clean, institution-neutral 2026.12.24 2-sheet blank Excel template."""
    sample_config = {
        "overall_method": "min",
        "attainment_decimals": attainment_decimals,
        "course": {"name": ""},
        "objectives": [
            {
                "id": "M1",
                "name": "课程目标1",
                "expected_attainment": 0.70,
                "evidence": [
                    {
                        "id": "m1_hw1",
                        "label": "平时测试1",
                        "assessment_group": "平时成绩50%",
                        "course_share": 0.10,
                        "assessment_max": 100,
                        "target_score": 100,
                        "raw_max": 100,
                        "raw_column": "平时测试1",
                    },
                    {
                        "id": "m1_hw2",
                        "label": "平时作业1",
                        "assessment_group": "平时成绩50%",
                        "course_share": 0.10,
                        "assessment_max": 100,
                        "target_score": 100,
                        "raw_max": 100,
                        "raw_column": "平时作业1",
                    },
                    {
                        "id": "m1_final",
                        "label": "期末考核",
                        "assessment_group": "期末考核50%",
                        "course_share": 0.15,
                        "assessment_max": 100,
                        "target_score": 30,
                        "raw_max": 30,
                        "raw_column": "期末_目标1",
                    },
                ],
            },
            {
                "id": "M2",
                "name": "课程目标2",
                "expected_attainment": 0.70,
                "evidence": [
                    {
                        "id": "m2_hw",
                        "label": "平时作业2",
                        "assessment_group": "平时成绩50%",
                        "course_share": 0.15,
                        "assessment_max": 100,
                        "target_score": 100,
                        "raw_max": 100,
                        "raw_column": "平时作业2",
                    },
                    {
                        "id": "m2_final",
                        "label": "期末考核",
                        "assessment_group": "期末考核50%",
                        "course_share": 0.20,
                        "assessment_max": 100,
                        "target_score": 40,
                        "raw_max": 40,
                        "raw_column": "期末_目标2",
                    },
                ],
            },
            {
                "id": "M3",
                "name": "课程目标3",
                "expected_attainment": 0.70,
                "evidence": [
                    {
                        "id": "m3_lab",
                        "label": "实践/报告",
                        "assessment_group": "平时成绩50%",
                        "course_share": 0.15,
                        "assessment_max": 100,
                        "target_score": 100,
                        "raw_max": 100,
                        "raw_column": "实践报告",
                    },
                    {
                        "id": "m3_final",
                        "label": "期末考核",
                        "assessment_group": "期末考核50%",
                        "course_share": 0.15,
                        "assessment_max": 100,
                        "target_score": 30,
                        "raw_max": 30,
                        "raw_column": "期末_目标3",
                    },
                ],
            },
        ],
    }
    objectives, warnings = validate_config(sample_config, 1e-6, overall_method="min")
    if warnings:
        raise RuntimeError(f"blank template config invalid: {warnings}")

    wb = Workbook()
    ws_calc = wb.active
    ws_calc.title = "达成度计算"
    ws_chart = wb.create_sheet("柱状图")

    meta = write_calculation_sheet(
        ws_calc,
        config=sample_config,
        objectives=objectives,
        grade_rows=[],
        grade_summary=None,
        overall_method="min",
        grade_mode="student_list",
        default_expected=0.70,
        attainment_decimals=attainment_decimals,
        live_formulas=True,
        blank_student_rows=60,
    )
    write_chart_sheet(
        ws_chart,
        objectives=objectives,
        grade_summary=None,
        obj_summary_rows=meta["obj_summary_rows"],
        default_expected=0.70,
        attainment_decimals=attainment_decimals,
        live_formulas=True,
    )
    wb.properties.title = "课程目标达成值计算及分数明细空模板"
    wb.properties.creator = ""
    wb.properties.lastModifiedBy = ""
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def main() -> None:
    parser = argparse.ArgumentParser(description="Render 2026.12.24 course attainment Excel workbook.")
    parser.add_argument("config", nargs="?", type=Path, help="Validated config JSON path")
    parser.add_argument("--grades", type=Path, help="Grades CSV path (student list or class summary)")
    parser.add_argument("--metadata", type=Path, help="Optional report_metadata.json (populates 评价依据 and 注释 in Table-4 Excel)")
    parser.add_argument("--output", required=True, type=Path, help="Output main calculation xlsx path")
    parser.add_argument(
        "--result-output",
        type=Path,
        help="Output path for standalone 四、课程目标达成评价结果.xlsx (default: sibling file in --output directory)",
    )
    parser.add_argument(
        "--no-result-workbook",
        action="store_true",
        help="Skip generating the standalone 四、课程目标达成评价结果.xlsx file",
    )
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="Unused/legacy compatibility option")
    parser.add_argument("--default-expected", type=float, default=0.7, help="Default expected attainment threshold")
    parser.add_argument(
        "--overall-method",
        choices=sorted(VALID_OVERALL_METHODS),
        help="Overall attainment aggregation method (default: config overall_method or 'min')",
    )
    parser.add_argument(
        "--grade-mode",
        choices=sorted(VALID_GRADE_MODES),
        help="Grade CSV mode: auto, student_list, or class_summary",
    )
    parser.add_argument(
        "--attainment-decimals",
        type=int,
        choices=[2, 3],
        help="Display decimal places for attainment values (default: config attainment_decimals or 2)",
    )
    parser.add_argument(
        "--values-only",
        action="store_true",
        help="Write calculated numeric values instead of live Excel formulas",
    )
    parser.add_argument(
        "--include-result-sheet",
        action="store_true",
        default=True,
        help="Include '达成评价结果' sheet inside the main workbook (enabled by default)",
    )
    parser.add_argument(
        "--no-result-sheet",
        action="store_false",
        dest="include_result_sheet",
        help="Omit the 3rd '达成评价结果' sheet inside the main workbook",
    )
    parser.add_argument(
        "--build-blank-template",
        action="store_true",
        help="Generate a clean 2026.12.24 blank Excel template at --output",
    )
    parser.add_argument("--tolerance", type=float, default=1e-6, help="Validation tolerance")
    args = parser.parse_args()

    if args.build_blank_template:
        build_blank_template(args.output, attainment_decimals=args.attainment_decimals or 2)
        print(json.dumps({"output": str(args.output), "blank_template": True, "formula_count": len(workbook_formulas(args.output))}, ensure_ascii=False))
        return

    if not args.config or not args.grades:
        raise SystemExit("config 和 --grades 为必填参数（除非传入 --build-blank-template）。")

    config = load_config(args.config)
    metadata = json.loads(args.metadata.read_text(encoding="utf-8")) if args.metadata and args.metadata.exists() else {}
    overall_method = resolve_overall_method(config, args.overall_method)
    attainment_decimals = resolve_attainment_decimals(config, args.attainment_decimals)
    objectives, warnings = validate_config(config, args.tolerance, overall_method=overall_method)
    if warnings:
        raise SystemExit("配置未通过校验，不能生成计算表：\n" + "\n".join(warnings))

    grade_rows = read_grades(args.grades)
    grade_mode = detect_grade_mode(grade_rows, args.grade_mode or config.get("grade_mode", "auto"))
    _, grade_summary, grade_warnings = calculate_grades(
        grade_rows,
        objectives,
        overall_method=overall_method,
        grade_mode=grade_mode,
        attainment_decimals=attainment_decimals,
    )
    if grade_warnings:
        raise SystemExit("成绩表存在异常，不能生成计算表：\n" + "\n".join(grade_warnings))

    live_formulas = not args.values_only
    wb = Workbook()
    ws_calc = wb.active
    ws_calc.title = "达成度计算"
    ws_chart = wb.create_sheet("柱状图")

    meta = write_calculation_sheet(
        ws_calc,
        config=config,
        objectives=objectives,
        grade_rows=grade_rows,
        grade_summary=grade_summary,
        overall_method=overall_method,
        grade_mode=grade_mode,
        default_expected=args.default_expected,
        attainment_decimals=attainment_decimals,
        live_formulas=live_formulas,
    )
    write_chart_sheet(
        ws_chart,
        objectives=objectives,
        grade_summary=grade_summary,
        obj_summary_rows=meta["obj_summary_rows"],
        default_expected=args.default_expected,
        attainment_decimals=attainment_decimals,
        live_formulas=live_formulas,
    )

    if args.include_result_sheet:
        ws_res = wb.create_sheet("达成评价结果")
        write_result_summary_sheet(
            ws_res,
            objectives=objectives,
            grade_summary=grade_summary,
            plan=meta["plan"],
            obj_summary_rows=meta["obj_summary_rows"],
            overall_row=meta["overall_row"],
            overall_method=overall_method,
            attainment_decimals=attainment_decimals,
            live_formulas=live_formulas,
            metadata=metadata,
            standalone=False,
        )

    course_name = str(config.get("course", {}).get("name") or "")
    wb.properties.title = f"{course_name}课程目标达成值计算及分数明细"
    wb.properties.creator = ""
    wb.properties.lastModifiedBy = ""

    args.output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.output)
    formulas = workbook_formulas(args.output)
    if args.values_only and formulas:
        raise SystemExit(f"--values-only 模式下输出文件仍包含公式：{formulas[:5]}")

    result_workbook_path: str | None = None
    result_formula_count = 0
    if not args.no_result_workbook:
        res_out = args.result_output or (args.output.parent / "四、课程目标达成评价结果.xlsx")
        res_formulas = save_standalone_result_workbook(
            res_out,
            course=config.get("course", {}),
            objectives=objectives,
            grade_summary=grade_summary,
            overall_method=overall_method,
            attainment_decimals=attainment_decimals,
            live_formulas=live_formulas,
            metadata=metadata,
        )
        if args.values_only and res_formulas:
            raise SystemExit(f"--values-only 模式下独立评价结果表仍包含公式：{res_formulas[:5]}")
        result_workbook_path = str(res_out)
        result_formula_count = len(res_formulas)

    print(
        json.dumps(
            {
                "output": str(args.output),
                "result_workbook": result_workbook_path,
                "overall_method": overall_method,
                "grade_mode": grade_mode,
                "attainment_decimals": attainment_decimals,
                "student_count": grade_summary["total_students"],
                "objective_count": len(objectives),
                "overall_attainment": round(grade_summary["overall_attainment"], attainment_decimals),
                "live_formulas": live_formulas,
                "formula_count": len(formulas),
                "result_formula_count": result_formula_count,
                "sheets": wb.sheetnames,
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
