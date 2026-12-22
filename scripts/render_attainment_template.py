#!/usr/bin/env python3
"""Render the course attainment detail workbook from the bundled Excel template.

The bundled template contains formulas for manual use. This renderer uses the
template as the visual/layout base, but writes calculated values directly so the
delivered workbook does not depend on Excel formula recalculation.

Supports 2026 barrel-theory mode (``overall_method='min'``, default) as well as
legacy weighted mode (``overall_method='weighted'``).
"""

from __future__ import annotations

import argparse
import shutil
from copy import copy
from pathlib import Path
from statistics import mean
from typing import Any

from openpyxl import load_workbook
from openpyxl.chart import Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from check_attainment_config import (
    VALID_OVERALL_METHODS,
    load_config,
    parse_number,
    read_grades,
    resolve_overall_method,
    validate_config,
)


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = SKILL_ROOT / "templates" / "课程目标达成值计算及分数明细_空模板.xlsx"
MIN_MAIN_COLUMNS = 16


HEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
BASE_FILL = PatternFill("solid", fgColor="FFFFFF")
SUMMARY_FILL = PatternFill("solid", fgColor="FFFFFF")
OBJECTIVE_FILLS = [
    PatternFill("solid", fgColor="FCE4D6"),
    PatternFill("solid", fgColor="D6DEE8"),
    PatternFill("solid", fgColor="D9EAD3"),
    PatternFill("solid", fgColor="E4DFEC"),
    PatternFill("solid", fgColor="DAEEF3"),
    PatternFill("solid", fgColor="F2DCDB"),
]
THIN_BORDER = Border(
    left=Side(style="thin", color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    bottom=Side(style="thin", color="000000"),
)


def as_float_or_blank(value: Any) -> float | None:
    if value is None or str(value).strip() == "":
        return None
    return parse_number(value, "score")


def rounded(value: float | None, digits: int = 2) -> float | None:
    if value is None:
        return None
    return round(float(value), digits)


def compact_number(value: float, digits: int = 2) -> tuple[int | float, str]:
    rounded_value = round(float(value), digits)
    if abs(rounded_value - round(rounded_value)) < 10 ** (-digits):
        return int(round(rounded_value)), "0"
    return rounded_value, "0." + "0" * digits


def percent_number_format(value: float, digits: int = 2) -> str:
    percent = float(value) * 100
    if abs(percent - round(percent)) < 10 ** (-digits):
        return "0%"
    return "0." + "0" * digits + "%"


def objective_fill(index: int) -> PatternFill:
    return OBJECTIVE_FILLS[index % len(OBJECTIVE_FILLS)]


def clear_sheet(ws) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged_range))
    for row in ws.iter_rows():
        for cell in row:
            cell.value = None


def style_range(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.border = copy(THIN_BORDER)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_cell(
    ws,
    row: int,
    col: int,
    value: Any,
    *,
    bold: bool = False,
    fill: PatternFill | None = None,
    number_format: str | None = None,
    align: str = "center",
    font_color: str | None = None,
) -> None:
    cell = ws.cell(row, col, value)
    cell.border = copy(THIN_BORDER)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.font = Font(bold=bold, color=font_color)
    if fill is not None:
        cell.fill = copy(fill)
    if number_format:
        cell.number_format = number_format


def fill_block(ws, min_row: int, max_row: int, min_col: int, max_col: int, fill: PatternFill) -> None:
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.fill = copy(fill)
            cell.border = copy(THIN_BORDER)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def find_column(row: dict[str, str], candidates: list[str]) -> Any:
    for name in candidates:
        if name in row and str(row[name]).strip() != "":
            return row[name]
    return None


def build_objective_layout(objectives: list[dict[str, Any]], start_col: int = 7) -> dict[str, dict[str, Any]]:
    layout: dict[str, dict[str, Any]] = {}
    col = start_col
    for objective in objectives:
        evidences = objective["evidence"]
        evidence_cols = list(range(col, col + len(evidences)))
        score_col = col + len(evidences)
        attainment_col = score_col + 1
        layout[objective["id"]] = {
            "start_col": col,
            "evidence_cols": evidence_cols,
            "score_col": score_col,
            "attainment_col": attainment_col,
            "end_col": attainment_col,
        }
        col = attainment_col + 1
    return layout


def calculate_student_rows(
    grade_rows: list[dict[str, str]],
    objectives: list[dict[str, Any]],
    *,
    overall_method: str = "min",
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    student_rows: list[dict[str, Any]] = []
    evidence_actuals: dict[tuple[str, str], list[float]] = {}
    objective_attainments: dict[str, list[float]] = {}
    objective_scores: dict[str, list[float]] = {}

    for index, row in enumerate(grade_rows, start=1):
        student: dict[str, Any] = {
            "序号": index,
            "学号": row.get("学号") or row.get("student_id") or row.get("id") or "",
            "姓名": row.get("姓名") or row.get("name") or "",
            "平时成绩": find_column(row, ["平时成绩", "平时成绩总评", "平时", "平时总评"]),
            "期末成绩": find_column(row, ["期末成绩", "考试成绩", "期末", "期末总评"]),
            "总评成绩": find_column(row, ["总评成绩", "总评", "最终成绩", "总评成绩_按50_50"]),
            "_objectives": {},
        }

        for objective in objectives:
            obj_id = objective["id"]
            objective_score = 0.0
            student_attainment = 0.0
            evidence_values = []

            for evidence in objective["evidence"]:
                raw_column = evidence.get("raw_column")
                if not raw_column or raw_column not in row:
                    raise ValueError(f"{obj_id}.{evidence.get('label', evidence.get('id'))}: missing raw_column {raw_column}")
                raw_value = as_float_or_blank(row.get(raw_column))
                if raw_value is None:
                    raise ValueError(f"row {index} {student['学号']} {student['姓名']}: empty score in {raw_column}")

                actual = raw_value / evidence["raw_max"] * evidence["target_score"]
                ev_attainment = actual / evidence["target_score"] if evidence["target_score"] else 0.0
                evidence_key = (obj_id, str(evidence.get("id", evidence.get("label", raw_column))))
                evidence_actuals.setdefault(evidence_key, []).append(actual)
                evidence_values.append(actual)
                objective_score += actual * evidence["evidence_weight"]
                student_attainment += ev_attainment * evidence["evidence_weight"]

            objective_scores.setdefault(obj_id, []).append(objective_score)
            objective_attainments.setdefault(obj_id, []).append(student_attainment)
            student["_objectives"][obj_id] = {
                "evidence_values": evidence_values,
                "score": objective_score,
                "attainment": student_attainment,
            }

        student_rows.append(student)

    summary: dict[str, Any] = {
        "overall_method": overall_method,
        "objectives": {},
        "overall_attainment": 0.0,
        "min_objective_id": None,
    }
    weighted_overall = 0.0
    for objective in objectives:
        obj_id = objective["id"]
        evidence_summary = []
        objective_attainment = 0.0

        for evidence in objective["evidence"]:
            evidence_key = (obj_id, str(evidence.get("id", evidence.get("label", ""))))
            values = evidence_actuals.get(evidence_key, [])
            avg_actual = mean(values) if values else 0.0
            evidence_attainment = avg_actual / evidence["target_score"] if evidence["target_score"] else 0.0
            objective_attainment += evidence_attainment * evidence["evidence_weight"]
            evidence_summary.append(
                {
                    "label": evidence.get("label", evidence.get("id", "")),
                    "average_actual": avg_actual,
                    "attainment": evidence_attainment,
                }
            )

        summary["objectives"][obj_id] = {
            "score_average": mean(objective_scores.get(obj_id, [0.0])),
            "student_attainment_average": mean(objective_attainments.get(obj_id, [0.0])),
            "objective_attainment": objective_attainment,
            "evidence": evidence_summary,
        }
        if objective.get("target_weight") is not None:
            weighted_overall += objective_attainment * objective["target_weight"]

    if objectives:
        min_obj = min(objectives, key=lambda o: summary["objectives"][o["id"]]["objective_attainment"])
        summary["min_objective_id"] = min_obj["id"]
        min_overall = summary["objectives"][min_obj["id"]]["objective_attainment"]
    else:
        min_overall = 0.0

    summary["overall_attainment"] = min_overall if overall_method == "min" else weighted_overall
    return student_rows, summary


def write_main_sheet(
    ws,
    course: dict[str, Any],
    objectives: list[dict[str, Any]],
    student_rows: list[dict[str, Any]],
    summary: dict[str, Any],
    *,
    default_expected: float,
    overall_method: str,
) -> dict[str, float]:
    if not objectives:
        raise ValueError("至少需要 1 个课程目标 M，不能生成空目标达成值计算表。")

    clear_sheet(ws)
    layout = build_objective_layout(objectives)
    objective_end_col = max(item["end_col"] for item in layout.values()) if layout else 6
    last_col = max(objective_end_col, MIN_MAIN_COLUMNS)

    course_name = course.get("name") or "课程"
    title = f"《{course_name}》课程目标达成值计算及分数明细" if course.get("name") else "课程目标达成值计算及分数明细"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    write_cell(ws, 1, 1, title, bold=True, fill=BASE_FILL)
    ws.row_dimensions[1].height = 28

    # Left fixed columns, following the original template layout.
    for col, label in enumerate(["序号", "学号", "学生\n姓名"], start=1):
        write_cell(ws, 2, col, label, bold=False, fill=BASE_FILL)
        ws.merge_cells(start_row=2, start_column=col, end_row=7, end_column=col)

    fixed_labels = {
        2: "课程目标",
        3: "评价方式",
        4: "评价依据权重",
        5: "目标分值",
        6: "赋分",
    }
    for row_num, label in fixed_labels.items():
        ws.merge_cells(start_row=row_num, start_column=4, end_row=row_num, end_column=6)
        write_cell(ws, row_num, 4, label, fill=BASE_FILL)

    for col, label in enumerate(["平时成绩", "期末成绩", "总评成绩"], start=4):
        write_cell(ws, 7, col, label, fill=BASE_FILL, font_color="FF0000")

    for objective_index, objective in enumerate(objectives):
        obj_id = objective["id"]
        obj_layout = layout[obj_id]
        evidence_cols = obj_layout["evidence_cols"]
        score_col = obj_layout["score_col"]
        attainment_col = obj_layout["attainment_col"]
        fill = objective_fill(objective_index)
        if evidence_cols:
            ws.merge_cells(start_row=2, start_column=evidence_cols[0], end_row=2, end_column=evidence_cols[-1])
        write_cell(ws, 2, evidence_cols[0], f"课程目标{obj_id}", bold=False, fill=fill)
        write_cell(ws, 2, score_col, "目标权重", bold=False, fill=fill)
        if objective.get("target_weight") is not None:
            weight_value, weight_format = compact_number(objective["target_weight"], 2)
            write_cell(ws, 2, attainment_col, weight_value, fill=fill, number_format=weight_format, font_color="FF0000")
        else:
            write_cell(ws, 2, attainment_col, "—", fill=fill)

        write_cell(ws, 3, score_col, f"{obj_id}得分", fill=fill)
        write_cell(ws, 3, attainment_col, f"{obj_id}达成度", fill=fill)
        ws.merge_cells(start_row=3, start_column=score_col, end_row=7, end_column=score_col)
        ws.merge_cells(start_row=3, start_column=attainment_col, end_row=7, end_column=attainment_col)

        for evidence, col in zip(objective["evidence"], evidence_cols):
            label = evidence.get("label", evidence.get("id", ""))
            write_cell(ws, 3, col, label, fill=fill, font_color="FF0000")
            write_cell(
                ws,
                4,
                col,
                evidence["evidence_weight"],
                fill=fill,
                number_format=percent_number_format(evidence["evidence_weight"]),
                font_color="FF0000",
            )
            target_value, target_format = compact_number(evidence["target_score"], 2)
            assigned_value, assigned_format = compact_number(evidence["assigned_points"], 2)
            write_cell(ws, 5, col, target_value, fill=fill, number_format=target_format, font_color="FF0000")
            write_cell(ws, 6, col, assigned_value, fill=fill, number_format=assigned_format, font_color="FF0000")
            write_cell(ws, 7, col, f"{label}实得分", fill=fill, font_color="FF0000")

    data_start = 8
    for offset, student in enumerate(student_rows):
        row_num = data_start + offset
        write_cell(ws, row_num, 1, student["序号"])
        write_cell(ws, row_num, 2, student["学号"])
        write_cell(ws, row_num, 3, student["姓名"])
        for col, key in [(4, "平时成绩"), (5, "期末成绩"), (6, "总评成绩")]:
            value = as_float_or_blank(student.get(key))
            write_cell(ws, row_num, col, "" if value is None else rounded(value, 2), number_format="0.00")

        for objective_index, objective in enumerate(objectives):
            obj_id = objective["id"]
            obj_layout = layout[obj_id]
            obj_values = student["_objectives"][obj_id]
            fill = objective_fill(objective_index)
            for value, col in zip(obj_values["evidence_values"], obj_layout["evidence_cols"]):
                write_cell(ws, row_num, col, rounded(value, 2), fill=fill, number_format="0.00")
            write_cell(ws, row_num, obj_layout["score_col"], rounded(obj_values["score"], 2), fill=fill, number_format="0.00")
            write_cell(ws, row_num, obj_layout["attainment_col"], rounded(obj_values["attainment"], 3), fill=fill, number_format="0.000")

    avg_row = data_start + len(student_rows)
    evidence_attainment_row = avg_row + 1
    expected_row = avg_row + 2
    objective_attainment_row = avg_row + 3
    overall_row = avg_row + 4

    for label_row, label in [
        (avg_row, "平均分(V)"),
        (evidence_attainment_row, "评价依据达成值"),
        (expected_row, "目标达成期望值"),
        (objective_attainment_row, "目标达成评价值"),
    ]:
        ws.merge_cells(start_row=label_row, start_column=1, end_row=label_row, end_column=3)
        write_cell(ws, label_row, 1, label, fill=SUMMARY_FILL)

    plain_cols = {
        4: "平时成绩",
        5: "期末成绩",
        6: "总评成绩",
    }
    for col, key in plain_cols.items():
        values = [as_float_or_blank(student.get(key)) for student in student_rows]
        values = [v for v in values if v is not None]
        write_cell(ws, avg_row, col, rounded(mean(values), 2) if values else "", fill=SUMMARY_FILL, number_format="0.00")

    objective_attainment_values: dict[str, float] = {}
    all_objectives_met = True
    for objective_index, objective in enumerate(objectives):
        obj_id = objective["id"]
        obj_layout = layout[obj_id]
        obj_summary = summary["objectives"][obj_id]
        fill = objective_fill(objective_index)
        for evidence, evidence_info, col in zip(objective["evidence"], obj_summary["evidence"], obj_layout["evidence_cols"]):
            write_cell(ws, avg_row, col, rounded(evidence_info["average_actual"], 2), fill=fill, number_format="0.00")
            write_cell(ws, evidence_attainment_row, col, rounded(evidence_info["attainment"], 3), fill=fill, number_format="0.000")
        write_cell(ws, avg_row, obj_layout["score_col"], rounded(obj_summary["score_average"], 2), fill=fill, number_format="0.00")
        write_cell(
            ws,
            avg_row,
            obj_layout["attainment_col"],
            rounded(obj_summary["student_attainment_average"], 3),
            fill=fill,
            number_format="0.000",
        )
        expected = parse_number(
            objective.get("expected_attainment", objective.get("expected_value", default_expected)),
            "expected_attainment",
        )
        ws.merge_cells(start_row=expected_row, start_column=obj_layout["start_col"], end_row=expected_row, end_column=obj_layout["score_col"])
        fill_block(ws, expected_row, expected_row, obj_layout["start_col"], obj_layout["score_col"], fill)
        write_cell(ws, expected_row, obj_layout["start_col"], rounded(expected, 2), fill=fill, number_format="0.00", font_color="FF0000")
        objective_attainment = obj_summary["objective_attainment"]
        objective_attainment_values[obj_id] = objective_attainment
        if objective_attainment < expected:
            all_objectives_met = False
        ws.merge_cells(start_row=objective_attainment_row, start_column=obj_layout["start_col"], end_row=objective_attainment_row, end_column=obj_layout["score_col"])
        fill_block(ws, objective_attainment_row, objective_attainment_row, obj_layout["start_col"], obj_layout["score_col"], fill)
        write_cell(ws, objective_attainment_row, obj_layout["start_col"], rounded(objective_attainment, 3), fill=fill, number_format="0.000")
        for row_num in [evidence_attainment_row, expected_row, objective_attainment_row]:
            for col in [obj_layout["attainment_col"]]:
                write_cell(ws, row_num, col, "", fill=fill)

    overall_label = "总目标达成度（EZ，木桶法）：" if overall_method == "min" else "总目标达成度（EZ）："
    achieved = (
        all_objectives_met and summary["overall_attainment"] >= default_expected
        if overall_method == "min"
        else summary["overall_attainment"] >= default_expected
    )

    ws.merge_cells(start_row=overall_row, start_column=1, end_row=overall_row, end_column=3)
    write_cell(ws, overall_row, 1, "课程目标达成度阈值（EY）：", fill=SUMMARY_FILL)
    ws.merge_cells(start_row=overall_row, start_column=4, end_row=overall_row, end_column=6)
    write_cell(ws, overall_row, 4, rounded(default_expected, 2), fill=SUMMARY_FILL, number_format="0.00", font_color="FF0000")
    ws.merge_cells(start_row=overall_row, start_column=7, end_row=overall_row, end_column=9)
    write_cell(ws, overall_row, 7, overall_label, fill=SUMMARY_FILL)
    ws.merge_cells(start_row=overall_row, start_column=10, end_row=overall_row, end_column=12)
    write_cell(ws, overall_row, 10, rounded(summary["overall_attainment"], 3), fill=SUMMARY_FILL, number_format="0.000")
    ws.merge_cells(start_row=overall_row, start_column=13, end_row=overall_row, end_column=15)
    write_cell(ws, overall_row, 13, "课程目标是否达成：", fill=SUMMARY_FILL)
    ws.merge_cells(start_row=overall_row, start_column=16, end_row=overall_row, end_column=last_col)
    write_cell(ws, overall_row, 16, "是" if achieved else "否", fill=SUMMARY_FILL)

    style_range(ws, 1, overall_row, 1, last_col)
    ws.freeze_panes = "A8"
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 28
    ws.row_dimensions[4].height = 22
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 22
    ws.row_dimensions[7].height = 44

    widths = {1: 6, 2: 14, 3: 12, 4: 10, 5: 10, 6: 10}
    for col in range(7, last_col + 1):
        widths[col] = 12
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    if ws.max_row > overall_row:
        ws.delete_rows(overall_row + 1, ws.max_row - overall_row)
    if ws.max_column > last_col:
        ws.delete_cols(last_col + 1, ws.max_column - last_col)

    ws.print_area = f"A1:{get_column_letter(last_col)}{overall_row}"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    return objective_attainment_values


def write_chart_sheet(ws, objectives: list[dict[str, Any]], objective_attainments: dict[str, float], default_expected: float) -> None:
    clear_sheet(ws)
    headers = ["课程目标", "达成度", "期望值"]
    for col, header in enumerate(headers, start=1):
        write_cell(ws, 1, col, header, bold=True, fill=HEADER_FILL)
    for idx, objective in enumerate(objectives, start=1):
        row_num = idx + 1
        write_cell(ws, row_num, 1, f"课程目标{idx}")
        write_cell(ws, row_num, 2, rounded(objective_attainments[objective["id"]], 3), number_format="0.000")
        write_cell(
            ws,
            row_num,
            3,
            rounded(
                parse_number(
                    objective.get("expected_attainment", objective.get("expected_value", default_expected)),
                    "expected_attainment",
                ),
                2,
            ),
            number_format="0.00",
        )
    ws.sheet_view.showGridLines = False
    end_row = len(objectives) + 1
    if ws.max_row > end_row:
        ws.delete_rows(end_row + 1, ws.max_row - end_row)
    if ws.max_column > 3:
        ws.delete_cols(4, ws.max_column - 3)
    for col in range(1, 4):
        ws.column_dimensions[get_column_letter(col)].width = 16

    if ws._charts:
        chart = ws._charts[0]
        cats = Reference(ws, min_col=1, min_row=2, max_row=end_row)
        data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=end_row)
        chart.series.clear()
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)


def workbook_has_formulas(path: Path) -> list[tuple[str, str, str]]:
    wb = load_workbook(path, data_only=False)
    formulas: list[tuple[str, str, str]] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas.append((ws.title, cell.coordinate, cell.value))
    return formulas


def main() -> None:
    parser = argparse.ArgumentParser(description="Render attainment detail workbook from the bundled template.")
    parser.add_argument("config", type=Path, help="Validated config JSON path")
    parser.add_argument("--grades", required=True, type=Path, help="Grades CSV path")
    parser.add_argument("--output", required=True, type=Path, help="Output xlsx path")
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="Template xlsx path")
    parser.add_argument("--default-expected", type=float, default=0.7, help="Default expected attainment threshold")
    parser.add_argument(
        "--overall-method",
        choices=sorted(VALID_OVERALL_METHODS),
        help="Overall attainment aggregation method (default: config overall_method or 'min')",
    )
    parser.add_argument("--tolerance", type=float, default=1e-6, help="Validation tolerance")
    args = parser.parse_args()

    config = load_config(args.config)
    overall_method = resolve_overall_method(config, args.overall_method)
    objectives, warnings = validate_config(config, args.tolerance, overall_method=overall_method)
    if warnings:
        raise SystemExit("配置未通过校验，不能生成正式模板表：\n" + "\n".join(warnings))

    grade_rows = read_grades(args.grades)
    student_rows, summary = calculate_student_rows(grade_rows, objectives, overall_method=overall_method)

    args.output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(args.template, args.output)
    wb = load_workbook(args.output)

    if "课程目标达成度" not in wb.sheetnames:
        raise SystemExit("模板缺少工作表：课程目标达成度")
    if "绘图" not in wb.sheetnames:
        wb.create_sheet("绘图")
    for sheet_name in ["百分制转化", "百分制转换"]:
        if sheet_name in wb.sheetnames:
            wb.remove(wb[sheet_name])

    objective_attainments = write_main_sheet(
        wb["课程目标达成度"],
        config.get("course", {}),
        objectives,
        student_rows,
        summary,
        default_expected=args.default_expected,
        overall_method=overall_method,
    )
    write_chart_sheet(wb["绘图"], objectives, objective_attainments, args.default_expected)

    wb.save(args.output)
    formulas = workbook_has_formulas(args.output)
    if formulas:
        raise SystemExit(f"输出文件仍包含公式，请检查：{formulas[:5]}")

    print(
        {
            "output": str(args.output),
            "overall_method": overall_method,
            "student_count": len(student_rows),
            "objective_count": len(objectives),
            "overall_attainment": round(summary["overall_attainment"], 3),
            "formula_count": 0,
        }
    )


if __name__ == "__main__":
    main()
