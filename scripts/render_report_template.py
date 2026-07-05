#!/usr/bin/env python3
"""Render a replicated Word course-attainment report from the bundled template.

Inputs are deliberately data-driven so the same template can be reused when the
course, objective count, evidence count, chart values, and detail image change.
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
from docx.oxml.ns import qn
from lxml import etree


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = SKILL_ROOT / "templates" / "课程目标达成评价报告_空模板.docx"
CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"c": CHART_NS}


def fmt(value: float, digits: int = 2) -> str:
    return f"{float(value):.{digits}f}"


def fmt4(value: float) -> str:
    return f"{float(value):.4f}"


def pct(value: float, digits: int = 2) -> str:
    return f"{float(value) * 100:.{digits}f}%"


def pct_compact(value: float, digits: int = 2) -> str:
    percent = float(value) * 100
    if abs(percent - round(percent)) < 10 ** (-digits):
        return f"{int(round(percent))}%"
    return f"{percent:.{digits}f}%"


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


def set_cell(table, row: int, col: int, text: Any) -> None:
    table.cell(row, col).text = "" if text is None else str(text)


def clear_paragraph_runs(paragraph) -> None:
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def append_text_with_breaks(paragraph, text: str, *, underline: bool = False) -> None:
    parts = str(text).split("\n")
    for idx, part in enumerate(parts):
        if idx:
            paragraph.add_run().add_break()
        run = paragraph.add_run(part)
        if underline:
            run.underline = True


def write_term_paragraph(paragraph, course: dict[str, Any], report: dict[str, Any]) -> None:
    text = term_line(course, report)
    match = re.search(r"(\d{2}\s*\d{2})\s*[—-]\s*(\d{2}\s*\d{2}).*?学年第\s*([一二12])\s*学期", text)
    clear_paragraph_runs(paragraph)
    if match:
        start, end, semester = match.groups()
        run = paragraph.add_run(f"  {start}  — {end}    学年第 {semester_cn(semester)}  学期")
        run.underline = True
        return
    run = paragraph.add_run(text)
    run.underline = True


def report_title(course: dict[str, Any], report: dict[str, Any]) -> str:
    title = str(report.get("report_title") or "课程目标达成评价报告").strip()
    institution = str(
        deep_get(
            report,
            "institution_name",
            "school_name",
            "university_name",
            default=course.get("institution_name", course.get("school_name", course.get("university_name", ""))),
        )
    ).strip()
    if institution and not title.startswith(institution):
        return f"{institution}{title}"
    return title


def write_title_paragraph(paragraph, course: dict[str, Any], report: dict[str, Any]) -> None:
    clear_paragraph_runs(paragraph)
    paragraph.add_run(report_title(course, report))


def write_course_category_paragraph(paragraph, report: dict[str, Any]) -> None:
    category = str(report.get("course_category", "")).strip()
    options = ["学科专业必修", "专业选修", "通识必修", "通识选修"]
    clear_paragraph_runs(paragraph)
    paragraph.add_run("课程类别√：")
    option_text = "  ".join(f"{option}（{'√' if category == option else ' '}）" for option in options)
    run = paragraph.add_run(option_text)
    run.underline = True


def assessment_form_text(report: dict[str, Any]) -> str:
    default = (
        "闭卷笔试（ ）  开卷笔试（ ）  实验操作（ ） 课程设计（ ）\n"
        "调查报告（ ）  课程论文（ ）  案例分析（ ） 技术演示（ ）   \n"
        "艺术创作（ ）  表演（ ）  体测（ ） 其他（ ）【考核形式说明】        "
    )
    return str(report.get("assessment_form_text", default)).replace("【考核形式说明】", str(report.get("assessment_other", "")))


def write_assessment_form_cell(cell, report: dict[str, Any]) -> None:
    text = assessment_form_text(report)
    cell.text = ""
    paragraph = cell.paragraphs[0]
    clear_paragraph_runs(paragraph)
    match = re.match(r"(?s)(.*其他（[ √]?）)(.*?)(\s*)$", text)
    if not match or not match.group(2).strip():
        append_text_with_breaks(paragraph, text)
        return
    prefix, fill, suffix = match.groups()
    fill_match = re.match(r"(?s)(\s*)(.*?)(\s*)$", fill)
    leading, fill_core, trailing = fill_match.groups() if fill_match else ("", fill, "")
    append_text_with_breaks(paragraph, prefix + leading)
    if fill_core:
        append_text_with_breaks(paragraph, fill_core, underline=True)
    append_text_with_breaks(paragraph, trailing + suffix)


def paragraph_has_drawing(paragraph) -> bool:
    return bool(paragraph._p.findall(".//" + qn("w:drawing")))


def apply_pagination_rules(doc: Document) -> None:
    for idx, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if text == "四、课程目标达成评价结果":
            paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.keep_with_next = True
            paragraph.paragraph_format.keep_together = True
        elif text == "课程考核成绩评价结果":
            paragraph.paragraph_format.keep_with_next = True
            paragraph.paragraph_format.keep_together = True
        elif text.startswith("图1") and "课程目标达成评价值" in text:
            paragraph.paragraph_format.keep_together = True
            for candidate in reversed(doc.paragraphs[:idx]):
                if paragraph_has_drawing(candidate):
                    candidate.paragraph_format.page_break_before = True
                    candidate.paragraph_format.keep_with_next = True
                    candidate.paragraph_format.keep_together = True
                    break


def clear_table_vertical_merges(table) -> None:
    for tr in table._tbl.tr_lst:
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


def ensure_rows_before_summary(table, target_rows: int) -> None:
    while len(table.rows) < target_rows:
        clone_row_before(table, len(table.rows) - 1, len(table.rows) - 2)
    while len(table.rows) > target_rows:
        delete_row(table, len(table.rows) - 2)


def semester_cn(value: str) -> str:
    mapping = {"1": "一", "2": "二", "一": "一", "二": "二"}
    return mapping.get(str(value).strip(), str(value).strip())


def term_line(course: dict[str, Any], report: dict[str, Any]) -> str:
    if report.get("term_line"):
        return report["term_line"]
    term = str(course.get("term", "")).strip()
    match = re.match(r"(\d{4})\D+(\d{4})\D*([12一二])?", term)
    if match:
        start, end, semester = match.groups()
        semester_text = semester_cn(semester or course.get("semester", ""))
        return f"  {start[:2]} {start[2:]}  — {end[:2]} {end[2:]}    学年第 {semester_text}  学期"
    return str(report.get("school_year_text") or term or "          学年第    学期")


def course_category_line(report: dict[str, Any]) -> str:
    category = str(report.get("course_category", "")).strip()
    options = ["学科专业必修", "专业选修", "通识必修", "通识选修"]
    marks = {name: "√" if category == name else " " for name in options}
    return (
        f"课程类别√：学科专业必修（{marks['学科专业必修']}） "
        f"专业选修（{marks['专业选修']}） "
        f"通识必修（{marks['通识必修']}） "
        f"通识选修（{marks['通识选修']}）"
    )


def objective_title(objective: dict[str, Any], index: int) -> str:
    text = str(objective.get("name") or objective.get("title") or f"目标{index}")
    return re.sub(r"^目标\d+[：:]\s*", "", text)


def assigned_points(objective: dict[str, Any]) -> float:
    if "assigned_points" in objective:
        return float(objective["assigned_points"])
    if "expected_points" in objective:
        return float(objective["expected_points"])
    return float(objective["target_weight"]) * 100


def objective_summary(check: dict[str, Any]) -> dict[str, Any]:
    summary = check.get("grade_summary", {})
    if not summary:
        raise ValueError("attainment check JSON must contain grade_summary")
    return summary


def expected_values(objectives: list[dict[str, Any]], report: dict[str, Any]) -> list[float]:
    if "expected_values" in report:
        values = report["expected_values"]
        if isinstance(values, dict):
            return [float(values.get(obj["id"], values.get(str(i + 1), report.get("expected_value", 0.7)))) for i, obj in enumerate(objectives)]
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
    for evidence in objective.get("evidence", []):
        note = evidence.get("source_note") or evidence.get("raw_column") or ""
        lines.append(f"{evidence.get('label', evidence.get('id', '评价依据'))}：{note}")
    return "\n".join(lines)


def objective_weight_formula(objective: dict[str, Any]) -> str:
    terms = []
    assigned = []
    for evidence in objective.get("evidence", []):
        weight = float(evidence.get("evidence_weight", 0))
        target = float(evidence.get("target_score", 0))
        points = float(evidence.get("assigned_points", weight * target))
        terms.append(f"{pct_compact(weight, 2)}×{compact(target)}")
        assigned.append(compact(points))
    assigned_total = compact(sum(float(evidence.get("assigned_points", 0)) for evidence in objective.get("evidence", [])))
    if assigned_total == "0":
        assigned_total = compact(float(objective["target_weight"]) * 100)
    return (
        f"({' + '.join(terms)})/100={pct(float(objective['target_weight']), 0)}\n"
        f"对应大纲表5及合理性审批表：{'+'.join(assigned)}={assigned_total}"
    )


def table3_subtasks(objective: dict[str, Any]) -> list[tuple[str, float]]:
    subtasks = objective.get("subtasks") or objective.get("assessment_subtasks") or objective.get("exam_subtasks")
    if subtasks:
        result = []
        for item in subtasks:
            if isinstance(item, dict):
                result.append((str(item.get("name") or item.get("label") or item.get("task") or "子任务"), float(item.get("score", item.get("points", 0)))))
            elif isinstance(item, (list, tuple)) and len(item) >= 2:
                result.append((str(item[0]), float(item[1])))
        return result[:3]
    evidence = objective.get("evidence", [])
    if len(evidence) <= 3:
        return [(str(item.get("label", item.get("id", "评价依据"))), float(item.get("assigned_points", 0))) for item in evidence]
    first = [(str(item.get("label", item.get("id", "评价依据"))), float(item.get("assigned_points", 0))) for item in evidence[:2]]
    rest = sum(float(item.get("assigned_points", 0)) for item in evidence[2:])
    return first + [("其他评价依据", rest)]


def table3_task(objective: dict[str, Any]) -> str:
    return str(
        objective.get("assessment_task")
        or objective.get("exam_task")
        or objective.get("task")
        or "课程综合考核任务"
    )


def objective_analysis(objective: dict[str, Any], obj_summary: dict[str, Any], expected: float, report: dict[str, Any], index: int) -> tuple[str, str, str]:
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
    status = "已达到预期目标" if attainment >= expected else "低于期望值，需要重点改进"
    evidence = obj_summary.get("evidence", [])
    weakest = min(evidence, key=lambda item: float(item.get("attainment", 0))) if evidence else {"label": "相关评价依据"}
    description = f"课程目标 {index} 达成值为{fmt4(attainment)}，期望值为{fmt(expected, 2)}，{status}。"
    problem = f"1. {weakest.get('label', '相关评价依据')}达成值相对较低，说明该目标下仍存在薄弱环节。\n2. 后续需要继续结合成绩来源复核学生在该目标中的表现差异。"
    improvement = "1. 后续教学应围绕薄弱评价依据增加过程性反馈和阶段性训练。\n2. 继续细化成绩记录和评分标准，保证课程目标达成评价可追溯。"
    return description, problem, improvement


def previous_improvements(report: dict[str, Any]) -> list[tuple[str, str, str]]:
    items = report.get("previous_improvements") or []
    result = []
    for idx, item in enumerate(items, start=1):
        if isinstance(item, dict):
            result.append(
                (
                    str(item.get("problem", f"问题 {idx}：上一次考核存在的问题")),
                    str(item.get("measure", item.get("improvement", f"改进措施 {idx}：针对问题{idx}采取的改进措施"))),
                    str(item.get("effect", f"成效 {idx}：问题{idx}改进措施的实施效果")),
                )
            )
    if result:
        return result
    return [
        (
            "问题 1：部分评价依据的过程记录还不够细化",
            "改进措施 1：\n后续课程进一步区分作业、实验/实训和终结性考核记录，明确每类评价依据的来源列和评分标准。",
            "成效 1：\n本次报告已通过配置校验和来源说明保证各评价依据赋分比例一致、来源可追溯。",
        ),
        (
            "问题 2：综合性任务的分析深度仍需提升",
            "改进措施 2：\n在后续教学中增加阶段性检查，重点审核选题合理性、数据处理过程、结果解释和结论论证。",
            "成效 2：\n课程目标达成情况可通过明细表与报告同步核查，后续将继续围绕薄弱评价依据进行改进。",
        ),
    ]


def fill_basic_table(doc: Document, course: dict[str, Any], report: dict[str, Any], objectives: list[dict[str, Any]], expected: list[float]) -> None:
    write_term_paragraph(doc.paragraphs[1], course, report)
    write_course_category_paragraph(doc.paragraphs[4], report)

    table = doc.tables[0]
    set_cell(table, 0, 2, deep_get(report, "open_unit", "department", default=course.get("department", course.get("open_unit", ""))))
    set_cell(table, 0, 6, deep_get(report, "teaching_office", "major", default=course.get("teaching_office", course.get("major", ""))))
    set_cell(table, 1, 2, course.get("name", ""))
    set_cell(table, 1, 6, course.get("teacher", ""))
    set_cell(table, 2, 2, course.get("classes", course.get("class", "")))
    write_assessment_form_cell(table.cell(3, 1), report)
    set_cell(table, 4, 2, deep_get(report, "selected_count", default=course.get("selected_count", "")))
    set_cell(table, 4, 4, deep_get(report, "evaluated_count", default=course.get("evaluated_count", "")))
    set_cell(table, 4, 7, fmt(expected[0], 2) if len(set(expected)) > 1 else fmt(expected[0], 1))
    set_cell(table, 5, 2, report.get("responsible_person", course.get("teacher", "")))
    set_cell(table, 5, 4, report.get("participants", course.get("teacher", "")))


def fill_objective_method_table(doc: Document, objectives: list[dict[str, Any]]) -> None:
    table = doc.tables[1]
    ensure_simple_body_rows(table, len(objectives) + 1)
    for idx, objective in enumerate(objectives, start=1):
        set_cell(table, idx, 0, f"目标{idx}：{objective_title(objective, idx)}")
        set_cell(table, idx, 1, objective.get("graduation_requirement", ""))
        content = objective.get("assessment_content") or objective.get("content") or f"围绕课程目标{idx}开展相关教学内容与评价任务。"
        method = objective.get("assessment_method") or "、".join(str(e.get("label", e.get("id", ""))) for e in objective.get("evidence", []))
        set_cell(table, idx, 2, content)
        set_cell(table, idx, 3, method)


def fill_task_distribution_table(doc: Document, objectives: list[dict[str, Any]]) -> None:
    table = doc.tables[2]
    ensure_rows_before_summary(table, len(objectives) + 2)
    totals = [0.0, 0.0, 0.0]
    for idx, objective in enumerate(objectives, start=1):
        subtasks = table3_subtasks(objective)
        score = float(objective.get("task_score", assigned_points(objective)))
        set_cell(table, idx, 0, f"课程目标 {idx}")
        set_cell(table, idx, 1, table3_task(objective))
        set_cell(table, idx, 2, compact(score))
        for sub_idx in range(3):
            label_col = 3 + sub_idx * 2
            score_col = label_col + 1
            if sub_idx < len(subtasks):
                label, points = subtasks[sub_idx]
                set_cell(table, idx, label_col, label)
                set_cell(table, idx, score_col, compact(points))
                totals[sub_idx] += points
            else:
                set_cell(table, idx, label_col, "—")
                set_cell(table, idx, score_col, "—")
    total_row = len(table.rows) - 1
    set_cell(table, total_row, 0, "合计")
    set_cell(table, total_row, 1, "—")
    set_cell(table, total_row, 2, compact(sum(assigned_points(objective) for objective in objectives)))
    for sub_idx, total in enumerate(totals):
        set_cell(table, total_row, 3 + sub_idx * 2, "—")
        set_cell(table, total_row, 4 + sub_idx * 2, compact(total) if total else "—")


def fill_attainment_result_table(
    doc: Document,
    objectives: list[dict[str, Any]],
    grade_summary: dict[str, Any],
    report: dict[str, Any],
) -> None:
    table = doc.tables[3]
    evidence_rows = sum(len(objective.get("evidence", [])) for objective in objectives)
    ensure_rows_before_summary(table, evidence_rows + 2)
    clear_table_vertical_merges(table)
    objective_summaries = grade_summary["objectives"]

    row_idx = 1
    for obj_idx, objective in enumerate(objectives, start=1):
        obj_id = objective["id"]
        obj_summary = objective_summaries[obj_id]
        attainment_terms = [
            f"{pct_compact(float(item['evidence_weight']), 2)}×{fmt4(float(item['attainment']))}"
            for item in obj_summary.get("evidence", [])
        ]
        target_attainment_text = f"{fmt4(float(obj_summary['objective_attainment']))}\n({' + '.join(attainment_terms)})"
        basis_text = evidence_source_text(objective, report)
        start_row = row_idx
        for evidence in obj_summary.get("evidence", []):
            set_cell(table, row_idx, 2, evidence.get("label", evidence.get("id", "")))
            set_cell(table, row_idx, 3, pct_compact(float(evidence["evidence_weight"]), 2))
            set_cell(table, row_idx, 4, compact(float(evidence["target_score"])))
            set_cell(table, row_idx, 5, fmt(float(evidence["average_actual"]), 2))
            set_cell(table, row_idx, 6, fmt4(float(evidence["attainment"])))
            row_idx += 1
        end_row = row_idx - 1
        merge_vertical_block(table, start_row, end_row, 0, f"课程目标{obj_idx}\n{objective_weight_formula(objective)}")
        merge_vertical_block(table, start_row, end_row, 1, basis_text)
        merge_vertical_block(table, start_row, end_row, 7, target_attainment_text)

    overall_formula = " + ".join(
        [
            f"{fmt(float(objective['target_weight']), 2)}×{fmt4(float(objective_summaries[objective['id']]['objective_attainment']))}"
            for objective in objectives
        ]
    )
    overall = float(grade_summary["overall_attainment"])
    set_cell(
        table,
        len(table.rows) - 1,
        0,
        f"整体课程目标达成值（各个目标：目标权重×目标达成评价值之和）={overall_formula}={fmt4(overall)}",
    )


def fill_analysis_table(doc: Document, objectives: list[dict[str, Any]], grade_summary: dict[str, Any], expected: list[float], report: dict[str, Any]) -> None:
    table = doc.tables[4]
    ensure_simple_body_rows(table, len(objectives) + 1)
    objective_summaries = grade_summary["objectives"]
    for idx, objective in enumerate(objectives, start=1):
        description, problem, improvement = objective_analysis(
            objective, objective_summaries[objective["id"]], expected[idx - 1], report, idx
        )
        set_cell(table, idx, 0, f"课程目标 {idx}")
        set_cell(table, idx, 1, description)
        set_cell(table, idx, 2, problem)
        set_cell(table, idx, 3, improvement)


def fill_previous_improvement_table(doc: Document, report: dict[str, Any]) -> None:
    table = doc.tables[5]
    items = previous_improvements(report)
    target_rows = max(2, len(items) * 2)
    ensure_simple_body_rows(table, target_rows, header_rows=0)
    for idx, (problem, measure, effect) in enumerate(items, start=1):
        row = (idx - 1) * 2
        set_cell(table, row, 0, problem)
        set_cell(table, row, 1, measure)
        set_cell(table, row + 1, 0, problem)
        set_cell(table, row + 1, 1, effect)


def set_cache_points(cache, values: list[str]) -> None:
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


def patch_chart_xml(xml_bytes: bytes, categories: list[str], attainments: list[float], expected: list[float]) -> bytes:
    root = etree.fromstring(xml_bytes)
    for external_data in root.xpath(".//c:externalData", namespaces=NS):
        external_data.getparent().remove(external_data)
    series_names = ["达成度", "期望值"]
    series_values = [[fmt(value, 2) for value in attainments], [fmt(value, 2) for value in expected]]
    for idx, ser in enumerate(root.xpath(".//c:ser", namespaces=NS)):
        str_cache = ser.find(".//c:tx//c:strCache", namespaces=NS)
        if str_cache is not None:
            set_cache_points(str_cache, [series_names[idx] if idx < len(series_names) else f"系列{idx + 1}"])
        cat_cache = ser.find(".//c:cat//c:strCache", namespaces=NS)
        if cat_cache is not None:
            set_cache_points(cat_cache, categories)
        num_cache = ser.find(".//c:val//c:numCache", namespaces=NS)
        if num_cache is not None:
            set_cache_points(num_cache, series_values[idx] if idx < len(series_values) else ["0"] * len(categories))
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


def patch_package(docx_path: Path, detail_image: Path, categories: list[str], attainments: list[float], expected: list[float]) -> None:
    replacements: dict[str, bytes] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        if "word/charts/chart1.xml" in names:
            replacements["word/charts/chart1.xml"] = patch_chart_xml(
                zf.read("word/charts/chart1.xml"), categories, attainments, expected
            )
        if "word/charts/_rels/chart1.xml.rels" in names:
            replacements["word/charts/_rels/chart1.xml.rels"] = patch_chart_rels(
                zf.read("word/charts/_rels/chart1.xml.rels")
            )
        image_names = [name for name in zf.namelist() if name.startswith("word/media/") and name.lower().endswith(".png")]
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
    detail_image: Path,
    output: Path,
) -> None:
    if not template.exists():
        raise FileNotFoundError(template)
    if not detail_image.exists():
        raise FileNotFoundError(detail_image)

    course = config.get("course", {})
    objectives = config.get("objectives", [])
    if not objectives:
        raise ValueError("config must contain at least one objective")
    if check.get("warnings"):
        raise ValueError(f"attainment check still has warnings: {check['warnings']}")
    summary = objective_summary(check)
    report = {**config.get("report", {}), **metadata.get("report", {}), **metadata}
    expected = expected_values(objectives, report)
    if len(expected) != len(objectives):
        raise ValueError("expected_values length must match objectives length")

    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, output)
    doc = Document(output)
    write_title_paragraph(doc.paragraphs[0], course, report)
    fill_basic_table(doc, course, report, objectives, expected)
    fill_objective_method_table(doc, objectives)
    fill_task_distribution_table(doc, objectives)
    fill_attainment_result_table(doc, objectives, summary, report)
    fill_analysis_table(doc, objectives, summary, expected, report)
    fill_previous_improvement_table(doc, report)
    apply_pagination_rules(doc)
    doc.core_properties.title = f"{course.get('name', '')}{report_title(course, report)}"
    doc.core_properties.subject = "course-attainment-report-general"
    doc.save(output)

    categories = [str(obj.get("id", f"M{idx}")) for idx, obj in enumerate(objectives, start=1)]
    attainments = [float(summary["objectives"][obj["id"]]["objective_attainment"]) for obj in objectives]
    patch_package(output, detail_image, categories, attainments, expected)

    xml = document_xml(output)
    placeholders = re.findall(r"【[^】]+】", xml)
    if placeholders:
        raise ValueError(f"rendered report still contains placeholders: {sorted(set(placeholders))}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=Path, help="course attainment config JSON")
    parser.add_argument("--check-json", required=True, type=Path, help="attainment_check.json generated by check_attainment_config.py")
    parser.add_argument("--detail-image", required=True, type=Path, help="PNG screenshot/export of the Excel detail sheet")
    parser.add_argument("--output", required=True, type=Path, help="output .docx")
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="Word template .docx")
    parser.add_argument("--metadata", type=Path, help="optional report metadata JSON")
    args = parser.parse_args()

    render_report(
        config=load_json(args.config),
        check=load_json(args.check_json),
        metadata=load_json(args.metadata),
        template=args.template,
        detail_image=args.detail_image,
        output=args.output,
    )
    print(args.output)


if __name__ == "__main__":
    main()
