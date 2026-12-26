#!/usr/bin/env python3
"""Verify a rendered Word course-attainment report against the 2026.12.24 (or legacy) contract."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.shape import WD_INLINE_SHAPE_TYPE
from docx.oxml.ns import qn
from lxml import etree


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_MANIFEST = SKILL_ROOT / "references" / "report-template-manifest.json"
DEFAULT_ENFORCE_EXPLICIT_INSTITUTION = True

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"w": W_NS, "a": A_NS, "c": CHART_NS}

EXPECTED_SECTION_SETUPS = [
    (6623685, 9359900, 720090, 720090, 720090, 720090),
    (9359900, 6623685, 720090, 720090, 720090, 720090),
    (6623685, 9359900, 720090, 720090, 720090, 720090),
]
EXPECTED_TABLE_COLS = [8, 4, 13, 10, 4, 2]
SOURCE_TEMPLATE_STRINGS = [
    "附件5",
    "黄运平",
    "月平",
    "陈华",
    "陶月平",
    "张雯",
    "30385",
    "计算机科学与技术学院试卷命题及审核记录表",
    "Python 与 AI 编程",
    "Python与 AI 编程",
    "20241066001",
    "宋晓歌",
    "/Users/",
    "C:\\Users\\",
    "file://",
]


def load_json(path: Path | None) -> dict[str, Any]:
    if path is None:
        return {}
    if not path.exists():
        raise FileNotFoundError(path)
    return json.loads(path.read_text(encoding="utf-8"))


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


def expected_section_setups(manifest: dict[str, Any]) -> list[tuple[int, int, int, int, int, int]]:
    sections = manifest.get("section_page_setup")
    if not isinstance(sections, list):
        return EXPECTED_SECTION_SETUPS
    result = []
    for item in sections:
        if not isinstance(item, dict):
            continue
        result.append(
            (
                int(item["page_width"]),
                int(item["page_height"]),
                int(item["left_margin"]),
                int(item["right_margin"]),
                int(item["top_margin"]),
                int(item["bottom_margin"]),
            )
        )
    return result or EXPECTED_SECTION_SETUPS


def expected_table_cols(manifest: dict[str, Any], table3_mode: str, config: dict[str, Any], report: dict[str, Any]) -> list[int]:
    tables = manifest.get("tables")
    if not isinstance(tables, list):
        base = list(EXPECTED_TABLE_COLS)
    else:
        base = [int(item["cols"]) for item in tables if isinstance(item, dict) and "cols" in item] or list(EXPECTED_TABLE_COLS)
    if len(base) >= 3:
        objectives = config.get("objectives", [])
        if table3_mode == "task":
            explicit_headers = config.get("task_subtask_headers") or report.get("task_subtask_headers") or []
            slots = [3, len(explicit_headers)]
            for obj in objectives:
                raw_subs = obj.get("subtasks") or obj.get("assessment_subtasks") or obj.get("task_subtasks") or obj.get("exam_items") or []
                slots.append(len(raw_subs))
                for it in raw_subs:
                    if isinstance(it, dict) and it.get("slot") is not None:
                        slots.append(int(it["slot"]))
            base[2] = 3 + 2 * max(slots)
        else:
            types: list[str] = []
            explicit_types = config.get("exam_question_types") or report.get("exam_question_types") or []
            for t in explicit_types:
                if str(t).strip() and str(t).strip() not in types:
                    types.append(str(t).strip())
            for obj in objectives:
                for it in obj.get("exam_items") or []:
                    if isinstance(it, dict):
                        t = str(it.get("type") or "").strip()
                        if t and t not in types:
                            types.append(t)
            base[2] = 3 + 2 * max(5, len(types))
    return base


def expected_chart_size(manifest: dict[str, Any]) -> tuple[int, int]:
    charts = manifest.get("inline_charts")
    if isinstance(charts, list) and charts and isinstance(charts[0], dict):
        return (int(charts[0]["width"]), int(charts[0]["height"]))
    return (6616700, 3657600)


def section_tuple(section) -> tuple[int, int, int, int, int, int]:
    return (
        section.page_width,
        section.page_height,
        section.left_margin,
        section.right_margin,
        section.top_margin,
        section.bottom_margin,
    )


def table_cols(table) -> int:
    return max(len(row.cells) for row in table.rows)


def collect_text(doc: Document) -> str:
    chunks = [para.text for para in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)
    return "\n".join(chunks)


def zip_texts(docx_path: Path) -> dict[str, str]:
    result = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        for name in zf.namelist():
            data = zf.read(name)
            result[name] = data.decode("utf-8", errors="ignore")
    return result


def media_hashes(docx_path: Path) -> dict[str, str]:
    hashes = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("word/media/"):
                hashes[name] = hashlib.sha256(zf.read(name)).hexdigest()
    return hashes


def image_hash(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def chart_series(docx_path: Path) -> dict[str, list[str]]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        xml = zf.read("word/charts/chart1.xml")
    root = etree.fromstring(xml)
    output: dict[str, list[str]] = {}
    for ser in root.xpath(".//c:ser", namespaces=NS):
        name_node = ser.find(".//c:tx//c:strCache//c:pt//c:v", namespaces=NS)
        name = name_node.text if name_node is not None else f"series_{len(output) + 1}"
        cat_nodes = ser.findall(".//c:cat//c:strCache//c:pt//c:v", namespaces=NS)
        val_nodes = ser.findall(".//c:val//c:numCache//c:pt//c:v", namespaces=NS)
        output[f"{name}:categories"] = [node.text or "" for node in cat_nodes]
        output[f"{name}:values"] = [node.text or "" for node in val_nodes]
    return output


def has_direct_underline(run) -> bool:
    r_pr = run._r.rPr
    if r_pr is None:
        return False
    u = r_pr.find(qn("w:u"))
    if u is None:
        return False
    return u.get(qn("w:val"), "single") not in ("none", "0", "false")


def is_underlined(run) -> bool:
    return bool(run.underline or has_direct_underline(run))


def paragraph_has_property(paragraph, property_name: str) -> bool:
    p_pr = paragraph._p.pPr
    if p_pr is None:
        return False
    node = p_pr.find(qn(f"w:{property_name}"))
    if node is None:
        return False
    val = node.get(qn("w:val"))
    return val not in ("0", "false", "False")


def paragraph_has_drawing(paragraph) -> bool:
    return bool(paragraph._p.findall(".//" + qn("w:drawing")))


def semester_cn(value: str) -> str:
    mapping = {"1": "一", "2": "二", "一": "一", "二": "二"}
    return mapping.get(str(value).strip(), str(value).strip())


def merged_report_metadata(config: dict[str, Any], metadata: dict[str, Any]) -> dict[str, Any]:
    return {**config.get("report", {}), **metadata.get("report", {}), **metadata}


def expected_values(config: dict[str, Any], metadata: dict[str, Any]) -> list[float]:
    objectives = config.get("objectives", [])
    report = merged_report_metadata(config, metadata)
    if "expected_values" in report:
        values = report["expected_values"]
        if isinstance(values, dict):
            return [
                float(values.get(obj["id"], values.get(str(i + 1), report.get("expected_value", 0.7))))
                for i, obj in enumerate(objectives)
            ]
        return [float(value) for value in values]
    default = float(report.get("expected_value", 0.7))
    return [float(obj.get("expected_value", obj.get("expected_attainment", default))) for obj in objectives]


def expected_institution(config: dict[str, Any], report: dict[str, Any]) -> str:
    course = config.get("course", {})
    for key in ("institution_name", "school_name", "university_name"):
        value = report.get(key) or course.get(key)
        if value:
            return str(value).strip()
    return ""


def expected_assessment_other(report: dict[str, Any]) -> str:
    if report.get("assessment_other"):
        return str(report["assessment_other"]).strip()
    text = str(report.get("assessment_form_text", ""))
    match = re.search(r"其他（√）\s*([^\n\r]+)", text)
    return match.group(1).strip() if match else ""


def resolve_overall_method(config: dict[str, Any], check: dict[str, Any]) -> str:
    raw = (
        check.get("overall_method")
        or check.get("grade_summary", {}).get("overall_method")
        or config.get("overall_method")
        or "min"
    )
    return str(raw).strip().lower()


def resolve_attainment_decimals(config: dict[str, Any], check: dict[str, Any]) -> int:
    raw = (
        check.get("attainment_decimals")
        or check.get("grade_summary", {}).get("attainment_decimals")
        or config.get("attainment_decimals")
        or 2
    )
    return int(raw)


def resolve_table3_mode(config: dict[str, Any], report: dict[str, Any]) -> str:
    raw = str(report.get("table3_mode") or config.get("table3_mode") or "auto").strip().lower()
    if raw in ("exam", "task"):
        return raw
    if config.get("exam_question_types") or report.get("exam_question_types"):
        return "exam"
    objectives = config.get("objectives", [])
    if any(obj.get("exam_items") for obj in objectives):
        return "exam"
    if any(obj.get("subtasks") or obj.get("assessment_subtasks") or obj.get("task_subtasks") for obj in objectives):
        return "task"
    return "exam"


def verify_report(
    docx_path: Path,
    *,
    config: dict[str, Any],
    check: dict[str, Any],
    metadata: dict[str, Any],
    template_manifest: dict[str, Any] | None,
    detail_image: Path | None,
    enforce_explicit_institution: bool = DEFAULT_ENFORCE_EXPLICIT_INSTITUTION,
) -> dict[str, Any]:
    errors: list[str] = []
    warnings: list[str] = []
    if not docx_path.exists():
        raise FileNotFoundError(docx_path)

    doc = Document(docx_path)
    texts = zip_texts(docx_path)
    document_xml = texts.get("word/document.xml", "")
    chart_xml = texts.get("word/charts/chart1.xml", "")
    chart_rels = texts.get("word/charts/_rels/chart1.xml.rels", "")
    full_text = collect_text(doc)
    report = merged_report_metadata(config, metadata)
    template_manifest = template_manifest or {}
    overall_method = resolve_overall_method(config, check)
    attainment_decimals = resolve_attainment_decimals(config, check)
    t3_mode = resolve_table3_mode(config, report)

    section_setups = [section_tuple(section) for section in doc.sections]
    wanted_sections = expected_section_setups(template_manifest)
    if section_setups != wanted_sections:
        errors.append("section page setup changed; report no longer replicates the template layout")

    wanted_cols = expected_table_cols(template_manifest, t3_mode, config, report)
    if len(doc.tables) != len(wanted_cols):
        errors.append(f"expected {len(wanted_cols)} tables, got {len(doc.tables)}")
    else:
        cols = [table_cols(table) for table in doc.tables]
        if cols != wanted_cols:
            errors.append(f"table column layout mismatch: expected {wanted_cols}, got {cols}")

    chart_shapes = [shape for shape in doc.inline_shapes if shape.type == WD_INLINE_SHAPE_TYPE.CHART]
    if len(chart_shapes) != 1:
        errors.append(f"expected exactly 1 Word chart object, got {len(chart_shapes)}")
    elif (chart_shapes[0].width, chart_shapes[0].height) != expected_chart_size(template_manifest):
        errors.append("Word chart object size changed")

    doc_root = etree.fromstring(document_xml.encode("utf-8"))
    drawing_count = len(doc_root.xpath(".//w:drawing", namespaces=NS))
    chart_ref_count = len(doc_root.xpath(".//c:chart", namespaces=NS))
    image_ref_count = len(doc_root.xpath(".//a:blip", namespaces=NS))

    has_detail_slot = bool(template_manifest.get("has_detail_image_slot", False))
    expected_min_drawings = 2 if has_detail_slot else 1
    if drawing_count < expected_min_drawings:
        errors.append(f"expected at least {expected_min_drawings} drawing(s), got {drawing_count}")
    if chart_ref_count != 1:
        errors.append(f"report must contain exactly one chart reference, got {chart_ref_count}")
    if has_detail_slot and image_ref_count < 1:
        errors.append("detail-sheet image reference is missing")
    if 'TargetMode="External"' in chart_rels or "oleObject" in chart_rels or "<c:externalData" in chart_xml:
        errors.append("chart still contains an external Excel/OLE link")

    placeholders = re.findall(r"【[^】]+】", document_xml)
    if placeholders:
        errors.append(f"report still contains placeholders: {sorted(set(placeholders))}")

    source_hits = [term for term in SOURCE_TEMPLATE_STRINGS if term in full_text or term in "\n".join(texts.values())]
    if source_hits:
        errors.append(f"report still contains source-template data: {source_hits}")

    objectives = config.get("objectives", [])
    if not objectives:
        errors.append("config has no objectives")
    course = config.get("course", {})
    if course.get("name") and course["name"] not in full_text:
        errors.append("course name is missing from report text")

    institution = expected_institution(config, report)
    title_para = next((p for p in doc.paragraphs if "课程目标达成评价报告" in p.text), doc.paragraphs[0] if doc.paragraphs else None)
    title_text = title_para.text.strip() if title_para is not None else ""
    if enforce_explicit_institution:
        expected_title = (
            str(report["report_title"]).strip()
            if report.get("report_title")
            else (f"{institution}课程目标达成评价报告" if institution else "课程目标达成评价报告")
        )
        if title_text != expected_title:
            errors.append(f"report title mismatch: expected {expected_title!r}, got {title_text!r}")
        if "南宁学院" in full_text and institution != "南宁学院" and "南宁学院" not in str(report.get("report_title", "")):
            errors.append("report still contains fixed institution name not provided by metadata: 南宁学院")
    elif "课程目标达成评价报告" not in title_text:
        errors.append(f"report title is missing or malformed: {title_text!r}")

    if not any("同一门课程有多个教学班" in p.text for p in doc.paragraphs):
        errors.append("multi-class shared-report note is missing below Table 0")

    term = str(course.get("term", "")).strip()
    term_match = re.match(r"(\d{4})\D+(\d{4})\D*([12一二])?", term)
    term_paragraph = next((para for para in doc.paragraphs if "学年第" in para.text and "学期" in para.text), None)
    if term_match and term_paragraph is not None:
        start, end, semester = term_match.groups()
        sem_cn = semester_cn(semester or course.get("semester", ""))
        for value in [start[2:], end[2:], sem_cn]:
            if value and not any(value in run.text and is_underlined(run) for run in term_paragraph.runs):
                errors.append(f"term fill field is not underlined: {value}")

    # Validate objective weights using checked objectives from check_json (which has derived evidence_weight)
    checked_objectives = check.get("objectives") or objectives
    for idx, objective in enumerate(checked_objectives, start=1):
        label = f"课程目标{idx}"
        spaced_label = f"课程目标 {idx}"
        if label not in full_text and spaced_label not in full_text:
            errors.append(f"{label} is missing from report text")
        evidence = objective.get("evidence", [])
        weight_sum = sum(float(item.get("evidence_weight", 0)) for item in evidence)
        if abs(weight_sum - 1.0) > 1e-5:
            errors.append(f"{label} evidence weights sum to {weight_sum:.6f}, not 1.0")
        if overall_method == "weighted":
            assigned_total = sum(
                float(item["assigned_points"])
                if item.get("assigned_points") is not None
                else float(item.get("evidence_weight", 0)) * float(item.get("target_score", 0))
                for item in evidence
            )
            expected_total = float(objective.get("target_weight", 0)) * 100
            if abs(assigned_total - expected_total) > 1e-4:
                errors.append(
                    f"{label} assigned points mismatch: evidence sum {assigned_total:.4f}, target weight points {expected_total:.4f}"
                )

    category = str(report.get("course_category", "")).strip()
    category_paragraph = next((para for para in doc.paragraphs if para.text.strip().startswith("课程类别")), None)
    if category:
        if category_paragraph is None:
            errors.append("course category paragraph is missing")
        else:
            category_options = ["学科专业必修", "专业选修", "通识必修", "通识选修"]
            expected_marked = f"{category}（√）"
            if expected_marked not in category_paragraph.text:
                errors.append(f"selected course category mark is missing: {expected_marked}")
            if not any(
                all(option in run.text for option in category_options) and is_underlined(run)
                for run in category_paragraph.runs
            ):
                errors.append("course category underline must be continuous across all options")

    if len(doc.tables) >= 1:
        assessment_runs = [run for para in doc.tables[0].cell(3, 1).paragraphs for run in para.runs]
        assessment_other = expected_assessment_other(report)
        if "其他（√）" in full_text:
            if assessment_other and not any(assessment_other in run.text and is_underlined(run) for run in assessment_runs):
                errors.append(f"assessment form fill text is not underlined: {assessment_other}")
            if any("其他（√）" in run.text and is_underlined(run) for run in assessment_runs):
                errors.append("assessment form option marker should not be underlined: 其他（√）")
        if any("符合的打√" in run.text and is_underlined(run) for run in assessment_runs):
            errors.append("assessment form note line should not be underlined")

    attainment_heading = next((para for para in doc.paragraphs if para.text.strip() == "四、课程目标达成评价结果"), None)
    is_10col_t4 = len(doc.tables) >= 4 and table_cols(doc.tables[3]) >= 10
    chart_caption_index = next(
        (idx for idx, para in enumerate(doc.paragraphs) if para.text.strip().startswith("图1") and "课程目标达成评价值" in para.text),
        None,
    )
    if attainment_heading is None:
        errors.append("attainment result heading is missing: 四、课程目标达成评价结果")
    else:
        if not paragraph_has_property(attainment_heading, "pageBreakBefore"):
            errors.append("attainment result heading must start on a new page")
        if not paragraph_has_property(attainment_heading, "keepNext"):
            errors.append("attainment result heading must keep with the result title/table")
    if is_10col_t4:
        if "课程考核成绩评价结果" not in doc.tables[3].rows[0].cells[0].text:
            errors.append("10-column Table 4 Row 0 must contain '课程考核成绩评价结果'")
    else:
        attainment_caption = next((para for para in doc.paragraphs if para.text.strip() == "课程考核成绩评价结果"), None)
        if attainment_caption is None:
            errors.append("attainment result title is missing: 课程考核成绩评价结果")
        elif not paragraph_has_property(attainment_caption, "keepNext"):
            errors.append("attainment result title must keep with the following table")

    if chart_caption_index is None:
        errors.append("chart caption is missing: 图1 课程目标达成评价值")
    else:
        chart_paragraph = next((para for para in reversed(doc.paragraphs[:chart_caption_index]) if paragraph_has_drawing(para)), None)
        if chart_paragraph is None:
            errors.append("course attainment chart paragraph is missing before 图1")
        else:
            if not paragraph_has_property(chart_paragraph, "pageBreakBefore"):
                errors.append("course attainment chart must start on a separate page")
            if not paragraph_has_property(chart_paragraph, "keepNext"):
                errors.append("course attainment chart must keep with its caption")

    forbidden_evidence_terms = ["登分册", "成绩均分", "批改汇总"]
    for term in forbidden_evidence_terms:
        if term in full_text:
            errors.append(f"report evidence wording still contains forbidden process term: {term}")
    active_obj_ids = {str(obj.get("id", "")) for obj in objectives}
    evidence_sources = report.get("evidence_sources", {})
    if isinstance(evidence_sources, dict):
        for objective_id, lines in evidence_sources.items():
            if active_obj_ids and str(objective_id) not in active_obj_ids:
                continue
            for line in lines if isinstance(lines, list) else [lines]:
                if str(line) and str(line) not in full_text:
                    errors.append(f"evidence source text is missing from report for {objective_id}: {line}")

    if check.get("warnings"):
        errors.append(f"attainment check has warnings: {check['warnings']}")
    grade_summary = check.get("grade_summary", {})
    total_students = grade_summary.get("total_students")
    sel_cnt = report.get("selected_count")
    eval_cnt = report.get("evaluated_count")
    if eval_cnt is not None and total_students is not None:
        if int(eval_cnt) != int(total_students):
            errors.append(f"evaluated_count ({eval_cnt}) != grade_summary total_students ({total_students})")
    if sel_cnt is not None and eval_cnt is not None:
        if int(eval_cnt) > int(sel_cnt):
            errors.append(f"evaluated_count ({eval_cnt}) exceeds selected_count ({sel_cnt})")
    objective_summary = grade_summary.get("objectives", {})
    overall = grade_summary.get("overall_attainment")
    if overall is not None and fmt_att(float(overall), attainment_decimals) not in full_text:
        errors.append(f"overall attainment value ({fmt_att(float(overall), attainment_decimals)}) is missing from report text")

    series = chart_series(docx_path) if "word/charts/chart1.xml" in texts else {}
    expected_categories = [f"课程目标{idx}" for idx in range(1, len(objectives) + 1)]
    expected_attainments = [
        fmt_att(float(objective_summary[obj["id"]]["objective_attainment"]), attainment_decimals)
        for obj in objectives
        if obj.get("id") in objective_summary
    ]
    expected_thresholds = [fmt(value, 2) for value in expected_values(config, metadata)]
    if series.get("达成度:categories") != expected_categories:
        errors.append(f"chart categories mismatch: expected {expected_categories}, got {series.get('达成度:categories')}")
    if series.get("达成度:values") != expected_attainments:
        errors.append(f"chart attainment values mismatch: expected {expected_attainments}, got {series.get('达成度:values')}")
    if series.get("期望值:values") != expected_thresholds:
        errors.append(f"chart expected values mismatch: expected {expected_thresholds}, got {series.get('期望值:values')}")

    if len(doc.tables) == 6 and objectives:
        expected_evidence_rows = sum(len(obj.get("evidence", [])) for obj in objectives)
        t2_header_rows = 2
        t4_header_rows = 2 if is_10col_t4 else 1
        row_expectations = {
            "objective_method_rows": len(objectives) + 1,
            "task_distribution_rows": len(objectives) + t2_header_rows + 1,
            "attainment_result_rows": expected_evidence_rows + t4_header_rows + 1,
            "analysis_rows": len(objectives) + 1,
        }
        actual_rows = {
            "objective_method_rows": len(doc.tables[1].rows),
            "task_distribution_rows": len(doc.tables[2].rows),
            "attainment_result_rows": len(doc.tables[3].rows),
            "analysis_rows": len(doc.tables[4].rows),
        }
        for key, expected_count in row_expectations.items():
            if actual_rows[key] != expected_count:
                errors.append(f"{key} mismatch: expected {expected_count}, got {actual_rows[key]}")

        attainment_table = doc.tables[3]
        formula_col_idx = 9 if is_10col_t4 else 7
        row_idx = t4_header_rows
        for obj_idx, objective in enumerate(checked_objectives, start=1):
            target_label = f"课程目标{obj_idx}"
            formula_text = []
            for evidence in objective.get("evidence", []):
                row = attainment_table.rows[row_idx]
                target_text = row.cells[0].text
                formula_text.append(row.cells[formula_col_idx].text)
                evidence_label = str(evidence.get("label", evidence.get("id", "")))
                if target_label not in target_text:
                    errors.append(f"attainment row {row_idx + 1} belongs to wrong objective: expected {target_label}, got {target_text!r}")
                if overall_method == "min" and "/100=" in target_text:
                    errors.append(f"attainment row {row_idx + 1} should not display target weight formula in min mode")
                if evidence_label and evidence_label not in row.cells[2].text:
                    errors.append(f"attainment row {row_idx + 1} evidence mismatch: expected {evidence_label}")
                row_idx += 1
            joined_formula_text = "\n".join(formula_text)
            for evidence in objective.get("evidence", []):
                weight = float(evidence.get("evidence_weight", 0))
                percent_term = f"{pct_display(weight, attainment_decimals)}×"
                if percent_term not in joined_formula_text:
                    errors.append(f"{target_label} formula must show evidence weight as percentage: {percent_term}")

        last_row_text = attainment_table.rows[-1].cells[0].text
        if overall_method == "min":
            if "木桶理论" not in last_row_text:
                errors.append(f"table 4 summary row must state 木桶理论 in min mode, got {last_row_text!r}")
        else:
            if "目标权重×目标达成评价值之和" not in last_row_text:
                errors.append(f"table 4 summary row must state weighted formula in weighted mode, got {last_row_text!r}")

        if grade_summary.get("shared_assessments") and "注释1" not in full_text:
            errors.append("shared single-score assessment detected, but 注释1 explanation is missing below Table 4")

        # Verify Table 0 (任课教师 col 5), Table 4 (inline), and Table 5 (fixed 2-col layout)
        t0_grid = doc.tables[0]._tbl.xpath("./w:tblGrid/w:gridCol/@w:w")
        if len(t0_grid) == 8 and int(t0_grid[5]) < 1360:
            errors.append(f"table 1 col 6 ('任课教师') width is too narrow ({t0_grid[5]} dxa < 1360)")
        if doc.tables[4]._tbl.find("./w:tblPr/w:tblpPr", NS) is not None:
            errors.append("table 5 (评价分析) must be inline, not floating (<w:tblpPr> causes overlap/deformation)")
        t5_pr = doc.tables[5]._tbl.find("./w:tblPr", NS)
        t5_layout = t5_pr.xpath("./w:tblLayout/@w:type") if t5_pr is not None else []
        if t5_layout != ["fixed"]:
            errors.append(f"table 6 (上一次考核改进措施及效果) must use fixed table layout, got {t5_layout}")
        if not report.get("previous_improvements"):
            warnings.append(
                "previous_improvements is not explicitly provided in metadata; "
                "ensure formal reports use truthful course-specific previous-assessment issues and measures"
            )

    if detail_image is not None and has_detail_slot:
        if not detail_image.exists():
            errors.append(f"detail image does not exist: {detail_image}")
        else:
            wanted_hash = image_hash(detail_image)
            media = media_hashes(docx_path)
            if wanted_hash not in media.values():
                errors.append("detail image bytes are not embedded in the report media parts")

    return {
        "report": str(docx_path),
        "overall_method": overall_method,
        "attainment_decimals": attainment_decimals,
        "table3_mode": t3_mode,
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "sections": len(doc.sections),
        "tables": [{"rows": len(table.rows), "cols": table_cols(table)} for table in doc.tables],
        "chart_count": len(chart_shapes),
        "drawing_count": drawing_count,
        "image_reference_count": image_ref_count,
        "chart_series": series,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path, help="rendered Word report .docx")
    parser.add_argument("--config", required=True, type=Path, help="config JSON used to render report")
    parser.add_argument("--check-json", required=True, type=Path, help="attainment_check.json")
    parser.add_argument("--metadata", type=Path, help="optional metadata JSON used during rendering")
    parser.add_argument("--template-manifest", type=Path, help="optional template manifest used to validate custom school templates")
    parser.add_argument("--detail-image", type=Path, help="optional detail sheet image (legacy 4-section templates only)")
    args = parser.parse_args()

    manifest_path = args.template_manifest
    if manifest_path is None and DEFAULT_MANIFEST.exists():
        manifest_path = DEFAULT_MANIFEST

    result = verify_report(
        args.report,
        config=load_json(args.config),
        check=load_json(args.check_json),
        metadata=load_json(args.metadata),
        template_manifest=load_json(manifest_path),
        detail_image=args.detail_image,
        enforce_explicit_institution=DEFAULT_ENFORCE_EXPLICIT_INSTITUTION,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if not result["ok"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
