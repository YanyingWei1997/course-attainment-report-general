#!/usr/bin/env python3
"""Verify a rendered Word course-attainment report against the template contract."""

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


CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"c": CHART_NS}
EXPECTED_SECTION_SETUPS = [
    (6623685, 9359900, 720090, 720090, 720090, 720090),
    (9359900, 6623685, 720090, 720090, 720090, 720090),
    (6623685, 9359900, 720090, 720090, 720090, 720090),
    (6623685, 9359900, 720090, 720090, 720090, 720090),
]
EXPECTED_TABLE_COLS = [8, 4, 9, 8, 4, 2]
SOURCE_TEMPLATE_STRINGS = [
    "Python 与 AI 编程",
    "Python与 AI 编程",
    "20241066001",
    "宋晓歌",
    "/Users/ying/Desktop/授课材料/2025Python",
]
FIXED_INSTITUTION_STRINGS = ["南宁学院"]


def load_json(path: Path | None) -> dict[str, Any]:
    if path is None:
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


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


def expected_table_cols(manifest: dict[str, Any]) -> list[int]:
    tables = manifest.get("tables")
    if not isinstance(tables, list):
        return EXPECTED_TABLE_COLS
    result = []
    for item in tables:
        if isinstance(item, dict) and "cols" in item:
            result.append(int(item["cols"]))
    return result or EXPECTED_TABLE_COLS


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


def compact(value: float, digits: int = 2) -> str:
    rounded = round(float(value), digits)
    if abs(rounded - round(rounded)) < 10 ** (-digits):
        return str(int(round(rounded)))
    return f"{rounded:.{digits}f}"


def pct_compact(value: float, digits: int = 2) -> str:
    percent = float(value) * 100
    if abs(percent - round(percent)) < 10 ** (-digits):
        return f"{int(round(percent))}%"
    return f"{percent:.{digits}f}%"


def has_direct_underline(run) -> bool:
    r_pr = run._r.rPr
    return r_pr is not None and r_pr.find(qn("w:u")) is not None


def is_underlined(run) -> bool:
    return bool(run.underline or has_direct_underline(run))


def paragraph_has_property(paragraph, property_name: str) -> bool:
    p_pr = paragraph._p.pPr
    return p_pr is not None and p_pr.find(qn(f"w:{property_name}")) is not None


def paragraph_has_drawing(paragraph) -> bool:
    return bool(paragraph._p.findall(".//" + qn("w:drawing")))


def semester_cn(value: str) -> str:
    mapping = {"1": "一", "2": "二", "一": "一", "二": "二"}
    return mapping.get(str(value).strip(), str(value).strip())


def expected_values(config: dict[str, Any], metadata: dict[str, Any]) -> list[float]:
    objectives = config.get("objectives", [])
    report = {**config.get("report", {}), **metadata.get("report", {}), **metadata}
    if "expected_values" in report:
        values = report["expected_values"]
        if isinstance(values, dict):
            return [float(values.get(obj["id"], values.get(str(i + 1), report.get("expected_value", 0.7)))) for i, obj in enumerate(objectives)]
        return [float(value) for value in values]
    default = float(report.get("expected_value", 0.7))
    return [float(obj.get("expected_value", obj.get("expected_attainment", default))) for obj in objectives]


def merged_report_metadata(config: dict[str, Any], metadata: dict[str, Any]) -> dict[str, Any]:
    return {**config.get("report", {}), **metadata.get("report", {}), **metadata}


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


def verify_report(
    docx_path: Path,
    *,
    config: dict[str, Any],
    check: dict[str, Any],
    metadata: dict[str, Any],
    template_manifest: dict[str, Any] | None,
    detail_image: Path | None,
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

    section_setups = [section_tuple(section) for section in doc.sections]
    wanted_sections = expected_section_setups(template_manifest)
    if section_setups != wanted_sections:
        errors.append("section page setup changed; report no longer fully replicates the source layout")

    wanted_cols = expected_table_cols(template_manifest)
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

    if document_xml.count("<w:drawing>") < 2:
        errors.append("report must keep both the chart drawing and the detail-sheet image drawing")
    if document_xml.count("c:chart") != 1:
        errors.append("report must contain exactly one chart reference")
    if document_xml.count("a:blip") < 1:
        errors.append("detail-sheet image reference is missing")
    if "TargetMode=\"External\"" in chart_rels or "oleObject" in chart_rels or "<c:externalData" in chart_xml:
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
    title_text = doc.paragraphs[0].text if doc.paragraphs else ""
    expected_title = f"{institution}课程目标达成评价报告" if institution else "课程目标达成评价报告"
    if expected_title not in title_text:
        errors.append(f"report title mismatch: expected {expected_title!r}, got {title_text!r}")
    for fixed_name in FIXED_INSTITUTION_STRINGS:
        if fixed_name in full_text and fixed_name != institution:
            errors.append(f"report still contains fixed institution name not provided by metadata: {fixed_name}")

    term = str(course.get("term", "")).strip()
    term_match = re.match(r"(\d{4})\D+(\d{4})\D*([12一二])?", term)
    term_paragraph = doc.paragraphs[1] if len(doc.paragraphs) > 1 else next((para for para in doc.paragraphs if "学年第" in para.text), None)
    if term_match and term_paragraph is not None:
        start, end, semester = term_match.groups()
        expected_underlined = [f"{start[:2]} {start[2:]}", f"{end[:2]} {end[2:]}", semester_cn(semester or course.get("semester", ""))]
        for value in expected_underlined:
            if value and not any(value in run.text and is_underlined(run) for run in term_paragraph.runs):
                errors.append(f"term field is not underlined: {value}")
        start_end_text = f"{start[:2]} {start[2:]}  — {end[:2]} {end[2:]}"
        if not any(start_end_text in run.text and is_underlined(run) for run in term_paragraph.runs):
            errors.append("term start/end underline must be continuous across the separator")
        full_term_text = f"{start[:2]} {start[2:]}  — {end[:2]} {end[2:]}    学年第 {semester_cn(semester or course.get('semester', ''))}  学期"
        if not any(full_term_text in run.text and is_underlined(run) for run in term_paragraph.runs):
            errors.append("term line must be one continuous underline run including 学年第 and 学期")

    for idx, objective in enumerate(objectives, start=1):
        label = f"课程目标 {idx}"
        compact_label = f"课程目标{idx}"
        if label not in full_text and compact_label not in full_text:
            errors.append(f"{label} is missing from report text")
        evidence = objective.get("evidence", [])
        assigned_total = sum(float(item.get("assigned_points", 0)) for item in evidence)
        expected_total = float(objective.get("target_weight", 0)) * 100
        if abs(assigned_total - expected_total) > 1e-6:
            errors.append(
                f"{label} assigned points mismatch: evidence sum {assigned_total:.4f}, target weight points {expected_total:.4f}"
            )
        for item in evidence:
            assigned = float(item.get("assigned_points", 0))
            target_score = float(item.get("target_score", expected_total))
            evidence_weight = float(item.get("evidence_weight", 0))
            if abs(evidence_weight * target_score - assigned) > 1e-4:
                errors.append(
                    f"{label} evidence weight mismatch for {item.get('label', item.get('id', '评价依据'))}: "
                    f"{evidence_weight:.4f}×{target_score:.4f}!={assigned:.4f}"
                )
            if objective.get("integer_weight_trial") or config.get("prefer_integer_evidence_weights"):
                percent_value = evidence_weight * 100
                if abs(percent_value - round(percent_value)) > 1e-6:
                    errors.append(
                        f"{label} evidence weight is not an integer percentage for "
                        f"{item.get('label', item.get('id', '评价依据'))}: {percent_value:.4f}%"
                    )

    category = str(report.get("course_category", "")).strip()
    category_paragraph = next((para for para in doc.paragraphs if "课程类别" in para.text), None)
    if category:
        if category_paragraph is None:
            errors.append("course category paragraph is missing")
        else:
            category_options = ["学科专业必修", "专业选修", "通识必修", "通识选修"]
            expected_marked = f"{category}（√）"
            if expected_marked not in category_paragraph.text:
                errors.append(f"selected course category mark is missing: {expected_marked}")
            for option in category_options:
                option_runs = [run for run in category_paragraph.runs if option in run.text]
                if not option_runs:
                    errors.append(f"course category option is missing: {option}")
                elif not any(is_underlined(run) for run in option_runs):
                    errors.append(f"course category option is not underlined: {option}")
            if not any(
                all(option in run.text for option in category_options) and is_underlined(run)
                for run in category_paragraph.runs
            ):
                errors.append("course category underline must be continuous across all options and spaces")

    if len(doc.tables) >= 1:
        assessment_runs = [run for para in doc.tables[0].cell(3, 1).paragraphs for run in para.runs]
        assessment_other = expected_assessment_other(report)
        if "其他（√）" in full_text:
            if assessment_other and not any(assessment_other in run.text and is_underlined(run) for run in assessment_runs):
                errors.append(f"assessment form fill text is not underlined: {assessment_other}")
            if any("其他（√）" in run.text and is_underlined(run) for run in assessment_runs):
                errors.append("assessment form option marker should not be underlined: 其他（√）")

    attainment_heading = next((para for para in doc.paragraphs if para.text.strip() == "四、课程目标达成评价结果"), None)
    attainment_caption = next((para for para in doc.paragraphs if para.text.strip() == "课程考核成绩评价结果"), None)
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
    evidence_sources = report.get("evidence_sources", {})
    if isinstance(evidence_sources, dict):
        for objective_id, lines in evidence_sources.items():
            for line in lines if isinstance(lines, list) else [lines]:
                if str(line) and str(line) not in full_text:
                    errors.append(f"evidence source text is missing from report for {objective_id}: {line}")

    if check.get("warnings"):
        errors.append(f"attainment check has warnings: {check['warnings']}")
    grade_summary = check.get("grade_summary", {})
    objective_summary = grade_summary.get("objectives", {})
    overall = grade_summary.get("overall_attainment")
    if overall is not None and fmt(float(overall), 4) not in full_text:
        warnings.append("overall attainment value is not shown with 4 decimals in report text")

    series = chart_series(docx_path) if "word/charts/chart1.xml" in texts else {}
    expected_categories = [str(obj.get("id", f"M{idx}")) for idx, obj in enumerate(objectives, start=1)]
    expected_attainments = [fmt(float(objective_summary[obj["id"]]["objective_attainment"]), 2) for obj in objectives if obj.get("id") in objective_summary]
    expected_thresholds = [fmt(value, 2) for value in expected_values(config, metadata)]
    if series.get("达成度:categories") != expected_categories:
        errors.append(f"chart categories mismatch: expected {expected_categories}, got {series.get('达成度:categories')}")
    if series.get("达成度:values") != expected_attainments:
        errors.append(f"chart attainment values mismatch: expected {expected_attainments}, got {series.get('达成度:values')}")
    if series.get("期望值:values") != expected_thresholds:
        errors.append(f"chart expected values mismatch: expected {expected_thresholds}, got {series.get('期望值:values')}")

    if len(doc.tables) == 6 and objectives:
        expected_evidence_rows = sum(len(obj.get("evidence", [])) for obj in objectives)
        row_expectations = {
            "objective_method_rows": len(objectives) + 1,
            "task_distribution_rows": len(objectives) + 2,
            "attainment_result_rows": expected_evidence_rows + 2,
            "analysis_rows": len(objectives) + 1,
        }
        actual_rows = {
            "objective_method_rows": len(doc.tables[1].rows),
            "task_distribution_rows": len(doc.tables[2].rows),
            "attainment_result_rows": len(doc.tables[3].rows),
            "analysis_rows": len(doc.tables[4].rows),
        }
        for key, expected in row_expectations.items():
            if actual_rows[key] != expected:
                errors.append(f"{key} mismatch: expected {expected}, got {actual_rows[key]}")

        attainment_table = doc.tables[3]
        row_idx = 1
        for obj_idx, objective in enumerate(objectives, start=1):
            target_label = f"课程目标{obj_idx}"
            assigned = [compact(float(item.get("assigned_points", 0))) for item in objective.get("evidence", [])]
            assigned_text = f"{'+'.join(assigned)}={compact(sum(float(item.get('assigned_points', 0)) for item in objective.get('evidence', [])))}"
            block_text = []
            formula_text = []
            for evidence in objective.get("evidence", []):
                row = attainment_table.rows[row_idx]
                target_text = row.cells[0].text
                block_text.append(target_text)
                formula_text.append(target_text)
                formula_text.append(row.cells[7].text)
                evidence_label = str(evidence.get("label", evidence.get("id", "")))
                if target_label not in target_text:
                    errors.append(f"attainment row {row_idx + 1} belongs to wrong objective: expected {target_label}, got {target_text!r}")
                if evidence_label and evidence_label not in row.cells[2].text:
                    errors.append(f"attainment row {row_idx + 1} evidence mismatch: expected {evidence_label}")
                row_idx += 1
            if assigned_text not in "\n".join(block_text):
                errors.append(f"{target_label} formula does not show syllabus/approval assigned-points sum: {assigned_text}")
            joined_formula_text = "\n".join(formula_text)
            for evidence in objective.get("evidence", []):
                weight = float(evidence.get("evidence_weight", 0))
                percent_term = f"{pct_compact(weight)}×"
                decimal_term = f"{weight:.4f}×"
                if percent_term not in joined_formula_text:
                    errors.append(f"{target_label} formula must show evidence weight as percentage: {percent_term}")
                if decimal_term in joined_formula_text:
                    errors.append(f"{target_label} formula still shows evidence weight as decimal: {decimal_term}")
                if abs(weight * 100 - round(weight * 100)) < 1e-6:
                    redundant_term = f"{weight * 100:.2f}%×"
                    if redundant_term in joined_formula_text:
                        errors.append(f"{target_label} integer percentage should not keep two decimals: {redundant_term}")

    if detail_image is not None:
        if not detail_image.exists():
            errors.append(f"detail image does not exist: {detail_image}")
        else:
            wanted_hash = image_hash(detail_image)
            media = media_hashes(docx_path)
            if wanted_hash not in media.values():
                errors.append("detail image bytes are not embedded in the report media parts")

    return {
        "report": str(docx_path),
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "sections": len(doc.sections),
        "tables": [{"rows": len(table.rows), "cols": table_cols(table)} for table in doc.tables],
        "chart_count": len(chart_shapes),
        "drawing_count": document_xml.count("<w:drawing>"),
        "image_reference_count": document_xml.count("a:blip"),
        "chart_series": series,
    }


def fmt(value: float, digits: int = 2) -> str:
    return f"{float(value):.{digits}f}"


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path, help="rendered Word report .docx")
    parser.add_argument("--config", required=True, type=Path, help="config JSON used to render report")
    parser.add_argument("--check-json", required=True, type=Path, help="attainment_check.json")
    parser.add_argument("--metadata", type=Path, help="optional metadata JSON used during rendering")
    parser.add_argument("--template-manifest", type=Path, help="optional template manifest used to validate custom school templates")
    parser.add_argument("--detail-image", type=Path, help="detail sheet image expected to be embedded")
    args = parser.parse_args()

    result = verify_report(
        args.report,
        config=load_json(args.config),
        check=load_json(args.check_json),
        metadata=load_json(args.metadata),
        template_manifest=load_json(args.template_manifest),
        detail_image=args.detail_image,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if not result["ok"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
