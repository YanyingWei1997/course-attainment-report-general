#!/usr/bin/env python3
"""Verify the Word report template keeps the 2026.12.24 fidelity contract."""

from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.shape import WD_INLINE_SHAPE_TYPE
from lxml import etree


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = SKILL_ROOT / "templates" / "课程目标达成评价报告_空模板.docx"
DEFAULT_MANIFEST = SKILL_ROOT / "references" / "report-template-manifest.json"
DEFAULT_DISALLOW_INSTITUTION = True

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"w": W_NS, "a": A_NS, "c": CHART_NS}

EXPECTED_TABLES = [(6, 8), (4, 4), (6, 13), (12, 10), (4, 4), (4, 2)]
EXPECTED_SECTION_SETUPS = [
    (6623685, 9359900, 720090, 720090, 720090, 720090),
    (9359900, 6623685, 720090, 720090, 720090, 720090),
    (6623685, 9359900, 720090, 720090, 720090, 720090),
]
DISALLOWED_SOURCE_STRINGS = [
    "附件5",
    "向量代数",
    "多元函数",
    "偏导数",
    "重积分",
    "曲线积分",
    "黄运平",
    "月平",
    "陈华",
    "陶月平",
    "张雯",
    "BIM工程造价应用",
    "交通工程与智能建造学院",
    "钢结构基本原理",
    "24级工程造价",
    "202410561XX",
    "20231078XXX",
    "30385",
    "计算机科学与技术学院",
    "Python 与 AI 编程",
    "Python与 AI 编程",
    "Python与",
    "韦艳莹",
    "24 级金融科技",
    "数字经济学院",
    "金融科技",
    "0.7735",
    "0.8454",
    "0.9355",
    "0.715",
    "0.632",
    "0.606",
    "20241066001",
    "宋晓歌",
    "/Users/",
    "C:\\Users\\",
    "file://",
]


def load_manifest(path: Path | None) -> dict[str, object]:
    if path is None:
        return {}
    if not path.exists():
        raise FileNotFoundError(path)
    return json.loads(path.read_text(encoding="utf-8"))


def expected_section_setups(manifest: dict[str, object]) -> list[tuple[int, int, int, int, int, int]]:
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


def expected_tables(manifest: dict[str, object]) -> list[tuple[int, int]]:
    tables = manifest.get("tables")
    if not isinstance(tables, list):
        return EXPECTED_TABLES
    result = []
    for item in tables:
        if not isinstance(item, dict):
            continue
        result.append((int(item["rows"]), int(item["cols"])))
    return result or EXPECTED_TABLES


def expected_chart_size(manifest: dict[str, object]) -> tuple[int, int]:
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


def table_shape(table) -> tuple[int, int]:
    return (len(table.rows), max(len(row.cells) for row in table.rows))


def scan_zip_text(docx_path: Path, disallowed: list[str]) -> tuple[list[dict[str, str]], dict[str, str]]:
    hits: list[dict[str, str]] = []
    texts: dict[str, str] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        for name in zf.namelist():
            data = zf.read(name)
            text = data.decode("utf-8", errors="ignore")
            texts[name] = text
            for term in disallowed:
                if term in text:
                    hits.append({"part": name, "term": term})
    return hits, texts


def verify(
    docx_path: Path,
    *,
    manifest: dict[str, object] | None = None,
    disallow_institution: bool = DEFAULT_DISALLOW_INSTITUTION,
) -> dict[str, object]:
    if not docx_path.exists():
        raise FileNotFoundError(docx_path)

    manifest = manifest or {}
    doc = Document(docx_path)
    warnings: list[str] = []
    errors: list[str] = []

    section_setups = [section_tuple(section) for section in doc.sections]
    wanted_sections = expected_section_setups(manifest)
    if section_setups != wanted_sections:
        errors.append("section page setup does not match the template manifest")

    table_shapes = [table_shape(table) for table in doc.tables]
    wanted_tables = expected_tables(manifest)
    if table_shapes != wanted_tables:
        errors.append(f"table layout mismatch: expected {wanted_tables}, got {table_shapes}")

    chart_shapes = [shape for shape in doc.inline_shapes if shape.type == WD_INLINE_SHAPE_TYPE.CHART]
    if len(chart_shapes) != 1:
        errors.append(f"expected exactly 1 inline Word chart, got {len(chart_shapes)}")
    elif (chart_shapes[0].width, chart_shapes[0].height) != expected_chart_size(manifest):
        errors.append("Word chart size changed")

    disallowed = list(DISALLOWED_SOURCE_STRINGS)
    if disallow_institution:
        disallowed.append("南宁学院")
    hits, texts = scan_zip_text(docx_path, disallowed)
    if hits:
        errors.append(f"template still contains source-course or private strings: {hits}")

    document_xml = texts.get("word/document.xml", "")
    chart_rels = texts.get("word/charts/_rels/chart1.xml.rels", "")
    chart_xml = texts.get("word/charts/chart1.xml", "")
    doc_root = etree.fromstring(document_xml.encode("utf-8"))
    drawing_count = len(doc_root.xpath(".//w:drawing", namespaces=NS))
    chart_ref_count = len(doc_root.xpath(".//c:chart", namespaces=NS))
    image_ref_count = len(doc_root.xpath(".//a:blip", namespaces=NS))

    has_detail_slot = bool(manifest.get("has_detail_image_slot", False))
    expected_min_drawings = 2 if has_detail_slot else 1
    if drawing_count < expected_min_drawings:
        errors.append(f"expected at least {expected_min_drawings} drawing(s), got {drawing_count}")
    if chart_ref_count != 1:
        errors.append(f"expected exactly one chart reference in document.xml, got {chart_ref_count}")
    if has_detail_slot and image_ref_count < 1:
        errors.append("detail-sheet image slot is missing")
    if not chart_xml:
        errors.append("word/charts/chart1.xml is missing")
    if 'TargetMode="External"' in chart_rels or "oleObject" in chart_rels:
        errors.append("chart still contains an external Excel/OLE link")
    if "<c:externalData" in chart_xml:
        errors.append("chart XML still contains c:externalData")

    if not any("同一门课程有多个教学班" in p.text for p in doc.paragraphs):
        errors.append("2026.12.24 multi-class note is missing below Table 0")

    placeholder_count = len(re.findall(r"【[^】]+】", document_xml))
    if placeholder_count < 20:
        warnings.append(f"placeholder count is low: {placeholder_count}")

    return {
        "template": str(docx_path),
        "manifest": str(manifest.get("template", "")) if manifest else "",
        "template_version": manifest.get("template_version", "2026.12.24"),
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "sections": len(doc.sections),
        "tables": [{"rows": rows, "cols": cols} for rows, cols in table_shapes],
        "paragraphs": len(doc.paragraphs),
        "chart_count": len(chart_shapes),
        "drawing_count": drawing_count,
        "image_reference_count": image_ref_count,
        "placeholder_count": placeholder_count,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", nargs="?", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument("--manifest", type=Path, help="optional manifest generated with build_report_template_from_source.py")
    parser.add_argument("--allow-institution", action="store_true", help="allow fixed institution name when verifying custom school templates")
    args = parser.parse_args()

    manifest_path = args.manifest
    if manifest_path is None and args.template.resolve() == DEFAULT_TEMPLATE.resolve() and DEFAULT_MANIFEST.exists():
        manifest_path = DEFAULT_MANIFEST

    disallow_inst = DEFAULT_DISALLOW_INSTITUTION and not args.allow_institution and (args.manifest is None)
    result = verify(args.template, manifest=load_manifest(manifest_path), disallow_institution=disallow_inst)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if not result["ok"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
