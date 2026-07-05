#!/usr/bin/env python3
"""Build the Word report template from a user-provided source report.

The source report is treated as the visual authority. This script blanks
course-specific values while preserving page setup, table geometry, the Word
chart object, and the positioned detail-sheet image slot.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import shutil
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.shape import WD_INLINE_SHAPE_TYPE
from lxml import etree
from PIL import Image, ImageDraw, ImageFont


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUTPUT = SKILL_ROOT / "templates" / "课程目标达成评价报告_空模板.docx"
DEFAULT_MANIFEST = SKILL_ROOT / "references" / "report-template-manifest.json"

CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"c": CHART_NS, "rel": REL_NS}


def set_cell(cell, text: str) -> None:
    cell.text = text


def blank_paragraphs(doc: Document) -> None:
    for para in doc.paragraphs:
        text = para.text
        if "课程目标达成评价报告" in text:
            para.text = "课程目标达成评价报告"
        elif "学年第" in text and "学期" in text:
            text = re.sub(r"20\s*\d{2}", "20【  】", text)
            text = re.sub(r"第\s*[一二三四五六七八九十12]", "第【  】", text)
            para.text = text
        elif text.startswith("课程类别"):
            para.text = "课程类别√：学科专业必修（ ） 专业选修（ ） 通识必修（ ） 通识选修（ ）"


def blank_tables(doc: Document) -> None:
    tables = doc.tables
    if len(tables) < 6:
        raise ValueError(f"source report must contain at least 6 tables, got {len(tables)}")

    t = tables[0]
    set_cell(t.cell(0, 2), "【开课单位】")
    set_cell(t.cell(0, 6), "【教研室】")
    set_cell(t.cell(1, 2), "【课程名称】")
    set_cell(t.cell(1, 6), "【任课教师】")
    set_cell(t.cell(2, 2), "【专业年级班级】")
    set_cell(
        t.cell(3, 1),
        "闭卷笔试（ ）  开卷笔试（ ）  实验操作（ ） 课程设计（ ）\n"
        "调查报告（ ）  课程论文（ ）  案例分析（ ） 技术演示（ ）   \n"
        "艺术创作（ ）  表演（ ）  体测（ ） 其他（ ）【考核形式说明】        ",
    )
    set_cell(t.cell(4, 2), "【选课人数】")
    set_cell(t.cell(4, 4), "【参评人数】")
    set_cell(t.cell(4, 7), "【期望值】")
    set_cell(t.cell(5, 2), "【评价责任人】")
    set_cell(t.cell(5, 4), "【评价参与人】")

    t = tables[1]
    for idx in range(1, len(t.rows)):
        set_cell(t.cell(idx, 0), f"目标{idx}：【填写课程目标{idx}文本】")
        set_cell(t.cell(idx, 1), f"【填写目标{idx}支撑的毕业要求或指标点】")
        set_cell(t.cell(idx, 2), f"【填写目标{idx}对应的考核内容】")
        set_cell(t.cell(idx, 3), f"【填写目标{idx}对应的评价方式，如作业、课堂表现、实验、期末考试、课程设计等】")

    t = tables[2]
    for idx in range(1, len(t.rows) - 1):
        set_cell(t.cell(idx, 0), f"课程目标 {idx}")
        set_cell(t.cell(idx, 1), f"【填写目标{idx}考核题型/任务】")
        set_cell(t.cell(idx, 2), "【考分】")
        set_cell(t.cell(idx, 3), "【题型/子任务1】")
        set_cell(t.cell(idx, 4), "【分值】")
        set_cell(t.cell(idx, 5), "【题型/子任务2】")
        set_cell(t.cell(idx, 6), "【分值】")
        set_cell(t.cell(idx, 7), "【题型/子任务3】")
        set_cell(t.cell(idx, 8), "【分值】")
    set_cell(t.cell(len(t.rows) - 1, 1), "—")
    set_cell(t.cell(len(t.rows) - 1, 2), "100")
    set_cell(t.cell(len(t.rows) - 1, 4), "【分值合计】")
    set_cell(t.cell(len(t.rows) - 1, 6), "【分值合计】")
    set_cell(t.cell(len(t.rows) - 1, 8), "【分值合计】")

    t = tables[3]
    template_rows = [
        ("课程目标1（【目标权重计算式】）", "【填写目标1评价依据】", "课堂表现"),
        ("课程目标1（【目标权重计算式】）", "【填写目标1评价依据】", "平时作业"),
        ("课程目标1（【目标权重计算式】）", "【填写目标1评价依据】", "期末考试/课程设计"),
        ("课程目标2（【目标权重计算式】）", "【填写目标2评价依据】", "课堂表现"),
        ("课程目标2（【目标权重计算式】）", "【填写目标2评价依据】", "平时作业"),
        ("课程目标2（【目标权重计算式】）", "【填写目标2评价依据】", "期末考试/课程设计"),
        ("课程目标3（【目标权重计算式】）", "【填写目标3评价依据】", "课堂表现/作业"),
        ("课程目标3（【目标权重计算式】）", "【填写目标3评价依据】", "实验/实训"),
    ]
    for row_idx, values in enumerate(template_rows, start=1):
        set_cell(t.cell(row_idx, 0), values[0])
        set_cell(t.cell(row_idx, 1), values[1])
        set_cell(t.cell(row_idx, 2), values[2])
        set_cell(t.cell(row_idx, 3), "【评价依据权重】")
        set_cell(t.cell(row_idx, 4), "【目标分值】")
        set_cell(t.cell(row_idx, 5), "【实际平均分】")
        set_cell(t.cell(row_idx, 6), "【评价依据达成值】")
        set_cell(t.cell(row_idx, 7), "【目标达成评价值及计算式】")
    set_cell(
        t.cell(9, 0),
        "整体课程目标达成值（各个目标：目标权重×目标达成评价值之和）=【整体达成值计算式】",
    )

    t = tables[4]
    for idx in range(1, len(t.rows)):
        set_cell(t.cell(idx, 0), f"课程目标 {idx}")
        set_cell(t.cell(idx, 1), f"【填写课程目标{idx}达成情况描述】")
        set_cell(t.cell(idx, 2), f"【填写课程目标{idx}存在问题】")
        set_cell(t.cell(idx, 3), f"【填写课程目标{idx}改进建议】")

    t = tables[5]
    for idx in range(len(t.rows)):
        problem_no = idx // 2 + 1
        if idx % 2 == 0:
            set_cell(t.cell(idx, 0), f"问题 {problem_no}：【填写上次考核存在的问题】")
            set_cell(t.cell(idx, 1), f"改进措施 {problem_no}：【填写针对问题{problem_no}采取的改进措施】")
        else:
            set_cell(t.cell(idx, 0), f"问题 {problem_no}：【填写上次考核存在的问题】")
            set_cell(t.cell(idx, 1), f"成效 {problem_no}：【填写问题{problem_no}改进措施的实施效果】")


def find_font() -> str | None:
    candidates = [
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Supplemental/Songti.ttc",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
        "/Library/Fonts/Arial Unicode.ttf",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return candidate
    return None


def make_placeholder_png(width: int, height: int) -> bytes:
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    border = (120, 120, 120)
    draw.rectangle([0, 0, width - 1, height - 1], outline=border, width=3)
    draw.line([0, 80, width, 80], fill=(220, 220, 220), width=2)
    text = "课程目标达成值计算及分数明细截图占位"
    font_path = find_font()
    try:
        font = ImageFont.truetype(font_path, 44) if font_path else ImageFont.load_default()
    except OSError:
        font = ImageFont.load_default()
    bbox = draw.textbbox((0, 0), text, font=font)
    x = (width - (bbox[2] - bbox[0])) / 2
    y = (height - (bbox[3] - bbox[1])) / 2
    draw.text((x, y), text, fill=(80, 80, 80), font=font)
    output = io.BytesIO()
    image.save(output, format="PNG")
    return output.getvalue()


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


def patch_chart_xml(xml_bytes: bytes) -> bytes:
    root = etree.fromstring(xml_bytes)
    for external_data in root.xpath(".//c:externalData", namespaces=NS):
        external_data.getparent().remove(external_data)

    categories = ["课程目标1", "课程目标2", "课程目标3"]
    series_values = [["0", "0", "0"], ["0.70", "0.70", "0.70"]]
    series_names = ["达成度", "期望值"]
    for idx, ser in enumerate(root.xpath(".//c:ser", namespaces=NS)):
        name = series_names[idx] if idx < len(series_names) else f"系列{idx + 1}"
        values = series_values[idx] if idx < len(series_values) else ["0", "0", "0"]
        str_cache = ser.find(".//c:tx//c:strCache", namespaces=NS)
        if str_cache is not None:
            set_cache_points(str_cache, [name])
        cat_cache = ser.find(".//c:cat//c:strCache", namespaces=NS)
        if cat_cache is not None:
            set_cache_points(cat_cache, categories)
        num_cache = ser.find(".//c:val//c:numCache", namespaces=NS)
        if num_cache is not None:
            set_cache_points(num_cache, values)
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


def first_image_dimensions(docx_path: Path) -> tuple[int, int]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        image_names = [name for name in zf.namelist() if name.startswith("word/media/") and name.lower().endswith(".png")]
        if not image_names:
            return (1468, 1772)
        image = Image.open(io.BytesIO(zf.read(image_names[0])))
        return image.size


def patch_package(docx_path: Path) -> None:
    replacements: dict[str, bytes] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/charts/chart1.xml" in zf.namelist():
            replacements["word/charts/chart1.xml"] = patch_chart_xml(zf.read("word/charts/chart1.xml"))
        if "word/charts/_rels/chart1.xml.rels" in zf.namelist():
            replacements["word/charts/_rels/chart1.xml.rels"] = patch_chart_rels(
                zf.read("word/charts/_rels/chart1.xml.rels")
            )
        image_names = [name for name in zf.namelist() if name.startswith("word/media/") and name.lower().endswith(".png")]
        if image_names:
            width, height = first_image_dimensions(docx_path)
            replacements[image_names[0]] = make_placeholder_png(width, height)
    if replacements:
        replace_zip_parts(docx_path, replacements)


def build_manifest(docx_path: Path) -> dict[str, object]:
    doc = Document(docx_path)
    chart_shapes = [shape for shape in doc.inline_shapes if shape.type == WD_INLINE_SHAPE_TYPE.CHART]
    with zipfile.ZipFile(docx_path, "r") as zf:
        document_xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8", errors="ignore")
        chart_rels = (
            zf.read("word/charts/_rels/chart1.xml.rels").decode("utf-8", errors="ignore")
            if "word/charts/_rels/chart1.xml.rels" in zf.namelist()
            else ""
        )
    return {
        "template": str(docx_path),
        "sections": len(doc.sections),
        "section_page_setup": [
            {
                "page_width": section.page_width,
                "page_height": section.page_height,
                "left_margin": section.left_margin,
                "right_margin": section.right_margin,
                "top_margin": section.top_margin,
                "bottom_margin": section.bottom_margin,
            }
            for section in doc.sections
        ],
        "tables": [
            {"rows": len(table.rows), "cols": max(len(row.cells) for row in table.rows)}
            for table in doc.tables
        ],
        "paragraphs": len(doc.paragraphs),
        "inline_charts": [
            {"width": shape.width, "height": shape.height}
            for shape in chart_shapes
        ],
        "drawing_count": document_xml.count("<w:drawing>"),
        "chart_reference_count": document_xml.count("c:chart"),
        "image_reference_count": document_xml.count("a:blip"),
        "has_chart_part": "charts/chart1.xml" in rels_xml,
        "chart_external_links": re.findall(r'TargetMode="External"|oleObject', chart_rels),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="source report .docx")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="output blank template .docx")
    parser.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST, help="write template manifest JSON")
    args = parser.parse_args()

    if not args.source.exists():
        raise FileNotFoundError(args.source)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.manifest.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmpdir:
        working = Path(tmpdir) / "working.docx"
        shutil.copy2(args.source, working)
        doc = Document(working)
        blank_paragraphs(doc)
        blank_tables(doc)
        props = doc.core_properties
        props.title = "课程目标达成评价报告空模板"
        props.subject = "course-attainment-report-general template"
        props.author = ""
        props.comments = ""
        doc.save(working)
        patch_package(working)
        shutil.copy2(working, args.output)

    manifest = build_manifest(args.output)
    args.manifest.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
