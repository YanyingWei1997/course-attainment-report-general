#!/usr/bin/env python3
"""Build a clean 2026.12.24 blank Word report template from a source report.

Upgrades any 2026 source report (such as the official template)
into the canonical 2026.12.24 blank template:
- 3 clean sections (Portrait -> Landscape -> Portrait, 2.0 cm uniform margins).
- Removes leading attachment labels (e.g. "附件5").
- Table 0 (6x8 fixed): keeps full assessment form prompt + widened '任课教师' col,
  and adds the 2026.12.24 multi-class shared-report note right below Table 0.
- Table 1 (4x4 fixed): updated 2026.12.24 column headers.
- Table 2 (6x13 fixed): canonical 13-col exam distribution table (renderer also
  supports automatic 9-col task distribution conversion for major-assignment courses).
- Table 3 (12x10 fixed, 12472 dxa): upgraded 2026.12.24 10-column attainment result
  table with course_share (%) and assessment_max columns + barrel-theory footer.
- Native self-contained Word clustered bar chart (zero external links, y-axis 0..1.0).
- Table 4 (4x4 inline fixed, non-floating) and Table 5 (4x2 inline fixed).
"""

from __future__ import annotations

import argparse
import io
import json
import re
import shutil
import tempfile
import zipfile
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.shape import WD_INLINE_SHAPE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree
from PIL import Image, ImageDraw, ImageFont


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUTPUT = SKILL_ROOT / "templates" / "课程目标达成评价报告_空模板.docx"
DEFAULT_MANIFEST = SKILL_ROOT / "references" / "report-template-manifest.json"
DEFAULT_STRIP_INSTITUTION = True

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

NS = {"w": W_NS, "a": A_NS, "wp": WP_NS, "c": CHART_NS, "r": R_NS, "rel": REL_NS, "ct": CT_NS}

CHART_WIDTH_EMU = 6616700
CHART_HEIGHT_EMU = 3657600
CHART_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
CHART_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"

MULTI_CLASS_NOTE = "注：同一门课程有多个教学班，只需撰写一份课程达成度评价报告，由课程负责人组织任课教师共同完成。"

# 10-column Table 3 (表4) geometry: total = 12472 dxa (exact 22.0 cm landscape usable width)
TABLE4_COL_WIDTHS = [920, 2180, 1480, 800, 880, 780, 860, 880, 1092, 2600]
TABLE4_HEADERS = [
    "课程目标",
    "评价依据",
    "考核方式",
    "各考核方式占比（%）",
    "该考核方式在课程目标中的权重",
    "该考核方式自身满分",
    "该目标在本考核方式中所占的分值",
    "实际平均得分",
    "该目标在本考核中的达成值（实得分/目标分值）",
    "课程目标最终达成值（各考核方式权重*达成值 之和）",
]


NATIVE_CHART_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:date1904 val="0"/>
  <c:lang val="zh-CN"/>
  <c:roundedCorners val="0"/>
  <c:chart>
    <c:autoTitleDeleted val="1"/>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:varyColors val="0"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          <c:tx>
            <c:strRef>
              <c:f>柱状图!$B$1</c:f>
              <c:strCache>
                <c:ptCount val="1"/>
                <c:pt idx="0"><c:v>达成度</c:v></c:pt>
              </c:strCache>
            </c:strRef>
          </c:tx>
          <c:spPr>
            <a:solidFill><a:srgbClr val="5B9BD5"/></a:solidFill>
            <a:ln><a:noFill/></a:ln>
            <a:effectLst/>
          </c:spPr>
          <c:invertIfNegative val="0"/>
          <c:cat>
            <c:strRef>
              <c:f>柱状图!$A$2:$A$4</c:f>
              <c:strCache>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>课程目标1</c:v></c:pt>
                <c:pt idx="1"><c:v>课程目标2</c:v></c:pt>
                <c:pt idx="2"><c:v>课程目标3</c:v></c:pt>
              </c:strCache>
            </c:strRef>
          </c:cat>
          <c:val>
            <c:numRef>
              <c:f>柱状图!$B$2:$B$4</c:f>
              <c:numCache>
                <c:formatCode>0.00</c:formatCode>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>0.00</c:v></c:pt>
                <c:pt idx="1"><c:v>0.00</c:v></c:pt>
                <c:pt idx="2"><c:v>0.00</c:v></c:pt>
              </c:numCache>
            </c:numRef>
          </c:val>
        </c:ser>
        <c:ser>
          <c:idx val="1"/>
          <c:order val="1"/>
          <c:tx>
            <c:strRef>
              <c:f>柱状图!$C$1</c:f>
              <c:strCache>
                <c:ptCount val="1"/>
                <c:pt idx="0"><c:v>期望值</c:v></c:pt>
              </c:strCache>
            </c:strRef>
          </c:tx>
          <c:spPr>
            <a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill>
            <a:ln><a:noFill/></a:ln>
            <a:effectLst/>
          </c:spPr>
          <c:invertIfNegative val="0"/>
          <c:cat>
            <c:strRef>
              <c:f>柱状图!$A$2:$A$4</c:f>
              <c:strCache>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>课程目标1</c:v></c:pt>
                <c:pt idx="1"><c:v>课程目标2</c:v></c:pt>
                <c:pt idx="2"><c:v>课程目标3</c:v></c:pt>
              </c:strCache>
            </c:strRef>
          </c:cat>
          <c:val>
            <c:numRef>
              <c:f>柱状图!$C$2:$C$4</c:f>
              <c:numCache>
                <c:formatCode>0.00</c:formatCode>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>0.70</c:v></c:pt>
                <c:pt idx="1"><c:v>0.70</c:v></c:pt>
                <c:pt idx="2"><c:v>0.70</c:v></c:pt>
              </c:numCache>
            </c:numRef>
          </c:val>
        </c:ser>
        <c:dLbls>
          <c:txPr>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p>
              <a:pPr>
                <a:defRPr sz="900" b="0">
                  <a:solidFill><a:srgbClr val="404040"/></a:solidFill>
                </a:defRPr>
              </a:pPr>
              <a:endParaRPr lang="zh-CN"/>
            </a:p>
          </c:txPr>
          <c:dLblPos val="outEnd"/>
          <c:showLegendKey val="0"/>
          <c:showVal val="1"/>
          <c:showCatName val="0"/>
          <c:showSerName val="0"/>
          <c:showPercent val="0"/>
          <c:showBubbleSize val="0"/>
        </c:dLbls>
        <c:gapWidth val="180"/>
        <c:overlap val="-20"/>
        <c:axId val="721388655"/>
        <c:axId val="721390367"/>
      </c:barChart>
      <c:catAx>
        <c:axId val="721388655"/>
        <c:scaling><c:orientation val="minMax"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="b"/>
        <c:numFmt formatCode="General" sourceLinked="1"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:spPr>
          <a:noFill/>
          <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">
            <a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill>
          </a:ln>
        </c:spPr>
        <c:txPr>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:pPr>
              <a:defRPr sz="1000" b="0">
                <a:solidFill><a:srgbClr val="595959"/></a:solidFill>
                <a:latin typeface="SimSun"/>
                <a:ea typeface="SimSun"/>
                <a:cs typeface="SimSun"/>
              </a:defRPr>
            </a:pPr>
            <a:endParaRPr lang="zh-CN"/>
          </a:p>
        </c:txPr>
        <c:crossAx val="721390367"/>
        <c:crosses val="autoZero"/>
        <c:auto val="1"/>
        <c:lblAlgn val="ctr"/>
        <c:lblOffset val="100"/>
        <c:noMultiLvlLbl val="0"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="721390367"/>
        <c:scaling>
          <c:orientation val="minMax"/>
          <c:max val="1.0"/>
          <c:min val="0"/>
        </c:scaling>
        <c:delete val="0"/>
        <c:axPos val="l"/>
        <c:majorGridlines>
          <c:spPr>
            <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">
              <a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill>
            </a:ln>
          </c:spPr>
        </c:majorGridlines>
        <c:numFmt formatCode="0.0" sourceLinked="0"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
        <c:txPr>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:pPr>
              <a:defRPr sz="900" b="0">
                <a:solidFill><a:srgbClr val="595959"/></a:solidFill>
              </a:defRPr>
            </a:pPr>
            <a:endParaRPr lang="zh-CN"/>
          </a:p>
        </c:txPr>
        <c:crossAx val="721388655"/>
        <c:crosses val="autoZero"/>
        <c:crossBetween val="between"/>
      </c:valAx>
      <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
    </c:plotArea>
    <c:legend>
      <c:legendPos val="b"/>
      <c:overlay val="0"/>
      <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
      <c:txPr>
        <a:bodyPr/>
        <a:lstStyle/>
        <a:p>
          <a:pPr>
            <a:defRPr sz="1000" b="0">
              <a:solidFill><a:srgbClr val="595959"/></a:solidFill>
              <a:latin typeface="SimSun"/>
              <a:ea typeface="SimSun"/>
              <a:cs typeface="SimSun"/>
            </a:defRPr>
          </a:pPr>
          <a:endParaRPr lang="zh-CN"/>
        </a:p>
      </c:txPr>
    </c:legend>
    <c:plotVisOnly val="1"/>
    <c:dispBlanksAs val="gap"/>
    <c:showDLblsOverMax val="0"/>
  </c:chart>
  <c:spPr>
    <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
    <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">
      <a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill>
    </a:ln>
  </c:spPr>
</c:chartSpace>
""".encode("utf-8")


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
    shading: str | None = None,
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
    if shading:
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), shading)
        tc_pr.append(shd)
    va = OxmlElement("w:vAlign")
    va.set(qn("w:val"), "center")
    tc_pr.append(va)
    tc.append(tc_pr)

    lines = str(text).split("\n")
    for line in lines:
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


def build_10col_table4_element():
    """Construct a clean, fixed-layout 12x10 Table 3 (表4) matching 2026.12.24 spec."""
    tbl = OxmlElement("w:tbl")
    total_w = sum(TABLE4_COL_WIDTHS)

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
    for side, val in (("top", "40"), ("bottom", "40"), ("left", "60"), ("right", "60")):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), val)
        m.set(qn("w:type"), "dxa")
        cell_mar.append(m)
    tbl_pr.append(cell_mar)
    tbl.append(tbl_pr)

    tbl_grid = OxmlElement("w:tblGrid")
    for w in TABLE4_COL_WIDTHS:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        tbl_grid.append(gc)
    tbl.append(tbl_grid)

    # Row 0: merged title row
    tr0 = OxmlElement("w:tr")
    tr0_pr = OxmlElement("w:trPr")
    tr0_pr.append(OxmlElement("w:cantSplit"))
    tr0_pr.append(OxmlElement("w:tblHeader"))
    tr0.append(tr0_pr)
    tr0.append(make_cell_element("课程考核成绩评价结果", width_dxa=total_w, align="center", size_pt=10.5, bold=True, grid_span=10))
    tbl.append(tr0)

    # Row 1: 10-column header row
    tr1 = OxmlElement("w:tr")
    tr1_pr = OxmlElement("w:trPr")
    tr1_pr.append(OxmlElement("w:cantSplit"))
    tr1_pr.append(OxmlElement("w:tblHeader"))
    tr1.append(tr1_pr)
    for w, header in zip(TABLE4_COL_WIDTHS, TABLE4_HEADERS):
        tr1.append(make_cell_element(header, width_dxa=w, align="center", size_pt=9.0, bold=True))
    tbl.append(tr1)

    # Rows 2..10: 3 objectives x 3 default evidences
    default_methods = ["期末考核", "平时作业", "课堂表现"]
    for obj_no in range(1, 4):
        for m_idx, method_name in enumerate(default_methods):
            tr = OxmlElement("w:tr")
            tr_pr = OxmlElement("w:trPr")
            tr_pr.append(OxmlElement("w:cantSplit"))
            tr.append(tr_pr)
            vm = "restart" if m_idx == 0 else "continue"
            tr.append(make_cell_element(f"课程目标{obj_no}" if m_idx == 0 else "", width_dxa=TABLE4_COL_WIDTHS[0], align="center", size_pt=9.5, v_merge=vm))
            tr.append(make_cell_element(f"【填写课程目标{obj_no}评价依据】" if m_idx == 0 else "", width_dxa=TABLE4_COL_WIDTHS[1], align="left", size_pt=9.5, v_merge=vm))
            tr.append(make_cell_element(method_name, width_dxa=TABLE4_COL_WIDTHS[2], align="center", size_pt=9.5))
            tr.append(make_cell_element("【占比】", width_dxa=TABLE4_COL_WIDTHS[3], align="center", size_pt=9.5))
            tr.append(make_cell_element("【权重】", width_dxa=TABLE4_COL_WIDTHS[4], align="center", size_pt=9.5))
            tr.append(make_cell_element("【自身满分】", width_dxa=TABLE4_COL_WIDTHS[5], align="center", size_pt=9.5))
            tr.append(make_cell_element("【所占分值】", width_dxa=TABLE4_COL_WIDTHS[6], align="center", size_pt=9.5))
            tr.append(make_cell_element("【实际平均得分】", width_dxa=TABLE4_COL_WIDTHS[7], align="center", size_pt=9.5))
            tr.append(make_cell_element("【该项达成值】", width_dxa=TABLE4_COL_WIDTHS[8], align="center", size_pt=9.5))
            tr.append(make_cell_element("【最终达成值及计算式】" if m_idx == 0 else "", width_dxa=TABLE4_COL_WIDTHS[9], align="center", size_pt=9.0, v_merge=vm))
            tbl.append(tr)

    # Row 11: barrel-theory summary row
    tr_end = OxmlElement("w:tr")
    tr_end_pr = OxmlElement("w:trPr")
    tr_end_pr.append(OxmlElement("w:cantSplit"))
    tr_end.append(tr_end_pr)
    tr_end.append(
        make_cell_element(
            "整体课程目标达成值（按照木桶理论，取达成的最小值）=【整体达成值】",
            width_dxa=total_w,
            align="center",
            size_pt=10.0,
            bold=True,
            grid_span=10,
        )
    )
    tbl.append(tr_end)
    return tbl


def set_cell_preserve_style(cell, text: str) -> None:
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
    lines = str(text).split("\n")
    for idx, line in enumerate(lines):
        if idx > 0:
            br_run = p0.add_run()
            br_run.add_break()
        run = p0.add_run(line)
        if rpr_copy is not None:
            run._r.insert(0, deepcopy(rpr_copy))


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
        for idx, line in enumerate(str(body).split("\n")):
            if idx > 0:
                p0.add_run().add_break()
            r_body = p0.add_run(line)
            r_body.bold = False
            r_body.font.size = Pt(size_pt)


def set_cell_align_and_size(cell, *, align: str | None = None, size_pt: float | None = None) -> None:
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
        if size_pt is not None:
            for run in p.runs:
                run.font.size = Pt(size_pt)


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


def normalize_section5_tables(table4, table5) -> None:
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
    new_w5 = [1600, 6637]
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
        tbl_w.set(qn("w:w"), str(sum(new_w5)))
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


def remove_paragraph(paragraph) -> None:
    parent = paragraph._p.getparent()
    if parent is not None:
        parent.remove(paragraph._p)


def ensure_multi_class_note_after_table0(doc: Document) -> None:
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


def blank_paragraphs(doc: Document, *, strip_institution: bool) -> None:
    if doc.paragraphs and re.match(r"^附件\s*\d+$", doc.paragraphs[0].text.strip()):
        remove_paragraph(doc.paragraphs[0])

    # Remove redundant external caption '课程考核成绩评价结果' right before Table 3
    # because the 2026.12.24 10-col Table 3 puts '课程考核成绩评价结果' as Row 0 inside the table.
    to_remove = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text == "课程考核成绩评价结果":
            to_remove.append(para)
            continue
        if "课程目标达成评价报告" in text:
            rpr = first_run_rpr(para)
            clear_paragraph_runs(para)
            new_title = "课程目标达成评价报告" if strip_institution else text
            run = para.add_run(new_title)
            if rpr is not None:
                run._r.insert(0, deepcopy(rpr))
        elif "学年第" in text and "学期" in text:
            clear_paragraph_runs(para)
            segments = [
                ("  20", False),
                ("【  】", True),
                (" — 20", False),
                ("【  】", True),
                (" 学年第", False),
                ("【  】", True),
                ("学期", False),
            ]
            for seg_text, is_u in segments:
                run = para.add_run(seg_text)
                run.font.size = Pt(12)
                if is_u:
                    run.underline = True
        elif text.startswith("课程类别"):
            clear_paragraph_runs(para)
            r_lbl = para.add_run("课程类别√：")
            r_lbl.font.size = Pt(12)
            r_lbl.underline = True
            r_opts = para.add_run("学科专业必修（ ） 专业选修（ ） 通识必修（ ） 通识选修（ ）")
            r_opts.font.size = Pt(10.5)
            r_opts.underline = True

    for para in to_remove:
        remove_paragraph(para)


def blank_tables(doc: Document) -> None:
    tables = doc.tables
    if len(tables) < 6:
        raise ValueError(f"source report must contain at least 6 tables, got {len(tables)}")

    # Table 0: 课程基本情况表 (6 x 8)
    t = tables[0]
    fix_table0_column_widths(t)
    set_cell_preserve_style(t.cell(0, 2), "【开课单位】")
    set_cell_preserve_style(t.cell(0, 6), "【教研室】")
    set_cell_preserve_style(t.cell(1, 2), "【课程名称】")
    set_cell_preserve_style(t.cell(1, 6), "【任课教师】")
    set_cell_preserve_style(t.cell(2, 2), "【专业年级班级】")
    set_cell_preserve_style(
        t.cell(3, 1),
        "闭卷笔试（ ）  开卷笔试（ ）  实验操作（ ） 课程设计（ ）\n"
        "调查报告（ ）  课程论文（ ）  案例分析（ ） 技术演示（ ）   \n"
        "艺术创作（ ）  表演（ ）  体测（ ） 其他（ ）【考核形式说明】\n"
        "（符合的打√，包含过程性考核和期末考核的主要形式）",
    )
    set_cell_preserve_style(t.cell(4, 2), "【选课人数】")
    set_cell_preserve_style(t.cell(4, 4), "【参评人数】")
    set_cell_preserve_style(t.cell(4, 7), "【期望值】")
    set_cell_preserve_style(t.cell(5, 2), "【评价责任人】")
    set_cell_preserve_style(t.cell(5, 4), "【评价参与人】")
    ensure_multi_class_note_after_table0(doc)

    # Table 1: 课程目标及评价方法表 (4 x 4) — update column headers to 2026.12.24 wording
    t = tables[1]
    set_cell_preserve_style(t.cell(0, 0), "课程目标")
    set_cell_preserve_style(t.cell(0, 1), "支撑毕业要求（指标点）")
    set_cell_preserve_style(t.cell(0, 2), "考核内容")
    set_cell_preserve_style(t.cell(0, 3), "考核方式（作业、课程表现及表1中所列举的各项）")
    for idx in range(1, len(t.rows)):
        set_cell_with_bold_prefix(t.cell(idx, 0), f"课程目标{idx}：", f"【填写课程目标{idx}文本】", align="left", size_pt=10.5)
        set_cell_with_bold_prefix(t.cell(idx, 1), "", f"【填写课程目标{idx}支撑的毕业要求指标点】", align="left", size_pt=10.5)
        set_cell_with_bold_prefix(t.cell(idx, 2), "", f"【填写课程目标{idx}对应的考核内容】", align="left", size_pt=10.5)
        set_cell_with_bold_prefix(t.cell(idx, 3), "", f"【填写课程目标{idx}对应的考核方式】", align="center", size_pt=10.5)

    # Table 2: 课程目标期末考试分布表 (6 x 13)
    t = tables[2]
    t2_cols = max(len(r.cells) for r in t.rows)
    if t2_cols >= 13 and len(t.rows) >= 4:
        for pair_idx in range(5):
            set_cell_preserve_style(t.cell(0, 3 + pair_idx * 2), f"【题型{pair_idx + 1}】")
        for row_idx in range(2, len(t.rows) - 1):
            obj_no = row_idx - 1
            set_cell_preserve_style(t.cell(row_idx, 0), f"课程目标{obj_no}")
            set_cell_preserve_style(t.cell(row_idx, 1), f"【填写目标{obj_no}考核题型】")
            set_cell_preserve_style(t.cell(row_idx, 2), "【考分】")
            for pair_idx in range(5):
                q_col = 3 + pair_idx * 2
                s_col = q_col + 1
                if pair_idx == min(obj_no - 1, 4):
                    set_cell_preserve_style(t.cell(row_idx, q_col), "【题号】")
                    set_cell_preserve_style(t.cell(row_idx, s_col), "【分值】")
                else:
                    set_cell_preserve_style(t.cell(row_idx, q_col), "")
                    set_cell_preserve_style(t.cell(row_idx, s_col), "")
        total_row = len(t.rows) - 1
        set_cell_preserve_style(t.cell(total_row, 0), "合计")
        set_cell_preserve_style(t.cell(total_row, 2), "100")
        for pair_idx in range(5):
            set_cell_preserve_style(t.cell(total_row, 3 + pair_idx * 2), "")
            set_cell_preserve_style(t.cell(total_row, 4 + pair_idx * 2), "【分值合计】")

    # Table 3: Replace with canonical 2026.12.24 12x10 fixed-layout table
    old_t3 = tables[3]._tbl
    new_t3 = build_10col_table4_element()
    old_t3.getparent().replace(old_t3, new_t3)

    # Table 4 & Table 5: normalize to inline fixed layout and blank placeholders
    normalize_section5_tables(tables[4], tables[5])
    t = tables[4]
    for idx in range(1, len(t.rows)):
        set_cell_preserve_style(t.cell(idx, 0), f"课程目标{idx}")
        set_cell_preserve_style(t.cell(idx, 1), f"【填写课程目标{idx}达成情况描述】")
        set_cell_preserve_style(t.cell(idx, 2), f"【填写课程目标{idx}存在问题】")
        set_cell_preserve_style(t.cell(idx, 3), f"【填写课程目标{idx}改进建议】")

    t = tables[5]
    for idx in range(len(t.rows)):
        problem_no = idx // 2 + 1
        if idx % 2 == 0:
            set_cell_preserve_style(t.cell(idx, 0), f"问题{problem_no}：【填写具体问题短句】")
            set_cell_align_and_size(t.cell(idx, 0), align="center", size_pt=12)
            set_cell_preserve_style(t.cell(idx, 1), f"改进措施{problem_no}：【填写针对问题{problem_no}可执行的教学改进措施】")
            set_cell_align_and_size(t.cell(idx, 1), align="left", size_pt=12)
        else:
            set_cell_preserve_style(t.cell(idx, 1), f"成效{problem_no}：【填写问题{problem_no}真实实施效果】")
            set_cell_align_and_size(t.cell(idx, 1), align="left", size_pt=12)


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
    draw.rectangle([0, 0, width - 1, height - 1], outline=(120, 120, 120), width=3)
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
    # Always standardize to the clean self-contained native chart XML (0..1.0 y-axis, zero external links)
    return NATIVE_CHART_XML


def patch_chart_rels(xml_bytes: bytes) -> bytes:
    root = etree.fromstring(xml_bytes)
    for rel in list(root):
        rel_type = rel.get("Type", "")
        target_mode = rel.get("TargetMode", "")
        if "oleObject" in rel_type or target_mode == "External":
            root.remove(rel)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def build_chart_drawing_element(chart_rid: str, width: int = CHART_WIDTH_EMU, height: int = CHART_HEIGHT_EMU):
    xml = f"""
    <w:drawing xmlns:w="{W_NS}" xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:c="{CHART_NS}" xmlns:r="{R_NS}">
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="{width}" cy="{height}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        <wp:docPr id="1" name="课程目标达成评价值柱状图"/>
        <wp:cNvGraphicFramePr/>
        <a:graphic>
          <a:graphicData uri="{CHART_NS}">
            <c:chart r:id="{chart_rid}"/>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
    """
    return etree.fromstring(xml.encode("utf-8"))


def next_relationship_id(rels_root) -> str:
    used = set()
    max_num = 0
    for rel in rels_root:
        rid = rel.get("Id", "")
        used.add(rid)
        match = re.fullmatch(r"rId(\d+)", rid)
        if match:
            max_num = max(max_num, int(match.group(1)))
    candidate = f"rId{max_num + 1}"
    while candidate in used:
        max_num += 1
        candidate = f"rId{max_num + 1}"
    return candidate


def scrub_app_xml(xml_bytes: bytes) -> bytes:
    root = etree.fromstring(xml_bytes)
    for child in list(root):
        if child.tag.endswith("}Company"):
            child.text = ""
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def upgrade_static_chart_image_to_native_chart(
    doc_xml: bytes, rels_xml: bytes, content_types_xml: bytes
) -> tuple[bytes, bytes, bytes, list[str], dict[str, bytes]]:
    doc_root = etree.fromstring(doc_xml)
    rels_root = etree.fromstring(rels_xml)
    ct_root = etree.fromstring(content_types_xml)

    body = doc_root.find("w:body", NS)
    paragraphs = body.findall("w:p", NS)
    caption_idx = None
    for idx, p in enumerate(paragraphs):
        text = "".join(p.xpath(".//w:t/text()", namespaces=NS)).strip()
        if text.startswith("图1") and "课程目标达成评价值" in text:
            caption_idx = idx
            break
    if caption_idx is None:
        return doc_xml, rels_xml, content_types_xml, [], {}

    target_p = None
    for p in reversed(paragraphs[:caption_idx]):
        if p.findall(".//w:drawing", NS):
            target_p = p
            break
    if target_p is None:
        return doc_xml, rels_xml, content_types_xml, [], {}

    removed_media_parts: list[str] = []
    removed_rids = set()
    for blip in target_p.findall(".//a:blip", NS):
        embed_rid = blip.get(f"{{{R_NS}}}embed")
        if embed_rid:
            removed_rids.add(embed_rid)

    for rel in list(rels_root):
        if rel.get("Id") in removed_rids:
            target = rel.get("Target", "")
            if target:
                removed_media_parts.append(f"word/{target.lstrip('/')}")
            rels_root.remove(rel)

    chart_rid = next_relationship_id(rels_root)
    new_rel = etree.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
    new_rel.set("Id", chart_rid)
    new_rel.set("Type", CHART_REL_TYPE)
    new_rel.set("Target", "charts/chart1.xml")

    has_chart_ct = any(
        el.get("PartName") == "/word/charts/chart1.xml" for el in ct_root.findall("ct:Override", NS)
    )
    if not has_chart_ct:
        override = etree.SubElement(ct_root, f"{{{CT_NS}}}Override")
        override.set("PartName", "/word/charts/chart1.xml")
        override.set("ContentType", CHART_CONTENT_TYPE)

    for child in list(target_p):
        if child.tag != f"{{{W_NS}}}pPr":
            target_p.remove(child)
    ppr = target_p.find("w:pPr", NS)
    if ppr is None:
        ppr = etree.Element(f"{{{W_NS}}}pPr")
        target_p.insert(0, ppr)
    jc = ppr.find("w:jc", NS)
    if jc is None:
        jc = etree.SubElement(ppr, f"{{{W_NS}}}jc")
    jc.set(f"{{{W_NS}}}val", "center")

    run = etree.SubElement(target_p, f"{{{W_NS}}}r")
    run.append(build_chart_drawing_element(chart_rid))
    etree.cleanup_namespaces(doc_root)

    return (
        etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True),
        etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True),
        etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True),
        removed_media_parts,
        {"word/charts/chart1.xml": NATIVE_CHART_XML},
    )


def rewrite_zip_parts(
    docx_path: Path,
    *,
    replacements: dict[str, bytes],
    additions: dict[str, bytes],
    removals: set[str],
) -> None:
    temp_path = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        seen: set[str] = set()
        for item in zin.infolist():
            if item.filename in removals:
                continue
            data = replacements.get(item.filename, zin.read(item.filename))
            zout.writestr(item, data)
            seen.add(item.filename)
        for name, data in additions.items():
            if name not in seen and name not in removals:
                zout.writestr(name, data)
    temp_path.replace(docx_path)


def patch_package(docx_path: Path) -> None:
    replacements: dict[str, bytes] = {}
    additions: dict[str, bytes] = {}
    removals: set[str] = set()

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        if "docProps/app.xml" in names:
            replacements["docProps/app.xml"] = scrub_app_xml(zf.read("docProps/app.xml"))

        if "word/charts/chart1.xml" in names:
            replacements["word/charts/chart1.xml"] = patch_chart_xml(zf.read("word/charts/chart1.xml"))
            if "word/charts/_rels/chart1.xml.rels" in names:
                replacements["word/charts/_rels/chart1.xml.rels"] = patch_chart_rels(
                    zf.read("word/charts/_rels/chart1.xml.rels")
                )
            png_names = [n for n in names if n.startswith("word/media/") and n.lower().endswith(".png")]
            if png_names:
                image = Image.open(io.BytesIO(zf.read(png_names[0])))
                replacements[png_names[0]] = make_placeholder_png(*image.size)
        else:
            new_doc, new_rels, new_ct, removed_media, added_parts = upgrade_static_chart_image_to_native_chart(
                zf.read("word/document.xml"),
                zf.read("word/_rels/document.xml.rels"),
                zf.read("[Content_Types].xml"),
            )
            replacements["word/document.xml"] = new_doc
            replacements["word/_rels/document.xml.rels"] = new_rels
            replacements["[Content_Types].xml"] = new_ct
            removals.update(removed_media)
            additions.update(added_parts)

    if replacements or additions or removals:
        rewrite_zip_parts(docx_path, replacements=replacements, additions=additions, removals=removals)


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
    doc_root = etree.fromstring(document_xml.encode("utf-8"))
    drawing_count = len(doc_root.xpath(".//w:drawing", namespaces=NS))
    chart_ref_count = len(doc_root.xpath(".//c:chart", namespaces=NS))
    image_ref_count = len(doc_root.xpath(".//a:blip", namespaces=NS))
    has_section6 = "六、课程目标达成值计算及分数明细" in "\n".join(p.text for p in doc.paragraphs)
    t4_cols = max(len(r.cells) for r in doc.tables[3].rows) if len(doc.tables) >= 4 else 0
    if len(doc.sections) == 3 and t4_cols == 10 and not has_section6:
        version = "2026.12.24"
    elif len(doc.sections) == 3 and not has_section6:
        version = "2026"
    else:
        version = "legacy"
    try:
        manifest_template_path = str(docx_path.resolve().relative_to(SKILL_ROOT.resolve()))
    except ValueError:
        manifest_template_path = docx_path.name
    return {
        "template": manifest_template_path,
        "template_version": version,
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
        "drawing_count": drawing_count,
        "chart_reference_count": chart_ref_count,
        "image_reference_count": image_ref_count,
        "has_chart_part": "charts/chart1.xml" in rels_xml,
        "has_detail_image_slot": has_section6 or image_ref_count > 0,
        "chart_external_links": re.findall(r'TargetMode="External"|oleObject', chart_rels),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="source report .docx")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="output blank template .docx")
    parser.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST, help="write template manifest JSON")
    parser.add_argument(
        "--strip-institution",
        action="store_true",
        default=DEFAULT_STRIP_INSTITUTION,
        help="strip institution prefix from report title (for generic templates)",
    )
    parser.add_argument(
        "--keep-institution",
        action="store_false",
        dest="strip_institution",
        help="keep institution prefix in report title",
    )
    args = parser.parse_args()

    if not args.source.exists():
        raise FileNotFoundError(args.source)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.manifest.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmpdir:
        working = Path(tmpdir) / "working.docx"
        shutil.copy2(args.source, working)
        doc = Document(working)
        blank_paragraphs(doc, strip_institution=args.strip_institution)
        blank_tables(doc)
        props = doc.core_properties
        props.title = "课程目标达成评价报告空模板"
        props.subject = "course-attainment-report template (2026.12.24)"
        props.author = ""
        props.last_modified_by = ""
        props.comments = ""
        doc.save(working)
        patch_package(working)
        shutil.copy2(working, args.output)

    manifest = build_manifest(args.output)
    args.manifest.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
