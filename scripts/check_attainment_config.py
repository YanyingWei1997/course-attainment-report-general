#!/usr/bin/env python3
"""Validate course objective attainment configuration and optionally calculate grades.

Supports the 2026.12.24 optimized OBE specification as well as
full backward compatibility with 2026.12.22 and legacy weighted configs:

- ``overall_method``:
  - ``min`` (default, 2026 木桶理论): overall attainment = min(objective attainments).
  - ``weighted`` (legacy): overall attainment = sum(objective_attainment * target_weight),
    enforcing cross-objective target weight and assigned points balancing.
- Two-level weighting (2026.12.24):
  - Optional ``course_share`` per evidence item (大纲表五“各考核方式占比（%）”):
    when provided, all course_share values across the course must sum to 1.0 (100%),
    and ``evidence_weight`` is automatically normalized inside each objective as
    ``course_share / sum_in_objective(course_share)`` (or validated against an
    explicit ``evidence_weight``).
  - Backward compatible when ``course_share`` is omitted (directly uses ``evidence_weight``).
- Assessment full score vs. objective allocated score (2026.12.24):
  - ``assessment_max`` (“该考核方式自身满分”, defaults to ``raw_max`` or ``target_score``).
  - ``target_score`` (“该目标在本考核方式中所占的分值”).
  - Shared single-score assessments (``shared_score_key`` or identical ``raw_column``
    split across objectives): validates that allocated ``target_score`` values sum to
    ``assessment_max`` and supports proportional allocation when ``target_score`` is omitted.
- Grade aggregation modes:
  - ``student_list`` (default): student-level CSV (with optional ``班级`` column).
  - ``class_summary``: per-class average + student count CSV, computing weighted grade average
    ``sum(class_avg * class_count) / sum(class_count)``.
- Display precision:
  - ``attainment_decimals``: default ``2`` (matching 2026.12.24 optimized samples),
    configurable to ``3`` when 3-decimal precision is required.
"""

from __future__ import annotations

import argparse
import csv
import json
import math
from pathlib import Path
from statistics import mean
from typing import Any


VALID_OVERALL_METHODS = {"min", "weighted"}
VALID_GRADE_MODES = {"auto", "student_list", "class_summary"}
CLASS_COUNT_COLUMNS = ("人数", "参评人数", "班级人数", "学生人数", "count", "student_count")
CLASS_NAME_COLUMNS = ("班级", "教学班", "班别", "class", "class_name")


def parse_number(value: Any, field: str) -> float:
    if value is None:
        raise ValueError(f"missing numeric field: {field}")
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if text.endswith("%"):
        return float(text[:-1].strip()) / 100.0
    return float(text)


def normalize_weight(value: Any, field: str) -> float:
    number = parse_number(value, field)
    if number > 1:
        number = number / 100.0
    return number


def close(a: float, b: float, tolerance: float) -> bool:
    return math.isclose(a, b, abs_tol=tolerance)


def load_config(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def resolve_overall_method(config: dict[str, Any], override: str | None = None) -> str:
    raw = override if override is not None else config.get("overall_method", "min")
    method = str(raw or "min").strip().lower()
    if method not in VALID_OVERALL_METHODS:
        raise ValueError(f"unsupported overall_method {method!r}; expected one of {sorted(VALID_OVERALL_METHODS)}")
    return method


def resolve_attainment_decimals(config: dict[str, Any], override: int | None = None) -> int:
    raw = override if override is not None else config.get("attainment_decimals", 2)
    decimals = int(raw)
    if decimals not in (2, 3):
        raise ValueError(f"unsupported attainment_decimals {decimals!r}; expected 2 or 3")
    return decimals


def infer_assessment_group(evidence: dict[str, Any]) -> str:
    explicit = evidence.get("assessment_group") or evidence.get("group")
    if explicit and str(explicit).strip():
        return str(explicit).strip()
    label = str(evidence.get("label") or evidence.get("id") or "")
    if "期末" in label:
        if "大作业" in label:
            return "期末大作业"
        if "考试" in label:
            return "期末考试"
        return "期末考核"
    if "实验" in label or "实训" in label:
        return "实验成绩"
    if "期中" in label:
        return "期中考核"
    return "平时成绩"


def _preparse_evidence(evidence: dict[str, Any], obj_id: str) -> dict[str, Any]:
    item = dict(evidence)
    ev_name = str(item.get("label") or item.get("id") or "evidence")

    raw_share = item.get("course_share")
    if raw_share is not None and str(raw_share).strip() != "":
        item["course_share"] = normalize_weight(raw_share, f"{obj_id}.{ev_name}.course_share")
    else:
        item["course_share"] = None

    raw_ew = item.get("evidence_weight")
    if raw_ew is not None and str(raw_ew).strip() != "":
        item["evidence_weight"] = normalize_weight(raw_ew, f"{obj_id}.{ev_name}.evidence_weight")
    else:
        item["evidence_weight"] = None

    raw_max = item.get("raw_max")
    assessment_max = item.get("assessment_max")
    target_score = item.get("target_score")
    assigned_points = item.get("assigned_points")

    if raw_max is not None and str(raw_max).strip() != "":
        item["raw_max"] = parse_number(raw_max, f"{obj_id}.{ev_name}.raw_max")
    elif assessment_max is not None and str(assessment_max).strip() != "":
        item["raw_max"] = parse_number(assessment_max, f"{obj_id}.{ev_name}.assessment_max")
    else:
        item["raw_max"] = 100.0

    if assessment_max is not None and str(assessment_max).strip() != "":
        item["assessment_max"] = parse_number(assessment_max, f"{obj_id}.{ev_name}.assessment_max")
    else:
        item["assessment_max"] = item["raw_max"]

    if target_score is not None and str(target_score).strip() != "":
        item["target_score"] = parse_number(target_score, f"{obj_id}.{ev_name}.target_score")
    else:
        item["target_score"] = None

    if assigned_points is not None and str(assigned_points).strip() != "":
        item["assigned_points"] = parse_number(assigned_points, f"{obj_id}.{ev_name}.assigned_points")
    else:
        item["assigned_points"] = None

    item["assessment_group"] = infer_assessment_group(item)
    shared_key = item.get("shared_score_key")
    item["shared_score_key"] = str(shared_key).strip() if shared_key and str(shared_key).strip() else None
    item["_explicit_evidence_weight"] = raw_ew is not None and str(raw_ew).strip() != ""
    item["_explicit_assigned_points"] = assigned_points is not None and str(assigned_points).strip() != ""
    return item


def detect_shared_assessments(objectives_evidences: list[tuple[str, list[dict[str, Any]]]]) -> dict[str, list[tuple[str, dict[str, Any]]]]:
    """Group evidence items that share a single total score across objectives."""
    by_explicit: dict[str, list[tuple[str, dict[str, Any]]]] = {}
    by_column: dict[str, list[tuple[str, dict[str, Any]]]] = {}

    for obj_id, evidences in objectives_evidences:
        for ev in evidences:
            if ev.get("shared_score_key"):
                by_explicit.setdefault(str(ev["shared_score_key"]), []).append((obj_id, ev))
            elif ev.get("raw_column"):
                by_column.setdefault(str(ev["raw_column"]), []).append((obj_id, ev))

    shared: dict[str, list[tuple[str, dict[str, Any]]]] = {}
    for key, entries in by_explicit.items():
        if len(entries) > 1:
            shared[key] = entries

    for col, entries in by_column.items():
        if len(entries) <= 1:
            continue
        obj_ids = {obj_id for obj_id, _ in entries}
        # Auto-treat same raw_column across multiple objectives as shared single-score
        # whenever target_scores are omitted or strictly less than assessment_max.
        if len(obj_ids) > 1 and any(
            ev.get("target_score") is None or float(ev["target_score"]) < float(ev["assessment_max"]) - 1e-6
            for _, ev in entries
        ):
            if col not in shared:
                shared[col] = entries
                for _, ev in entries:
                    ev["shared_score_key"] = col

    return shared


def validate_config(
    config: dict[str, Any],
    tolerance: float,
    *,
    overall_method: str | None = None,
) -> tuple[list[dict[str, Any]], list[str]]:
    method = resolve_overall_method(config, overall_method)
    warnings: list[str] = []
    summaries: list[dict[str, Any]] = []
    objective_weight_sum = 0.0
    total_points = 0.0

    objectives = config.get("objectives", [])
    if not objectives:
        warnings.append("config has no objectives")
        return summaries, warnings

    # First pass: pre-parse all objectives & evidences so cross-objective checks
    # (course_share sum == 1.0, shared_score_key allocation) can run accurately.
    parsed_objectives: list[tuple[dict[str, Any], str, list[dict[str, Any]]]] = []
    any_course_share = False
    all_course_share = True
    total_course_share = 0.0

    for obj in objectives:
        obj_id = str(obj.get("id", "M?"))
        raw_evidences = obj.get("evidence", [])
        parsed = [_preparse_evidence(e, obj_id) for e in raw_evidences]
        for ev in parsed:
            if ev["course_share"] is not None:
                any_course_share = True
                total_course_share += ev["course_share"]
            else:
                all_course_share = False
        parsed_objectives.append((obj, obj_id, parsed))

    if any_course_share and not all_course_share:
        warnings.append("course_share is set on some evidence items but missing on others; either provide course_share for every evidence item or omit it")
    if any_course_share and all_course_share and not close(total_course_share, 1.0, max(tolerance, 1e-4)):
        warnings.append(f"all course_share values across the course sum to {total_course_share:.6f}, not 1.0 (100%)")

    # Detect shared single-score assessments and auto-derive omitted target_score proportionally
    shared_groups = detect_shared_assessments([(obj_id, parsed) for _, obj_id, parsed in parsed_objectives])
    for skey, entries in shared_groups.items():
        max_vals = {round(float(ev["assessment_max"]), 6) for _, ev in entries}
        if len(max_vals) > 1:
            warnings.append(f"shared assessment '{skey}' has inconsistent assessment_max values: {sorted(max_vals)}")
        raw_cols = {str(ev.get("raw_column", "")) for _, ev in entries if ev.get("raw_column")}
        if len(raw_cols) > 1:
            warnings.append(f"shared assessment '{skey}' references multiple raw_column names: {sorted(raw_cols)}")
        groups = {str(ev.get("assessment_group", "")) for _, ev in entries}
        if len(groups) > 1:
            primary_group = str(entries[0][1].get("assessment_group", "平时成绩"))
            for _, ev in entries:
                ev["assessment_group"] = primary_group
            warnings.append(
                f"shared assessment '{skey}' spans multiple assessment_group names {sorted(groups)}; "
                "set the same assessment_group on all sharing items"
            )

        # Auto-derive missing target_score from course_share ratio when all entries have course_share
        if any(ev["target_score"] is None for _, ev in entries):
            if all(ev["course_share"] is not None for _, ev in entries):
                share_sum = sum(float(ev["course_share"]) for _, ev in entries)
                if share_sum > 0:
                    amax = float(entries[0][1]["assessment_max"])
                    for _, ev in entries:
                        if ev["target_score"] is None:
                            ev["target_score"] = amax * (float(ev["course_share"]) / share_sum)
            else:
                warnings.append(f"shared assessment '{skey}' omits target_score without course_share to split assessment_max")

        if all(ev["target_score"] is not None for _, ev in entries):
            alloc_sum = sum(float(ev["target_score"]) for _, ev in entries)
            amax = float(entries[0][1]["assessment_max"])
            if not close(alloc_sum, amax, max(tolerance, 1e-3)):
                warnings.append(
                    f"shared assessment '{skey}' allocated target_score sum ({alloc_sum:.4f}) "
                    f"!= assessment_max ({amax:.4f})"
                )

    # Second pass: finalize evidence_weight, target_score, assigned_points and validate per objective
    for obj, obj_id, parsed in parsed_objectives:
        raw_target_weight = obj.get("target_weight")
        if raw_target_weight is not None and str(raw_target_weight).strip() != "":
            target_weight: float | None = normalize_weight(raw_target_weight, f"{obj_id}.target_weight")
            objective_weight_sum += target_weight
        else:
            target_weight = None
            if method == "weighted":
                warnings.append(f"{obj_id}: target_weight is required when overall_method='weighted'")

        if not parsed:
            warnings.append(f"{obj_id}: must contain at least one evidence item")

        obj_share_sum = sum(float(e["course_share"]) for e in parsed if e["course_share"] is not None)
        obj_has_all_shares = bool(parsed) and all(e["course_share"] is not None for e in parsed)

        completed: list[dict[str, Any]] = []
        for e in parsed:
            ev_name = str(e.get("label") or e.get("id") or "evidence")
            if e["course_share"] is not None and e["course_share"] <= 0:
                warnings.append(f"{obj_id}.{ev_name}: course_share must be > 0, got {e['course_share']}")

            if obj_has_all_shares and obj_share_sum > 0:
                derived_ew = float(e["course_share"]) / obj_share_sum
                if e["evidence_weight"] is None:
                    e["evidence_weight"] = derived_ew
                elif not close(float(e["evidence_weight"]), derived_ew, max(tolerance, 1e-4)):
                    warnings.append(
                        f"{obj_id}.{ev_name}: explicit evidence_weight ({e['evidence_weight']:.6f}) "
                        f"!= course_share / objective_share_sum ({derived_ew:.6f})"
                    )
            elif e["evidence_weight"] is None:
                warnings.append(f"{obj_id}.{ev_name}: either evidence_weight or course_share is required")
                e["evidence_weight"] = 0.0

            weight = float(e["evidence_weight"])
            if e["target_score"] is None:
                if e["assigned_points"] is not None and weight > 0:
                    e["target_score"] = float(e["assigned_points"]) / weight
                else:
                    warnings.append(f"{obj_id}.{ev_name}: target_score or assigned_points is required")
                    e["target_score"] = 0.0

            if e["assigned_points"] is None:
                e["assigned_points"] = float(e["target_score"]) * weight

            if weight <= 0:
                warnings.append(f"{obj_id}.{ev_name}: evidence_weight must be > 0, got {weight}")
            if float(e["target_score"]) <= 0:
                warnings.append(f"{obj_id}.{ev_name}: target_score must be > 0, got {e['target_score']}")
            if float(e["raw_max"]) <= 0:
                warnings.append(f"{obj_id}.{ev_name}: raw_max must be > 0, got {e['raw_max']}")
            if float(e["assessment_max"]) <= 0:
                warnings.append(f"{obj_id}.{ev_name}: assessment_max must be > 0, got {e['assessment_max']}")
            if float(e["target_score"]) > float(e["assessment_max"]) + 1e-6:
                warnings.append(
                    f"{obj_id}.{ev_name}: target_score ({e['target_score']}) exceeds assessment_max ({e['assessment_max']})"
                )

            if method == "weighted":
                expected_assigned = weight * float(e["target_score"])
                if not close(float(e["assigned_points"]), expected_assigned, max(tolerance, 1e-4)):
                    warnings.append(
                        f"{obj_id}.{ev_name}: assigned_points {e['assigned_points']:.6f} != "
                        f"evidence_weight * target_score ({expected_assigned:.6f})"
                    )

            clean_ev = {k: v for k, v in e.items() if not k.startswith("_")}
            completed.append(clean_ev)

        evidence_weight_sum = sum(float(e["evidence_weight"]) for e in completed)
        assigned_sum = sum(float(e["assigned_points"]) for e in completed)
        total_points += assigned_sum

        if completed and not close(evidence_weight_sum, 1.0, max(tolerance, 1e-5)):
            warnings.append(f"{obj_id}: evidence weights sum to {evidence_weight_sum:.6f}, not 1.0")

        expected_points: float | None = None
        if obj.get("expected_points") is not None:
            expected_points = parse_number(obj["expected_points"], f"{obj_id}.expected_points")
        elif target_weight is not None:
            expected_points = target_weight * 100.0

        if method == "weighted":
            expected_val = expected_points if expected_points is not None else 0.0
            balanced = close(assigned_sum, expected_val, tolerance)
            if not balanced:
                warnings.append(f"{obj_id}: assigned points sum to {assigned_sum:.6f}, expected {expected_val:.6f}")
        else:
            balanced = close(evidence_weight_sum, 1.0, max(tolerance, 1e-5))

        summary_item: dict[str, Any] = {
            "id": obj_id,
            "name": obj.get("name", ""),
            "target_weight": target_weight,
            "course_share_sum": obj_share_sum if obj_has_all_shares else None,
            "expected_points": expected_points,
            "assigned_points": assigned_sum,
            "balanced": balanced,
            "evidence_weight_sum": evidence_weight_sum,
            "evidence": completed,
        }
        if "expected_attainment" in obj:
            summary_item["expected_attainment"] = obj["expected_attainment"]
        if "expected_value" in obj:
            summary_item["expected_value"] = obj["expected_value"]
        summaries.append(summary_item)

    if method == "weighted":
        if not close(objective_weight_sum, 1.0, tolerance):
            warnings.append(f"objective weights sum to {objective_weight_sum:.6f}, not 1.0")
        if not close(total_points, 100.0, tolerance):
            warnings.append(f"all assigned points sum to {total_points:.6f}, not 100.0")

    return summaries, warnings


def read_grades(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def detect_grade_mode(rows: list[dict[str, str]], requested_mode: str = "auto") -> str:
    mode = str(requested_mode or "auto").strip().lower()
    if mode not in VALID_GRADE_MODES:
        raise ValueError(f"unsupported grade_mode {mode!r}; expected one of {sorted(VALID_GRADE_MODES)}")
    if mode != "auto":
        return mode
    if not rows:
        return "student_list"
    headers = set(rows[0].keys())
    has_count_col = any(c in headers for c in CLASS_COUNT_COLUMNS)
    has_student_id = any(c in headers for c in ("学号", "student_id", "姓名", "name"))
    if has_count_col and not has_student_id:
        return "class_summary"
    return "student_list"


def find_first_value(row: dict[str, str], candidates: tuple[str, ...]) -> str:
    for col in candidates:
        if col in row and row[col] is not None and str(row[col]).strip() != "":
            return str(row[col]).strip()
    return ""


def safe_score(row: dict[str, str], column: str, raw_max: float) -> float:
    value = row.get(column, "")
    if value is None or str(value).strip() == "":
        raise ValueError(f"missing grade in column {column}")
    return parse_number(value, column) / raw_max


def build_shared_assessment_notes(summaries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    groups: dict[str, list[dict[str, Any]]] = {}
    for obj_idx, obj in enumerate(summaries, start=1):
        for ev in obj["evidence"]:
            skey = ev.get("shared_score_key")
            if skey:
                groups.setdefault(str(skey), []).append(
                    {
                        "objective_index": obj_idx,
                        "objective_id": obj["id"],
                        "label": ev.get("label", skey),
                        "assessment_max": ev["assessment_max"],
                        "target_score": ev["target_score"],
                        "course_share": ev.get("course_share"),
                    }
                )
    notes: list[dict[str, Any]] = []
    for skey, entries in groups.items():
        if len(entries) > 1:
            notes.append(
                {
                    "key": skey,
                    "label": entries[0]["label"],
                    "assessment_max": entries[0]["assessment_max"],
                    "allocations": entries,
                }
            )
    return notes


def calculate_grades(
    rows: list[dict[str, str]],
    summaries: list[dict[str, Any]],
    *,
    overall_method: str = "min",
    grade_mode: str = "auto",
    attainment_decimals: int = 2,
) -> tuple[list[dict[str, Any]], dict[str, Any], list[str]]:
    if overall_method not in VALID_OVERALL_METHODS:
        raise ValueError(f"unsupported overall_method {overall_method!r}")

    resolved_mode = detect_grade_mode(rows, grade_mode)
    warnings: list[str] = []
    detail_rows: list[dict[str, Any]] = []
    evidence_weighted_sums: dict[tuple[str, int], float] = {}
    evidence_weight_counts: dict[tuple[str, int], float] = {}
    evidence_raw_weighted_sums: dict[tuple[str, int], float] = {}
    objective_attainments: dict[str, list[tuple[float, float]]] = {}
    seen_ids: set[str] = set()
    total_students = 0

    if not rows:
        warnings.append("grades CSV has 0 data rows")

    for index, row in enumerate(rows, start=1):
        if resolved_mode == "class_summary":
            count_raw = find_first_value(row, CLASS_COUNT_COLUMNS)
            if not count_raw:
                warnings.append(f"row {index}: missing class student count column ({CLASS_COUNT_COLUMNS})")
                row_weight = 0.0
            else:
                row_weight = parse_number(count_raw, "class_count")
                if row_weight <= 0:
                    warnings.append(f"row {index}: class student count must be > 0, got {row_weight}")
                    row_weight = 0.0
            total_students += int(round(row_weight))
            out: dict[str, Any] = {
                "序号": index,
                "班级": find_first_value(row, CLASS_NAME_COLUMNS) or f"班级{index}",
                "人数": int(round(row_weight)),
            }
            if out["班级"] in seen_ids:
                warnings.append(f"row {index}: duplicate class name {out['班级']!r}")
            seen_ids.add(out["班级"])
            row_label = out["班级"]
        else:
            row_weight = 1.0
            total_students += 1
            sid = str(row.get("学号") or row.get("student_id") or row.get("id") or "").strip()
            sname = str(row.get("姓名") or row.get("name") or "").strip()
            if sid:
                if sid in seen_ids:
                    warnings.append(f"row {index}: duplicate student ID {sid!r} ({sname})")
                seen_ids.add(sid)
            out = {
                "序号": index,
                "学号": sid,
                "姓名": sname,
            }
            cls_name = find_first_value(row, CLASS_NAME_COLUMNS)
            if cls_name:
                out["班级"] = cls_name
            row_label = f"{out['学号']} {out['姓名']}".strip()

        for obj in summaries:
            obj_id = obj["id"]
            objective_score = 0.0
            student_attainment = 0.0

            for ev_idx, evidence in enumerate(obj["evidence"]):
                column = evidence.get("raw_column")
                if not column:
                    warnings.append(f"{obj_id}.{evidence.get('id', ev_idx)}: no raw_column, skipped grade calculation")
                    continue
                if column not in row:
                    warnings.append(f"row {index} {row_label}: missing column {column!r} in grades CSV")
                    raw_val = 0.0
                    raw_ratio = 0.0
                else:
                    raw_cell = row.get(column, "")
                    if raw_cell is None or str(raw_cell).strip() == "":
                        warnings.append(f"row {index} {row_label}: missing grade in column {column}")
                        raw_val = 0.0
                        raw_ratio = 0.0
                    else:
                        try:
                            raw_val = parse_number(raw_cell, column)
                            if raw_val < -1e-6 or raw_val > evidence["raw_max"] + 1e-6:
                                warnings.append(
                                    f"row {index} {row_label}: grade {raw_val} in column {column!r} "
                                    f"out of valid range [0, {evidence['raw_max']}]"
                                )
                            raw_ratio = raw_val / evidence["raw_max"]
                        except ValueError as exc:
                            warnings.append(f"row {index} {row_label}: {exc}")
                            raw_val = 0.0
                            raw_ratio = 0.0

                actual = raw_ratio * evidence["target_score"]
                ev_attainment = actual / evidence["target_score"] if evidence["target_score"] else 0.0
                key = (obj_id, ev_idx)
                evidence_weighted_sums[key] = evidence_weighted_sums.get(key, 0.0) + actual * row_weight
                evidence_raw_weighted_sums[key] = evidence_raw_weighted_sums.get(key, 0.0) + raw_val * row_weight
                evidence_weight_counts[key] = evidence_weight_counts.get(key, 0.0) + row_weight
                col_key = f"{obj_id}-{evidence.get('label', column)}实得分"
                if col_key in out:
                    col_key = f"{obj_id}-{evidence.get('label', column)}_{ev_idx + 1}实得分"
                out[col_key] = round(actual, 6)
                objective_score += actual * evidence["evidence_weight"]
                student_attainment += ev_attainment * evidence["evidence_weight"]

            objective_attainments.setdefault(obj_id, []).append((student_attainment, row_weight))
            out[f"{obj_id}得分"] = round(objective_score, 6)
            out[f"{obj_id}达成度"] = round(student_attainment, 6)

        detail_rows.append(out)

    objective_summary: dict[str, Any] = {}
    weighted_overall = 0.0
    has_course_share = all(obj.get("course_share_sum") is not None for obj in summaries)

    for obj in summaries:
        obj_id = obj["id"]
        evidence_rows = []
        objective_attainment = 0.0
        for ev_idx, evidence in enumerate(obj["evidence"]):
            key = (obj_id, ev_idx)
            denom = evidence_weight_counts.get(key, 0.0)
            avg_actual = evidence_weighted_sums.get(key, 0.0) / denom if denom > 0 else 0.0
            avg_raw = evidence_raw_weighted_sums.get(key, 0.0) / denom if denom > 0 else 0.0
            evidence_attainment = avg_actual / evidence["target_score"] if evidence["target_score"] else 0.0
            objective_attainment += evidence_attainment * evidence["evidence_weight"]
            evidence_rows.append(
                {
                    "id": evidence.get("id"),
                    "label": evidence.get("label"),
                    "assessment_group": evidence.get("assessment_group"),
                    "course_share": evidence.get("course_share"),
                    "evidence_weight": evidence["evidence_weight"],
                    "assessment_max": evidence["assessment_max"],
                    "target_score": evidence["target_score"],
                    "raw_max": evidence["raw_max"],
                    "raw_column": evidence.get("raw_column"),
                    "shared_score_key": evidence.get("shared_score_key"),
                    "average_raw": avg_raw,
                    "average_actual": avg_actual,
                    "attainment": evidence_attainment,
                }
            )

        att_pairs = objective_attainments.get(obj_id, [])
        att_denom = sum(w for _, w in att_pairs)
        student_att_avg = sum(a * w for a, w in att_pairs) / att_denom if att_denom > 0 else 0.0

        objective_summary[obj_id] = {
            "target_weight": obj["target_weight"],
            "course_share_sum": obj.get("course_share_sum"),
            "objective_attainment": objective_attainment,
            "student_attainment_average": student_att_avg,
            "evidence": evidence_rows,
        }
        if obj["target_weight"] is not None:
            weighted_overall += objective_attainment * obj["target_weight"]

    min_objective_id: str | None = None
    if summaries:
        min_obj = min(summaries, key=lambda o: objective_summary[o["id"]]["objective_attainment"])
        min_objective_id = min_obj["id"]
        min_overall = objective_summary[min_objective_id]["objective_attainment"]
    else:
        min_overall = 0.0

    overall = min_overall if overall_method == "min" else weighted_overall

    return (
        detail_rows,
        {
            "overall_method": overall_method,
            "grade_mode": resolved_mode,
            "total_students": total_students,
            "attainment_decimals": attainment_decimals,
            "has_course_share": has_course_share,
            "shared_assessments": build_shared_assessment_notes(summaries),
            "overall_attainment": overall,
            "min_objective_id": min_objective_id,
            "objectives": objective_summary,
        },
        warnings,
    )


def write_csv(path: Path, rows: list[dict[str, Any]]) -> None:
    if not rows:
        return
    fieldnames: list[str] = []
    for row in rows:
        for key in row:
            if key not in fieldnames:
                fieldnames.append(key)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description="Validate course attainment M configuration.")
    parser.add_argument("config", type=Path, help="JSON config path")
    parser.add_argument("--grades", type=Path, help="Optional CSV grade file (student list or class summary)")
    parser.add_argument("--out-dir", type=Path, default=Path("attainment_check"))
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
    parser.add_argument("--tolerance", type=float, default=1e-6)
    args = parser.parse_args()

    config = load_config(args.config)
    overall_method = resolve_overall_method(config, args.overall_method)
    attainment_decimals = resolve_attainment_decimals(config, args.attainment_decimals)
    grade_mode = args.grade_mode or config.get("grade_mode", "auto")
    summaries, warnings = validate_config(config, args.tolerance, overall_method=overall_method)
    args.out_dir.mkdir(parents=True, exist_ok=True)

    output: dict[str, Any] = {
        "course": config.get("course", {}),
        "overall_method": overall_method,
        "attainment_decimals": attainment_decimals,
        "objectives": summaries,
        "warnings": warnings,
    }

    if args.grades:
        rows = read_grades(args.grades)
        detail_rows, grade_summary, grade_warnings = calculate_grades(
            rows,
            summaries,
            overall_method=overall_method,
            grade_mode=grade_mode,
            attainment_decimals=attainment_decimals,
        )
        warnings.extend(grade_warnings)
        output["grade_summary"] = grade_summary
        output["warnings"] = warnings
        write_csv(args.out_dir / "student_detail.csv", detail_rows)

    with (args.out_dir / "attainment_check.json").open("w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(
        json.dumps(
            {
                "overall_method": overall_method,
                "attainment_decimals": attainment_decimals,
                "warnings": warnings,
                "output": str(args.out_dir / "attainment_check.json"),
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
