#!/usr/bin/env python3
"""Validate course objective attainment configuration and optionally calculate CSV grades.

Supports both:
- ``min`` (2026 default, 木桶理论): overall attainment = min(objective attainments),
  requiring only per-objective evidence weights to sum to 1.0 (100%) and positive target scores.
- ``weighted`` (legacy mode): overall attainment = sum(objective_attainment * target_weight),
  enforcing full cross-objective balancing (sum(target_weight) = 1.0, assigned_points = target_weight * 100,
  all assigned_points sum = 100).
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


def complete_evidence(evidence: dict[str, Any]) -> dict[str, Any]:
    item = dict(evidence)
    weight = normalize_weight(item["evidence_weight"], f"{item.get('id', '')}.evidence_weight")
    item["evidence_weight"] = weight

    target_score = item.get("target_score")
    assigned_points = item.get("assigned_points")

    if target_score is None and assigned_points is None:
        raise ValueError(f"{item.get('id', item.get('label', 'evidence'))}: target_score or assigned_points is required")

    if target_score is None:
        if weight <= 0:
            raise ValueError(f"{item.get('id', item.get('label', 'evidence'))}: evidence_weight must be > 0")
        item["target_score"] = parse_number(assigned_points, "assigned_points") / weight
    else:
        item["target_score"] = parse_number(target_score, "target_score")

    if assigned_points is None:
        item["assigned_points"] = item["target_score"] * weight
    else:
        item["assigned_points"] = parse_number(assigned_points, "assigned_points")

    item["raw_max"] = parse_number(item.get("raw_max", 100), "raw_max")
    return item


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

    for obj in objectives:
        obj_id = str(obj.get("id", "M?"))
        raw_target_weight = obj.get("target_weight")
        if raw_target_weight is not None and str(raw_target_weight).strip() != "":
            target_weight: float | None = normalize_weight(raw_target_weight, f"{obj_id}.target_weight")
            objective_weight_sum += target_weight
        else:
            target_weight = None
            if method == "weighted":
                warnings.append(f"{obj_id}: target_weight is required when overall_method='weighted'")

        raw_evidences = obj.get("evidence", [])
        if not raw_evidences:
            warnings.append(f"{obj_id}: must contain at least one evidence item")

        completed = [complete_evidence(e) for e in raw_evidences]
        evidence_weight_sum = sum(e["evidence_weight"] for e in completed)
        assigned_sum = sum(e["assigned_points"] for e in completed)
        total_points += assigned_sum

        if not close(evidence_weight_sum, 1.0, tolerance):
            warnings.append(f"{obj_id}: evidence weights sum to {evidence_weight_sum:.6f}, not 1.0")

        for e in completed:
            ev_name = e.get("label") or e.get("id") or "evidence"
            if e["evidence_weight"] <= 0:
                warnings.append(f"{obj_id}.{ev_name}: evidence_weight must be > 0, got {e['evidence_weight']}")
            if e["target_score"] <= 0:
                warnings.append(f"{obj_id}.{ev_name}: target_score must be > 0, got {e['target_score']}")
            if e["raw_max"] <= 0:
                warnings.append(f"{obj_id}.{ev_name}: raw_max must be > 0, got {e['raw_max']}")
            if method == "weighted":
                expected_assigned = e["evidence_weight"] * e["target_score"]
                if not close(e["assigned_points"], expected_assigned, max(tolerance, 1e-4)):
                    warnings.append(
                        f"{obj_id}.{ev_name}: assigned_points {e['assigned_points']:.6f} != "
                        f"evidence_weight * target_score ({expected_assigned:.6f})"
                    )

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
            balanced = close(evidence_weight_sum, 1.0, tolerance)

        summary_item: dict[str, Any] = {
            "id": obj_id,
            "name": obj.get("name", ""),
            "target_weight": target_weight,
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


def safe_score(row: dict[str, str], column: str, raw_max: float) -> float:
    value = row.get(column, "")
    if value is None or str(value).strip() == "":
        raise ValueError(f"missing grade in column {column}")
    return parse_number(value, column) / raw_max


def calculate_grades(
    rows: list[dict[str, str]],
    summaries: list[dict[str, Any]],
    *,
    overall_method: str = "min",
) -> tuple[list[dict[str, Any]], dict[str, Any], list[str]]:
    if overall_method not in VALID_OVERALL_METHODS:
        raise ValueError(f"unsupported overall_method {overall_method!r}")

    warnings: list[str] = []
    detail_rows: list[dict[str, Any]] = []
    evidence_actuals: dict[tuple[str, str], list[float]] = {}
    objective_attainments: dict[str, list[float]] = {}

    for index, row in enumerate(rows, start=1):
        out: dict[str, Any] = {
            "序号": index,
            "学号": row.get("学号") or row.get("student_id") or row.get("id") or "",
            "姓名": row.get("姓名") or row.get("name") or "",
        }

        for obj in summaries:
            obj_id = obj["id"]
            objective_score = 0.0
            student_attainment = 0.0

            for evidence in obj["evidence"]:
                column = evidence.get("raw_column")
                if not column:
                    warnings.append(f"{obj_id}.{evidence.get('id')}: no raw_column, skipped grade calculation")
                    continue
                try:
                    raw_ratio = safe_score(row, column, evidence["raw_max"])
                except ValueError as exc:
                    warnings.append(f"row {index} {out['学号']} {out['姓名']}: {exc}")
                    raw_ratio = 0.0

                actual = raw_ratio * evidence["target_score"]
                ev_attainment = actual / evidence["target_score"] if evidence["target_score"] else 0.0
                key = (obj_id, str(evidence.get("id", evidence.get("label", column))))
                evidence_actuals.setdefault(key, []).append(actual)
                out[f"{obj_id}-{evidence.get('label', column)}实得分"] = round(actual, 6)
                objective_score += actual * evidence["evidence_weight"]
                student_attainment += ev_attainment * evidence["evidence_weight"]

            objective_attainments.setdefault(obj_id, []).append(student_attainment)
            out[f"{obj_id}得分"] = round(objective_score, 6)
            out[f"{obj_id}达成度"] = round(student_attainment, 6)

        detail_rows.append(out)

    objective_summary: dict[str, Any] = {}
    weighted_overall = 0.0
    for obj in summaries:
        obj_id = obj["id"]
        evidence_rows = []
        objective_attainment = 0.0
        for evidence in obj["evidence"]:
            key = (obj_id, str(evidence.get("id", evidence.get("label", ""))))
            values = evidence_actuals.get(key, [])
            avg_actual = mean(values) if values else 0.0
            evidence_attainment = avg_actual / evidence["target_score"] if evidence["target_score"] else 0.0
            objective_attainment += evidence_attainment * evidence["evidence_weight"]
            evidence_rows.append(
                {
                    "id": evidence.get("id"),
                    "label": evidence.get("label"),
                    "average_actual": avg_actual,
                    "target_score": evidence["target_score"],
                    "attainment": evidence_attainment,
                    "evidence_weight": evidence["evidence_weight"],
                }
            )
        objective_summary[obj_id] = {
            "target_weight": obj["target_weight"],
            "objective_attainment": objective_attainment,
            "student_attainment_average": mean(objective_attainments.get(obj_id, [0.0])),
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
    parser.add_argument("--grades", type=Path, help="Optional CSV grade file")
    parser.add_argument("--out-dir", type=Path, default=Path("attainment_check"))
    parser.add_argument(
        "--overall-method",
        choices=sorted(VALID_OVERALL_METHODS),
        help="Overall attainment aggregation method (default: config overall_method or 'min')",
    )
    parser.add_argument("--tolerance", type=float, default=1e-6)
    args = parser.parse_args()

    config = load_config(args.config)
    overall_method = resolve_overall_method(config, args.overall_method)
    summaries, warnings = validate_config(config, args.tolerance, overall_method=overall_method)
    args.out_dir.mkdir(parents=True, exist_ok=True)

    output: dict[str, Any] = {
        "course": config.get("course", {}),
        "overall_method": overall_method,
        "objectives": summaries,
        "warnings": warnings,
    }

    if args.grades:
        rows = read_grades(args.grades)
        detail_rows, grade_summary, grade_warnings = calculate_grades(
            rows, summaries, overall_method=overall_method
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
                "warnings": warnings,
                "output": str(args.out_dir / "attainment_check.json"),
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
