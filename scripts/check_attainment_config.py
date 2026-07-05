#!/usr/bin/env python3
"""Validate course objective attainment configuration and optionally calculate CSV grades."""

from __future__ import annotations

import argparse
import csv
import json
import math
from pathlib import Path
from statistics import mean
from typing import Any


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


def complete_evidence(evidence: dict[str, Any]) -> dict[str, Any]:
    item = dict(evidence)
    weight = normalize_weight(item["evidence_weight"], f"{item.get('id', '')}.evidence_weight")
    item["evidence_weight"] = weight

    target_score = item.get("target_score")
    assigned_points = item.get("assigned_points")

    if target_score is None and assigned_points is None:
        raise ValueError(f"{item.get('id', item.get('label', 'evidence'))}: target_score or assigned_points is required")

    if target_score is None:
        item["target_score"] = parse_number(assigned_points, "assigned_points") / weight
    else:
        item["target_score"] = parse_number(target_score, "target_score")

    if assigned_points is None:
        item["assigned_points"] = item["target_score"] * weight
    else:
        item["assigned_points"] = parse_number(assigned_points, "assigned_points")

    item["raw_max"] = parse_number(item.get("raw_max", 100), "raw_max")
    return item


def validate_config(config: dict[str, Any], tolerance: float) -> tuple[list[dict[str, Any]], list[str]]:
    warnings: list[str] = []
    summaries: list[dict[str, Any]] = []
    objective_weight_sum = 0.0
    total_points = 0.0

    for obj in config.get("objectives", []):
        obj_id = str(obj.get("id", "M?"))
        target_weight = normalize_weight(obj["target_weight"], f"{obj_id}.target_weight")
        objective_weight_sum += target_weight
        expected_points = parse_number(obj.get("expected_points", target_weight * 100), f"{obj_id}.expected_points")

        completed = [complete_evidence(e) for e in obj.get("evidence", [])]
        evidence_weight_sum = sum(e["evidence_weight"] for e in completed)
        assigned_sum = sum(e["assigned_points"] for e in completed)
        total_points += assigned_sum

        if not close(evidence_weight_sum, 1.0, tolerance):
            warnings.append(f"{obj_id}: evidence weights sum to {evidence_weight_sum:.6f}, not 1.0")
        if not close(assigned_sum, expected_points, tolerance):
            warnings.append(f"{obj_id}: assigned points sum to {assigned_sum:.6f}, expected {expected_points:.6f}")

        summaries.append(
            {
                "id": obj_id,
                "name": obj.get("name", ""),
                "target_weight": target_weight,
                "expected_points": expected_points,
                "assigned_points": assigned_sum,
                "balanced": close(assigned_sum, expected_points, tolerance),
                "evidence_weight_sum": evidence_weight_sum,
                "evidence": completed,
            }
        )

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
    rows: list[dict[str, str]], summaries: list[dict[str, Any]]
) -> tuple[list[dict[str, Any]], dict[str, Any], list[str]]:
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
            assigned_sum = obj["assigned_points"]
            objective_score = 0.0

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
                key = (obj_id, str(evidence.get("id", evidence.get("label", column))))
                evidence_actuals.setdefault(key, []).append(actual)
                out[f"{obj_id}-{evidence.get('label', column)}实得分"] = round(actual, 6)
                objective_score += actual * evidence["evidence_weight"]

            attainment = objective_score / assigned_sum if assigned_sum else 0.0
            objective_attainments.setdefault(obj_id, []).append(attainment)
            out[f"{obj_id}得分"] = round(objective_score, 6)
            out[f"{obj_id}达成度"] = round(attainment, 6)

        detail_rows.append(out)

    objective_summary: dict[str, Any] = {}
    overall = 0.0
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
        overall += objective_attainment * obj["target_weight"]

    return detail_rows, {"overall_attainment": overall, "objectives": objective_summary}, warnings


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
    parser.add_argument("--tolerance", type=float, default=1e-6)
    args = parser.parse_args()

    config = load_config(args.config)
    summaries, warnings = validate_config(config, args.tolerance)
    args.out_dir.mkdir(parents=True, exist_ok=True)

    output = {
        "course": config.get("course", {}),
        "objectives": summaries,
        "warnings": warnings,
    }

    if args.grades:
        rows = read_grades(args.grades)
        detail_rows, grade_summary, grade_warnings = calculate_grades(rows, summaries)
        warnings.extend(grade_warnings)
        output["grade_summary"] = grade_summary
        output["warnings"] = warnings
        write_csv(args.out_dir / "student_detail.csv", detail_rows)

    with (args.out_dir / "attainment_check.json").open("w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(json.dumps({"warnings": warnings, "output": str(args.out_dir / "attainment_check.json")}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
