#!/usr/bin/env python3
"""Verify audience-driven emphasis changes without shared-fact drift."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

from talk_common import TalkError, load_json, utc_now, write_json

FACT_FIELDS = ("statement", "source_id", "locator", "evidence_type", "strength", "high_risk",
               "value", "unit", "qualifier")


def index(items: list[dict[str, Any]], key: str) -> dict[str, dict[str, Any]]:
    return {item[key]: item for item in items}


def compare(baseline: dict[str, Any], variant: dict[str, Any]) -> dict[str, Any]:
    errors: list[str] = []
    if baseline.get("case_id") != variant.get("case_id"):
        errors.append("Plans do not belong to the same case_id")
    if baseline.get("audience", {}).get("id") == variant.get("audience", {}).get("id"):
        errors.append("Audience IDs are identical; no audience variant was provided")
    base_facts = index(baseline.get("facts", []), "fact_id")
    variant_facts = index(variant.get("facts", []), "fact_id")
    shared = sorted(set(base_facts) & set(variant_facts))
    if not shared:
        errors.append("Plans have no shared fact_id; factual invariance cannot be tested")
    fact_differences = []
    for fact_id in shared:
        for field in FACT_FIELDS:
            if base_facts[fact_id].get(field) != variant_facts[fact_id].get(field):
                fact_differences.append({"fact_id": fact_id, "field": field,
                                         "baseline": base_facts[fact_id].get(field),
                                         "variant": variant_facts[fact_id].get(field)})
    if fact_differences:
        errors.append("Shared facts changed in meaning, evidence, numeric value, unit or qualification")

    base_sources = index(baseline.get("sources", []), "source_id")
    variant_sources = index(variant.get("sources", []), "source_id")
    required_sources = {base_facts[fact_id]["source_id"] for fact_id in shared}
    source_differences = []
    for source_id in sorted(required_sources):
        if source_id not in variant_sources:
            source_differences.append({"source_id": source_id, "error": "missing in variant"})
            continue
        for field in ("path", "sha256"):
            if base_sources.get(source_id, {}).get(field) != variant_sources[source_id].get(field):
                source_differences.append({"source_id": source_id, "field": field,
                                           "baseline": base_sources.get(source_id, {}).get(field),
                                           "variant": variant_sources[source_id].get(field)})
    if source_differences:
        errors.append("Shared facts no longer use the same material or source hash")

    def signatures(plan: dict[str, Any]) -> dict[str, Any]:
        slides = plan.get("slides", [])
        fact_seconds: dict[str, int] = {}
        for slide in slides:
            for fact_id in slide.get("fact_ids", []):
                fact_seconds[fact_id] = fact_seconds.get(fact_id, 0) + slide.get("seconds", 0)
        return {
            "slide_order": [slide.get("slide_id") for slide in slides],
            "fact_order": [slide.get("fact_ids", []) for slide in slides],
            "roles": [slide.get("narrative_role") for slide in slides],
            "timing": [slide.get("seconds") for slide in slides],
            "fact_seconds": fact_seconds,
            "candidate_decisions": {item["candidate_id"]: item.get("decision")
                                    for item in plan.get("candidates", [])},
        }

    base_sig = signatures(baseline)
    variant_sig = signatures(variant)
    changed_axes = [axis for axis in base_sig if base_sig[axis] != variant_sig[axis]]
    substantive_axes = [axis for axis in changed_axes if axis != "slide_order"]
    if not substantive_axes:
        errors.append("No substantive emphasis change: renamed slide IDs alone do not alter narrative, facts or timing")
    report = {
        "case_id": baseline.get("case_id"), "compared_at": utc_now(),
        "status": "pass" if not errors else "fail",
        "baseline_audience": baseline.get("audience"), "variant_audience": variant.get("audience"),
        "shared_fact_count": len(shared), "shared_facts_unchanged": not fact_differences,
        "fact_differences": fact_differences, "source_differences": source_differences,
        "changed_axes": changed_axes, "substantive_emphasis_changed": bool(substantive_axes),
        "baseline_signature": base_sig, "variant_signature": variant_sig,
        "errors": errors,
        "interpretation": "该比较只验证计划层的事实一致性与叙事重点变化，不构成演示质量评分或实际听众效果增益。",
    }
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--baseline", type=Path, required=True)
    parser.add_argument("--variant", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        report = compare(load_json(args.baseline), load_json(args.variant))
        write_json(args.output, report)
        print(f"status={report['status']}; shared_facts={report['shared_fact_count']}; changed_axes={report['changed_axes']}")
        return 0 if report["status"] == "pass" else 2
    except (TalkError, KeyError, TypeError) as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
