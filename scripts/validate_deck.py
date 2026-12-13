#!/usr/bin/env python3
"""Reopen and validate delivered talk artifacts; finalize only after real visual review."""

from __future__ import annotations

import argparse
import struct
import sys
import zipfile
from pathlib import Path
from typing import Any

import pymupdf
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from talk_common import (
    TalkError,
    actual_files,
    load_json,
    safe_output_path,
    sha256_file,
    utc_now,
    validate_case,
    write_json,
)

DEFAULT_NAMES = {
    "pptx": "presentation.pptx", "pdf": "presentation.pdf", "evidence": "evidence.json",
    "speaker_notes": "speaker_notes.md", "qa": "qa.md", "versions": "versions.json",
    "validation": "validation.json", "result": "result.json", "preview_dir": "preview",
}


def png_dimensions(path: Path) -> tuple[int, int]:
    with path.open("rb") as handle:
        header = handle.read(24)
    if len(header) != 24 or header[:8] != b"\x89PNG\r\n\x1a\n" or header[12:16] != b"IHDR":
        raise TalkError(f"Not a valid PNG preview: {path}", "execution_failed")
    return struct.unpack(">II", header[16:24])


def validate_visual_review(review: Any, plan: dict[str, Any], output_dir: Path,
                           preview_dir: Path) -> tuple[list[str], list[dict[str, Any]]]:
    errors: list[str] = []
    observations: list[dict[str, Any]] = []
    if not isinstance(review, dict) or not isinstance(review.get("slides"), list):
        return ["visual_review.json must contain a slides list"], observations
    if not review.get("reviewer"):
        errors.append("Visual review lacks reviewer identity")
    expected = {slide["slide_id"]: index for index, slide in enumerate(plan["slides"], start=1)}
    seen: set[str] = set()
    required_flags = ("no_overflow", "no_unintended_overlap", "legible", "fonts_checked", "layout_checked")
    for item in review["slides"]:
        slide_id = item.get("slide_id")
        if slide_id not in expected:
            errors.append(f"Visual review references unknown slide: {slide_id}")
            continue
        if slide_id in seen:
            errors.append(f"Duplicate visual review for {slide_id}")
            continue
        seen.add(slide_id)
        index = expected[slide_id]
        expected_png = preview_dir / f"slide-{index:02d}.png"
        expected_relative = expected_png.relative_to(output_dir).as_posix()
        if item.get("png") != expected_relative:
            errors.append(f"Visual review PNG path mismatch for {slide_id}")
        if not expected_png.is_file():
            errors.append(f"Visual review PNG is missing for {slide_id}")
            continue
        actual_hash = sha256_file(expected_png)
        if item.get("png_sha256") != actual_hash:
            errors.append(f"Visual review PNG hash is stale for {slide_id}")
        for flag in required_flags:
            if item.get(flag) is not True:
                errors.append(f"Visual review {slide_id} did not pass {flag}")
        if not isinstance(item.get("notes"), str) or len(item["notes"].strip()) < 8:
            errors.append(f"Visual review {slide_id} lacks specific inspection notes")
        observations.append({"slide_id": slide_id, "png": expected_relative, "png_sha256": actual_hash,
                             **{flag: item.get(flag) for flag in required_flags}, "notes": item.get("notes")})
    missing = set(expected) - seen
    if missing:
        errors.append(f"Visual review is missing slides: {sorted(missing)}")
    return errors, observations


def validate(output_dir: Path, case: dict[str, Any], plan: dict[str, Any], review: Any) -> dict[str, Any]:
    names = dict(DEFAULT_NAMES)
    names.update(plan.get("output_names", {}))
    paths = {key: safe_output_path(output_dir, value) for key, value in names.items()}
    errors: list[str] = []
    checks: dict[str, Any] = {}
    for key in ("pptx", "pdf", "evidence", "speaker_notes", "qa", "versions"):
        checks[f"{key}_exists"] = paths[key].is_file()
        if not checks[f"{key}_exists"]:
            errors.append(f"Required artifact is missing: {names[key]}")

    slide_records: list[dict[str, Any]] = []
    if paths["pptx"].is_file():
        try:
            with zipfile.ZipFile(paths["pptx"]) as archive:
                checks["pptx_zip_valid"] = archive.testzip() is None
                package_names = archive.namelist()
                checks["masters_preserved"] = any(x.startswith("ppt/slideMasters/") for x in package_names)
                checks["layouts_preserved"] = any(x.startswith("ppt/slideLayouts/") for x in package_names)
                checks["no_macros"] = not any(x.lower().endswith("vbaproject.bin") for x in package_names)
            prs = Presentation(str(paths["pptx"]))
            checks["slide_count"] = len(prs.slides) == plan["slide_count"]
            checks["duration_seconds"] = sum(x["seconds"] for x in plan["slides"]) == plan["duration_seconds"]
            checks["native_text"] = True
            checks["notes_match"] = True
            checks["layout_match"] = True
            checks["native_tables"] = True
            checks["nonzero_text_shape_area"] = True
            checks["shape_bounds"] = True
            checks["no_flattened_page_risk"] = True
            for index, (slide, slide_plan) in enumerate(zip(prs.slides, plan["slides"]), start=1):
                texts = [shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False) and shape.text]
                checks["native_text"] &= bool(texts)
                notes_frame = slide.notes_slide.notes_text_frame
                notes = notes_frame.text if notes_frame else ""
                checks["notes_match"] &= slide_plan["speaker_script"] in notes and slide_plan["transition"] in notes
                checks["layout_match"] &= slide.slide_layout.name == slide_plan["layout"]
                if slide_plan.get("table"):
                    checks["native_tables"] &= any(getattr(shape, "has_table", False) for shape in slide.shapes)
                for shape in slide.shapes:
                    if getattr(shape, "has_text_frame", False) and shape.text and (shape.width <= 0 or shape.height <= 0):
                        checks["nonzero_text_shape_area"] = False
                    if shape.left < 0 or shape.top < 0 or shape.left + shape.width > prs.slide_width or shape.top + shape.height > prs.slide_height:
                        checks["shape_bounds"] = False
                    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                        coverage = (shape.width * shape.height) / (prs.slide_width * prs.slide_height)
                        if coverage > 0.9:
                            checks["no_flattened_page_risk"] = False
                slide_records.append({"slide_id": slide_plan["slide_id"], "layout": slide.slide_layout.name,
                                      "text_shapes": len(texts), "notes_characters": len(notes)})
        except Exception as exc:
            errors.append(f"PPTX reopen failed: {type(exc).__name__}: {exc}")
    for key in ("pptx_zip_valid", "masters_preserved", "layouts_preserved", "no_macros", "slide_count",
                "duration_seconds", "native_text", "notes_match", "layout_match", "native_tables",
                "nonzero_text_shape_area", "shape_bounds", "no_flattened_page_risk"):
        if key in checks and checks[key] is not True:
            errors.append(f"PPTX check failed: {key}")

    preview_records = []
    if paths["pdf"].is_file():
        try:
            document = pymupdf.open(paths["pdf"])
            checks["pdf_page_count"] = document.page_count == plan["slide_count"]
            if not checks["pdf_page_count"]:
                errors.append(f"PDF page count is {document.page_count}, expected {plan['slide_count']}")
            document.close()
        except Exception as exc:
            errors.append(f"PDF reopen failed: {type(exc).__name__}: {exc}")
            checks["pdf_page_count"] = False
    for index, slide in enumerate(plan["slides"], start=1):
        png = paths["preview_dir"] / f"slide-{index:02d}.png"
        if not png.is_file():
            errors.append(f"PNG preview missing for {slide['slide_id']}")
            continue
        try:
            width, height = png_dimensions(png)
            if width < 400 or height < 225:
                errors.append(f"PNG resolution too low for {slide['slide_id']}: {width}x{height}")
            preview_records.append({"slide_id": slide["slide_id"], "path": png.relative_to(output_dir).as_posix(),
                                    "width": width, "height": height, "sha256": sha256_file(png)})
        except TalkError as exc:
            errors.append(str(exc))
    checks["png_count"] = len(preview_records) == plan["slide_count"]

    if paths["evidence"].is_file():
        evidence = load_json(paths["evidence"])
        checks["evidence_facts_match"] = evidence.get("facts") == plan["facts"]
        checks["evidence_candidates_match"] = evidence.get("candidates") == plan["candidates"]
        if not checks["evidence_facts_match"] or not checks["evidence_candidates_match"]:
            errors.append("Evidence registry does not match the reviewed plan")
    if paths["speaker_notes"].is_file():
        notes_text = paths["speaker_notes"].read_text(encoding="utf-8")
        checks["external_notes_match"] = all(slide["speaker_script"] in notes_text and slide["transition"] in notes_text
                                             for slide in plan["slides"])
        if not checks["external_notes_match"]:
            errors.append("External speaker notes do not match the plan")
    if paths["qa"].is_file():
        qa_text = paths["qa"].read_text(encoding="utf-8")
        checks["qa_boundaries_present"] = all(qa["cannot_answer"] in qa_text for qa in plan["qa"])
        if not checks["qa_boundaries_present"]:
            errors.append("QA file lacks one or more cannot-answer boundaries")
    if paths["versions"].is_file():
        version_document = load_json(paths["versions"])
        render = version_document.get("render") or {}
        expected_png_hashes = {path.name: sha256_file(path) for path in paths["preview_dir"].glob("slide-*.png")}
        checks["render_provenance"] = bool(render) and all([
            render.get("pptx_sha256") == sha256_file(paths["pptx"]) if paths["pptx"].is_file() else False,
            render.get("pdf_sha256") == sha256_file(paths["pdf"]) if paths["pdf"].is_file() else False,
            render.get("png_sha256") == expected_png_hashes,
            len(expected_png_hashes) == plan["slide_count"],
        ])
        if not checks["render_provenance"]:
            errors.append("PPTX→PDF→PNG provenance hashes do not match the current build")

    visual_errors, observations = validate_visual_review(review, plan, output_dir, paths["preview_dir"])
    errors.extend(visual_errors)
    checks["visual_review_pass"] = not visual_errors
    status = "complete" if not errors else "partial"
    return {
        "case_id": case["case_id"], "validated_at": utc_now(), "status": status,
        "checks": checks, "errors": errors, "slides": slide_records, "previews": preview_records,
        "visual_review": {"reviewer": review.get("reviewer") if isinstance(review, dict) else None,
                          "overall_notes": review.get("overall_notes") if isinstance(review, dict) else None,
                          "slides": observations},
        "_paths": paths,
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--visual-review", type=Path, required=True)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    for field in ("case", "plan", "output_dir", "visual_review"):
        setattr(args, field, getattr(args, field).resolve())
    case: dict[str, Any] = {}
    try:
        case = validate_case(load_json(args.case))
        plan = load_json(args.plan)
        review = load_json(args.visual_review)
        report = validate(args.output_dir, case, plan, review)
        paths = report.pop("_paths")
        result_path = paths["result"]
        result = load_json(result_path) if result_path.is_file() else {}
        result["case_id"] = case["case_id"]
        result["output_contract"] = case["output_contract"]
        result["status"] = report["status"]
        result["errors"] = report["errors"]
        result["visual_review"] = report["visual_review"]
        if report["status"] == "complete":
            result["limitations"] = [x for x in result.get("limitations", [])
                                     if not x.startswith("逐页视觉复核尚未完成") and "尚未生成或完整核验真实" not in x]
            result["human_confirmation"] = [x for x in result.get("human_confirmation", [])
                                            if not x.startswith("逐页打开 PNG") and not x.startswith("修复 validation.json")]
            if "正式上台前按现场设备、字体与语速试讲。" not in result["human_confirmation"]:
                result["human_confirmation"].append("正式上台前按现场设备、字体与语速试讲。")
        else:
            result["human_confirmation"] = list(dict.fromkeys(result.get("human_confirmation", []) +
                                                               ["修复 validation.json 所列问题后重新复核。"]))
        write_json(paths["validation"], report)
        write_json(result_path, result)
        result["files"] = [item for item in actual_files(args.output_dir)
                           if item["path"] != result_path.relative_to(args.output_dir).as_posix()]
        write_json(result_path, result)
        print(f"status={report['status']}; errors={len(report['errors'])}")
        return 0 if report["status"] == "complete" else 3
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
