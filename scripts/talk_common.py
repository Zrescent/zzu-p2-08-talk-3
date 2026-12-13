"""Shared, deterministic helpers for academic-talk Skill scripts."""

from __future__ import annotations

import copy
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


class TalkError(Exception):
    """An input or execution error that can be reported without a traceback."""

    def __init__(self, message: str, status: str = "invalid_input") -> None:
        super().__init__(message)
        self.status = status


def reject_duplicate_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in pairs:
        if key in result:
            raise TalkError(f"JSON contains duplicate key: {key}")
        result[key] = value
    return result


def load_json(path: Path) -> Any:
    try:
        with path.open("r", encoding="utf-8") as handle:
            return json.load(handle, object_pairs_hook=reject_duplicate_keys)
    except FileNotFoundError as exc:
        raise TalkError(f"Required JSON file is missing: {path}", "missing_input") from exc
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        raise TalkError(f"Invalid UTF-8 JSON: {path}: {exc}") from exc


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def get_by_path(data: dict[str, Any], dotted: str) -> Any:
    value: Any = data
    for component in dotted.split("."):
        if not isinstance(value, dict) or component not in value:
            raise TalkError(f"Missing plan field: {dotted}")
        value = value[component]
    return value


def json_pointer(data: Any, pointer: str) -> Any:
    if pointer == "":
        return data
    if not pointer.startswith("/"):
        raise TalkError(f"Invalid JSON Pointer: {pointer}")
    value = data
    for raw_component in pointer[1:].split("/"):
        component = raw_component.replace("~1", "/").replace("~0", "~")
        if isinstance(value, dict):
            if component not in value:
                raise TalkError(f"JSON Pointer does not exist: {pointer}")
            value = value[component]
        elif isinstance(value, list):
            try:
                value = value[int(component)]
            except (ValueError, IndexError) as exc:
                raise TalkError(f"JSON Pointer does not exist: {pointer}") from exc
        else:
            raise TalkError(f"JSON Pointer traverses a scalar: {pointer}")
    return value


def resolve_material_path(raw_path: str, roots: list[Path]) -> Path:
    candidate = Path(raw_path)
    if not candidate.is_absolute():
        candidate = roots[0] / candidate
    if candidate.is_symlink():
        raise TalkError(f"Symbolic-link inputs are not accepted: {candidate}")
    resolved = candidate.resolve()
    for root in roots:
        try:
            resolved.relative_to(root.resolve())
            break
        except ValueError:
            continue
    else:
        raise TalkError(f"Material path is outside authorized input/work roots: {raw_path}")
    if not resolved.is_file():
        raise TalkError(f"Material file is missing: {resolved}", "missing_input")
    if resolved.is_symlink():
        raise TalkError(f"Symbolic-link inputs are not accepted: {resolved}")
    return resolved


def safe_output_path(output_dir: Path, relative: str) -> Path:
    if not relative or Path(relative).is_absolute() or ".." in Path(relative).parts:
        raise TalkError(f"Unsafe output path: {relative}")
    target = (output_dir / relative).resolve()
    try:
        target.relative_to(output_dir.resolve())
    except ValueError as exc:
        raise TalkError(f"Output path escapes output directory: {relative}") from exc
    return target


def actual_files(output_dir: Path) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for path in sorted(output_dir.rglob("*")):
        if path.is_symlink():
            raise TalkError(f"Symbolic-link output is not accepted: {path}", "execution_failed")
        if path.is_file():
            records.append(
                {
                    "path": path.relative_to(output_dir).as_posix(),
                    "bytes": path.stat().st_size,
                    "sha256": sha256_file(path),
                }
            )
    return records


def base_result(case: dict[str, Any], status: str) -> dict[str, Any]:
    return {
        "case_id": case.get("case_id"),
        "output_contract": copy.deepcopy(case.get("output_contract")),
        "status": status,
        "files": [],
        "sources": [],
        "limitations": [],
        "uncertainties": [],
        "versions": [],
        "changes": [],
        "unchanged": [],
        "human_confirmation": [],
        "errors": [],
    }


def write_failure_result(
    output_dir: Path,
    case: dict[str, Any],
    status: str,
    message: str,
) -> Path:
    result = base_result(case, status)
    result["errors"].append(message)
    result["human_confirmation"].append("解决所列输入或执行错误后重新运行。")
    result_path = output_dir / "result.json"
    write_json(result_path, result)
    result["files"] = [item for item in actual_files(output_dir) if item["path"] != "result.json"]
    write_json(result_path, result)
    return result_path


def validate_case(case: Any) -> dict[str, Any]:
    if not isinstance(case, dict):
        raise TalkError("case.json must contain a JSON object")
    if not case.get("case_id"):
        raise TalkError("case.json is missing non-empty case_id")
    if "output_contract" not in case:
        raise TalkError("case.json is missing output_contract; it must be preserved verbatim")
    return case


def verify_requirement_sources(
    plan: dict[str, Any], case: dict[str, Any], task_text: str, input_dir: Path
) -> list[dict[str, Any]]:
    entries = plan.get("requirement_sources")
    if not isinstance(entries, list):
        raise TalkError("requirement_sources must be a list")
    required_fields = {"duration_seconds", "slide_count", "audience.description"}
    seen: set[str] = set()
    verified: list[dict[str, Any]] = []
    for entry in entries:
        if not isinstance(entry, dict):
            raise TalkError("Each requirement source must be an object")
        field = entry.get("field")
        if field not in required_fields:
            raise TalkError(f"Unsupported or duplicate requirement field: {field}")
        if field in seen:
            raise TalkError(f"Duplicate requirement source for {field}")
        seen.add(field)
        expected = get_by_path(plan, field)
        record = dict(entry)
        if "json_pointer" in entry:
            source_file = entry.get("source_file")
            source_path = resolve_material_path(source_file, [input_dir])
            source_data = case if source_path.name == "case.json" else load_json(source_path)
            observed = json_pointer(source_data, entry["json_pointer"])
            transform = entry.get("transform", "none")
            if transform == "minutes_to_seconds":
                transformed = observed * 60
            elif transform == "string":
                transformed = str(observed)
            elif transform == "none":
                transformed = observed
            else:
                raise TalkError(f"Unsupported requirement transform: {transform}")
            if transformed != expected:
                raise TalkError(
                    f"Requirement mismatch for {field}: source={transformed!r}, plan={expected!r}"
                )
            record["observed"] = observed
            record["transformed"] = transformed
        elif "quote" in entry:
            source_file = entry.get("source_file")
            source_path = resolve_material_path(source_file, [input_dir])
            source_text = task_text if source_path.name == "task.md" else source_path.read_text(encoding="utf-8")
            if not entry["quote"] or entry["quote"] not in source_text:
                raise TalkError(f"Requirement quote for {field} was not found in {source_file}")
            record["quote_verified"] = True
        else:
            raise TalkError(f"Requirement source for {field} needs json_pointer or quote")
        verified.append(record)
    missing = required_fields - seen
    if missing:
        raise TalkError(f"Missing requirement sources: {sorted(missing)}")
    return verified
