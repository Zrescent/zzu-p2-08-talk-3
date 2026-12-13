#!/usr/bin/env python3
"""Build an editable academic talk from a reviewed narrative plan."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import traceback
import zipfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches, Pt

from talk_common import (
    TalkError,
    actual_files,
    base_result,
    load_json,
    resolve_material_path,
    safe_output_path,
    sha256_file,
    utc_now,
    validate_case,
    verify_requirement_sources,
    write_failure_result,
    write_json,
    write_text,
)

DEFAULT_OUTPUT_NAMES = {
    "pptx": "presentation.pptx",
    "pdf": "presentation.pdf",
    "evidence": "evidence.json",
    "speaker_notes": "speaker_notes.md",
    "qa": "qa.md",
    "versions": "versions.json",
    "validation": "validation.json",
    "result": "result.json",
    "preview_dir": "preview",
}
EVIDENCE_TYPES = {"observation", "computation", "literature", "estimate", "hypothesis"}
STRENGTHS = {"direct", "inferred", "contextual"}


def require(condition: bool, message: str) -> None:
    if not condition:
        raise TalkError(message)


def unique_ids(items: list[dict[str, Any]], key: str, label: str) -> set[str]:
    values: set[str] = set()
    for item in items:
        require(isinstance(item, dict), f"{label} entries must be objects")
        value = item.get(key)
        require(isinstance(value, str) and bool(value), f"Missing {label} {key}")
        require(value not in values, f"Duplicate {label} {key}: {value}")
        values.add(value)
    return values


def positive_int(value: Any) -> bool:
    return isinstance(value, int) and not isinstance(value, bool) and value > 0


def validate_and_prepare_plan(
    plan: dict[str, Any], case: dict[str, Any], task_text: str, input_dir: Path, work_dir: Path
) -> dict[str, Any]:
    require(isinstance(plan, dict), "Plan must be a JSON object")
    require(plan.get("plan_version") == "1.0", "Unsupported plan_version")
    require(plan.get("case_id") == case["case_id"], "Plan case_id does not match case.json")
    require(positive_int(plan.get("duration_seconds")), "duration_seconds must be a positive integer")
    require(positive_int(plan.get("slide_count")), "slide_count must be a positive integer")
    require(isinstance(plan.get("title"), str) and plan["title"], "Plan title is required")
    audience = plan.get("audience")
    require(isinstance(audience, dict), "audience must be an object")
    for key in ("id", "description", "knowledge", "objective"):
        require(isinstance(audience.get(key), str) and audience[key], f"audience.{key} is required")
    requirements = verify_requirement_sources(plan, case, task_text, input_dir)

    template_path = resolve_material_path(plan.get("template_path", ""), [input_dir, work_dir])
    require(template_path.suffix.lower() == ".pptx", "A real .pptx template/original is required")
    original_path = template_path
    if plan.get("original_deck_path"):
        original_path = resolve_material_path(plan["original_deck_path"], [input_dir, work_dir])
        require(original_path.suffix.lower() == ".pptx", "original_deck_path must be .pptx")

    sources = plan.get("sources")
    facts = plan.get("facts")
    candidates = plan.get("candidates")
    slides = plan.get("slides")
    qa_items = plan.get("qa")
    require(all(isinstance(value, list) for value in (sources, facts, candidates, slides, qa_items)),
            "sources, facts, candidates, slides and qa must be lists")
    source_ids = unique_ids(sources, "source_id", "source")
    fact_ids = unique_ids(facts, "fact_id", "fact")
    unique_ids(candidates, "candidate_id", "candidate")
    slide_ids = unique_ids(slides, "slide_id", "slide")
    unique_ids(qa_items, "qa_id", "qa")
    require(len(slides) == plan["slide_count"], "Slide count does not match fixed constraint")
    require(len(slides) == len(set(slide_ids)), "Slide IDs are not unique")

    prepared_sources: list[dict[str, Any]] = []
    for source in sources:
        path = resolve_material_path(source.get("path", ""), [input_dir, work_dir])
        digest = sha256_file(path)
        if source.get("sha256"):
            require(source["sha256"] == digest, f"Source hash changed: {source['source_id']}")
        require(isinstance(source.get("kind"), str) and source["kind"], "Source kind is required")
        require(isinstance(source.get("synthetic"), bool), "Source synthetic flag must be boolean")
        record = dict(source)
        record.update({"path": str(path), "sha256": digest, "bytes": path.stat().st_size})
        prepared_sources.append(record)

    fact_map: dict[str, dict[str, Any]] = {}
    for fact in facts:
        require(fact.get("source_id") in source_ids, f"Unknown fact source: {fact.get('source_id')}")
        require(isinstance(fact.get("statement"), str) and fact["statement"], "Fact statement is required")
        require(isinstance(fact.get("locator"), str) and fact["locator"], "Fact locator is required")
        require(fact.get("evidence_type") in EVIDENCE_TYPES, f"Invalid evidence_type for {fact['fact_id']}")
        require(fact.get("strength") in STRENGTHS, f"Invalid evidence strength for {fact['fact_id']}")
        require(isinstance(fact.get("high_risk"), bool), f"high_risk must be boolean for {fact['fact_id']}")
        fact_map[fact["fact_id"]] = fact

    for candidate in candidates:
        require(set(candidate.get("fact_ids", [])).issubset(fact_ids), "Candidate references unknown fact")
        for key in ("necessity", "evidence_strength"):
            value = candidate.get(key)
            require(isinstance(value, int) and not isinstance(value, bool) and 0 <= value <= 3,
                    f"Candidate {candidate['candidate_id']} {key} must be an integer from 0 to 3")
        require(isinstance(candidate.get("time_cost_seconds"), int) and candidate["time_cost_seconds"] >= 0,
                "Candidate time_cost_seconds must be a non-negative integer")
        require(candidate.get("decision") in {"kept", "dropped"}, "Candidate decision must be kept or dropped")
        require(isinstance(candidate.get("reason"), str) and len(candidate["reason"]) >= 8,
                f"Candidate {candidate['candidate_id']} needs a specific decision reason")

    total_seconds = 0
    used_high_risk: set[str] = set()
    for index, slide in enumerate(slides, start=1):
        for key in ("layout", "title", "narrative_role", "core_claim", "speaker_script", "transition"):
            require(isinstance(slide.get(key), str) and slide[key], f"Slide {index} missing {key}")
        require(positive_int(slide.get("seconds")), f"Slide {index} seconds must be positive")
        total_seconds += slide["seconds"]
        require(slide.get("narrative_role") not in {"backup", "appendix", "hidden"},
                "Backup, appendix and hidden slides are not allowed")
        references = slide.get("fact_ids")
        require(isinstance(references, list) and set(references).issubset(fact_ids),
                f"Slide {index} has invalid fact_ids")
        if slide["narrative_role"] not in {"title", "closing"}:
            require(bool(references), f"Evidence-bearing slide {index} needs at least one fact")
        used_high_risk.update(fid for fid in references if fact_map[fid]["high_risk"])
        require(isinstance(slide.get("on_slide"), list), f"Slide {index} on_slide must be a list")
        require(len(slide["on_slide"]) <= 8, f"Slide {index} has too many bullets for review")
        require(all(isinstance(item, str) and item for item in slide["on_slide"]),
                f"Slide {index} bullets must be non-empty strings")
        table = slide.get("table")
        if table is not None:
            columns = table.get("columns")
            rows = table.get("rows")
            require(isinstance(columns, list) and columns and all(isinstance(c, str) and c for c in columns),
                    f"Slide {index} table columns are invalid")
            require(isinstance(rows, list) and rows, f"Slide {index} table rows are invalid")
            require(all(isinstance(row, list) and len(row) == len(columns) for row in rows),
                    f"Slide {index} table row width mismatch")
            require(len(rows) <= 12 and len(columns) <= 8, f"Slide {index} table is too dense")
        if slide.get("image_path"):
            require(isinstance(slide.get("image_locator"), str) and slide["image_locator"],
                    f"Slide {index} image requires image_locator")
            image_path = resolve_material_path(slide["image_path"], [input_dir, work_dir])
            require(image_path.suffix.lower() in {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"},
                    f"Slide {index} image format is unsupported")
            slide["image_path"] = str(image_path)
            require(table is None, f"Slide {index} cannot combine a dense table and image")
    require(total_seconds == plan["duration_seconds"],
            f"Slide seconds sum to {total_seconds}, expected {plan['duration_seconds']}")

    answered_facts: set[str] = set()
    for qa in qa_items:
        require(qa.get("fact_id") in fact_ids, f"QA references unknown fact: {qa.get('fact_id')}")
        answered_facts.add(qa["fact_id"])
        for key in ("question", "answer", "locator", "limitation", "cannot_answer"):
            require(isinstance(qa.get(key), str) and qa[key], f"QA {qa['qa_id']} missing {key}")
    require(used_high_risk.issubset(answered_facts),
            f"High-risk facts lack QA: {sorted(used_high_risk - answered_facts)}")

    names = dict(DEFAULT_OUTPUT_NAMES)
    names.update(plan.get("output_names", {}))
    require(set(names) == set(DEFAULT_OUTPUT_NAMES), "output_names contains unknown keys")
    targets = [value for key, value in names.items() if key != "preview_dir"]
    require(len(targets) == len(set(targets)), "Output filenames must be unique")
    require(names["preview_dir"] not in targets, "preview_dir must not collide with an output file")
    require(names["pptx"].lower().endswith(".pptx"), "PPTX output name must end in .pptx")
    require(names["pdf"].lower().endswith(".pdf"), "PDF output name must end in .pdf")
    require(not names["preview_dir"].endswith(("/", "\\")), "preview_dir must be a directory name")

    return {
        "requirements": requirements,
        "template_path": template_path,
        "original_path": original_path,
        "sources": prepared_sources,
        "fact_map": fact_map,
        "output_names": names,
    }


def all_layouts(prs: Presentation) -> list[Any]:
    return [layout for master in prs.slide_masters for layout in master.slide_layouts]


def select_layout(prs: Presentation, slide_plan: dict[str, Any]) -> Any:
    layouts = all_layouts(prs)
    if "layout_index" in slide_plan:
        index = slide_plan["layout_index"]
        require(isinstance(index, int) and 0 <= index < len(layouts), "layout_index is out of range")
        layout = layouts[index]
        require(layout.name == slide_plan["layout"], "layout_index and layout name disagree")
        return layout
    matches = [layout for layout in layouts if layout.name == slide_plan["layout"]]
    require(bool(matches), f"Template layout not found: {slide_plan['layout']}; available={[x.name for x in layouts]}")
    require(len(matches) == 1, f"Layout name is ambiguous; add layout_index: {slide_plan['layout']}")
    return matches[0]


def original_manifest(prs: Presentation) -> list[dict[str, Any]]:
    records = []
    for index, slide in enumerate(prs.slides, start=1):
        title = slide.shapes.title.text if slide.shapes.title is not None else ""
        records.append({"original_index": index, "slide_id": slide.slide_id,
                        "layout": slide.slide_layout.name, "title": title})
    return records


def clear_slides(prs: Presentation) -> None:
    slide_id_list = prs.slides._sldIdLst
    for slide_id in list(slide_id_list):
        prs.part.drop_rel(slide_id.rId)
        slide_id_list.remove(slide_id)


def title_shape(slide: Any) -> Any:
    if slide.shapes.title is not None:
        return slide.shapes.title
    for shape in slide.placeholders:
        if shape.placeholder_format.type in {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}:
            return shape
    return None


def body_shapes(slide: Any) -> list[Any]:
    allowed = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}
    shapes = [shape for shape in slide.placeholders if shape.placeholder_format.type in allowed]
    return sorted(shapes, key=lambda shape: (shape.top, shape.left))


def set_text_frame(shape: Any, lines: list[str]) -> None:
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    if not lines:
        return
    frame.paragraphs[0].text = lines[0]
    for line in lines[1:]:
        paragraph = frame.add_paragraph()
        paragraph.text = line
        paragraph.level = 0


def fallback_body(slide: Any, prs: Presentation) -> Any:
    return slide.shapes.add_textbox(
        Inches(0.65), Inches(1.35), prs.slide_width - Inches(1.3), prs.slide_height - Inches(2.05)
    )


def remove_shape(shape: Any) -> None:
    element = shape.element
    element.getparent().remove(element)


def add_native_table(slide: Any, table_plan: dict[str, Any], rect: tuple[int, int, int, int]) -> Any:
    left, top, width, height = rect
    rows = table_plan["rows"]
    columns = table_plan["columns"]
    shape = slide.shapes.add_table(len(rows) + 1, len(columns), left, top, width, height)
    table = shape.table
    for column in table.columns:
        column.width = int(width / len(columns))
    values = [columns] + rows
    for row_index, row in enumerate(values):
        for col_index, value in enumerate(row):
            cell = table.cell(row_index, col_index)
            cell.text = str(value)
            cell.text_frame.word_wrap = True
            cell.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    return shape


def add_contained_picture(slide: Any, image_path: str, rect: tuple[int, int, int, int]) -> Any:
    left, top, width, height = rect
    picture = slide.shapes.add_picture(image_path, left, top, width=width)
    if picture.height > height:
        ratio = picture.width / picture.height
        picture.height = height
        picture.width = int(height * ratio)
    picture.left = left + int((width - picture.width) / 2)
    picture.top = top + int((height - picture.height) / 2)
    return picture


def source_footer(fact_map: dict[str, Any], fact_ids: list[str]) -> str:
    locators = []
    for fact_id in fact_ids:
        fact = fact_map[fact_id]
        locators.append(f"{fact['source_id']}｜{fact['locator']}")
    return "来源：" + "；".join(dict.fromkeys(locators))


def build_notes(slide: dict[str, Any], fact_map: dict[str, Any], qa_items: list[dict[str, Any]]) -> str:
    evidence = [
        f"- {fact_id}: {fact_map[fact_id]['statement']}｜{fact_map[fact_id]['source_id']}｜{fact_map[fact_id]['locator']}｜{fact_map[fact_id]['strength']}"
        for fact_id in slide["fact_ids"]
    ] or ["- 本页为标题或收束页，不引入新事实。"]
    related_qa = [qa for qa in qa_items if qa["fact_id"] in slide["fact_ids"]]
    qa_text = []
    for qa in related_qa:
        qa_text.extend([
            f"Q: {qa['question']}", f"A: {qa['answer']}", f"定位: {qa['locator']}",
            f"限制: {qa['limitation']}", f"边界: {qa['cannot_answer']}",
        ])
    return "\n".join([
        f"页ID: {slide['slide_id']}", f"叙事角色: {slide['narrative_role']}",
        f"核心主张: {slide['core_claim']}", f"讲述秒数: {slide['seconds']}",
        "证据:", *evidence, "讲稿:", slide["speaker_script"],
        f"转场: {slide['transition']}", "高风险问答:", *(qa_text or ["- 本页无高风险事实。"]),
    ])


def populate_slide(prs: Presentation, slide: Any, slide_plan: dict[str, Any],
                   fact_map: dict[str, Any], qa_items: list[dict[str, Any]]) -> None:
    title = title_shape(slide)
    require(title is not None, f"Layout {slide.slide_layout.name} has no usable title placeholder")
    title.text = slide_plan["title"]
    title.text_frame.word_wrap = True
    title.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE

    bodies = body_shapes(slide)
    body = bodies[0] if bodies else fallback_body(slide, prs)
    footer_top = prs.slide_height - Inches(0.48)
    left, top, width, height = body.left, body.top, body.width, body.height
    # A placeholder can inherit geometry without its own xfrm. Setting only one
    # dimension then materializes the other inherited dimensions as zero in
    # python-pptx/PowerPoint. Materialize the full rectangle before resizing.
    body.left, body.top, body.width, body.height = left, top, width, height
    if top + height > footer_top:
        body.height = max(Inches(0.5), footer_top - top)
        height = body.height
    lines = slide_plan["on_slide"]
    table_plan = slide_plan.get("table")
    image_path = slide_plan.get("image_path")

    if image_path:
        text_width = int(width * 0.47) if lines else 0
        if lines:
            body.width = text_width
            set_text_frame(body, lines)
        else:
            remove_shape(body)
        image_left = left + int(width * 0.52) if lines else left
        image_width = width - (image_left - left)
        add_contained_picture(slide, image_path, (image_left, top, image_width, height))
    elif table_plan:
        if lines:
            body.height = int(height * 0.32)
            set_text_frame(body, lines)
            table_top = top + int(height * 0.37)
            table_height = height - int(height * 0.37)
        else:
            remove_shape(body)
            table_top, table_height = top, height
        add_native_table(slide, table_plan, (left, table_top, width, table_height))
    else:
        set_text_frame(body, lines)

    footer = source_footer(fact_map, slide_plan["fact_ids"])
    if footer != "来源：":
        box = slide.shapes.add_textbox(Inches(0.5), footer_top, prs.slide_width - Inches(1.0), Inches(0.3))
        box.text_frame.text = footer
        box.text_frame.word_wrap = True
        box.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        for paragraph in box.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(9)

    notes_frame = slide.notes_slide.notes_text_frame
    require(notes_frame is not None, f"Notes master has no body placeholder for {slide_plan['slide_id']}")
    notes_frame.text = build_notes(slide_plan, fact_map, qa_items)


def markdown_notes(plan: dict[str, Any], fact_map: dict[str, Any]) -> str:
    chunks = [
        f"# {plan['title']}：逐页讲稿与证据", "",
        f"- 听众：{plan['audience']['description']}",
        f"- 总时长：{plan['duration_seconds']} 秒",
        f"- 固定页数：{plan['slide_count']} 页", "",
        "## 内容取舍", "",
        "| 候选 | 必要性 | 证据强度 | 时间成本（秒） | 决定 | 理由 |",
        "|---|---:|---:|---:|---|---|",
    ]
    for item in plan["candidates"]:
        chunks.append(f"| {item['candidate_id']} | {item['necessity']} | {item['evidence_strength']} | {item['time_cost_seconds']} | {item['decision']} | {item['reason']} |")
    for index, slide in enumerate(plan["slides"], start=1):
        chunks.extend(["", f"## 第 {index} 页｜{slide['title']}", "",
                       f"- 页 ID：{slide['slide_id']}", f"- 叙事角色：{slide['narrative_role']}",
                       f"- 核心主张：{slide['core_claim']}", f"- 讲述秒数：{slide['seconds']}",
                       f"- 真实版式：{slide['layout']}", "- 证据："])
        if slide["fact_ids"]:
            for fact_id in slide["fact_ids"]:
                fact = fact_map[fact_id]
                chunks.append(f"  - {fact_id}：{fact['statement']}（{fact['source_id']}，{fact['locator']}，{fact['strength']}）")
        else:
            chunks.append("  - 本页不引入新事实。")
        chunks.extend(["", "### 讲稿", "", slide["speaker_script"], "", f"**转场：**{slide['transition']}"])
    return "\n".join(chunks) + "\n"


def markdown_qa(plan: dict[str, Any]) -> str:
    chunks = [f"# {plan['title']}：高风险问答与边界", "",
              "问答不计入演示页数；回答不得超出实际材料。", ""]
    if not plan["qa"]:
        chunks.append("本计划未采用高风险事实，无额外问答项。")
    for qa in plan["qa"]:
        chunks.extend([f"## {qa['qa_id']}｜{qa['fact_id']}", "", f"**问：**{qa['question']}", "",
                       f"**答：**{qa['answer']}", "", f"**定位：**{qa['locator']}", "",
                       f"**限制：**{qa['limitation']}", "", f"**无法回答的边界：**{qa['cannot_answer']}", ""])
    return "\n".join(chunks)


def run_command(command: list[str], timeout: int = 180) -> subprocess.CompletedProcess[str]:
    try:
        completed = subprocess.run(
            command, capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=timeout, check=False
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise TalkError(f"Renderer invocation failed: {exc}", "execution_failed") from exc
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()[-1500:]
        raise TalkError(f"Renderer returned {completed.returncode}: {detail}", "execution_failed")
    return completed


def find_libreoffice() -> str | None:
    executable = shutil.which("soffice") or shutil.which("libreoffice")
    if executable:
        return executable
    for candidate in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(candidate).is_file():
            return candidate
    return None


def render_pdf(pptx_path: Path, pdf_path: Path, work_dir: Path) -> dict[str, Any]:
    render_dir = work_dir / "render"
    render_dir.mkdir(parents=True, exist_ok=True)
    libreoffice = find_libreoffice()
    if libreoffice:
        profile = work_dir / "libreoffice-profile"
        profile.mkdir(parents=True, exist_ok=True)
        run_command([
            libreoffice, "--headless", f"-env:UserInstallation={profile.resolve().as_uri()}",
            "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(render_dir), str(pptx_path),
        ])
        produced = render_dir / f"{pptx_path.stem}.pdf"
        require(produced.is_file(), "LibreOffice did not produce the expected PDF")
        shutil.copy2(produced, pdf_path)
        version = run_command([libreoffice, "--version"], timeout=30).stdout.strip()
        return {"renderer": "LibreOffice Impress", "version": version, "pdf": str(pdf_path)}
    if os.name == "nt":
        shell = shutil.which("powershell") or shutil.which("pwsh")
        script = Path(__file__).resolve().with_name("render_powerpoint.ps1")
        if shell and script.is_file():
            diagnostics = work_dir / "powerpoint-render.json"
            run_command([
                shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
                "-PptxPath", str(pptx_path), "-PdfPath", str(pdf_path),
                "-DiagnosticsPath", str(diagnostics),
            ])
            require(pdf_path.is_file(), "PowerPoint did not produce the expected PDF")
            return json.loads(diagnostics.read_text(encoding="utf-8"))
    raise TalkError("No supported renderer found: install LibreOffice Impress or enable Windows PowerPoint", "partial")


def render_pngs(pdf_path: Path, preview_dir: Path, expected_pages: int) -> list[Path]:
    preview_dir.mkdir(parents=True, exist_ok=True)
    try:
        import pymupdf
    except ImportError:
        pymupdf = None
    if pymupdf is not None:
        document = pymupdf.open(pdf_path)
        require(document.page_count == expected_pages,
                f"PDF has {document.page_count} pages, expected {expected_pages}")
        paths = []
        for index, page in enumerate(document, start=1):
            target = preview_dir / f"slide-{index:02d}.png"
            page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False).save(target)
            paths.append(target)
        document.close()
        return paths
    executable = shutil.which("pdftoppm")
    if not executable:
        raise TalkError("PNG rendering needs PyMuPDF or pdftoppm", "partial")
    prefix = preview_dir / "slide"
    run_command([executable, "-png", "-r", "144", str(pdf_path), str(prefix)])
    generated = sorted(preview_dir.glob("slide-*.png"))
    require(len(generated) == expected_pages, "pdftoppm page count does not match slide count")
    paths = []
    for index, old_path in enumerate(generated, start=1):
        target = preview_dir / f"slide-{index:02d}.png"
        if old_path != target:
            old_path.replace(target)
        paths.append(target)
    return paths


def initial_validation(pptx_path: Path, plan: dict[str, Any]) -> dict[str, Any]:
    with zipfile.ZipFile(pptx_path) as archive:
        require(archive.testzip() is None, "PPTX ZIP package is corrupt")
        names = archive.namelist()
        require(any(name.startswith("ppt/slideMasters/") for name in names), "PPTX has no slide master")
        require(any(name.startswith("ppt/slideLayouts/") for name in names), "PPTX has no slide layouts")
    prs = Presentation(str(pptx_path))
    checks = {
        "slide_count": len(prs.slides) == plan["slide_count"],
        "duration_seconds": sum(slide["seconds"] for slide in plan["slides"]) == plan["duration_seconds"],
        "native_text_on_every_slide": True,
        "notes_on_every_slide": True,
        "layout_inheritance": True,
        "nonzero_text_shape_area": True,
        "out_of_slide_shapes": [],
    }
    slide_records = []
    for index, (slide, slide_plan) in enumerate(zip(prs.slides, plan["slides"]), start=1):
        texts = [shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False) and shape.text]
        checks["native_text_on_every_slide"] &= bool(texts)
        notes = slide.notes_slide.notes_text_frame.text if slide.notes_slide.notes_text_frame else ""
        checks["notes_on_every_slide"] &= slide_plan["speaker_script"] in notes and slide_plan["transition"] in notes
        checks["layout_inheritance"] &= slide.slide_layout.name == slide_plan["layout"]
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text and (shape.width <= 0 or shape.height <= 0):
                checks["nonzero_text_shape_area"] = False
            if shape.left < 0 or shape.top < 0 or shape.left + shape.width > prs.slide_width or shape.top + shape.height > prs.slide_height:
                checks["out_of_slide_shapes"].append({"slide": index, "shape": shape.name})
        slide_records.append({"slide_id": slide_plan["slide_id"], "layout": slide.slide_layout.name,
                              "text_shapes": len(texts), "notes_characters": len(notes)})
    checks["shape_bounds"] = not checks["out_of_slide_shapes"]
    checks["structural_pass"] = all([
        checks["slide_count"], checks["duration_seconds"], checks["native_text_on_every_slide"],
        checks["notes_on_every_slide"], checks["layout_inheritance"], checks["nonzero_text_shape_area"],
        checks["shape_bounds"],
    ])
    require(checks["structural_pass"], f"Initial PPTX validation failed: {checks}")
    return {"checks": checks, "slides": slide_records}


def build(args: argparse.Namespace) -> tuple[dict[str, Any], bool]:
    case = validate_case(load_json(args.case))
    plan = load_json(args.plan)
    if not args.task.is_file():
        raise TalkError(f"Required task.md is missing: {args.task}", "missing_input")
    try:
        task_text = args.task.read_text(encoding="utf-8")
    except UnicodeDecodeError as exc:
        raise TalkError(f"task.md must be UTF-8: {args.task}") from exc
    prepared = validate_and_prepare_plan(plan, case, task_text, args.input_dir, args.work_dir)
    names = prepared["output_names"]
    output_paths = {key: safe_output_path(args.output_dir, value) for key, value in names.items()}
    for key, path in output_paths.items():
        if key != "preview_dir":
            path.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(prepared["template_path"]))
    original_prs = Presentation(str(prepared["original_path"]))
    before = original_manifest(original_prs)
    template_info = {
        "path": str(prepared["template_path"]), "sha256": sha256_file(prepared["template_path"]),
        "original_deck_path": str(prepared["original_path"]),
        "original_deck_sha256": sha256_file(prepared["original_path"]),
        "original_slide_count": len(original_prs.slides), "slide_width": prs.slide_width,
        "slide_height": prs.slide_height, "masters": len(prs.slide_masters),
        "layouts": [layout.name for layout in all_layouts(prs)], "original_slides": before,
    }
    clear_slides(prs)
    for slide_plan in plan["slides"]:
        slide = prs.slides.add_slide(select_layout(prs, slide_plan))
        populate_slide(prs, slide, slide_plan, prepared["fact_map"], plan["qa"])

    version_dir = args.work_dir / "versions"
    version_dir.mkdir(parents=True, exist_ok=True)
    draft_path = version_dir / "presentation-v1.pptx"
    prs.save(draft_path)
    shutil.copy2(draft_path, output_paths["pptx"])
    structure = initial_validation(output_paths["pptx"], plan)
    # Persist a contract-preserving result before potentially slow rendering.
    early_result = base_result(case, "partial")
    early_result["sources"] = prepared["sources"]
    early_result["limitations"] = ["首版PPTX已生成，证据文件与真实渲染仍在处理。"]
    write_json(output_paths["result"], early_result)

    evidence = {
        "case_id": case["case_id"], "title": plan["title"], "audience": plan["audience"],
        "duration_seconds": plan["duration_seconds"], "slide_count": plan["slide_count"],
        "requirement_sources": prepared["requirements"], "sources": prepared["sources"],
        "facts": plan["facts"], "candidates": plan["candidates"],
        "slides": [{key: value for key, value in slide.items() if key not in {"speaker_script", "transition"}}
                   for slide in plan["slides"]],
        "synthetic_material": any(source["synthetic"] for source in prepared["sources"]),
    }
    write_json(output_paths["evidence"], evidence)
    write_text(output_paths["speaker_notes"], markdown_notes(plan, prepared["fact_map"]))
    write_text(output_paths["qa"], markdown_qa(plan))

    render_record: dict[str, Any] | None = None
    preview_paths: list[Path] = []
    render_error: str | None = None
    if output_paths["pdf"].exists():
        output_paths["pdf"].unlink()
    output_paths["preview_dir"].mkdir(parents=True, exist_ok=True)
    for old_preview in output_paths["preview_dir"].glob("slide-*.png"):
        if old_preview.is_symlink():
            raise TalkError(f"Refusing to replace symbolic-link preview: {old_preview}", "execution_failed")
        if old_preview.is_file():
            old_preview.unlink()
    try:
        render_record = render_pdf(output_paths["pptx"], output_paths["pdf"], args.work_dir)
        preview_paths = render_pngs(output_paths["pdf"], output_paths["preview_dir"], plan["slide_count"])
        render_record["pptx_sha256"] = sha256_file(output_paths["pptx"])
        render_record["pdf_sha256"] = sha256_file(output_paths["pdf"])
        render_record["png_sha256"] = {path.name: sha256_file(path) for path in preview_paths}
    except TalkError as exc:
        render_error = str(exc)

    versions = [
        {"version": "source", "path": str(prepared["template_path"]),
         "sha256": template_info["sha256"], "reason": "真实模板/原稿，只读且未修改"},
        {"version": "v1-work", "path": str(draft_path), "sha256": sha256_file(draft_path),
         "reason": "依据固定听众、时长和页数形成的首版"},
        {"version": "v1-delivered", "path": names["pptx"], "sha256": sha256_file(output_paths["pptx"]),
         "reason": "通过结构复核后交付的同一首版；视觉复核另行记录"},
    ]
    version_document = {
        "case_id": case["case_id"], "created_at": utc_now(), "template": template_info,
        "versions": versions, "changes": plan.get("changes", []),
        "unchanged": plan.get("unchanged", []),
        "revision_history": plan.get("revision_history", []),
        "rollback": "输入模板/原稿未被修改；可回退到 source，或使用 work 中的 v1 首版重新生成。",
        "render": render_record,
    }
    write_json(output_paths["versions"], version_document)
    validation = {
        **structure, "render": {"pdf_created": output_paths["pdf"].is_file(),
                                "png_count": len(preview_paths), "renderer": render_record,
                                "error": render_error},
        "visual_review": "pending", "status": "partial",
    }
    write_json(output_paths["validation"], validation)

    result = base_result(case, "partial")
    result.update({
        "sources": prepared["sources"], "limitations": list(plan.get("limitations", [])),
        "uncertainties": ["分配的讲述秒数尚未经过现场试讲测量。"],
        "versions": versions, "changes": plan.get("changes", []),
        "unchanged": plan.get("unchanged", []),
        "human_confirmation": ["逐页打开 PNG 并填写 visual_review.json，再运行 validate_deck.py。",
                               "正式上台前按现场设备、字体与语速试讲。"],
    })
    if render_error:
        result["errors"].append(render_error)
        result["limitations"].append("尚未生成或完整核验真实 PDF/PNG 预览。")
    else:
        result["limitations"].append("逐页视觉复核尚未完成，当前状态不能视为最终通过。")
    result_path = output_paths["result"]
    write_json(result_path, result)
    result["files"] = [item for item in actual_files(args.output_dir)
                       if item["path"] != result_path.relative_to(args.output_dir).as_posix()]
    write_json(result_path, result)
    return result, render_error is None


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--task", type=Path, required=True)
    parser.add_argument("--input-dir", type=Path, required=True)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--work-dir", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    for field in ("case", "task", "input_dir", "plan", "work_dir", "output_dir"):
        setattr(args, field, getattr(args, field).resolve())
    args.output_dir.mkdir(parents=True, exist_ok=True)
    args.work_dir.mkdir(parents=True, exist_ok=True)
    case: dict[str, Any] = {}
    try:
        if args.case.is_file():
            loaded = load_json(args.case)
            if isinstance(loaded, dict):
                case = loaded
        result, rendered = build(args)
        print(json.dumps({"status": result["status"], "rendered": rendered,
                          "output_dir": str(args.output_dir)}, ensure_ascii=False))
        return 0 if rendered else 3
    except TalkError as exc:
        write_failure_result(args.output_dir, case, exc.status, str(exc))
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:  # Keep a contract-preserving failure artifact for unexpected errors.
        trace = traceback.format_exc()
        (args.work_dir / "build-error.log").write_text(trace, encoding="utf-8")
        write_failure_result(args.output_dir, case, "execution_failed", f"{type(exc).__name__}: {exc}")
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
