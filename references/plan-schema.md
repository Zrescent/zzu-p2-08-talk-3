# deck_plan.json 与 visual_review.json 约定

## 1. 叙事计划

计划是代理判读真实材料后的工作文件，不是预制答案。所有路径须在输入材料目录或工作目录内。示例字段如下，值仅为结构说明。

```json
{
  "plan_version": "1.0",
  "case_id": "case-001",
  "title": "报告标题",
  "language": "zh-CN",
  "audience": {
    "id": "methods-reviewers",
    "description": "熟悉研究领域但不了解本研究方法的评审",
    "knowledge": "已知领域背景，需要解释识别假设",
    "objective": "判断证据是否支持核心结论"
  },
  "duration_seconds": 300,
  "slide_count": 5,
  "template_path": "/input/template.pptx",
  "original_deck_path": "/input/original.pptx",
  "requirement_sources": [
    {
      "field": "duration_seconds",
      "source_file": "case.json",
      "json_pointer": "/duration_minutes",
      "transform": "minutes_to_seconds"
    },
    {
      "field": "slide_count",
      "source_file": "case.json",
      "json_pointer": "/slide_count",
      "transform": "none"
    },
    {
      "field": "audience.description",
      "source_file": "task.md",
      "quote": "面向熟悉领域但不了解本研究方法的评审"
    }
  ],
  "sources": [
    {
      "source_id": "SRC-PAPER",
      "path": "/input/paper.pdf",
      "sha256": "可选；填写后必须与文件一致",
      "kind": "paper",
      "synthetic": false
    }
  ],
  "facts": [
    {
      "fact_id": "F01",
      "statement": "在材料界定的对象与条件下成立的完整主张",
      "source_id": "SRC-PAPER",
      "locator": "PDF 第4页，图2a",
      "evidence_type": "observation",
      "strength": "direct",
      "high_risk": true,
      "value": null,
      "unit": null,
      "qualifier": "仅适用于原文实验条件"
    }
  ],
  "candidates": [
    {
      "candidate_id": "C01",
      "fact_ids": ["F01"],
      "necessity": 3,
      "evidence_strength": 3,
      "time_cost_seconds": 60,
      "decision": "kept",
      "reason": "直接支撑听众需要判断的核心结论"
    },
    {
      "candidate_id": "C02",
      "fact_ids": [],
      "necessity": 1,
      "evidence_strength": 2,
      "time_cost_seconds": 30,
      "decision": "dropped",
      "reason": "听众已具备该背景，且不能支撑本报告核心判断"
    }
  ],
  "slides": [
    {
      "slide_id": "S01",
      "layout": "Title Slide",
      "title": "结论式标题",
      "narrative_role": "establish_problem",
      "core_claim": "本页希望听众接受的一项主张",
      "fact_ids": ["F01"],
      "seconds": 60,
      "on_slide": ["不超过五项的屏幕要点"],
      "table": null,
      "speaker_script": "可直接讲述的完整讲稿。",
      "transition": "下一页需要解释的具体问题。"
    }
  ],
  "qa": [
    {
      "qa_id": "Q01",
      "fact_id": "F01",
      "question": "该结论能否外推到另一条件？",
      "answer": "依据原文定位给出回答，保留适用范围。",
      "locator": "PDF 第4页图2a及第6页限制段",
      "limitation": "原文未检验另一条件。",
      "cannot_answer": "现有材料无法回答另一条件下的效应方向与幅度。"
    }
  ],
  "limitations": ["材料未覆盖的边界"],
  "changes": ["相对原稿删除重复背景，合并两项证据"],
  "unchanged": ["模板母版、主题与页面尺寸"],
  "revision_history": [
    {"version": "v1", "reason": "依据固定听众和五页约束形成首版"}
  ],
  "output_names": {
    "pptx": "presentation.pptx",
    "pdf": "presentation.pdf",
    "evidence": "evidence.json",
    "speaker_notes": "speaker_notes.md",
    "qa": "qa.md",
    "versions": "versions.json",
    "validation": "validation.json",
    "result": "result.json",
    "preview_dir": "preview"
  }
}
```

### 字段规则

- `duration_seconds`、`slide_count` 为正整数；秒数之和与页数必须精确匹配。`slide_id`、`fact_id`、`source_id`、`candidate_id`、`qa_id` 各自唯一。
- `requirement_sources` 至少覆盖总时长、页数和听众。JSON Pointer 用于核验 `case.json` 中的原始值；`transform` 仅允许 `none`、`minutes_to_seconds`、`string`。`quote` 用于核验 `task.md` 中确实存在对应原文。
- `evidence_type` 为 `observation`、`computation`、`literature`、`estimate`、`hypothesis` 之一；`strength` 为 `direct`、`inferred`、`contextual`。直接事实与作者推论不得混写。
- 事实的 `locator` 必须能定位到 PDF 页、原稿页、图/表或数据行列。`value` 与 `unit` 在无数值时填 `null`，不得补造。`high_risk` 事实一旦用于页面，必须至少有一个完整问答项。
- `layout` 必须是真实模板中的版式名称。标题页/结束页可以没有事实；承担证据或论证功能的页面必须关联至少一个事实。
- `on_slide` 与 `table` 可二选一或组合，但不得堆叠过多内容。表格为 `{"columns": [...], "rows": [[...]]}`，生成原生 PPTX 表格。图片不在基础脚本中自动生成；确需源图时，由代理从真实材料提取到工作目录并在该页 `image_path`、`image_locator` 中记录，脚本将其作为独立图片对象插入。
- 每页可设 `image_path`，并同时提供非空 `image_locator`。图片不得替代整页文本。没有实际源图时省略该字段，不使用占位图。
- `necessity`、`evidence_strength` 取 0–3 的整数；`time_cost_seconds` 为非负整数；`decision` 只能是 `kept` 或 `dropped`，每个候选都必须有具体理由。删除记录是必要交付，不得只保留下来的大纲。
- `output_names` 只能是当前输出目录下的相对路径，不能包含 `..`、绝对路径、符号链接或重复目标。`pptx`/`pdf` 扩展名必须匹配。
- 不允许 `backup`、`appendix`、隐藏页等绕过页数的字段；问答只写备注和问答文件。

## 2. 视觉复核

代理必须实际打开构建脚本生成的每张 PNG，再写 `/app/work/visual_review.json`：

```json
{
  "reviewer": "实际执行视觉复核的代理或人员",
  "slides": [
    {
      "slide_id": "S01",
      "png": "preview/slide-01.png",
      "png_sha256": "当前PNG文件的SHA-256",
      "no_overflow": true,
      "no_unintended_overlap": true,
      "legible": true,
      "fonts_checked": true,
      "layout_checked": true,
      "notes": "核对了标题换行、表格边界、来源脚注和母版元素"
    }
  ],
  "overall_notes": "PPTX与PDF页数一致，逐页预览已打开检查"
}
```

`png_sha256` 必须对应当前交付 PNG，防止拿旧图通过新版本。五项检查均须为 `true`，且 `notes` 写明实际检查对象。缺页、旧散列、失败项或空泛记录均不能将状态更新为 `complete`。视觉文件只记录真实观察，不由构建脚本自动伪造。

## 3. 状态

- `complete`：原生文件、证据、备注、真实预览、结构和逐页视觉复核全部通过。
- `partial`：已生成部分可用成果，但缺渲染、视觉复核或仍有明确排版问题。
- `missing_input`：必要模板、材料或约束缺失。
- `invalid_input`：计划、引用、约束或输出契约不合法。
- `execution_failed`：依赖或渲染器执行失败，或文件损坏。

所有状态均保留可读取的 `case_id` 与原始 `output_contract`，记录实际文件、局限、修改及下一步人工事项。
