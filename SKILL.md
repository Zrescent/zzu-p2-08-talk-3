---
name: academic-talk-content-organizer
description: 面向有固定报告目标、听众、时长和页数的学术汇报，依据真实论文、图表、原稿及模板组织叙事，生成原生可编辑 PPTX、逐页证据和演讲备注、真实 PDF/PNG 预览、问答边界与版本记录；也用于改编已有学术演示或比较同一材料面向不同听众的重点变化。普通论文写作、无演示交付的文献综述、单纯科研绘图或不需证据定位的一般幻灯片美化不触发。
---

# 学术汇报内容组织

## 目标与硬约束

从报告目标、听众知识、固定时长和固定页数反推叙事。每页只承担一个主要叙事功能，核心主张必须能追溯到实际材料。问答放入备注或独立问答文件，不得用备份页、附录页或隐藏页突破页数。不得补造事实、引文、数据、视觉检查、渲染结果或对照增益。

交付必须包含原生可编辑 PPTX、逐页证据与完整讲稿备注、真实 PDF 和逐页 PNG 预览、内容取舍理由、高风险问答、版本记录、校验结果及 `result.json`。PPTX 不能把整页渲染成图片；正文、标题和表格应保持原生可编辑，源图仅作为独立图片对象插入。

## 1. 发现输入并建立检查表

1. 从本 Skill 所在目录解析脚本与参考文件，不依赖当前工作目录。默认读取 `/input/case.json`、`/input/task.md` 和 `/input` 下实际材料；如宿主提供其他明确路径，使用宿主路径。查看 `environment/resources.yaml` 和实际可用工具。
2. 在 `/app/work` 处理，在 `/app/output` 交付。逐项记录 `case_id`、原始 `output_contract` 全字段、报告目标、听众及先验知识、时长、页数、模板、原稿、编辑范围、禁止改动项和指定文件名。数值或文本约束须记录 JSON Pointer 或 `task.md` 原文片段。
3. 只使用实际存在的论文、附件、数据和演示文件。列出文件路径、SHA-256、类型和可用定位方式。PDF 优先读取已有解析文本；无解析文本时提取原 PDF，保留页码。编辑或适配时必须读取原稿，不用内置空白演示冒充真实模板。
4. 缺少必要约束、真实模板、材料或权限时，尽早写 `result.json`，区分 `missing_input`、`invalid_input`、`execution_failed` 与 `partial`，明确缺口，返回非零状态。不得用猜测值继续生成“完整”作品。

## 2. 建立事实与证据登记表

在 `/app/work/deck_plan.json` 中建立稳定的 `fact_id`、`source_id`、`slide_id` 和候选内容 ID。每个事实记录原文含义、来源文件、页/图/表/数据行列等定位、证据类型和强度；推论、估计与假设必须显式标注。记录来源散列，文件变化后停止并重新判读。

高风险事实包括核心结论、数值比较、因果或外推主张、易受质疑的方法选择，以及材料内部冲突。每个被采用的高风险事实都必须有：可预期提问、可定位回答、适用限制和无法回答的边界。材料不支持的问题写明“现有材料无法回答”，不得即兴补造。

## 3. 反推叙事并取舍

1. 写明听众已经知道什么、需要作出什么判断或采取什么行动，以及报告后应记住的结论。
2. 对候选内容记录必要性、证据强度、讲述时间成本、保留/删除决定和具体理由。优先保留支撑报告目标且证据直接的内容；背景只补足理解缺口；重复、弱相关或定位不清的内容删除。时间成本不是省略关键限制的理由。
3. 先分配叙事角色，再分配页数和秒数。常见角色包括建立问题、给出主张、解释方法、展示证据、界定限制和收束结论；按材料选用，不机械套模板。逐页填写核心主张、事实 ID、源页或图表、讲述秒数、完整讲稿和到下一页的转场。
4. 页数必须精确等于约束，逐页秒数之和必须精确等于总时长。讲稿长度只作节奏提示，最终仍需人工试讲。不得增加隐藏备份页。
5. 按 `references/plan-schema.md` 完成计划，并保存所有取舍记录。最小字段和路径规则以该参考为准。

## 4. 生成可编辑演示

最小调用：

```bash
python /skills/weekly-skill/scripts/build_deck.py \
  --case /input/case.json \
  --task /input/task.md \
  --input-dir /input \
  --plan /app/work/deck_plan.json \
  --work-dir /app/work \
  --output-dir /app/output
```

脚本从计划指定的真实 `.pptx` 原稿/模板开始，保留母版、版式、主题和页面尺寸，按指定版式新增页面并填写标题、正文或原生表格，写入讲稿和证据备注。它同时生成首版、证据文件、问答、版本记录及初版 `result.json`，随后仅尝试通过宿主已有的 LibreOffice Impress（`soffice` 或 `libreoffice`）导出真实 PDF，再由 PDF 生成逐页 PNG。正式包不调用 PowerShell、Windows PowerPoint COM 或包外渲染脚本；缺少 LibreOffice 时保留 PPTX、证据文件和 `partial` 结果。

不得把来源未核验的脚本复制到材料目录或执行。不要调用 PPTAgent 的动态代码执行器。字体、溢出和母版继承不能仅凭文件存在判定通过。

## 5. 渲染复核与完成交付

逐页打开实际 PNG，核对裁切、重叠、字号、图表文字、颜色、字体替换和页面继承；对照 PPTX 与 PDF 页数。把每页真实检查结果写入 `/app/work/visual_review.json`，格式见 `references/plan-schema.md`。发现问题的，修改计划或生成逻辑后重建并重新检查，不能直接宣称通过。

复核并完成状态更新：

```bash
python /skills/weekly-skill/scripts/validate_deck.py \
  --case /input/case.json \
  --plan /app/work/deck_plan.json \
  --output-dir /app/output \
  --visual-review /app/work/visual_review.json
```

只有结构校验、页数/时长、备注、证据、真实预览和逐页视觉复核均通过，状态才为 `complete`。缺渲染器、无法视觉检查或仍有排版问题时保持 `partial`，在局限和人工确认事项中写明，不以静态检查代替真实效果。

## 6. 同一材料的听众对照

需要验证受众适配时，为另一听众生成独立计划，保持共享 `fact_id` 的事实陈述、数值、单位和来源定位不变，只调整优先级、解释深度、页序、讲稿和时间分配，然后运行：

```bash
python /skills/weekly-skill/scripts/compare_plans.py \
  --baseline /app/work/deck_plan.json \
  --variant /app/work/deck_plan_variant.json \
  --output /app/output/audience_comparison.json
```

比较必须同时证明“重点发生变化”和“共享事实未漂移”。若仅措辞变化而重点、时间或页序完全不变，不视为完成听众适配；若同一事实的数值、单位、证据定位或限定条件改变，则校验失败。

## 7. 结果与版本

`result.json` 必须原样保留 `case_id` 和 `output_contract`，并记录状态、实际文件、来源定位、限制、不确定性、版本、修改和人工确认事项。文件清单由实际产物计算，不列不存在的文件。版本记录至少包含真实模板/原稿散列、工作首版、交付版散列、变更理由、未改内容和回退方法。

渲染成功时，预期正常输出包括 `presentation.pptx`、`presentation.pdf`、`preview/slide-*.png`、`evidence.json`、`speaker_notes.md`、`qa.md`、`versions.json`、`validation.json` 和 `result.json`；缺少 LibreOffice 时只列实际生成的 PPTX、证据与状态文件，并保持 `partial`。契约指定其他合法文件名时，以契约及计划为准。
