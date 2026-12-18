---
name: classical-ppt-simple
description: 按带画面标记逐字稿与轻量语义动作编译小古文课件计划，执行确定性切页、状态机、母版路由及门禁。
---

# classical-ppt-simple

脚本负责切页、页面状态机、选版、绘制和门禁；AI 只输出闭集语义动作 `actions.json`，不直接编写版式参数或累计页面状态。唯一机器规则见 `policy/policy.json`，执行规则见 `references/切页与状态切换原则.md`。

## 快速命令

```powershell
python scripts/lesson_compiler.py "逐字稿.md" "actions.json" --plan "render_plan.json" --trace "state_trace.json"
python scripts/harness_gate.py "render_plan.json" --transcript "逐字稿.md" --recording "录音稿.md"
python scripts/render_lesson.py "render_plan.json" "sample.pptx" --sample-pages
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "sample.pptx" "sample_png"
python scripts/render_lesson.py "render_plan.json" "成品.pptx" --transcript "逐字稿.md" --recording "录音稿.md"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "成品.pptx" "slides_png"
```

先读 `references/lesson-plan-schema.md`（内含完整可复制 `actions.json` 模板与字段速查）和 `references/现行制作规范.md`。渲染整课前建议用 `--sample-pages` 先出 4–6 张代表版式样页看实图；如需微调字号、行距、留白或衬条高度，写一份轻量 `layout_overrides.json` 传给 `--layout-overrides`（同版式族全局生效，不改动文字与切页）。`render_powerpoint.ps1` 使用位置参数 `"成品.pptx" "slides_png"`，默认仅输出逐页 PNG，不生成 PDF。

有录音稿时，门禁参数统一使用 `--recording "录音稿.md"`；逐字稿使用 `--transcript "逐字稿.md"`。`reading_chain` 的 `node_notes` 必须将总述口播按节点切分（不得全堆在 `intro_note` 里而把古文原句填进 `node_notes`）；可选 `intro_note`/`outro_note` 单独生成无刷条、无标红、无花字的干净起止页。除封面和环节过渡页外，内容页备注必填。`reading`、`appreciation`、`study_wide` 单页高亮覆盖达到 85% 时，必须有原稿精确匹配的 `【高亮「完整原句」】`。全文品读默认使用干净的无框全文卷轴。原稿提供 `【词义板：...】` 时，研读词头须在清单中，且不同原文分句的词义逐词替换。

按环节需要再查 `references/rules/`。`render_plan.json` 兼容 `render_lesson.py` 的旧整课计划结构；`state_trace.json` 逐页记录动作、词条、标红、规则和母版来源。

环境依赖与后台自动更新说明见 [安装与依赖.md](安装与依赖.md)。
