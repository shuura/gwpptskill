# 整课规划与语义输入协议

## 一、完整 `actions.json` 可直接复制模板

AI 仅输出闭集语义动作 `actions.json`（不得手写字号、坐标、行距、对齐或原生形状参数）；切页、状态机与母版路由由 `lesson_compiler.py` 确定性生成。

顶层字段：`level`（`L1`/`L2`/`L3`）、`title`（**不加书名号**）、可选 `author`（如 `"唐·刘禹锡"`）、`book_citation`（首次全文页右下出处，如 `"——选自民国时期的小学国文课本"`）、`lesson_citation`（语段研读绿框右下出处，默认 `"——选自《篇名》"`）、`third_section_title`（第三环节标题，取自逐字稿）。

```json
{
  "level": "L1",
  "title": "篇名（不加书名号）",
  "author": "",
  "book_citation": "——选自《书名》",
  "lesson_citation": "——选自《篇名》",
  "third_section_title": "特点品读",
  "actions": [
    {
      "id": "cover",
      "type": "opening",
      "notes": "（逐字稿开场白原话）"
    },
    {
      "id": "fulltext",
      "type": "fulltext",
      "title": "篇名（不加书名号）",
      "text": "完整古文正文（多段时用 paragraphs 数组代替 text）",
      "notes": "（逐字稿全文引入原话）"
    },
    {
      "id": "sec-read",
      "type": "section",
      "title": "古文通读",
      "notes": "（逐字稿通读环节过渡原话）"
    },
    {
      "id": "read-chain",
      "type": "reading_chain",
      "nodes": ["花色", "茎叶形态", "水下藕"],
      "intro_note": "这则短文仅用三十余字，",
      "node_highlights": {
        "花色": "池中种荷，夏日开花，或红或白。",
        "茎叶形态": "荷梗直立。荷叶形圆。",
        "水下藕": "茎横泥中，其名曰藕。藕有节，中有孔，断之有丝。"
      },
      "node_notes": {
        "花色": "就写出了荷花的花色、",
        "茎叶形态": "茎叶形态",
        "水下藕": "以及水下藕的特征，"
      },
      "outro_note": "以极其简练的文字勾勒出荷花的完整形象。"
    },
    {
      "id": "q1",
      "type": "prompt",
      "section": "古文通读",
      "question": "（逐字稿思考题原话）",
      "notes": "（本页口播原话）"
    },
    {
      "id": "sec-study",
      "type": "section",
      "title": "语段研读",
      "notes": "（逐字稿研读过渡原话）"
    },
    {
      "id": "p1-open",
      "type": "narration",
      "section": "语段研读",
      "text": "第一语段原文（宽板亮底、串讲、翻译或无词义板时使用）",
      "highlight": "需要高亮的分句（可选，单页不可达到全文 85%）",
      "notes": "（本页口播原话）"
    },
    {
      "id": "p1-word1",
      "type": "study",
      "section": "语段研读",
      "text": "第一语段原文",
      "highlight": "正在讲的分句",
      "red": [{"text": "或", "occurrence": 1}, {"text": "或", "occurrence": 2}],
      "red_refs": ["或"],
      "definitions": [
        {"id": "或", "word": "或", "meaning": "有的", "pinyin": ""}
      ],
      "notes": "（本页讲词原话；同一语段已讲字保留在 red，不同分句词义在 definitions 中逐词替换，同分句词义可叠加）"
    },
    {
      "id": "p1-word2",
      "type": "study",
      "section": "语段研读",
      "text": "第一语段原文",
      "highlight": "下一分句",
      "red": [{"text": "或", "occurrence": 1}, {"text": "或", "occurrence": 2}, "梗"],
      "red_refs": ["梗"],
      "definitions": [
        {"id": "梗", "word": "梗", "meaning": "叶柄", "pinyin": "gěng"}
      ],
      "notes": "（本页讲词原话；仅【词义板】清单内的词头可入右栏，未入清单的口头解释走 narration + red）"
    },
    {
      "id": "p2-idiom",
      "type": "narration",
      "section": "语段研读",
      "text": "第二语段原文",
      "highlight": "对应原句",
      "focus_note": "藕断丝连",
      "notes": "（本页口播原话；原稿明确高亮课外成语/短语时可用 focus_note 或 emphasis）"
    },
    {
      "id": "sec-app",
      "type": "section",
      "title": "特点品读",
      "notes": "（逐字稿第三环节过渡原话）"
    },
    {
      "id": "app-ev1",
      "type": "appreciation",
      "section": "特点品读",
      "text": "完整古文正文（与 fulltext 相同且未设 require_green_frame 时自动复用干净无框卷轴）",
      "marks": ["或红或白"],
      "notes": "（本页找证据口播原话）"
    },
    {
      "id": "app-close",
      "type": "appreciation",
      "section": "特点品读",
      "text": "完整古文正文",
      "focus_note": "花红白 · 梗直 · 叶圆 · 有节 · 有孔 · 有丝",
      "notes": "（收束板页原文保持干净、不加 marks，单行底板自动水平居中）"
    },
    {
      "id": "sec-sum",
      "type": "section",
      "title": "总结与收获",
      "notes": "（逐字稿总结过渡原话）"
    },
    {
      "id": "sum-1",
      "type": "summary",
      "section": "总结与收获",
      "knowledge": [
        "或：有的。",
        "梗(gěng)：叶柄。"
      ],
      "takeaway": "（取自逐字稿总结原话的一句话收获）",
      "notes": "（逐字稿总结与结课原话）"
    }
  ]
}
```

## 二、动作字段速查与硬规则

- **支持动作类型**：`opening`、`fulltext`、`reading_chain`、`reading`、`section`、`study`、`narration`、`prompt`、`appreciation`、`board`、`emphasis`、`summary`。
- **`reading_chain` 切分规则**：
  - 节点列表取自 `nodes`（省略时解析原稿 `【清板书：A→B→C】`），为每个节点生成 1 张 `reading` 页（`label` 为节点名，`focus` 为 `node_highlights[node]`）。
  - `intro_note`（可选）先生成 1 张无刷条、无标红、无花字的干净引出页；`outro_note`（可选）在末尾生成 1 张干净收束页。
  - `node_notes` 必填，必须将**总述口播原话按讲到哪一部分逐段切分**，严禁把整段口播全堆在 `intro_note` 而把古文原句机械回填进 `node_notes`。
- **高亮与词义板门禁**：
  - 除 `cover`、`section` 外，每张内容页必须有非空 `notes`（逐字取自录音稿/逐字稿）。
  - `reading`、`appreciation`、`study_wide` 单页刷条覆盖原文 ≥85% 时，仅原稿明确给出对应全句 `【高亮「完整原句」】` 才放行。
  - 原稿给出 `【词义板：...】` 时，只有清单内词头可进入 `study.definitions`；稿中仅口头解释但未入词义板的字词用 `narration` + `red` + `highlight`。同一语段不同原文分句的词义在 `definitions` 中逐词替换，同分句词义可叠加。
  - 带底部板书（`focus_note` / `board`）的 `appreciation` 收束页原文保持干净（不加 `marks`，除非原稿明确标注对应高亮句）。

## 三、标准命令（含样页微调）

```powershell
# 1. 编译 actions.json -> render_plan.json + state_trace.json
python scripts/lesson_compiler.py "逐字稿.md" "actions.json" --plan "render_plan.json" --trace "state_trace.json"

# 2. 渲染前门禁（有录音稿务必加 --recording）
python scripts/harness_gate.py "render_plan.json" --transcript "逐字稿.md" --recording "录音稿.md"

# 3a.（推荐）先渲染 4-6 张代表版式样页并导图，看一眼视觉呼吸感
python scripts/render_lesson.py "render_plan.json" "sample.pptx" --sample-pages
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "sample.pptx" "sample_png"

# 3b. 若需微调留白/字号/衬条高度，写 layout_overrides.json（同版式族生效，不改文字和切页），再渲染整课
python scripts/render_lesson.py "render_plan.json" "成品.pptx" --transcript "逐字稿.md" --recording "录音稿.md" --layout-overrides "layout_overrides.json"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "成品.pptx" "slides_png"
```

可选 `layout_overrides.json` 白名单结构（全部字段均可省略，仅按视觉需要写需微调的版式族）：

```json
{
  "global": { "brush_height_ratio": 0.95 },
  "study_split": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0, "cite_bottom_pad": 34 },
  "study_wide": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0, "cite_bottom_pad": 34 },
  "appreciation": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0, "cite_bottom_pad": 34 },
  "fulltext": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0 }
}
```

> 注意：`render_powerpoint.ps1` 接收**位置参数** `"<pptx路径>" "<输出目录>"`（不是 `-PptxPath`）；仅交付逐页 PNG，默认不生成 PDF。
> 具体切页与状态生命周期以 `../policy/policy.json` 及 [切页与状态切换原则](切页与状态切换原则.md) 为准。
