# 整课规划与语义输入协议（`actions.json`）

AI 只输出闭集语义动作 `actions.json`；切页、同板叠加、母版路由与连续性锁由 `lesson_compiler.py` 与 `render_lesson.py` 自动完成，禁止手写底层坐标或字号。**严禁杜撰逐字稿未提供的任何教学内容**（包括释义、提问、观点卡 `theme_tag`、花字、板书、表格、总结 `takeaway` 与口播 `notes`）。规则阈值单一真源见 [policy.json](../policy/policy.json)。

## 一、完整 `actions.json` 模板

顶层字段：`level`（`L1`/`L2`/`L3`）、`title`（**不加书名号**）、可选 `author`（如 `"东晋·陶渊明"`）、`book_citation`（首次全文页右下**书名出处**，取自逐字稿，如 `"——选自《陶渊明集》"`、`"——选自《樊川文集》"`）、`lesson_citation`（语段研读绿框右下**篇名出处**，必须写本课篇名 `"——选自《篇名》"`，默认由 `title` 自动生成且自动剥离 `（上）/（下）` 后缀，**严禁错填为书名，建议省略**）、`third_section_title`、可选 `style_preset`（`lyric_airy` / `prose_balanced` 默认 / `long_compact`）、可选 `pedagogy_plan`。

```json
{
  "level": "L2",
  "title": "五柳先生传",
  "author": "东晋·陶渊明",
  "book_citation": "——选自《陶渊明集》",
  "lesson_citation": "——选自《五柳先生传》",
  "third_section_title": "人物品读",
  "style_preset": "prose_balanced",
  "actions": [
    {
      "id": "cover",
      "type": "opening",
      "notes": "（逐字稿开场白原话）"
    },
    {
      "id": "fulltext",
      "type": "fulltext",
      "title": "五柳先生传",
      "text": "完整古文正文（多段时用 paragraphs 数组）",
      "steps": [
        {"notes": "今天我们读《五柳先生传》，"},
        {"title_note": "陶渊明给自己写的小传。", "notes": "这是晋代文学家陶渊明给自己写的小传。"}
      ]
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
      "nodes": ["好读书", "性嗜酒", "爱写文章"],
      "intro_note": "文中作者表明自己的三大志趣，",
      "node_highlights": {
        "好读书": "好读书，不求甚解；每有会意，便欣然忘食。",
        "性嗜酒": "性嗜酒，家贫不能常得。",
        "爱写文章": "常著文章自娱，颇示己志。"
      },
      "node_colors": {"好读书": "blue", "性嗜酒": "blue", "爱写文章": "blue"},
      "node_notes": {"好读书": "一是读书，", "性嗜酒": "二是饮酒，", "爱写文章": "三是写文章，"}
    },
    {
      "id": "q1",
      "type": "prompt",
      "section": "古文通读",
      "question": "读完这篇自传，你觉得陶渊明是个什么样的人呢？",
      "notes": "同学们可以思考一个问题，读完这篇自传，你觉得陶渊明是个什么样的人呢？"
    },
    {
      "id": "sec-study",
      "type": "section",
      "title": "语段研读",
      "notes": "接下来我们一起逐句阅读，一边学字词，一边寻找答案。"
    },
    {
      "id": "p1-open",
      "type": "narration",
      "section": "语段研读",
      "text": "先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。闲静少言，不慕荣利。",
      "notes": "开头，作者先交代了“五柳先生”号的由来。"
    },
    {
      "id": "p1-words",
      "type": "study",
      "section": "语段研读",
      "text": "先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。",
      "board_capacity": 3,
      "steps": [
        {
          "highlight": "先生不知何许人也，",
          "red": ["何许人"],
          "definitions": [{"word": "何许人", "meaning": "哪里人。"}],
          "notes": "「何许人」是哪里人的意思；"
        },
        {
          "highlight": "亦不详其姓字。",
          "red": ["详"],
          "definitions": [{"word": "详", "meaning": "清楚知道。"}],
          "notes": "「详」是清楚知道。"
        }
      ]
    },
    {
      "id": "p1-trans",
      "type": "narration",
      "section": "语段研读",
      "text": "先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。闲静少言，不慕荣利。",
      "steps": [
        {"highlight": "先生不知何许人也，亦不详其姓字。", "notes": "先生不知道是什么地方的人，也不清楚他的姓和表字；"},
        {"highlight": "宅边有五柳树，因以为号焉。", "notes": "住宅旁边有五棵柳树，于是就把五柳当作号。"}
      ]
    },
    {
      "id": "sec-app",
      "type": "section",
      "title": "人物品读",
      "notes": "文段读完了，现在进入人物品读环节。"
    },
    {
      "id": "app-p1",
      "type": "appreciation",
      "section": "人物品读",
      "text": "完整古文正文（与 fulltext 相同时自动复用无框卷轴并锁死篇名/作者/出处）",
      "steps": [
        {"theme_tag": {"text": "淡泊名利", "style": "point_tag"}, "notes": "一、淡泊名利。"},
        {
          "theme_tag": {"text": "淡泊名利", "style": "point_tag"},
          "marks": [{"text": "先生不知何许人也，亦不详其姓字。", "color": "blue"}],
          "red": ["不知何许人也"],
          "notes": "文中说“不知何许人也”，透露出不慕荣利的高洁。"
        }
      ]
    },
    {
      "id": "app-close",
      "type": "board",
      "section": "人物品读",
      "show_lesson_title": true,
      "steps": [
        {
          "board": {"kind": "character", "name": "五柳先生", "slots": ["淡泊名利", "安贫乐道", "热爱阅读", "爱好饮酒"], "visible_count": 1},
          "notes": "综上所述，五柳先生淡泊名利、"
        },
        {
          "board": {"kind": "character", "name": "五柳先生", "slots": ["淡泊名利", "安贫乐道", "热爱阅读", "爱好饮酒"], "visible_count": 4, "footer": "修养与生活态度统一"},
          "notes": "安贫乐道、热爱阅读、爱好饮酒，体现了修养与生活态度的统一。"
        }
      ]
    },
    {
      "id": "sec-sum",
      "type": "section",
      "title": "总结与收获",
      "notes": "先来总结这节课的内容。"
    },
    {
      "id": "sum-1",
      "type": "summary",
      "section": "总结与收获",
      "knowledge": ["何许人：哪里人。", "详：清楚知道。"],
      "takeaway": "五柳先生的人物形象：淡泊名利、安贫乐道。",
      "notes": "（逐字稿总结与结课原话）"
    }
  ]
}
```

## 二、动作类型与核心字段速查

- **支持动作类型**：`opening`、`fulltext`、`reading_chain`、`reading`、`section`、`study`、`narration`、`prompt`、`appreciation`、`board`、`table`、`emphasis`、`summary`。
- **`reading`（通读）**：同一屏严禁重复传 `paragraphs`/`text`（省略时直接克隆 `fulltext` 实现 0 跳行）；仅 L3 >300 字分页或 `……` 节录时传 `paragraphs` + `page_key`。L3 通读短概览用 `focus` 划 **3–5 个大块（每大块 1 页）**；**若通读口播较长（多句译讲/超过 ~90 字），停用 `focus` 静态虚线框，改用 `highlight`/`marks` 逐句高亮刷条，同段落的黄色 3D `label` 保持不变**。严禁把同一画面拆成多页只换备注，严禁逐句跳 10+ 虚线框，严禁无 `label` 裸框，`reading_intro: true` 只能放在首张 `reading` 页、严禁放末尾。
- **`study` / `narration`（研读）**：
  - 严禁合并两处独立 `【出示「……」】`。120–200 字长段放 `narration`（`study_wide`），进 `study`（`study_split`）须用 `……` 节选 1–2 句至 ≤90 字（理想 40–75，硬上限 100）。
  - `study` 优先用 `steps`（每步 1 条 `definitions`），推荐 `board_capacity: 3`（长释义或带 `category` 胶囊满 3 条自动翻板并重置左 `red`，硬上限 5）。`reset_board: true` 可手动提前翻板。
  - `definitions` 推荐对象：`{"word": "辇（niǎn）", "meaning": "乘辇车。", "category": "词类活用"}`。`category` 枚举：`古今异义`、`通假字`、`词类活用`、`使动用法`、`意动用法`、`一字多义`。
  - `red` / `marks` / `highlight` 在原文有重字时必带 1-based `occurrence`（如 `{"text": "之", "occurrence": 2}`），跨句支持 `{"start": "...", "end": "...", "start_occ": 1}`。
- **`prompt`（提问）**：纯单卡提问页；`prompt_kind` 可选 `"think"`（默认，浅绿撕纸想一想板）、`"reading_task"`（读一读）、`"bar"`（单行提问横条）；可选 `prompt_title`、`question`。**严禁传 `answer`（门禁直接拦截）**。
- **`appreciation`（品读）**：默认 `color: "blue"`；支持 `accumulate_marks: true`（同 `theme_tag` 跨步保留刷条，切换 `theme_tag` 自动清空，单步可用 `reset_marks`/`clear_marks`）。`theme_tag` 传字符串或 `style: "point_tag"`/`"item36"` 渲染为素材库第 5 页 `id=10` 原生白底蓝框太阳点题板（`item36`，也可选第 9 页原生层级胶囊 `l1_orange_outline`/`l1_blue_outline` 等）。**严禁红字压绿刷条**；单页刷色 ≤3 色、覆盖 ≥85% 须原稿精确 `【高亮「完整原句」】`。全文 >120 字时禁挂底部板书，改切独立 `board`/`table`。
- **`board` 与 `table`**：
  - `board.kind: "character"`：`name`、`slots`、`visible_count`、`rows_layout`、`group_boxes`、`footer`；
  - `board.kind: "badges"`：无底框大圆徽章，`slots`、`visible_count`、`title`、`footer`；
  - `board.kind: "numbered_list"`：双层灰蓝虚线卡 + 珊瑚红圆点，`slots`（支持 `{"title": "盯得住。", "text": "“尔先学不瞬”"}` 或字符串）、`visible_count`、`title`、`footer`；
  - 其余可选：`pin_moral`、`blue_dashed`、`moral`、`allusion`、`idiom`、`focus_note`。`show_lesson_title: true` 可保留顶部篇名与作者。
  - `table`：`headers`、`rows`、`highlight_row` / `highlight_rows`（1-based 数据行）、`highlight_col`（1-based 列号或数组）；支持 `steps` 逐行渐进。
- **`summary`**：`knowledge` 必须 100% 回收 `study_split` 实讲词头（默认硬门禁，特殊情况才传 `allow_partial_summary: true`）；支持可选 `columns`（1–3）与 `divider_x`。

## 三、标准 CLI 与 `layout_overrides.json`

```powershell
# 1. 编译与门禁
python scripts/lesson_compiler.py "逐字稿.md" "actions.json" --plan "render_plan.json" --trace "state_trace.json"
python scripts/harness_gate.py "render_plan.json" --transcript "逐字稿.md" --recording "录音稿.md"

# 2. 样页体检（5–7 张代表页 + *-metrics.json + 拼图）
python scripts/render_lesson.py "render_plan.json" "sample.pptx" --sample-pages --style-preset prose_balanced --review-sheet "sample-review.jpg"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "sample.pptx" "sample_png"

# 3. 整课渲染（可选加 --layout-overrides）与导出 PNG
python scripts/render_lesson.py "render_plan.json" "成品.pptx" --transcript "逐字稿.md" --recording "录音稿.md" --style-preset prose_balanced --layout-overrides "layout_overrides.json"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "成品.pptx" "slides_png"
```

可选 `layout_overrides.json` 白名单（同版式族全局生效，所有字段可省）：

```json
{
  "global": { "brush_height_ratio": 1.25 },
  "fulltext": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0, "body_width_delta": 0 },
  "study_split": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0, "cite_bottom_pad": 34 },
  "study_wide": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0, "cite_bottom_pad": 34 },
  "appreciation": { "font_size_delta": 0, "line_spacing_delta": 0.0, "body_y_offset": 0, "cite_bottom_pad": 34 },
  "summary": { "font_size_delta": 0, "line_spacing_delta": 0.0 }
}
```
