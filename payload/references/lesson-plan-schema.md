# 整课规划与语义输入协议

## 一、完整 `actions.json` 可直接复制模板

AI 仅输出闭集语义动作 `actions.json`（不得手写底层字号、坐标或粘贴截图刷条）；切页、同板叠加状态机与母版路由由 `lesson_compiler.py` 确定性生成。

顶层字段：`level`（`L1`/`L2`/`L3`）、`title`（**不加书名号**）、可选 `author`（如 `"东晋·陶渊明"`）、`book_citation`（首次全文页右下出处，如 `"——选自《五柳先生传》"`）、`lesson_citation`（语段研读绿框右下出处，默认 `"——选自《篇名》"`）、`third_section_title`（第三环节标题，取自逐字稿）、可选 `style_preset`（体裁排版起点：`lyric_airy` 短篇韵文小品 / `prose_balanced` 中篇传记记叙，默认 / `long_compact` 长篇史传）、可选 `pedagogy_plan`（动笔前教学逻辑预规划对象，透传至 `render_plan.json`）。

```json
{
  "level": "L2",
  "title": "五柳先生传",
  "author": "东晋·陶渊明",
  "book_citation": "——选自《五柳先生传》",
  "lesson_citation": "——选自《五柳先生传》",
  "third_section_title": "人物品读",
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
      "text": "完整古文正文（多段时用 paragraphs 数组代替 text）",
      "steps": [
        {
          "notes": "今天我们读《五柳先生传》，"
        },
        {
          "title_note": "陶渊明给自己写的小传。",
          "notes": "这是东晋的文学家陶渊明给自己写的小传。"
        }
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
      "node_colors": {
        "好读书": "blue",
        "性嗜酒": "blue",
        "爱写文章": "blue"
      },
      "node_notes": {
        "好读书": "一是读书，",
        "性嗜酒": "二是饮酒，",
        "爱写文章": "三是写文章，"
      }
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
      "text": "先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。闲静少言，不慕荣利。",
      "board_capacity": 4,
      "steps": [
        {
          "highlight": "先生不知何许人也，",
          "red": ["何许人"],
          "definitions": [{"word": "何许人", "meaning": "哪里人。"}],
          "notes": "「何许人」是何处人或哪里人的意思；"
        },
        {
          "highlight": "亦不详其姓字。",
          "red": ["详"],
          "definitions": [{"word": "详", "meaning": "清楚知道。"}],
          "notes": "「详」是清楚知道。"
        },
        {
          "highlight": "因以为号焉。",
          "red": ["因"],
          "definitions": [{"word": "因", "meaning": "于是。"}],
          "notes": "「因」是于是，"
        },
        {
          "highlight": "因以为号焉。",
          "red": ["以为"],
          "definitions": [{"word": "以为", "meaning": "把……当作。"}],
          "notes": "「以为」是把……当作。"
        }
      ]
    },
    {
      "id": "p1-trans",
      "type": "narration",
      "section": "语段研读",
      "text": "先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。闲静少言，不慕荣利。",
      "steps": [
        {
          "highlight": "先生不知何许人也，亦不详其姓字。",
          "notes": "这几句的意思是，先生不知道是什么地方的人，也不清楚他的姓和表字；"
        },
        {
          "highlight": "宅边有五柳树，因以为号焉。",
          "notes": "住宅旁边有五棵柳树，于是就把五柳当作号。"
        },
        {
          "highlight": "闲静少言，不慕荣利。",
          "notes": "最后这两句是全篇的总纲：「闲静少言，不慕荣利」"
        },
        {
          "highlight": "闲静少言，不慕荣利。",
          "focus_note": "超脱世俗、不慕名利的隐士形象。",
          "notes": "直接塑造了陶渊明超脱世俗、不慕名利的隐士形象。"
        }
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
      "text": "完整古文正文（与 fulltext 相同时自动复用无框卷轴，并固定保留篇名、作者与出处）",
      "steps": [
        {
          "theme_tag": {"text": "淡泊名利，安贫乐道", "style": "l2_blue"},
          "notes": "一、淡泊名利，安贫乐道"
        },
        {
          "theme_tag": {"text": "淡泊名利，安贫乐道", "style": "l2_blue"},
          "marks": [{"text": "先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。", "color": "blue"}],
          "notes": "文中提到「先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。」"
        },
        {
          "theme_tag": {"text": "淡泊名利，安贫乐道", "style": "l2_blue"},
          "marks": [{"text": "先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。", "color": "blue"}],
          "red": ["不知何许人也，亦不详其姓字"],
          "notes": "这种不明确身世和姓名的做法，本身就透露出一种超脱世俗、不慕荣利的高洁品质。"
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
          "board": {
            "kind": "character",
            "name": "五柳先生",
            "slots": ["淡泊名利", "安贫乐道", "简朴率真", "不拘小节", "热爱阅读", "爱好饮酒"],
            "rows_layout": [4, 2],
            "visible_count": 1
          },
          "notes": "综上所述，《五柳先生传》中的五柳先生是一个淡泊名利"
        },
        {
          "board": {
            "kind": "character",
            "name": "五柳先生",
            "slots": ["淡泊名利", "安贫乐道", "简朴率真", "不拘小节", "热爱阅读", "爱好饮酒"],
            "rows_layout": [4, 2],
            "visible_count": 2
          },
          "notes": "安贫乐道"
        },
        {
          "board": {
            "kind": "character",
            "name": "五柳先生",
            "slots": ["淡泊名利", "安贫乐道", "简朴率真", "不拘小节", "热爱阅读", "爱好饮酒"],
            "rows_layout": [4, 2],
            "visible_count": 6,
            "group_boxes": [{"row": 1, "color": "orange"}, {"row": 2, "color": "green"}],
            "footer": "个人修养和生活态度统一"
          },
          "notes": "不仅体现了个人修养和生活态度的高度统一，"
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
      "knowledge": [
        "何许人：哪里人。",
        "详：清楚知道。",
        "因：于是。",
        "以为：把……当作。"
      ],
      "takeaway": "五柳先生的人物形象：淡泊名利、安贫乐道、热爱阅读、爱好饮酒、简朴率真、不拘小节。",
      "notes": "（逐字稿总结与结课原话）"
    }
  ]
}
```

## 二、动作字段速查与硬规则

- **支持动作类型**：`opening`、`fulltext`、`reading_chain`、`reading`、`section`、`study`、`narration`、`prompt`、`appreciation`、`board`、`table`、`emphasis`、`summary`。
- **细粒度视频分镜切页（51 份定稿基准：单页均值 ~22 字、中位数 ~18 字、约 40% 微切页 ≤15 字）**：
  - 在 `fulltext`、`reading`、`narration`、`study`、`appreciation`、`board`、`table` 中优先使用 `"steps": [...]` 拆细画面节奏。
  - **讲词严格一词一页**：`study` 的每个 `step` 只传入本页新讲的 **1 条** `definitions`（及对应 `red`），编译器默认在同板内自动向下叠加词义与左栏红字，并在达到 `board_capacity`（默认 5 条，可按语段设为 4 或 5，或某步设 `"reset_board": true`）时自动翻板清空重置。
  - **宽板串讲按分句拆页**：`narration` 翻译长段时按分号 `；`、句号 `。` 拆成多步移动刷条；“引述总纲/照应原句”与“评价形象/作用”拆成两步。
  - **第三环节按口播视线落点切留**：不预设固定三拍，按口播是否转移视线落点决定切页：① 抛分点/设问未指具体原句时留白挂 `theme_tag` 或切 `prompt`（无铺垫直接跳过）；② 指文中依据时刷亮原句，点第二处呼应或对比原句时切页追刷/换色；③ 顺承分析时，抠已刷句内具体词眼才切页 `red` 标红（或分步落刷），回扣前文追刷总纲句或挂短签，普通整体短评（连同上句 30～50 字）直接保留同页，严禁把普通解释口播塞进 `blue_dashed` 长句框；④ 归纳收束时按结构自主选 `character` 胶囊、`table` 对照表或 `moral`/`allusion` 道理卡（只要内容源于本课原稿口播，无需原稿显式写 `【表格】`/`【板书】` 字样）。
  - **收束板防压字与微切**：全文 >120 字的无框品读页底部无留白，**严禁在 `appreciation` 页直接挂底部收束板**；须改用独立 `board`（可设 `show_lesson_title: true` 保留篇名与作者，`character` 支持 `slots` + `visible_count` 逐页弹出特质胶囊、`group_boxes` 虚线分组框、`footer` 底部点题）或 `table` 页逐项揭晓。
- **全量收词与 `【出示】` 选段门禁**：
  - 原稿有多处独立 `【出示「……」】` 时，严禁把相邻两段拼进同一块 `study` / `narration` 绿框。
  - 原稿 `【词义板】`/`【词类活用板】` 等标记中的词条必须 100% 收录；同时语段研读口播中逐一明确解释词义的其他实词/虚词也应纳入 `study.definitions`（未在原稿出现的稿外词义严禁编造）。
- **第三环节品读与新组件字段**：
  - `appreciation` 默认刷条色已设为 **`blue`**（区别于第二环节 `orange`）；若显式指定 `color` 或每条 `mark.color`，以显式值为准。
  - `appreciation` 支持 action 级 **`"accumulate_marks": true`**：同一 `theme_tag` 下跨步保留前文证据刷条，切换 `theme_tag` 时自动清空；单步可用 `"reset_marks": true` 清空重起，或 `"clear_marks": true` 彻底清刷。
  - 无框全文品读页上，`theme_tag` 若直接传字符串或 `style: "viewpoint_dashed"`，渲染为固定右上角太阳虚线观点卡（默认槽位 `[550, 69, 318, 72]`，同环节按最长文案统一字号）。
  - `board.kind: "badges"`（别名 `badge` / `circle_badges`）：无底框大圆形徽章序列，支持 `slots`、`visible_count`、`title`、`footer` 逐页弹出，全程锁死圆位与间距。
  - `board.kind: "numbered_list"`（别名 `numbered` / `points_card`）：双层灰蓝虚线圆角卡 + 珊瑚红编号圆点（`#E07B67`）；`slots` / `items` 同时支持 `{"title": "盯得住。", "text": "“尔先学不瞬”"}`（红粗引词 + 正文，也兼容 `lead`/`keyword`/`label` 与 `desc`/`quote`/`body`）和纯字符串（自动按短冒号/句号拆分引词），支持 `visible_count` 渐进弹出与可选 `title`、`footer`，同组卡片尺寸与圆点坐标全程锁死。
  - `table`：默认渲染为浅橄榄绿圆角外框（`#EDF4E3` 底 / `#B9C7A7` 边框）包裹纯白细线原生表（去斑马纹），表头 `#716937` 加粗、无底板时视觉居中于卷轴且避让右下松树。`highlight_row` / `highlight_rows` 对重点行叠加浅绿底纹并对关键列红粗强调；可用 `highlight_col`（1-based 整数或数组）显式指定高亮列（未传时两列取短列、三列及以上取中列短项）。
  - `prompt_kind`：默认 `"think"` 渲染高对比双色“想一想”思考板（`item04`）；传 `"bar"` / `"question_bar"` 使用浅绿圆角提问横条（`item03`）；传 `"reading_task"` 使用“读一读：”朗读任务板（`item04`）。
  - `board_group_id` 由 `lesson_compiler.py` 自动写入（无需手写），供 Two-Pass 预计算锁死同板词义字号、渐进胶囊/徽章/表格及渐进文本框布局。
  - `summary` 上栏词条回收已升级为硬门禁（须 100% 覆盖 `study_split` 实讲词头）；仅极特殊情况才显式设 `"allow_partial_summary": true`。
- **刷条配色灵活规则**：
  - `marks` 支持 `{"text": "...", "color": "orange|green|blue|red"}`（或页级 `"color"`）。常规研读讲词默认 `orange`，第三环节品读默认 `blue`；遇到双人/正反对比、首尾照应回扣、功能维度切换、同句多义辨析或因果链递进时按本课逻辑灵活换色或同页双色。
- **音画对位 4 条高频防错**：
  1. 段首 `【高亮】` 按口播实际讲到该句时触发，前文概念承接句不提前错刷；
  2. 概括性口播要连框对应的全部并列原句，不截半留半；
  3. 提问句不提前框出答案句剧透；
  4. 切分口播不把中文右引号 `”`/`」` 劈到下一页开头。

## 三、标准命令（含样页微调）

```powershell
# 1. 编译 actions.json -> render_plan.json + state_trace.json
python scripts/lesson_compiler.py "逐字稿.md" "actions.json" --plan "render_plan.json" --trace "state_trace.json"

# 2. 渲染前门禁（有录音稿务必加 --recording）
python scripts/harness_gate.py "render_plan.json" --transcript "逐字稿.md" --recording "录音稿.md"

# 3a.（推荐）先渲染 5-7 张代表版式样页并输出疏密体检单（sample-metrics.json）与拼图，查看版面疏密与留白呼吸感
python scripts/render_lesson.py "render_plan.json" "sample.pptx" --sample-pages --style-preset prose_balanced --review-sheet "sample-review.jpg"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "sample.pptx" "sample_png"

# 3b. 结合样页实图与 sample-metrics.json 指标微调（可选），写 layout_overrides.json（同版式族全局生效，显式参数覆盖预设，不改文字和切页），再渲染整课
python scripts/render_lesson.py "render_plan.json" "成品.pptx" --transcript "逐字稿.md" --recording "录音稿.md" --style-preset prose_balanced --layout-overrides "layout_overrides.json"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "成品.pptx" "slides_png"
```

可选 `layout_overrides.json` 白名单结构（全部字段均可省略，仅按视觉需要微调）：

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

> 注意：`render_powerpoint.ps1` 接收**位置参数** `"<pptx路径>" "<输出目录>"`；默认仅交付逐页 PNG，不生成 PDF。
