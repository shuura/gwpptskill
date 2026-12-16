# 整课规划协议（`lesson_plan.json`）与通用渲染引擎

AI 读完原稿防漏清单与 1 篇同级范例参考卡后，**直接输出一份 `lesson_plan.json`**，交给唯一通用渲染引擎一次性生成全课可编辑 PPTX（**严禁 AI 手写坐标或缩小花字字号**，所有几何比例、字号与避让由引擎按母版与模板库自动保证）：

```powershell
python scripts/render_lesson.py 工作目录/lesson_plan.json 成品.pptx --recording 录音稿.md --transcript 逐字稿.pdf
```

## 一、顶层结构

```json
{
  "level": "L3",
  "title": "《鸿门宴》",
  "author": "西汉·司马迁",
  "book_citation": "——选自《史记·项羽本纪》",
  "lesson_citation": "——选自《鸿门宴》",
  "slides": [ ... ]
}
```

## 二、11 种标准页型速查

每条 slide 均支持 `notes`（本页演讲者备注，与录音稿逐字一致、无 `【】` 残留）和可选 `section`（左上角环节标题）。

| `type` | 用途 | 核心字段 |
|---|---|---|
| `cover` | 固定封面（“古文精读”） | `notes` |
| `section` | 环节过渡页 | `title`（如 `"古文通读"` / `"语段研读"` / `"人物品读"` / `"总结与收获"`）、`notes` |
| `fulltext` | 首次全文（无标注） | `paragraphs`（原文段落数组）、可选 `title`/`author`/`citation`、可选 `title_note`（`item06`）、`notes` |
| `reading` | 古文通读（复用首次全文版式，长文支持 `paragraphs`+`page_key` 连续多屏且自动保留作者） | `focus` 或 `marks`（**引擎按级别自动锁定标注方式并精准起止**：L1/L2 强制高亮条精准刷句头尾，L3 强制虚线框精准框句头尾、跨半行自动“大框＋小框”拼合）、可选 `color`、可选 `label`（仅逐字稿 `【】` 指定时出母版黄色结构花字）、可选 `callout`/`theme_tag`/`sequence_cards`/`board`、`notes` |
| `study_split` | 语段研读·左右分栏 | `original`、`highlight` 或 `marks`、`red`（标红词数组）、`definitions`（字符串或 `{"text": "...", "category": "词类活用"}` 自动同行居中胶囊；需注音时直接写 `"衣(yì)：穿。"` 或附 `pinyin`，引擎自动行内半角括号排版并用 `澳声通拼音文楷Medium` + `e/ē/é/ě/è` 切 `澳声通拼音鼎楷-简`）、可选 `syntax`（`item08`）、可选 `translation`（`item11`）、可选 `callout`、`notes` |
| `study_wide` | 语段研读·居中宽板 | `original`、`marks` 或 `highlight`、`red`、可选 `inline_notes`、可选 `translation`（`item11`）、可选 `theme_tag`（`item12..25`）、可选 `board`、可选 `callout`、`notes` |
| `prompt` | 思考/交互页 | `section`、`prompt_kind`（默认 `"think"`/`"interactive"` 统一调圆角浅绿横条 `item03`；仅 `"reading_task"` 调 `item04` 朗读任务板）、`question`、可选 `prompt_title`、可选 `answer`（`item02` 揭晓板）、`notes` |
| `appreciation` | 第三环节·全文品读 | `section`、`paragraphs`、可选 `hide_title`、`marks`（遇到 `……` 自动切分跳过不涂省略号）、可选 `inline_notes`、可选 `theme_tag`、可选 `board`（支持全部板类组件；有底部板书时引擎自动整组垂直居中，无底板页自然居中偏上不留空底）、可选 `callout`、`notes` |
| `table` | **原生可编辑表格页**（仅当逐字稿正文明确写有 `【逐行出表格】`/`【复现表格】`/`【表格】` 或正文讲解处嵌有多行多列教学对比表时使用；古文通读的故事脉络/结构层次严禁用 `table`，一律改用 `reading.label` 黄色结构花字） | `section`、`headers`（可选表头数组）、`rows`（二维单元格数组）、可选 `highlight_row`/`highlight_rows`（1 起算高亮行）、可选 `theme_tag`、可选底部 `board`、可选 `callout`、`notes` |
| `board` | **独立原生组件页**（单独居中展示典故寓意板、成语板、序列卡、多人物板等） | `section`、`board`（支持单个组件或组件数组堆叠）或 `sequence_cards`（`item26`）、可选 `theme_tag`、可选 `callout`、`notes` |
| `summary` | 唯一一页总结正文 | `knowledge`（词条数组）、`takeaway`（一句话品读收获）、可选 `upper_label`/`lower_label`、可选 `columns`/`divider_x`/`divider_y`/`label_size`（默认全自动动态平衡）、`notes` |

---

## 三、模板库全部 37 个原生组件（`item01`–`item37`）完整接线表

所有组件均从 [小古文模板素材.pptx](../assets/小古文模板库/小古文模板素材.pptx)（2026-12-04 版，附程序索引 [组件索引.json](../assets/小古文模板库/组件索引.json)）原样克隆，支持直接传编号（如 `"item36"`）或语义别名：

### 1. 板子（13 项：`item01`–`item11`、`item36`–`item37`，通过 `board: {"kind": ...}` 或专用字段调用）
| 编号 | 语义别名 (`kind`) | 组件样式与字段 |
|---|---|---|
| `item01` | `character` | **人物板**：`{"kind": "character", "name": "樊哙", "text": "勇敢闯帐，有勇有谋"}` |
| `item02` | `blue_dashed` / `definitions` | **道理板·蓝色虚线**：`{"kind": "blue_dashed", "text": "..."}` 或 `{"kind": "definitions", "items": [...]}` |
| `item03` | `question_bar` / `interactive` | **提问横条**：`{"kind": "item03", "text": "你觉得……？"}`（或 `prompt` 页 `prompt_kind: "interactive"`） |
| `item04` | `reading_task` / `think` | **朗读任务板 / 思考板**：`{"kind": "item04", "title": "读一读：", "text": "..."}` |
| `item05` | `moral` / `moral_green` | **道理板·浅绿**：`{"kind": "moral", "label": "道理：", "text": "..."}` |
| `item06` | `title_note` | **题目备注标签**：页级字段 `"title_note": "指彼此信任的深厚友谊。"` 或 `board` 调用 |
| `item07` | `idiom` | **成语解释板·橙色虚线**：`{"kind": "idiom", "title": "滥竽充数", "text": "比喻没有真才实学而混在行家里充数。"}` |
| `item08` | `syntax` | **句式讲解板**：`study_split` 的 `syntax: {"label": "省略主语", "body": "..."}` 或 `board` 居中调用 |
| `item09` | `allusion` | **典故寓意板**：`{"kind": "allusion", "title": "亡羊补牢", "allusion": "羊丢了再修补羊圈。", "meaning": "比喻出差错后及时补救还来得及。"}` |
| `item10` | `pin_moral` | **道理板·图钉**：`{"kind": "pin_moral", "label": "道理：", "text": "..."}`（保持原生纸片与图钉比例，文字严格限在纸片内框） |
| `item11` | `sentence_gloss` / `translation` | **句子释义标签**：页级字段 `"translation": "整句译文"` 或 `board` 调用 |
| `item36` | `focus_note` / `point_board` | **非翻译解释板／点题板**：`{"kind": "item36", "text": "..."}` 或页级字段 `"focus_note": "..."`（保留左上图标原宽高） |
| `item37` | `reading_frame` | **全文通读·虚线框**：通读 `mode: "frame"` 默认底座（或 `{"kind": "item37", "box": [x,y,w,h]}` 单独调用） |

### 2. 层级标签与序列卡（15 项：`item12`–`item26`）
- **一级标签（`item12`–`item19`）**：通过 `theme_tag: {"text": "...", "style": "..."}`（支持传数组并排多个标签）：
  - 线框：`item12`/`l1_orange_outline`、`item14`/`l1_green_outline`、`item16`/`l1_blue_outline`、`item18`/`l1_red_outline`
  - 实心：`item13`/`l1_orange`、`item15`/`l1_green`、`item17`/`l1_blue`、`item19`/`l1_red`
- **二级标签（`item20`–`item22`）**：`item20`/`l2_orange`、`item21`/`l2_green`、`item22`/`l2_blue`
- **三级平行四边形下划线标签（`item23`–`item25`）**：`item23`/`l3_orange`、`item24`/`l3_green`、`item25`/`l3_blue`
- **空间/线索顺序整套卡（`item26`）**：通过页级 `sequence_cards: [{"title": "空间顺序", "items": ["屋前瓜架", "门前鲜花", "屋后绿竹"]}]`（支持 1～4 列并排梳理阵营、方位或事件脉络）或 `board: {"kind": "item26", ...}`。

### 3. 花字（5 项：`item27`–`item31`，通过 `callout` / `callouts` 调用）
- `item27` / `blue`（蓝色立体）、`item28` / `orange`（橙色立体）、`item29` / `yellow`（黄色立体）、`item30` / `orange_grad`（橙色渐变）、`item31` / `green_grad` 或 `green_q`（绿色渐变）。
- 用法：`{"text": "舞剑暗藏杀机", "style": "orange_grad", "anchor": "项庄拔剑起舞"}` —— **不要传 `size`**，引擎自动保持原生大字号并避让正文行。

### 4. 高亮条（4 项：`item32`–`item35`，通过 `marks` 的 `color` 调用）
- `item32` / `blue`、`item33` / `green`、`item34` / `orange`、`item35` / `red`（自动置于文字下层，跨行自动切条，遇到 `……` 自动跳过不涂色）。
