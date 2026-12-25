---
name: classical-ppt-simple
description: 按带画面标记逐字稿与轻量语义动作编译小古文课件计划，执行确定性切页、状态机、母版路由及门禁。
---

# classical-ppt-simple

脚本负责切页、同板叠加状态机、选版、绘制和门禁；AI 只输出闭集语义动作 `actions.json`，不逐页手写底层坐标。唯一机器规则见 `policy/policy.json`，执行规则见 `references/切页与状态切换原则.md`。

**定位**：小古文精读课件是 0 动画、0 切换的**视频静帧半成品**。同一版式族内，背景、环节横幅、标题、绿框底板、出处、篇名/作者以及渐进板/表格的槽位全程锁死；右下竹叶装饰仅保留在首次全文展示页（通读/研读/品读页不放竹叶）；渲染前先走 Two-Pass 预计算，再由 `com_geometry_audit.py` 做跨页跳动硬门禁。

## 动笔前 4 步教学逻辑预规划

写 `actions.json` 前先确认 4 项（可写入顶层可选字段 `pedagogy_plan`）：
1. **核心驱动问题**：贯穿通读与第三环节的唯一主问题；
2. **通读短锚点**：`reading_chain` 各节点对应原句与固定右上黄签；
3. **语段研读单向闭环**：每段按“宽板亮底 → 连续分栏逐词叠加 → 宽板串讲收束”推进，不在同一语段内反复往返宽板/分栏，也不出空右栏分栏页；
4. **第三环节选型与证据链**：先定第三环节版式与配色（区别于第二环节橙黄刷条），再按视线落点安排追刷或收束。

## 快速命令

```powershell
python scripts/lesson_compiler.py "逐字稿.md" "actions.json" --plan "render_plan.json" --trace "state_trace.json"
python scripts/harness_gate.py "render_plan.json" --transcript "逐字稿.md" --recording "录音稿.md"
python scripts/render_lesson.py "render_plan.json" "sample.pptx" --sample-pages --style-preset prose_balanced --review-sheet "sample-review.jpg"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "sample.pptx" "sample_png"
python scripts/render_lesson.py "render_plan.json" "成品.pptx" --transcript "逐字稿.md" --recording "录音稿.md"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "成品.pptx" "slides_png"
```

先读 `references/lesson-plan-schema.md`（内含完整 `actions.json` 模板与字段速查）和 `references/现行制作规范.md`。渲染整课前建议用 `--sample-pages` 先出代表版式样页：脚本会同步输出逐页疏密体检单 `*-metrics.json`（含字号、行距、行数、末行占比、容器纵向填充率、正文距出处间距及调参建议），可先按体裁选 `style_preset`（`lyric_airy` 短篇铭文小品 / `prose_balanced` 中篇传记记叙 / `long_compact` 长篇史传），再结合实图与体检指标写轻量 `layout_overrides.json` 传给 `--layout-overrides`（同版式族全局生效，不改文字与切页）。`render_powerpoint.ps1` 使用位置参数 `"成品.pptx" "slides_png"`，默认仅输出逐页 PNG，不生成 PDF。

有录音稿时门禁统一传 `--recording "录音稿.md"`，逐字稿传 `--transcript "逐字稿.md"`。切页严格执行**细粒度视频分镜切页**（51 份定稿基准：单页口播均值约 22 字、约四成微切页 ≤15 字）：每讲一个词、每移动半句/分句翻译、每切换“引用证据原句”与“评价分析”、每弹出一个人物特质胶囊或表格行都要独立切页，停在逗号/分号处直接切。

核心编排准则：
- **首次全文与通读**：首次全文若有出处或作者小传介绍拆为两页（`highlight_citation: true` 或轻量 `title_note`）；`reading_chain` 的 `node_notes` 按节点切分总述口播，可选 `intro_note`/`outro_note` 出干净起止页。
- **语段研读**：选段严格服从逐字稿 `【出示「……」】` 边界，严禁合并两处独立 `【出示】`；新语段有引入句时先切 1 页干净宽板亮底；讲词既要 100% 覆盖 `【词义板】` 清单，也要收录口播逐一解释的其他实词/虚词，**一词一页同板叠加、左红同步累计、满 4～5 条翻板清空重置**；分类小胶囊同行尾内联；宽板串讲按分号/句号逐句移动刷条。
- **第三环节品读与收束**：全文品读默认复用无框卷轴并**全程固定保留篇名、作者与出处不跳动**（可选分点小标签自动落于篇名右侧空白区）；按**口播视线落点**决定切与留（不套固定三拍）：① 抛分点/设问未指具体原句时原文留白挂 `theme_tag` 或切 `prompt`（无铺垫直接跳过）；② 指原文依据时刷亮原句，跨句呼应或对立人物切页追刷/换色；③ 顺承分析时，抠句内词眼才切页标红或分步落刷，回扣前文追刷总纲句或挂短签，普通整体短评直接同页不硬拆、严禁把解释口播粘进 `blue_dashed` 长句框；④ 归纳收束时按结论结构自主选组件（多列对照/演变用浅绿圆角外框原生 `table` 逐行揭晓，2–4 条并列/递进要点用双层灰蓝虚线圆角卡 `numbered_list` 逐条弹出，4–8 个短特质词用 `character` 胶囊逐词弹出，3–5 个核心短词用 `badges` 圆形徽章，单条哲理典故用 `moral`/`pin_moral`/`allusion`，文字源于原稿即可，不要求原稿必有 `【板书】`/`【表格】` 字样）。全文 >120 字或含 ≥3 个特质/对比的收束板**必须撤掉全文改用独立居中组件**逐项弹出，严禁压盖长全文底部与出处。
- **刷条灵活分色与总结回收**：原生四色刷条（`orange`/`green`/`blue`/`red`）随每篇稿件逻辑灵活选配（常规讲词橙黄，双人/正反对比、首尾照应、维度切换、多义辨析按需分色）；刷条默认高度为当前字号的 **1.25 倍**，按文字视觉中线对齐，左右各留 **0.1 倍字号**；同一行连续高亮的同色范围合并成一笔（含中间标点），异色接缝保留原生错落边缘并轻微重叠，让实际刷色连续，**中途不得露底色或出现浅色竖缝**；总结页上栏从研读实页**全量去重回收**已讲词条（不只收总结口播举例词）。
- **音画对位 4 条底线**：① 段首 `【高亮】` 等口播真正讲到该句再刷出；② 概括口播连框全部并列原句；③ 提问句不提前框答案；④ 切分口播右引号 `”`/`」` 留在前页末尾。除封面与环节页外内容页 `notes` 必填；单页刷条覆盖 ≥85% 须有原稿精确匹配的 `【高亮「完整原句」】`。

按环节需要再查 `references/rules/`。`state_trace.json` 逐页记录动作、词条、标红与母版来源。

## 成品复核

按 [成品检查与交付](references/final-review.md) 对已保存课件跑 `course_review.py audit` 与关键页快扫，核对机器错误与待查项。整课几何检查失败时保留原成品，问题副本后缀为 `.failed-geom.pptx`。仅页序、页数及未选页内容都不变时才用 `--only-slides` 局部重渲。

环境依赖与后台自动更新说明见 [安装与依赖.md](安装与依赖.md)。
