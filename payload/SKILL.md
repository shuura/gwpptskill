---
name: classical-ppt-simple
description: 按带画面标记逐字稿与轻量语义动作编译小古文课件计划，执行确定性切页、状态机、母版路由及门禁。
---

# classical-ppt-simple

AI 只输出闭集 `actions.json`，不手写坐标/字号；切页、叠加、母版路由、布局求解与门禁由脚本执行。阈值见 [policy.json](policy/policy.json)，规范见 [现行制作规范.md](references/现行制作规范.md)，字段见 [lesson-plan-schema.md](references/lesson-plan-schema.md)。

**最高铁律（防杜撰）**：**逐字稿决定一切教学内容，严禁杜撰稿外内容。** 不得自增逐字稿未提供的释义、读音、词类分类、译文、提问、答案、观点卡（`theme_tag`）、花字、板书、表格、总结收获（`takeaway`）或口播备注（含封面/环节过渡口播）；未传 `--transcript` / `--recording` 不得直接出正式成品。原稿 `【】` 未指定时，全课最多提炼 2 个短花字（≤12 字、须源于原稿）与第三环节最多 1 组收束板书/表格（每条内容均须源于原稿），超出直接门禁拦截。

**出处铁律（书名 vs 篇名）**：首次全文页右下角 `book_citation` 写逐字稿给出的**书名出处**（如 `——选自《樊川文集》`）；语段研读绿框右下角 `lesson_citation` **必须写本课篇名**（如 `——选自《阿房宫赋》`，默认按 `title` 自动生成并剥离 `（上）/（下）`，**严禁把书名错填进 `lesson_citation`**，推荐省略该字段由编译器自动生成）。

**定位**：0 动画、0 切换的视频关键帧底稿，跨页锁死背景、横幅、标题、绿框与出处，段落按自身高度居中。基准取《苏武传》（上）、《愚公移山》上/下、《北冥有鱼》、《塞翁失马》、《亡羊补牢》、《五柳先生传》定稿；《岳阳楼记》定稿与《齐桓晋文之事》定稿不作版式参考，严禁引用。

## 动笔前 4 步预规划（`pedagogy_plan`，只归纳原稿已有信息）
1. **核心驱动问题**：仅当逐字稿有明确提问/主问题时提取，无则留空，严禁自编提问；
2. **通读短锚点**：仅从原稿通读口播提取短签与对应原句；
3. **研读单向闭环**：宽板亮底 → 连续分栏逐词叠加 → 宽板串讲收束（不往返切屏，不出空右栏）；
4. **第三环节选型**：定版式与配色（默认 `blue` 区别 `orange`），按视线落点切留，无新依据不硬加观点卡或板书。

## 切页节奏层（Pacing：每页讲多少字、何时微切）
- **实证基线**：全级别 71 份定稿均页 ~21 字、中位 ~18 字；L3 定稿常态 **40–55 页**（~1,150 字对应 46–55 页、均页 21–25 字），页数主力是逐分句拆解的 `study_wide`（13–39 页）与第三环节赏析（5–14 页）。
- **L3 通读**：按口播长短分流——短概览口播按结构划 **3–5 个大块**（每大块 1 页橙虚线框 + 黄色 3D `label`）；**若古文通读口播较长（单块多句译讲/超过 ~90 字），停用静态虚线框，改用逐句刷条高亮（`highlight`/`marks`），同段落/结构块的黄色 3D `label` 保持不变**，避免画面长时间静止。严禁把同一画面拆成 2–3 页只换备注、严禁逐句跳 10+ 虚线框、严禁无 `label` 裸框、严禁把 `reading_intro: true` 放末尾。
- **零重复页与微切触发**：**严禁相邻两页画面配置完全相同（仅备注不同）**——无视觉焦点变化绝不翻页；真实微切触发包括一词一页、宽板按分号/句号逐分句移刷、新语段先亮干净宽板、引证与评价拆页、胶囊/表格行逐项弹出。除封面与环节页外，`notes` 必填且忠实原稿。

## 视觉容器层（Container：每页画什么框、放多少字）
- **全文与通读**：竹叶仅留首次 `fulltext`；L3 >300 字分页或 `……` 节录保 ≥20pt 并避开左右木滚轴；L3 `reading` 短口播结构分块用橙虚线框（跨行选区自动合并为单一闭合多边形外轮廓，不在行间断开），长口播译讲改用逐句刷条高亮，均配黄色 3D `label`（同段逐句高亮期间 `label` 固定不动）。
- **研读边界**：严守 `【出示】`；120–200 字长段完整放 `study_wide`，进 `study_split` 窄左栏须用 `……` 节选 1–2 句至 ≤90 字（理想 40–75、硬上限 100）；**每页讲词 `study_split` 左侧原文必须同时具备「当前词标红（`red`）+ 所在分句高亮刷条（`highlight`/`marks`，默认橙黄）」**，严禁只标红不出高亮条；右栏建议 1–3 条翻板（硬上限 5），左红同步增减。
- **交互与第三环节**：`prompt` 严格纯单卡提问（**严禁 `prompt.answer` 同页放答案框**）；第三环节全文 >120 字或 ≥3 要点撤掉原文改独立居中 `board`/`table`；**严禁红字压绿刷条**；单页刷色 ≤3 色，>50% 为密度软红线，≥85% 须原稿精确 `【高亮「完整原句」】`。
- **总结与防错**：`summary` 100% 回收研读词头、自适应 1–3 列防孤字、上下栏左起笔同竖线；可见文本三层中文标点防错。

## 快速命令

```powershell
python scripts/lesson_compiler.py "逐字稿.md" "actions.json" --plan "render_plan.json" --trace "state_trace.json"
python scripts/harness_gate.py "render_plan.json" --transcript "逐字稿.md" --recording "录音稿.md"
python scripts/render_lesson.py "render_plan.json" "sample.pptx" --sample-pages --style-preset prose_balanced --review-sheet "sample-review.jpg"
python scripts/render_lesson.py "render_plan.json" "成品.pptx" --transcript "逐字稿.md" --recording "录音稿.md"
powershell -ExecutionPolicy Bypass -File scripts/render_powerpoint.ps1 "成品.pptx" "slides_png"
```

成品审计见 [final-review.md](references/final-review.md)；环境与更新见 [安装与依赖.md](安装与依赖.md)。
