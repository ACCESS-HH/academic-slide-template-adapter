# 内容、页法与 outline schema（v3 细则）

`outline.json` 是你的最终内容计划；builder 不替你发明主张，只把计划放进真实模板并记录适配。`auto_outline.json` 是 `run.py prepare` 生成的**草稿**（角色序 + 候选证据 + 原图挂载），必须改写后再作为正式内容。`built_outline.json` 是实际构建后的计划，finalize/compact 读取它。

## 1. 页法与受众

- **页序按贡献，不按论文章节**：`title → problem/gap → method（1–2）→ result（1–2）→ limitation → conclusion`。论文有强动机/强结果时，把最强的数字或图放到结果的第一页；不要“Background/Related Work 各占一页”却把结果压缩。
- **页数是硬约束**：`target_slides` 精确匹配；有 `max_slides` 时不得超；`min_slides` 时不得少。超页先砍方法细节、背景铺垫和重复结果，不砍限制与结论；不足时补有来源的页（新结果、对照、真实限制），禁止 filler、重复页、占位页。
- **受众与时长**：`audience`/`duration_min` 来自 case；10 分钟汇报一般 8 页左右，每页 40–75 秒；答辩/组会可把方法/对照讲细。标题页写清论文标题与场合（`subtitle` 或一行信息）；讲稿用受众能懂的语言。**语言默认随 task.md**：本平台 task.md 为中文且无明确英文要求时，标题/要点/讲稿用中文；术语可保留英文；`evidence.quote` 保留原文逐字，`supports`/notes 用中文解释；明确英语/英文受众时才全英文；不要中英混杂。
- **标题页**：论文标题 + 一行 `Paper reading · <N> min · <audience>`（或会议/年份信息）；至少 1 条标题/摘要证据；不要放整段 abstract。
- **问题页**：旧方法/真实瓶颈 + 本文要回答的问题；用 1–2 条原文证据；不要泛泛“随着深度学习发展…”。
- **方法页**：关键机制/架构 + 为什么解决前一页的瓶颈；优先原始架构图；避免公式堆叠（如无公式渲染能力，不要伪造公式图片）。
- **结果页**：最相关的数字、表或图；数字逐字；caption/source_loc；一页只讲一个结论；不要把整张结果表的所有行搬上去。
- **限制页**：区分“作者明说的限制”与“讲者推断”；材料没有 limitations 时，写“作者未展开；以下为讲者推断”，不要编造作者结论。
- **结论页**：回扣主线（问题→方法→证据），区分“论文证明的”与“讲者推断”，给一个可带走结论；不引入新事实。`role=conclusion` 或 `closing` 均可；builder 会映射到 closing/title 版式。
- **重排与取舍**：`decisions` 记录删除/合并/改角色/讲者推断；`open_issues` 记录真实限制。

## 1b. 内容丰度（与基础 Agent 对照时尤其重要）

平台按固定案例比较基础 Agent 与加载 Skill 的结果；只有文字+1 张图的“合规但单薄”演示会在使用增益/实际效果上吃亏。源文支持时请做到：
- **exhibit**：全稿尽量 2–4 个高质量图/表/图（原图、native table、native chart）；结果页至少 1 个表或图承载数字/对照；图/表必须有 caption+source_loc；一页 1 个主 exhibit，别塞满。
- **证据**：每页 ≥1 条是底线；内容页尽量 2–4 条（每个关键数字、图/表、主张各有逐字 quote+locator）；8 页稿常见 20–60 条；覆盖优先、准确优先，不是凑数。`evidence` 里的每个 quote 都要能在引用页核到。
- **讲稿**：每页针对本页的 40–600 字符（10 分钟 8 页优先 350–600/页），覆盖承上/强调数字与证据强度/预判追问；不要写 30k 逐字稿，也不要两句了事。`auto_outline` 的通用草稿不能直接交付。
- **原图**：`auto_outline` 会把材料里可提取的 Figure 图片挂到合适页（Figure 2 的左右两图会作为两张图/同一页多图保留）；不要无故删掉。源文有关键架构/结果图就用足；缺图才写限制。
- **表/图**：源文有数值表/多组数据时，优先 native table/chart（真实 rows/categories/series）；`auto_outline` 不自动把 PDF 表格结构猜成 rows，需你从源文/页面渲染核对后填写；表头/单位/caption/source_loc 齐。不要因为“只放 bullet 也能过”就放弃表/图。
- **语言**：`meta.language` 是默认；中文题用中文页面/讲稿（英文原文只作 quote），英文题全英文；不要直接交付英文 auto 草稿。

## 2. outline.json 顶层

```json
{
  "meta": {"title": "Deck title", "target_slides": 8, "max_slides": 8,
           "duration_min": 10, "audience": "graduate ML seminar", "language": "en"},
  "narrative": {
    "problem": {"statement": "...", "evidence": []},
    "method": {"statement": "...", "evidence": []},
    "results": {"statement": "...", "evidence": []},
    "limitations": {"statement": "...", "evidence": []}
  },
  "slides": [],
  "decisions": [{"action": "keep", "item": "headline result", "reason": "supports the thesis"}],
  "open_issues": ["The paper has no explicit limitations section; caveats are presenter inference."]
}
```
`meta` 建议填写；`narrative` 用于 result 的 narrative 摘要；`decisions` 进 changes；`open_issues` 进 uncertainty。模板由 `run.py` 自动传，不必写在 outline 里；显式写 `layout`/`layout_hint` 时用 `template_manifest.json` 中的真实版式名。

## 3. 单页对象

```json
{
  "role": "result",
  "layout_hint": "content",
  "title": "Transformer (big) reaches 41.8 BLEU at lower cost",
  "claim": "On WMT14 En-Fr, the big Transformer sets a single-model SOTA of 41.8 BLEU at a fraction of prior training cost.",
  "subtitle": "",
  "bullets": [
    {"text": "41.8 BLEU on WMT14 En-Fr (Table 2)", "level": 0},
    {"text": "Single-model SOTA, lower training cost", "level": 0}
  ],
  "figures": [],
  "tables": [],
  "charts": [],
  "evidence": [
    {"type": "quote", "locator": "Abstract, p.1", "page": 1,
     "quote": "Our model establishes a new single-model state-of-the-art BLEU score of 41.8",
     "supports": "headline BLEU"}
  ],
  "notes": "承上：上一页给出架构…；强调：41.8 是单模型 SOTA，不是集成结果…；预判：训练成本如何比较？",
  "qa": []
}
```

| 字段 | 说明 |
|---|---|
| `role` | `title`/`problem`/`method`/`result`/`figure`/`table`/`two_column`/`comparison`/`section`/`limitation`/`conclusion`（`summary`/`closing` 同义）。引导版式选择。 |
| `title` | 可见标题，写成**可证伪/可追问的主张**（≤60 字符/字）；不要“方法/结果/讨论”标签。`run.py` 会把泛化标题改为 claim 草稿并记录。 |
| `claim` | 一页的完整断言（可 1–2 句）；用于叙事、页审计与结果。默认等于 title，但建议单写。 |
| `subtitle` | 标题/结论页的副标题、作者/会议、受众/时长信息。 |
| `bullets` | 字符串或 `{text, level}`；**≤5 条**、每条尽量 ≤40 字符/字、正文总计 ≤420 字符；是“证据/结论”不是段落摘要。 |
| `notes` | 讲稿/提示：**40–600 字符/页**，三段式：①承上/过渡；②本页强调点、证据强度与数字（逐字）；③预判追问与回答。不要复述 bullet；目标时长较长时取上限，不要写成逐字长稿。 |
| `evidence` | 每页 ≥1 条（标题/结论也要）；字段见 §4。 |
| `figures` | 原始图，见 §5；无图不要放占位图。 |
| `tables` | 原生表格，见 §6；有真实行数据才用。 |
| `charts` | 原生图表，见 §7；有真实 categories/series 才用。 |
| `left`/`right` | 双栏页：各含 `title`/`bullets`/`figures`/`tables`（可选 charts）；每页仍需 evidence/notes。 |
| `layout`/`layout_hint`/`layout_index` | 可选显式版式；默认让 builder 按 role/内容从目标 manifest 选择。不要用目标模板不存在的版式名。 |
| `priority` | 可选；超页时低优先级页可能被删并记录。 |
| `qa` | 可选预设问答；讲稿仍是主要脚本。 |

## 4. 证据 (evidence)

```json
{"type":"quote","locator":"Table 2, p.8","page":8,
 "quote":"The Transformer (big) model ... establishes a new state-of-the-art BLEU score of 28.4",
 "supports":"En-De headline result","file":"paper.pdf"}
```
- `type`: `quote`/`figure`/`table`/`section`/`data`。带数字/单位/图表值的主张优先用 `quote`。
- `quote` 必须**逐字**来自材料（可容忍空白/换行/连字符规范化；不能改写、取整、换算、拼接错位）；`locator` 写 `Abstract, p.1`、`Section 3.2, p.5`、`Table 2, p.8`、`Figure 1 caption, p.3` 等；`page` 1-based，材料有页码就填对。`auto_outline` 的 quote/page 是候选，逐条核对；若验证报“found elsewhere/not on page”，改 locator/page 或换 quote，不能编。
- 每个数字（含表格/图表数值、caption 中数字）都要能在引用页/证据/材料中找到；`verify_deck.py` 会逐 token 检查。不要放无出处的装饰数字。
- 无分页材料（md/docx/txt）可省略 `page`，用章节/表格定位；多材料时加 `file`。
- 每页至少 1 条；claim 多/图表页建议 2 条。`supports` 写清支持哪一句；不要只写“support”。

## 5. 原图 (figures)

```json
{"image":"/app/work/figures/embedded_p03_img01.png","paper_ref":"Figure 1",
 "caption":"Figure 1: The Transformer - model architecture (p.3). Original figure.",
 "source_loc":"Figure 1, p.3","page":3,"alt":"Encoder-decoder stacks"}
```
- `image` 用 `materials_index.json`/`auto_outline`/`evidence_candidates.figure_candidates` 中已提取的**真实栅格图**；`auto_outline` 会尽量挂载原图。
- caption 保留图号与来源；`source_loc` 必填；`page` 对齐；不要拉伸（builder contain-fit）、不要重绘数据图、不要用截图/占位图冒充原图。
- 图片提取失败：跳过该图，在 `open_issues`/notes 写限制；不要放“[Figure placeholder]”。
- 一页 1–2 张图；图过大/同页有表时，优先图上表下或拆页；不要压住正文。

## 6. 原生表格 (tables)

```json
{"caption":"Headline BLEU values from the abstract; presenter-compiled, not a reproduction of Table 2.",
 "source_loc":"Abstract, p.1; Table 2, p.8","page":1,"header":true,
 "rows":[["Task","BLEU"],["WMT 2014 En-De","28.4"],["WMT 2014 En-Fr","41.8"]]}
```
- `rows` 或 `csv`；首行为表头；数值逐字；caption+source_loc 必填；汇总自多处时注明并逐处引用。
- 表格是论文表格截图且无法可靠还原数据时：保留原表图片作为 figure，或只放已核对的关键行；不要猜模糊数字。
- 行/列过多会缩小字号；只放关键行/列或拆页。

## 7. 原生图表 (charts)

```json
{"kind":"column","title":"Accuracy improves across sets",
 "categories":["Set A","Set B","Set C"],
 "series":[{"name":"Ours","values":[78.2,84.5,91.0]},{"name":"Baseline","values":[70.1,73.4,77.8]}],
 "x_title":"Dataset","y_title":"Accuracy (%)","legend":true,"data_labels":false,
 "caption":"Presenter-compiled from the source table; values not rounded.","source_loc":"Table 2, p.8","page":8}
```
- 支持 `column/bar/line/pie/doughnut/area`；scatter/radar/bubble/stock 等不支持的类型保留原图或写限制，不伪造。
- `categories` 与每个 series 的 `values` 下标对齐；数值不取整、不改轴；caption+source_loc 必填。
- builder 用目标主题生成**可编辑原生图表**；图表范围大时自动隐藏数据标签（assembly report 记录）。表格/图表值会与 outline 对比并进入数字/出处检查。
- 源没有可靠数据时不要配图表；用真实原图或纯文字+引用。

## 8. `auto_outline`/`evidence_candidates` 怎么用

- `prepare` 给出角色序、每页草稿 claim/title/bullets/notes、逐字候选证据、原图挂载和 `evidence_candidates.figure_candidates`（含 table caption 候选）。
- **不要原样交付 `auto_outline`**：它的标题可能偏长/截断、要点是临时短语、讲稿是通用模板、部分证据 page 可能需要校正。把 `auto_outline.json` 复制成 `outline.json` 后重写：标题→主张，要点→3–5 条，notes→针对本页的具体讲稿，evidence→核对 locator/page，结果页补表/图。
- `run.py deliver` 的 `lint_outline` 会兜底：泛化标题用 claim 替换、bullets >5 截到 5、正文 >420 字符裁尾、空 notes/空 bullets/空 evidence 从同位置草稿回填；并写入 `work/content_lint.json`。**兜底不是替代作者**；看到 lint 记录应检查内容。
- 证据候选按 problem/method/result/limitation/conclusion 排序；标题页/结论页优先用 abstract/conclusion；限制页只能从材料明说的限制/作者未来工作选，否则写讲者推断。

## 9. 反例与修正

| 反例 | 修正 |
|---|---|
| 标题“Results”“方法” | 改成“41.8 BLEU：单模型新 SOTA，训练成本更低” |
| 8 条 bullet 全段搬运 | 留 3–5 条证据/结论；其余移讲稿/删；或拆页 |
| 讲稿=bullet 复述 | 改三段式：承上→强调/数字→预判追问；补证据定位 |
| 整段 abstract 复制到页上 | 提炼 1 句结论+2–3 条证据，证据放 evidence/notes |
| 图/表无 caption/source_loc | 补 caption+source_loc；数值/图号与证据一致；页面可核验 |
| 图表数字与 outline 不一致 | 以原文/表格为准重写 outline 与 caption；重新 build；不取整 |
| 无 limitations 却写“作者承认…” | 写“作者未明确；讲者推断/边界如下”并进 open_issues |
| 把源 deck 当目标模板（adapt） | 目标模板是唯一风格源；重建 layouts；不复制源 master/theme |
| 代码/公式图当数据图 | 保留原图并在 caption 说明；不画假曲线/占位图 |
