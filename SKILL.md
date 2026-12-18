---
name: academic-slide-template-adapter
description: >-
  学术 PPT 模板与格式适配技能（result-first v3）：把论文/科研材料或已有 deck 真实迁移到指定母版/版式/主题模板，保留可编辑性、源事实、图表数据与逐页证据；支持套模板生成、迁移适配与局部编辑。单命令 prepare/deliver 产出 result.json（逐页 slides、逐页模板规则映射、字体/颜色/版式映射、证据/备注、六要素 page_audit、阻断/咨询分层校验与同运行基线对照），在 64 请求/900 秒预算内优先交付完整可选版本。适用于按模板重排、母版/版式/字体配色适配、图表/表格格式适配、批量一致性与按指令改页。
---

# 学术 PPT 模板与格式适配（result-first v3）

**一句话：先把指定模板真实套用、把完整可评的产物交出来，再把内容与格式做深。** 评分器首先读 `/app/output/result.json`；本技能把每页标题/主张/要点/备注/证据/图表、**逐页模板规则映射（模板原始值→应用值→依据→inheritance）**、字体/颜色/版式映射、六要素审计都内嵌进它，完整调试信息留在 `result_full.json`。本技能提供确定性引擎：真实探查母版/版式/占位符/主题、`add_slide(target_layout)` 真实继承、源 deck 抽取与迁移、图表/表格数据绑定、图片 contain-fit、容量阶梯、整册模板/字体/几何/PDF 审计、版本/逐页 diff、定点编辑保留和同运行基线对照；**内容与适配决策（页序、主张、取舍、证据、讲稿、版式选择、图表迁移、编辑指令）由你负责**。不得编造数字、图、引用、渲染或官方分数。

**模板适配的三条硬约束**（细节见 §3 与 `references/engine-internals.md`）：①目标模板是唯一视觉风格源——所有页必须用目标真实 `master/layout/theme` 与占位符，目标母版/版式/主题部件保留；不能用截图/背景图冒充继承，不能把源 deck 的母版/主题带进目标。②源事实、原始图、表格、图表数值、备注与证据迁移时不改写、不取整、不造数；源 chart 类型不支持则保留源图并记录限制。③每页必须有可核验的 `template_rule_map` + 字体/颜色/版式映射；几何/字号/图片比例、模板 chrome（footer/date/slide号）与 PDF 导出逐页可核对。

## 0. 强制执行协议（最高优先级，先于一切）

1. **第一个动作必须是准备**：运行 `run.py prepare`。它读取 `/input/case.json` 与任务文件，探查模板/材料，**立即写出 `result.json` 骨架**（`case_id` + 全部 `output_contract` 字段，`status=in_progress`）。若准备失败，立刻手写同样的骨架；**任何中断点交付目录里都必须有合法 `result.json`**。
2. **抄契约**：最终 `result.json` 必须保留 `case_id` + `output_contract` 的全部原字段名（值可为路径/摘要/结构化对象，不能缺字段；null 必须有原因）。
3. **广度优先**：先打通 `prepare → outline → deliver → 渲染/finalize`，拿到完整低配产物；再回头改内容。严禁在单页措辞上打磨到全链路未通。
4. **自熔断**：平台预算 64 请求 / 900 秒 / 单响应 16384 token。自设 **48 请求 / 700 秒**；接近时停止可选工作（gain/额外精修），直接收口并如实写状态。
5. **写盘自检**：最后一次 `run.py deliver/finalize` 会自动校验 `result.json`、契约字段、slides/rule/audit 长度与状态一致性（`check_result_v3`），以退出码与输出为准。不要手改坏 JSON；不要删除 `slides`、`template_rule_map`、`page_audit`、`contract_fields`。
6. **状态四级诚实**：`complete` / `partial` / `failed` / `blocked`；只有核心链路（可打开 deck + 真实 PDF 页数一致 + 页数符合约束 + 目标模板继承/编辑保留 + 契约字段齐 + 无阻断失败）成立才 `complete`；咨询性发现（个别证据/备注/时长/字体替换）只进 warnings，不降级。失败也要留合法 `result.json` 并写明原因。

**成功判据（按此自查）**：`/app/output/result.json` 的 `status` 为 `complete`，`verification.blocking` 为空，`slides` 每页有主张/要点/备注/证据，`page_audit` 覆盖六要素，`template_rule_map` 覆盖每页，`rendered_preview` 是真实 PDF，`contract_coverage.null=0`（或有说明）。

## 1. 五步主流程（核心 ≤8 次请求）

**Step 1 — 准备（1 次）**
```bash
python3 /skills/weekly-skill/scripts/run.py prepare \
  --input /input/case.json --workdir /app/work --output-dir /app/output
```
产出：`case_brief.md`、`template_brief.md`、`materials_index.json`、`template_manifest.json`、`result.json` 骨架；生成/适配路径还会产出 `auto_outline.json`（角色序+草稿）与 `evidence_candidates.json`（按 problem/method/result/limitation/conclusion 排序的**逐字**证据候选），并自动挂载有原图的 figure；编辑路径产出 `deck_inventory.json`、`deck_brief.md`、`final_outline.json`，自动探查起始 deck 作为继承模板。
读 `case_brief.md`、`template_brief.md`、`auto_outline.json`、`evidence_candidates.json`，确认 `route`、页数上限、时长、受众、模板、是否已有起始 deck。路由不确定时读 `task.md` 并在下一步显式传 `--route generate|adapt|edit`。

**Step 2 — 写内容计划（2–5 次，核心智力产出）**
生成/适配：把 `auto_outline.json` 复制为 `/app/work/outline.json` 并**重写**为正式内容（不要原样交付草稿）；至少覆盖全部页、逐页主张、3–5 条要点、40–600 字讲稿、逐字证据、可用图表。也可从零写 `outline.json`；字段见 §2 与 `references/content-and-outline.md`。
编辑：读 `final_outline.json` 与 `deck_brief.md`，写 `/app/work/ops.json`（只改任务点名的页），必要时同步 `final_outline.json` 的标题/主张/证据/讲稿。操作见 §4。

**Step 3 — 构建、渲染、压缩结果（1–2 次）**
```bash
python3 /skills/weekly-skill/scripts/run.py deliver \
  --input /input/case.json --workdir /app/work --output-dir /app/output [--route generate|adapt|edit] [--gain]
```
`deliver` 自动：路由→构建/定点编辑→渲染（若运行时能发现 `soffice`/`libreoffice`）→finalize（校验+整册审计）→把完整结果保留为 `result_full.json`、写出紧凑 `result.json`→契约检查。**若输出 `pdf: null` 或 `status: partial` 且原因是渲染缺失**：用运行时 office 工具把 `/app/output/deck.pptx` 转成 PDF 放到 `/app/output/render/deck.pdf`，然后：
```bash
python3 /skills/weekly-skill/scripts/run.py finalize \
  --input /input/case.json --workdir /app/work --output-dir /app/output \
  --pdf /app/output/render/deck.pdf --gain
```
`finalize` 不重建 deck，只完成渲染登记、校验、result 重写与契约检查。**不得伪造 PDF/渲染状态。**

**Step 4 — 读结果、只修一轮（1–2 次）**
读 `result.json` 的 `status`、`status_reasons`、`warnings`、`verification.blocking/advisory`、`page_audit`（六要素）、`requirements`、每页 `acceptance`。
- **阻断项**（`status=partial`）：渲染缺失/页数不符、页数不符约束、目标模板未继承/未保留、契约字段缺失、deck 打不开、图表数据与 outline 不符 → 立即修。
- **咨询项**（warn）：个别证据定位页不符、数字未绑定、图表缺 `source_loc`、备注偏短、时长估计偏低、字体替换 → 尽量修；**不要为追求零 warn 拖到超时**。
- 只做一轮定点修复：改 outline/ops → 重跑 `deliver`/`finalize`；不要反复整册重构。

**Step 5 — 基线对照（可选，≤1 次，预算允许时）**
`finalize --gain` 或 `run.py gain` 会用**同模板、同 builder、同渲染器**把论文段落做成朴素基线，比较页数约束、主张式标题页、证据页、备注页、图数、溢出页等，写 `gain_report.json` 并嵌入 `result.json.gain`。它**不是平台基础 Agent 对照**，不得当作官方增益/分数；没有时间可跳过（`gain: null`，不影响交付）。

## 2. 内容与页法（把“好”写进 outline）

**页序**：按贡献排，不按章节搬运：标题 → 问题/缺口 → 方法（1–2 页）→ 结果（1–2 页，数字/图/表）→ 限制/边界 → 结论/继续追问。页数严格等于 `target_slides`（有 `max_slides` 时不得超）；超页先砍方法细节，不砍结果与限制；不足时补真实有来源的页，禁止填充页。受众/时长/语言以 task.md 为准：**本平台题目 task.md 为中文且无明确英文要求时，标题/要点/讲稿默认用中文**（术语可保英文；evidence `quote` 保留原文逐字，`supports`/notes 用中文解释）；task.md/受众明确英语或英文汇报时才用英文。case.json 的英文 instruction 不自动等于“必须英文”；不要中英混杂，固定受众写进标题信息与讲稿语气。

**每页字段**（最小示例；完整 schema 见 `references/content-and-outline.md`）：
```json
{"role":"result","layout_hint":"content","title":"Transformer (big) reaches 41.8 BLEU at lower cost",
 "claim":"On WMT14 En-Fr, the big Transformer sets a single-model SOTA of 41.8 BLEU at a fraction of prior training cost.",
 "bullets":[{"text":"41.8 BLEU on WMT14 En-Fr (Table 2)","level":0},
            {"text":"Single-model SOTA at lower training cost","level":0}],
 "evidence":[{"type":"quote","locator":"Abstract, p.1","page":1,
              "quote":"Our model establishes a new single-model state-of-the-art BLEU score of 41.8","supports":"headline BLEU"}],
 "notes":"承上：上一页给出架构…；强调：41.8 是单模型 SOTA，不是集成结果…；预判：训练成本如何比较？",
 "figures":[],"tables":[],"charts":[]}
```
**硬规则**：
- **内容丰度（与基础 Agent 对照时尤其重要）**：只用文字+1 张图会明显吃亏。源文支持时，全稿尽量用足 **2–4 个高质量 exhibit**（原图、native 表或 native 图；结果页至少 1 个表/图承载数字）；证据不要每页只放 1 条泛引文——**内容页尽量 2–4 条**（每个关键数字/图/表/主张各有逐字 quote+locator），8 页稿常见 20–60 条，覆盖优先、准确优先；`auto_outline` 挂载的多张原图可保留，源文有数值表/多组数据时按 §2 图表规则建 native table/chart（不要因为麻烦退回纯 bullet；不要把整表所有行/列搬上去）。讲稿不要复制 auto 草稿；每页写针对本页的 40–600 字符（10 分钟 8 页优先 350–600/页），覆盖数字、证据强度与预判追问，不写 30k 逐字长稿，也不要两句了事。
- `title` 是**可证伪/可追问的主张**（≤60 字符/字），不要“Results/方法/讨论”这类标签；`claim` 写完整结论句。`run.py` 会把泛化标题/超量 bullets 自动纠正并记入 `content_lint.json`；但正式内容必须你自己写。
- **bullets ≤5 条**、每条尽量 ≤40 字符/字；正文总长 ≤420 字符；正文 ≥14pt（由 builder 容量阶梯保证）；放不下就删次要要点或拆页，禁止硬塞/缩到不可读。
- **notes 每页 40–600 字符**、三段式：①承上/过渡；②本页强调点、证据强度与数字（逐字）；③预判追问/回答。不得复述页面 bullet；不要写逐字长稿（讲稿是提示与逻辑，时间按 D/N 分配，长汇报取上限）；目标时长下偏短时补实质内容，不要靠堆页面字。
- **evidence 每页 ≥1 条**（标题页也要）：`quote` 必须是材料**逐字**子句（不能改写/取整/换算），`locator` 写 `Abstract, p.1`、`Table 2, p.8`、`Section 3.2, p.5` 等；`page` 写对，否则会触发 warn。数字（含表格/图表数据）必须能在引用页/证据/材料中找到；找不到就删或改证据，不能编。`auto_outline` 的草稿证据/page 只是候选，逐条核对后再用。
- **图表三态**：①源有**原始图片**（如 Figure 1）→用 `figures` 引用 `auto_outline` 里的原图路径/`evidence_candidates.figure_candidates`，`caption`+`source_loc` 必填，不重绘、不占位；②源有**数值表**→用 native `tables`（`rows` 真实值，caption+source_loc）；只把行数据放 bullet 会丢“图表与数据”检查；③源有**多组数值**→native `charts`（`categories`/`series`/`chart_kind`，值逐字一致，caption+source_loc）。**禁止假曲线、编造数值、占位图；读不到就写限制/不配图。**
- **标题页**：论文标题 + 一行场合/受众/时长信息（可作 `subtitle` 或 1 条 bullet）；至少 1 条标题/贡献证据；不要用整段摘要。**结论页**：回扣主线、区分“论文证明的”与“讲者推断的”，不引入新事实；证据落在结果/摘要。
- **限制页**：只写材料支持或明确标注为讲者推断的限制；没有明确 limitations 时如实写“作者未展开/讲者推断”，不要编造作者结论。
- **适配（adapt）**：源 deck 的事实、原图、表格、图表数值、备注优先保留；缺失处补论文证据；按目标模板重排，页数按 case 约束增补/删减，不丢关键结果；源 deck 的母版/主题**绝不能**复制进目标模板。
- **编辑（edit）**：只改任务点名的页/项；未点名页与母版/版式/主题保持字节不变；改数字先核对证据；新增页/表/图按 ops schema；详见 §4。
- **不使用隐藏案例假设**；不声称官方/榜单分数；不编造“base Agent 对比”；`gain` 只标为确定性段落搬运代理。

## 2b. 模板/格式适配硬规则（本技能重点）

- **真实继承**：用目标 manifest 的版式，`build_deck` 通过 `add_slide(target_layout)` 建页并填真实占位符；目标 master/layout/theme 部件必须保留（`template_rule_map[].inheritance=real` 或 `real_plus_textbox_fallback`，后者需 rationale 说明缺槽位）。禁止把截图/整页图片当背景、禁止复制源模板的 master/theme、禁止伪造“已套模板”。
- **逐页 rule map**：`template_rule_map[]` 每页含 `template_layout`、`placeholders_used`、`template_original`（layout 占位符/主题字体/主题色/基字号/chrome）、`applied`（实际布局/字号/字体颜色策略/图 fit/视觉计数）、`rationale`、`inheritance`；字体/颜色/版式三组映射在 `font_color_layout_mapping`。这些由 `run.py` 自动从真实 deck+manifest 生成；你只需确保选对布局/内容，不要手编。
- **源迁移（adapt）**：源 deck 的标题/主张/要点/备注/原图/表格/图表值/证据优先保留；目标页数不足时增加真实结果/限制页，超页先砍方法细节；源 chart 的 categories/series 值逐字一致，caption/source_loc 补全；源图缺失/不支持类型保留原图或写限制；源样式不复用。`page_deviations` 记录源→成品变化。
- **格式与几何**：字号沿模板阶梯、正文不低于 effective floor（默认 14pt，密模板按 template base 下降）；图片 contain-fit 不变形；图表/表格不重叠、不越界、不遮正文；长标题/多行正文有界收缩；页脚/日期/页码按目标 sample-slide chrome 继承（没有就不发明）；全册布局/字号/图注/页码一致；PDF 页数/标题/图片/占位提示逐页核对。
- **编辑保留（edit）**：同设计/同文件 + 局部修改时，只改点名页/项；未点名页、母版/版式/主题、其它 ZIP 部件保持字节不变；`result.edit_log` 写明 preserved/edited/created/touched parts/ops/versions/diff；跨页重排/批量改版/迁新模板走 adapt，不要用 edit 模拟。
- **图表/表格数据门**：native table rows 与 native chart categories/series 必须与 outline 一致、与源值逐字一致；`verify_deck.py` 会比对存储值、数字 token 与 caption/source_loc；不一致就不能 `complete`。图表类型不支持时保留原图/写限制，不画假曲线。
- **标题/内容语言与证据**：同 §2 的丰度与语言规则；`evidence` quote 保留原文逐字（英文论文可中文讲稿 + 英文 quote），`supports`/notes 用目标语言；表格/图表/数字/图注都要有可核验出处。

## 3. 结果与校验（评分器读什么）

`result.json`（紧凑，目标 <150KB）核心字段：
- `status` / `status_reasons` / `warnings` / `route` / `case_id` / `title` / `deck`；
- **`slides[]`**：每页 `no/role/layout/title/claim/bullets/notes/evidence/figures/tables/charts/visuals/acceptance/verification_status/page_audit_overall/template_rule`；
- **`template_rule_map[]`**：逐页 `template_layout`、`placeholders_used`、`template_original`（版式/占位符/主题字体/主题色/基字号/chrome）、`applied`、`rationale`、`inheritance`；
- **`font_color_layout_mapping`**：字体/颜色/版式三组 `template_value→applied→rationale`；
- **`page_audit[]`**：六要素（主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染）逐页 pass/warn/fail；
- **`verification`**：`blocking`/`advisory`/`information`、逐页检查摘要；`requirements`（页数/时长/六要素/渲染检查）；`coverage`；`render`；`template`；`sources`；`edit_log`（编辑轮）；`gain`；`contract_fields`/`contract_coverage`；以及**顶层镜像的每个 `output_contract` 字段**。完整版在 `result_full.json`，不要只交完整版或删掉紧凑版。
- 评分面：`page_audit` 六要素对应完整性/可核验性；`template_rule_map`/`font_color_layout_mapping` 对应模板真实继承与格式适配；`slides[].evidence`/验收检查对应证据与数据可核验；`render`/PDF 页面校验对应导出不塌版；`edit_log` 对应“改了什么、保留了什么”；`gain` 对应“使用增益可验证”；`verification` 分层对应可靠性。**warn 不降级，但实际质量由页面与证据决定。**

`run.py` 末尾的 `check_result_v3.py` 校验核心结构、契约字段、slides/rule/audit 长度与状态一致性。若它报 error，按输出修复；不要忽略。

## 4. 路由与编辑

| 输入 | 路由 | 做法 |
|---|---|---|
| 目标模板 + 论文/材料，无起始 deck | **generate** | `prepare` → 改 `outline.json` → `deliver --route generate` |
| 目标模板 + 起始 deck，母版/版式/主题不同；或同设计但任务明确要 adapt/migrate/reformat/迁移/重排 | **adapt** | `prepare`（自动抽取源 deck 到 `auto_outline`）→ 改成 `outline.json` → `deliver --route adapt`（重建到目标，不保留源样式） |
| 起始 deck 已用目标/同一设计，任务只改某些页（retitle/replace/leave untouched/add chart/局部修改）；或无目标模板的局部修改 | **edit** | `prepare`（inspect 出 `final_outline.json`）→ 写 `ops.json` → `deliver --route edit`（未点名页/母版字节保留） |
> 路由 hinted 在 `case-parsed.json.route_evidence`；不确定时读 `task.md` 后在 `deliver` 显式传 `--route`。case 的数字约束优先于关键词。同设计但 `adapt` 字样必须走 adapt；同设计 + 局部编辑走 edit。

**编辑 ops 最小示例**（完整见 `references/routes-and-edit.md`；也可用 `inspect_deck.py` 查 shape_id）：
```json
{"ops":[
 {"op":"set_title","slide":2,"title":"Recurrence blocks parallel training"},
 {"op":"replace_text","slide":2,"target":"body","bullets":[{"text":"…","level":0}]},
 {"op":"set_notes","slide":2,"notes":"…"},
 {"op":"add_slide","after":3,"role":"figure","title":"…","claim":"…","bullets":[],"charts":[{...}],"evidence":[{...}]}
]}
```
每个 op 的 `slide` 用 1 起始的最终页序；`set_text/replace_text/set_title/set_notes/replace_image/add_image/add_table/add_chart/add_slide/delete_slide/reorder/replace_text_global` 见参考。`deliver --route edit` 自动产出 `edit_log`（preserved/edited/created/touched parts + ops + versions/diff），未改页/母版保留可核验。

## 5. 失败处理与预算

| 情形 | 处置 |
|---|---|
| `prepare` 失败 | 手写 `result.json` 骨架（case_id+contract 字段+in_progress）；读 `case_brief`/`task.md` 后重试/走 `run.py` 的最小路径；保留失败原因 |
| `deliver` 后 `pdf:null` | 用运行时 office 转换得到 `/app/output/render/deck.pdf`，再 `run.py finalize --pdf …`；绝不伪造 PDF/渲染 |
| 无 office/LibreOffice | `status=partial` + `uncertainty` 写明；保留可编辑 pptx、valid result；不得假预览 |
| 构建/编辑报错 | 读 stderr 与 `build.log`/`edit_report.json`；只改对应页/op 重跑一次；保留合法 result |
| 页数超限/不足 | 改 outline 角色序/删增真实页；不要改 case 约束；`run.py` lint 会告警并记录 |
| 个别证据/page 不符 | 改 locator/page 或换逐字 quote；不能编造；修一轮即可 |
| 讲稿偏短/时长 warn | 增补实质讲稿（承上/强调/预判），不要堆页面字；这是咨询项 |
| 缺 ops / 缺 edit 目标 | 先 `inspect_deck` 或读 `final_outline` 定位实际页/shape；缺 ops 不会产出 deck |
| 预算将尽 | 立即跑 `run.py deliver` 或 `finalize --pdf` 收口；停在 `in_progress` 最差；宁可 `partial` 完整交付 |

**核心命令速查**：
```bash
D="python3 /skills/weekly-skill/scripts/run.py"
$D prepare  --input /input/case.json --workdir /app/work --output-dir /app/output
$D deliver  --input /input/case.json --workdir /app/work --output-dir /app/output [--route ...] [--gain]
$D finalize --input /input/case.json --workdir /app/work --output-dir /app/output --pdf /app/output/render/deck.pdf --gain
$D gain     --input /input/case.json --workdir /app/work --output-dir /app/output
$D selfcheck
```
`--gain` 可选；若已 `deliver` 且预算够，可在 `finalize` 加 `--gain`。脚本、模板/材料路径由 `run.py` 自动探查，通常不必手传。

## 6. 交付自查

- [ ] `result.json` 存在、合法、`case_id` + 全部 contract 字段、`slides` 覆盖每页、`template_rule_map` 覆盖每页、`page_audit` 六要素覆盖每页
- [ ] 每页有主张式标题、≤5 要点、≥1 逐字证据（locator+page 对）、40–600 字三段式讲稿；正文 ≤420 字符；数字/图表数据有出处
- [ ] 原图/原生表/原生图至少按材料情况使用；caption+source_loc 齐；无假数据/占位图/假曲线
- [ ] 目标模板真实继承（adapt/generate）或起始页/母版保留（edit）；`template_rule_map`/`font_color_layout_mapping` 可核验；`edit_log` 记录保留/修改
- [ ] 真实 PDF 存在且页数一致；`render`/`status` 如实；`verification.blocking` 为空；`page_audit` 无阻断 fail
- [ ] `status=complete`（或如实 partial/failed 且写原因）；`contract_coverage.null=0`（或有 null_reasons）；`check_result_v3` 无 error
- [ ] 没有编造官方分/隐藏案例/base Agent 对照；`gain` 明确标注为确定性代理；GitHub 公开链接可访问

## 7. 参考文件（按需读）

- `references/content-and-outline.md`：页法、受众、主张/证据/讲稿/图表 schema、常见反例与修订示例
- `references/routes-and-edit.md`：三路由判据、源 deck 抽取、编辑 op 全表、保留/版本语义
- `references/result-and-failure.md`：紧凑 result 字段字典、状态与阻断/咨询、合同映射、失败恢复、命令/预算
- `references/engine-internals.md`：模板 manifest/角色映射、容量阶梯、数据绑定、verify/check 代码与渲染检查（排障时读）

只在需要时读参考；主流程与硬规则以本文件为准。内容判断留在你手里，引擎负责可编辑落盘、继承、数据绑定与逐页可核验。
