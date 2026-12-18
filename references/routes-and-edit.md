# 路由、适配与定点编辑（v3 细则）

## 1. 路由判定

| 输入与措辞 | 路由 | 产物与做法 |
|---|---|---|
| 目标模板 + 论文/材料，无起始 deck | **generate** | 改 `auto_outline`/写 `outline.json` → `run.py deliver --route generate`；builder 在目标模板上建页 |
| 目标模板 + 起始 deck，母版/版式/主题不同 | **adapt** | `prepare` 抽取源 deck 到 `auto_outline.json`/`outline_from_deck.json`；改 `outline.json` → `deliver --route adapt`；重建到目标，不复制源样式 |
| 目标模板 + 起始 deck 同设计，但任务明确说 adapt/migrate/reformat/迁移/重排/套新模板 | **adapt** | 同上；不要因为设计相同就误走 edit |
| 起始 deck 已用目标/同一设计，任务只改部分页/项（retitle/replace/leave untouched/add chart/compress/expand/换受众/换语言/局部修改）；或无目标模板的局部修改 | **edit** | 写 `ops.json`（+ `final_outline.json`）→ `deliver --route edit`；未点名页与母版字节保留 |
| 目标模板 + 起始 deck 同设计，任务同时要求重排+局部改 | 视主指令 | 明确迁移/重排走 adapt；明确只改几页走 edit；不确定时在 `task.md` 找措辞并在 outline `decisions` 记录 |

`intake` 在 `case-parsed.json` 记录 `route_hint`、`route_evidence`（模板关系、迁移词、局部编辑词）；`run.py` 默认用该 hint，`--route` 可覆盖。case 的数字约束（页数、时长）优先于关键词。**目标模板是唯一视觉风格源**（除 edit 保留源设计）。如果目标模板与起始 deck 是同一文件/同一设计且只局部改，不要整体重建。

## 2. adapt（迁移/套模板）

1. `prepare` 生成 `outline_from_deck.json`、`source_deck_content.json`、`source_assets/`、`template_manifest.json`。`auto_outline.json` 会按源内容+目标页数补页/挂证据；它只是草稿。
2. 读源内容：标题/要点/备注/图/表/图表。保留源事实、原图、表格与图表数值；缺失的 claim/evidence/notes 用论文/材料补；目标页数不足时增加真实结果/限制页；超页时按贡献取舍。
3. 源 deck 的 master/layout/theme 不进入最终文件；所有页用目标模板真实布局；源图表类型不支持时保留源图并注明；源图缺失不要造。
4. 目标页数、受众、时长、语言以 case/task 为准；源内容顺序可重排为主贡献序。
5. `deliver --route adapt` 会记录 source→final `page_deviations`、版本记录、target 继承/保留。`template_rule_map` 应逐页显示目标布局/占位符/主题，不是源布局。

## 3. edit（定点编辑）

`prepare` 会运行 `inspect_deck` 写出 `deck_inventory.json`、`deck_brief.md`、`final_outline.json`；若没有目标模板，还会用起始 deck 生成 `template_manifest.json`，供 rule_map/字体映射使用。

流程：读 `final_outline.json` 与 `deck_brief.md` → 写 `/app/work/ops.json` → `run.py deliver --route edit`。`edit_deck.py` 从源 deck 生成新 deck，**不修改源文件**；把未触碰的原 ZIP 部件字节合并回去；母版/版式/主题与未改页保持原样。

- `slide` 是**操作时点**的 1-based 页序；`add_slide`/`delete_slide`/`move_slide` 会改变后续索引，建议按顺序计算。
- `target`: `title` / `body`（最大正文占位符，默认）/ `subtitle` / `picture` / `idx:N` / `shape_id:N` / 字面形状名。先用 `inspect_deck` 看 `deck_inventory.json`/`deck_brief.md`。
- 只改任务点名的页；`final_outline.json` 记录最终页序/标题/claim/证据/讲稿（未改页也保留），`edit_log` 会列出 preserved/edited/created/touched parts、ops、versions、diff。
- 改数字前先核对 evidence quote；改数字/事实需在 ops/最终 outline 提供新证据；不要凭空改数。
- 增/删/重排页时，同步更新 `final_outline.json` 的页序/内容，否则 verification/page gold 与 deck 会错位。

### 常用操作

```json
{"op":"set_title","slide":2,"title":"Recurrence blocks parallel training"}
```
```json
{"op":"replace_text","slide":2,"target":"body",
 "bullets":[{"text":"RNN/LSTM process positions sequentially","level":0},
            {"text":"Parallelization within examples is precluded","level":0}]}
```
```json
{"op":"set_notes","slide":2,"notes":"承上：…；强调：…；预判：…"}
```
```json
{"op":"find_replace","slide":2,"target":"body","find":"old","replace":"new","count":1}
```
`replace_bullets`/`set_bullets` 同义；`append_bullets`；`delete_slide`（`slide`）；`move_slide`（`from`,`to`）；`duplicate_slide`（`slide`，克隆到末尾）；`replace_text_global` 等见 `deck_inventory`/脚本。

### 添加页（add_slide）

```json
{"op":"add_slide","after":3,"role":"result",
 "title":"Recall rises from 61% to 78%",
 "claim":"The intervention raises week-four recall at the same total review time.",
 "bullets":[{"text":"Recall 61% → 78% (p.5)","level":0}],
 "tables":[{"caption":"Recall values from the source table.","source_loc":"Table 2, p.5",
            "rows":[["Schedule","Week-four recall"],["Fixed","61%"],["SweetSpot","78%"]]}],
 "evidence":[{"type":"quote","locator":"Table 2, p.5","page":5,"quote":"Recall rose from 61% to 78%"}],
 "notes":"…"}
```
`after` 是插入点（当前页数=末尾）；builder 按 role/内容选模板布局；`add_slide` 支持 `charts`（同 outline schema，真实 categories/series/caption/source_loc/evidence）。新增页的母版/版式/主题仍是原模板；不要用它绕过整体重排（那是 adapt）。

### 图片/图表编辑

```json
{"op":"insert_image","slide":2,"image":"/app/work/figures/fig.png",
 "rect_in":[0.8,1.6,5.0,3.8],"caption":"Figure 2: … (p.4)","source_loc":"Figure 2, p.4"}
```
```json
{"op":"replace_image","slide":4,"target":"picture","image":"/app/work/figures/new.png",
 "caption":"Figure 3: … (p.5)","source_loc":"Figure 3, p.5"}
```
图片 contain-fit、不拉伸；矩形与正文重叠会告警，换空形状/分开；替换图时清理旧 caption；PICTURE 占位符在部分渲染器会显示提示，优先用空形状+自由图片或验证过再使用。`add_chart` 可挂 native chart（同 outline `charts`）；源图表类型不支持时保留图片，不造数据。

### 常见错误

- 用整体重建来做局部编辑（破坏未改页字节）；应该 adapt 的却走 edit（源样式残留）；改数字先核对 evidence；忘记更新 final_outline；add_slide 后索引算错；母版/版式/主题被改动；把图压到正文上；只改 outline 没写 notes 到 deck（`set_notes`/`add_slide.notes`）。

### 编辑产物与证据

`edit_report.json` 含 `ops_log`、before/after 页数、`touched_slides`/`created_slides`/`deleted_slides`、`preservation`（未动页/母版/版式/主题 raw/canonical 保留）、`merge`、`version_diff`。`result.json.edit_log` 汇总这些；`version_records` 记录源/成品 hash；`page_deviations` 列源→成品变化。未改页/母版/主题的保留是“改了什么、保留了什么”的可核验证据。
