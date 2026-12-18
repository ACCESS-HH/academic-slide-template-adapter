# result.json、状态与失败恢复（v3 细则）

## 1. 文件角色

- `/app/output/result.json`：**主结果**，紧凑、可读、自我包含；评分器首先读它。
- `/app/output/result_full.json`：finalize 的完整调试面（含全量 manifest/证据/审计）；排障用，不替代主结果。
- `/app/output/deck.pptx`、`render/deck.pdf`（+PNG）：实际交付。`evidence_map.json`、`speaker_notes.md`、`page_gold_standard.json`、`page_diff.json`、`consistency_scan.json`、`template_manifest.json`、`layout_mapping.json`、`verification.json`、`change_log.json`、`versions/` 等作为可核验附件存在，result 引用其路径/摘要。
- `run.py` 自动维护 result；**不要删除** `slides`/`template_rule_map`/`page_audit`/`verification`/`contract_fields`。

## 2. 主结果字段（compact v3）

| 字段 | 内容 |
|---|---|
| `schema`/`generated_at`/`case_id`/`route`/`title` | 身份与路由 |
| `status`/`status_label`/`status_reasons` | `complete`/`partial`/`failed`/`blocked` + 阻断原因 |
| `deck` | 路径、页数、sha256、可读性 |
| **`slides[]`** | 每页 `no/role/layout/title/claim/bullets/notes/evidence/evidence_status/figures/tables/charts/visuals/notes_overlap_jaccard/numeric_unsupported/table_data/chart_data/acceptance/verification_status/page_audit_overall/template_rule` |
| **`template_rule_map[]`** | 逐页 `template_layout`/`placeholders_used`/`template_original`（layout placeholders、theme fonts/colors、title/body base pt、chrome）/`applied`（实际布局、字号、字体/颜色策略、图 fit、视觉/备注计数）/`rationale`/`inheritance` |
| **`font_color_layout_mapping`** | `fonts`/`colors`/`layout` 三组 `template_value→applied→rationale` + inheritance |
| **`page_audit[]`** | 每页六要素：`main_line`（主张式标题）、`page_structure`（标题/正文/图结构、密度/溢出）、`visual_citations`（图/表/图 data 与 caption/source_loc）、`speaking_logic`（备注与讲稿）、`template_constraints`（真实继承/保留）、`export_rendering`（PDF 页/提示/图片）；每项 pass/warn/fail + note |
| `coverage` | 页角色直方图、证据/备注/视觉页数、六要素 pass/warn/fail 统计 |
| `requirements` | 页数目标/最大/最小、时长、备注估计、模板、渲染、六要素；`checks` 列表与 `status` |
| `verification` | `overall`、`blocking`（阻断 fail）、`advisory`（warn/fail 咨询）、`information`、逐页检查摘要、`summary`/`constraints` |
| `render` | 真实 PDF 路径、页数、page_count_match、字体/渲染 issues |
| `template` | 模板路径/sha、页尺寸、版式列表、主题字体/色彩、floors、继承/保留 |
| `sources`/`source_coverage`/`constraint_audit` | 材料/覆盖/约束审计 |
| `edit_log` | 编辑轮：source_preserving、ops_count/summary、preserved/edited/created/deleted slides、touched parts、versions、diff、merge |
| `version_records`/`page_deviations`/`changes`/`uncertainty`/`warnings`/`null_reasons` | 版本/页差/变更/诚实记录 |
| `gain` | 可选同运行基线摘要（`path`、baseline/final slides、comparison、discriminates、not_claimed）；不是官方 base Agent 对照 |
| `contract_fields`/`contract_coverage`/`output_contract_spec` | 契约字段列表/填充率/字段说明 |
| 顶层镜像的 `output_contract` 字段 | 每个原始字段都有真实值/路径/结构化摘要；null 必须有 `null_reasons` |

## 3. 状态与阻断/咨询

**信息读取优先级**：`path`（真实文件）→ `slides`（每页内容）→ `page_audit`（六要素）→ `template_rule_map`/`font_color_layout_mapping` → `verification`/`requirements` → `edit_log`/`gain`。

**`status=complete` 条件（核心）**：
1. `deck.pptx` 存在且可打开；2. 真实 PDF 存在，页数=deck 页数；3. 页数满足 case 的 target/max/min；4. 目标模板继承/保留（generate/adapt）或 edit 的未改页/母版保留；5. `output_contract` 字段全部有值（或 null 有理由）；6. 无阻断失败（deck 打不开、图表/表格数据与 outline 不符、模板被改、页数不符等）。

**咨询项（只 warn，不降级）**：个别页缺证据/备注、个别证据 page/locator 不符、数字未绑定引用、caption/source_loc 缺失、讲稿偏短/时长估计低、主题字体替换、PDF 图片数差异、少部分六要素 warn。修它们提升质量，但不要为清零拖超时。

**`partial`**：核心项失败但仍有可评 deck（例如渲染缺失、页数不符、模板未继承、某必需字段缺失）；`failed`：没有可评 deck（构建失败/缺 ops/模板不可读）；`blocked`：输入缺失无法开始（模板/材料缺失等）；`status_reasons` 写具体原因。

**`page_audit` 六要素**：`main_line`（主张式标题）、`page_structure`（结构/密度/溢出）、`visual_citations`（视觉/数据出处）、`speaking_logic`（备注/讲稿）、`template_constraints`（继承/版式/字体）、`export_rendering`（渲染/导出）。`overall=fail` 的页面通常对应真实质量缺陷，应修。

## 4. 契约字段映射

`finalize_result.py` 读取 case 的 `output_contract`：按原**字段名**保留，值可为：
- 路径（`editable_pptx`、`rendered_preview`、`speaker_notes` 等）；
- 结构化对象/数组（`slide_evidence_map`、`template_manifest`、`layout_mapping`、`template_inheritance`、`consistency_scan`、`font_audit`、`page_deviations`、`changes`、`uncertainty`）；
- 未识别字段按原值/压缩摘要保留；大值用 `path`+摘要。
- 不能改名字段；未知字段也保留；`case_id` 必须保留；null 写 `null_reasons`。
- 本地 generation 例（12 字段）：`editable_pptx, slide_evidence_map, speaker_notes, rendered_preview, template_manifest, layout_mapping, template_inheritance, consistency_scan, font_audit, page_deviations, uncertainty, changes`。其他 case 可能不同；以 case 为准。

## 5. 命令、渲染与预算

```bash
D="python3 /skills/weekly-skill/scripts/run.py"
$D prepare  --input /input/case.json --workdir /app/work --output-dir /app/output
$D deliver  --input /input/case.json --workdir /app/work --output-dir /app/output [--route generate|adapt|edit] [--gain]
$D finalize --input /input/case.json --workdir /app/work --output-dir /app/output --pdf /app/output/render/deck.pdf [--gain]
$D gain     --input /input/case.json --workdir /app/work --output-dir /app/output
$D selfcheck
```
- `deliver` 在运行时能发现 `soffice`/`libreoffice` 时会自动渲染；找不到时 `pdf:null`、`status:partial`。此时用运行时 office 工具把 `deck.pptx` 转成 `/app/output/render/deck.pdf`，再 `finalize --pdf …`。**不要手写/伪造 PDF、页数或渲染状态。**
- `finalize` 不重建 deck；用于外部渲染后收口、重新校验、带 `--gain` 生成基线。
- 预算：64 请求/900 秒；自熔断 48/700；核心 3–6 次命令调用；避免反复整册重建。`run.py` 的 prepare/deliver/finalize 各自输出 JSON 摘要；按摘要行动，不盲跑。
- `run.py deliver` / `finalize` 末尾自动运行 `check_result_v3.py`；它报 error 表示结果结构/契约/状态有硬问题，必须修（通常是缺字段/页数/渲染/模板）。

## 6. 失败恢复

| 现象 | 原因/动作 |
|---|---|
| `prepare` 报 intake 失败 | 读 stderr；确认 `/input/case.json` 可读、材料路径存在；手写 result 骨架；重试 prepare；不要把 `in_progress` 留到结束 |
| 无 `outline.json` / 只有 auto_outline | `deliver` 会用 auto_outline 草稿建低配版；但应改写成 `outline.json` 内容；可先让 deliver 生成完整产物再改 |
| `deliver` 构建失败 | 读 `build_deck` stderr/`work/build.log`；常见：outline 非法、模板路径错、图路径缺失、字体/布局异常；修 outline 后重跑，保留合法 result |
| `deliver` 后 `status=partial`（render missing） | 用 office 工具转 PDF → `finalize --pdf`；不要只交 partial |
| `status=partial`（slide count） | 调整 outline 页数到 target/max；或 case 约束确实无法满足时在 uncertainty 说明；不要改 case |
| `status=partial`（template inheritance） | 读 `template_inheritance.part_comparison`/`missing/extra`；确认没用源模板/错误模板；重建；不要伪造保留 |
| `edit` 报缺 ops / 目标不存在 | 读 `deck_inventory.json`/`deck_brief.md`；target 用 title/body/idx/shape_id/名字；重算 add/delete 后索引；补 ops |
| 证据 found elsewhere / page 不符 | 改 `locator`/`page` 到实际页，或换同页逐字 quote；不要保留错误 locator；修一轮 |
| 数字/图表值未被引用 | 在 evidence 加逐字 quote + page，或从页面/图表删去无出处值；表格/图表 caption 加 source_loc；重 build |
| 讲稿偏短/重叠 | 补三段式讲稿；不要复制 bullet；目标时长长时取 40–600 字上限；不要堆页面字 |
| 无 office/LibreOffice | 保留可编辑 pptx + 合法 result；`render.status=no_renderer`、`status=partial`、`uncertainty` 写清；不得造假预览 |
| 预算将尽 | 立即 `deliver` 或 `finalize --pdf`；确保 `result.json` 合法、status 如实、已得产物存在；不启动新整册重构 |
| 视觉问题（溢出/重叠/图片变形） | 看 `page_audit`/`consistency_scan.findings`/`needs_split`；删次要内容或拆页；查图片 aspect；重 build |

## 7. gain 的诚实口径

`gain_report.json` 是**同运行确定性段落搬运基线**（一页一段、无 claim/evidence/notes/图表），用同模板/同 builder/同渲染器比较结构差异（页数约束、主张式标题页、证据页、备注页、图数、溢出页）。它的 `not_claimed` 明确不声称页面审美、科学质量、返工轮次、平台 base Agent 对照或官方分数。官方质量/增益由平台固定案例 base-vs-skill 对照与评审裁定。无时间可跳过；跳过不影响 complete。
