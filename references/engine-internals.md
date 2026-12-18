# 引擎与排障细节（v3）

只在需要理解/排障时读。主流程用 `scripts/run.py`，不要逐脚本手工拼装；旧式分步命令仍可用，但结果优先面由 `run.py` 维护。

## 1. 脚本地图

| 脚本 | 作用 |
|---|---|
| `run.py` | 单命令编排：prepare / deliver / finalize / gain / selfcheck（推荐唯一入口） |
| `intake.py` | 读 case/task、路由证据、材料、模板 manifest、输出 result 骨架、源 deck 抽取 |
| `auto_outline.py` | 生成草稿 outline、逐字证据候选、原图挂载、角色序 |
| `build_deck.py` | 用目标模板真实布局/占位符/主题构建；原生表/图；容量阶梯；备注；assembly report |
| `edit_deck.py` | 定点编辑；源文件不改；未触碰 ZIP 部件原字节合并；edit_report/versions/diff |
| `inspect_deck.py` | 起始 deck 清单/标题/正文/备注/形状；写 final_outline 骨架 |
| `analyze_template.py` | 模板 manifest：masters/layouts/placeholders/theme/字体阶梯/角色映射/chrome/floors |
| `verify_deck.py` | 逐页证据/数字/备注/图表数据/模板保留/渲染/约束审计（verification.json） |
| `check_deck.py` | 整册版式/模板/字体/颜色/图片/PDF 审计（consistency_scan.json） |
| `finalize_result.py` | 汇总 result_full、契约字段映射、证据/notes/页差/版本、渲染登记 |
| `compact_result.py` | 从 full 构建紧凑 result.json（slides/rule map/audit/verification/contracts/gain） |
| `check_result_v3.py` | 校验紧凑 result 结构/契约/状态一致性 |
| `gain_audit.py` | 同运行段落搬运基线对比（gain_report.json） |
| `render_preview.py` | 尽力用 soffice/libreoffice 导 PDF/PNG，并登记/检查 PDF |
| `extract_deck.py` | 源 deck 抽取（标题/正文/表格/图表/图/备注/[evidence]） |
| `parse_sources.py` | PDF/docx/md/txt 文本、章节、图表 caption、嵌入图、页渲染 |
| `page_diff.py` | 源/计划 vs 成品逐页差异 |
| `core.py` / `pptx_common.py` | 常量/工具/证据匹配/文本/形状/模板安全 |
| `scripts/` 外 | `references/` 细则、`examples/` 示例、README/SUBMISSION/VALIDATION/worklog |

## 2. 模板 manifest 与真实继承

`analyze_template.py` 写 `template_manifest.json`：
- `template`: path/sha/slide_size/sample slide count；
- `masters`: 标题/正文/其他字号阶梯（level→pt）；
- `layouts[]`: name/index/master/placeholders（idx,type,kind,name,geometry_in）/counts/suggested_roles；
- `role_mapping`/`role_preferred`/`role_preferred_safe`: 角色→布局推荐（safe 排除 picture 占位符）；
- `theme`: 主 theme 的色彩（dk/lt/accent/hlink）与 major/minor 字体（latin/ea/cs）；
- `declared_fonts`、`chrome`（footer/date/slide_number）、`anomalies`、`readability_floors_pt`、`text_style_ladders_pt`。

builder 用 `slides.add_slide(target_layout)` 建页，填真实占位符，继承主题；不在 run 级写字体/颜色；字号只沿模板阶梯收缩到 floor（默认 title 20/body 14/caption 10，`effective=min(default, template base)`）。模板自带 sample slides 先移除；sample 的 footer/date/slide-number chrome 会被记录并在成品重放（没有就不发明）。源 deck 的模板在 adapt 中不进入成品；edit 只动目标页并保留原母版/版式/主题。

## 3. 内容装配规则

- 图片 contain-fit、不拉伸；原图可用 `figures[].image`/`paper_ref/caption/source_loc/page`；缺图不造占位。
- 表格为 native table；`rows`/`csv`；首行 header；字号不低于表 floor；caption/source_loc；数据与 outline 对比。
- 图表为 native chart（`column/bar/line/pie/doughnut/area`）；categories/series 按索引对齐；值逐字；caption/source_loc；密集图自动隐藏数据标签（assembly report 记录）；不支持类型保留原图/记录限制。
- 文字容量：标题/正文/辅助文字按模板阶梯；`fit` 记录 base/final pt、溢出/裁剪/needs_split；不静默删证据；放不下 → 删次要 bullet/拆页/移讲稿。
- 自动修复：picture-placeholder 安全选择、图上表下/正文分区、缺标题 fallback 文本框、caption/source 文本框等，`assembly_report.adaptations` 记录。

## 4. 验证代码与含义

`verify_deck.py`（`verification.json`）：`deck_open`、`slide_count_*`、`evidence_map_present`、`slide_evidence`（每页）、`evidence_*`（quote 找到/页不符）、`numeric_tokens_*`（supported/unsupported）、`notes_all_slides`、`image_geometry`、`table_data`/`chart_data`（存储值 vs outline）、`template_preservation`、`render_preview`、`constraint/time`、`route`。`slide_checks[]` 每页含 title/notes/evidence/numeric/notes_overlap/bullets/visual 期望与实际/table_data/chart_data。
`check_deck.py`（`consistency_scan.json`）主要 code：
- 版式/容量：`OVERFLOW_EST`、`OVERFLOW_AUX`、`MISSING_TITLE`、`MISSING_NOTES`、`TITLE_TOO_LONG`、`PAGE_TOO_DENSE`、`IMAGE_DISTORTION`、`TABLE_*`、`SHAPE_OFF_SLIDE`；
- 字体/颜色：`FONT_SIZE_FLOOR`、`FONT_OVERRIDE`、`COLOR_OVERRIDE`、`BULLET_FONT_OVERRIDE`、`THEME_FONT_NOT_IN_PDF`；
- 模板/编辑：`LAYOUT_NOT_IN_TEMPLATE`、`MISSING_TARGET_LAYOUT`、`EXTRA_LAYOUT/MASTER`、`THEME_MISMATCH`、`SLIDE_SIZE_MISMATCH`、`TEMPLATE_PART_MISSING/MODIFIED`、`TITLE_POSITION_DRIFT`、`FOOTER_NOT_INHERITED`、`SLIDENUM_NOT_INHERITED`、编辑保留类；
- PDF：`PDF_PAGE_MISMATCH`、`PDF_PLACEHOLDER_PROMPT`、`PDF_IMAGES_MISSING`、`PDF_IMAGE_COUNT_DIFF`（只为“PDF 图片少于 deck”告警；模板自带/矢量图多出的图不误报）、`PDF_TITLE_MISSING`、`PDF_EMPTY_PAGE`。
`compact_result.py` 把 blocking 与 advisory 分层：核心阻断（deck 打不开/无 PDF/页数不符/模板未保留/图表数据不符等）→ partial；讨论/咨询项 → warnings；详见 result-and-failure。

## 5. 渲染与 PDF

- `render_preview.py` 优先 `soffice`/`libreoffice`；可用 `SOFFICE` 环境变量或 `--soffice`；无则 `no_renderer`；已提供 PDF 时 `--pdf` 登记并做 pypdf 检查（页数/标题/图片/占位提示/字体）。
- `run.py finalize --pdf` / `deliver --pdf` 传入已由 office 工具生成的 PDF；`render_preview` 仍做一致性检查。
- PDF 检查不回写 pptx；只报告。PDF 页数/标题/图片与 deck 不一致 → `render`/audit 记录，`finalize` 状态 partial（如实）。
- PDF 不存在时绝不伪造；输出 `pdf:null`/`status=partial`，写 uncertainty。

## 6. 编辑保留机制

`edit_deck.py` 用 python-pptx 应用 ops，然后在 ZIP 层把未触碰的原部件（slide/master/layout/theme/notes/media/rels 等）原字节合并回去；`edit_report.preservation` 报告 untouched_slides expected/raw-identical、master/layout/theme raw+canonical、missing/extra；`merge` 标记合并。`finalize` 将 `edit_report`/`version_diff` 的摘要写入 `result.json.edit_log`，并做 source→final `page_diff`。源 deck 永不被改写；回滚=重跑 ops；每轮生成 `versions/deck_vN.pptx`。

## 7. 常用命令/标志

```bash
# 推荐：run.py（prepare/deliver/finalize/gain/selfcheck）
# 高级手工（排查/开发）：
python scripts/intake.py --input /input/case.json --workdir /app/work --output-dir /app/output
python scripts/auto_outline.py --workdir /app/work --case /input/case.json --route generate
python scripts/build_deck.py --outline /app/work/outline.json --template TPL --out /app/output/deck.pptx \
  --report /app/work/assembly_report.json --workdir /app/work --manifest /app/work/template_manifest.json
python scripts/verify_deck.py --deck /app/output/deck.pptx --outline /app/work/built_outline.json \
  --workdir /app/work --out /app/output/verification.json --render-report /app/output/render/render-report.json
python scripts/check_deck.py /app/output/deck.pptx --out /app/output/consistency_scan.json \
  --template TPL --manifest /app/work/template_manifest.json --pdf /app/output/render/deck.pdf
python scripts/finalize_result.py --case /input/case.json --deck /app/output/deck.pptx \
  --outline /app/work/built_outline.json --workdir /app/work --output-dir /app/output \
  --render-pdf /app/output/render/deck.pdf
python scripts/compact_result.py --case /input/case.json --workdir /app/work --output-dir /app/output \
  --outline /app/work/built_outline.json --full-result /app/output/result_full.json --route generate
```
`build_deck` 标志：`--template/--outline/--out/--report/--workdir/--manifest/--max-slides/--target-slides/--floor-*`。`edit_deck`：`--deck/--ops/--out/--report/--workdir/--input-dir`。`check_deck`：`--template/--manifest/--pdf/--floor-*`。`gain_audit`：`--case/--workdir/--output-dir/--outline/--route/--template/--final-pdf`。

## 8. 已知边界

- 表格/公式/图表支持取决于源解析；扫描 PDF 无文本层时证据 quote 会 unmatched（写 uncertainty，不编）。
- 不支持 scatter/radar/bubble/stock 等复杂图表原生化；保留原图或记录限制。
- 字体替换取决于评测机；记录 PDF 字体与缺失，不伪造。
- SmartArt/OLE/音频不迁移（edit/adapt 记录限制）。
- 不重算统计/显著性、不重绘原图数据图；只做来源可核验的编辑与呈现。
- `gain` 是确定性代理；官方 A/B 由平台运行；不得声称隐藏案例或官方分。

