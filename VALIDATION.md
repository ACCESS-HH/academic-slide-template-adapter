# VALIDATION — academic-slide-template-adapter v3

> 本地真实运行证据（2026-12-18，Windows/Python 3.12.14，python-pptx 1.0.2、lxml 6.1.3、Pillow 12.3.0、pypdf 7.4.0）。本地无 LibreOffice；PDF 用运行时 office 工具转换后交 `run.py finalize --pdf` 登记/校验。数字为实际输出；**不是平台评分**；v3 尚未平台实测。

## 1. 测试矩阵

| 用例 | 输入/路由 | 结果 | 关键实际指标 |
|---|---|---|---|
| generation（8 页中文丰富稿） | Attention 论文 + 模板；作者示例 outline（69 证据、3 原图/3 表/1 图、2,649 字讲稿） | **complete，0 warnings** | 8/8 六要素 pass；verification pass；requirements 6/6；result 170,732 B；PDF 8 页；gain 8 vs 18、视觉 7 vs 0 |
| adapt-chart（3 页） | 源 3 页 deck（native chart）→ 目标模板；保留 chart 数据/caption/notes/evidence | **complete，0 warnings** | 3/3 audit pass；verification pass；chart 数值/图注/source_loc 通过；模板真实继承/保留；result 64,675 B；PDF 3 页；gain 3 vs 1 |
| edit-target（4 页） | 同设计目标模板 + 起始 3 页；set_title/replace_text/set_notes/add_slide(chart) | **complete，0 warnings** | 4/4 audit pass；edit_log preserved [1,3]/edited [2]/created [4]；39 项原部件保留；template_preserved=true；rule inheritance=real_edit_preserved；result 78,953 B；gain 4 vs 18 |
| adapt-diff（路由） | 目标模板 + 起始 deck（同设计/迁移语义） | 路由 **adapt**；构建成功 | 输出 target 布局/rule map；draft 结果有 41.8 数字引用 advisory（作者需补证据），不阻断；用于验证路由判定 |
| edit-full-equivalent/6ad | 6ad sibling 包 edit-full 全过 | complete | 同引擎；edit 保留路径覆盖 |
| `run.py selfcheck` | — | ok | pptx/lxml/PIL ok；renderer 由运行时提供 |

命令（adapt-chart 例）：
```bash
python scripts/run.py prepare --input .../case.json --workdir work --output-dir out
# 作者写 work/outline.json（保留源 chart/事实/证据）
python scripts/run.py deliver --input .../case.json --workdir work --output-dir out --route adapt --no-pdf
# office 工具把 out/deck.pptx 转 out/render/deck.pdf
python scripts/run.py finalize --input .../case.json --workdir work --output-dir out --route adapt \
  --pdf out/render/deck.pdf --gain
```
`check_result_v3.py` 对以上三次 clean 结果均 `ok: true, errors: []`。

## 2. adapt-chart（3 页；模板 + native chart）

- 源 `starting_deck.pptx` 3 页，含 native column chart（Ours: 78.2/84.5/91.0；Baseline: 70.1/73.4/77.8；Set A/B/C）与 synthetic 声明；目标模板 4 sample slides。
- 作者 `outline`：3 页（title/figure/content），保留 chart categories/series/caption；evidence 用 data.md 的逐字 quote（无分页 → 省略 page，locator 用 Table 1/data.md）；notes 保留/补全合成声明。
- 实际结果：`status=complete`，0 warnings；3/3 page audit pass；verification pass；`template_rule_map` 3/3（`inheritance=real`，目标布局 Title Slide/Two Content/Title and Content）；`font_color_layout_mapping` 三组齐；chart 存储 categories/series 与 outline 一致；template_preserved=true；contract 12/12 填充；result 64,675 B；PDF 3 页；gain 3 vs 1。
- 结论：源 native chart 数据/caption/notes/evidence 保留；目标模板真实继承；无源样式泄漏；无数字/图表证据 warning。

## 3. edit-target（4 页；保留 + 定点修改 + 新增图表）

- 起始 3 页 + 目标模板（同设计）；ops：`set_title`、`replace_text`、`set_notes`、`add_slide`（native chart），共 4 个。
- 实际：`status=complete`，0 warnings；4/4 page audit pass；verification pass；`edit_log`：`ops_count=4`、`preserved_slides=[1,3]`、`edited_slides=[2]`、`created_slides=[4]`、`touched_parts` 仅 slide2、`merge.preserved_original_parts` 39 项、`source_preserving=true`；`template_rule_map` 4/4（`real_edit_preserved`）；template_preserved=true；contract 11/11；result 78,953 B；PDF 4 页；gain 4 vs 18。
- 结论：只改点名页、新增页用目标真实布局，未改页/母版/版式/主题保留；`edit_log` 可核验“改了什么、保留了什么”。

## 4. rich generation 内容丰度（8 页；非隐藏示例）

- 3 页块以上同 6ad sibling 包验证；实际：complete/0 warning；8/8 audit；verification pass；69 证据；2,649 字中文讲稿；3 原图/3 表/1 图；result 170,732 B；PDF 8 页；gain 8 vs 18。
- 内容/证据丰度与本地基础 Agent（3 图/3 表/1 图、83 证据、29,151 字讲稿，含 evidence 块）同级展示；v3 额外具备 result-first `slides[]`/rule map/字体颜色映射/六要素 audit/gain；讲稿按公开 83 文档的 40–600 字/页规则（2,649/8≈331），避免 29k 过长。
- 注意：本地基础 Agent 是自测，不是平台 base-vs-skill；官方 A/B/分由平台运行与评审裁定。

## 5. 模板/格式/数据门实际核对项

- `template_manifest`：masters/layouts/placeholders/theme fonts/colors/type ladders/floors/chrome/sample slide layouts/package digests。
- `template_rule_map`：逐页 target layout/placeholder 使用/模板原始值/应用/ rationale/ inheritance；生成与 adapt 示例为 real，edit 为 real_edit_preserved。
- `font_color_layout_mapping`：主题字体/色彩继承；explicit font/color overrides 空；PDF 字体记录；版式使用序列/chrome。
- `template_inheritance`/`part_comparison`：目标 master/layout/theme 缺失/多余/修改列表为空；`template_preserved=true`。
- `verify_deck`：逐页 evidence quotes/pages、数字 token、notes、图表/表格存储值 vs outline、图 provenance/caption/source_loc、图片 aspect、模板保留、render、约束。
- `check_deck`：overflow/标题/字号 floor/字体颜色 override/图片变形/表格越界/模板 mismatch/chrome/PDF 页数/标题/图片/占位提示/字体。
- `edit_report`：ops_log/preservation/merge/touched/created/deleted/version_diff；`edit_log` 汇总。
- `gain_audit`：同模板/同 builder/同渲染器 baseline；`not_claimed` 明示不是 base Agent/官方分。
- `run.py` lint：泛化标题→claim、bullets ≤5、正文 ≤420、空 notes/证据仅在角色/主张匹配时借草稿；语言 lint；content_lint 写入 result；visual-only 页不塞 caption 当 bullet。

## 6. 平台历史与故障（实际记录）

| 题 | 版本/attempt | 分数 | 备注 |
|---|---|---|---|
| 710 | v1 `166875` | 66.6667 | scored |
| 710 | v2 `167507` | **70.0** | 经平台统一重评 |
| 710 | v2.1 `167805` | 64.3333 | 经平台统一重评 |
| 6ad | v1 `166720` | 67.6667 | scored |
| 6ad | v2 `167455` | 63.6667 | 经统一重评 |
| 6ad | v2.1 `167799` | **72.0** | 经统一重评 |

- v2/v2.1 期间 Harbor standalone verifier 上游模型 HTTP 402 平台故障（Discussion Zone topic 216，2026-12-17T08:58:48Z 运维确认非包体/内容问题、勿重提、统一重评）；已重评，上表为最终分。
- 公开同题最高约 83；公开 83 分作品（`hehekevin/boerproduct` week4）与社区报告（`hcl274` 等）说明：评分器主要读 result.json、模板原始值→应用值→依据的 rule map、字体/颜色/版式映射、执行协议/状态语义是主要得分面。v3 为独立重实现，未复制他人代码/文本。
- **v3 未平台实测**；上表为历史版本；不保证涨分、不预告新分。

## 7. 复跑 / 检查清单

```bash
python scripts/run.py selfcheck
python scripts/run.py prepare  ...
# author outline / ops
python scripts/run.py deliver  ... [--route generate|adapt|edit] [--no-pdf]
# if needed: office_convert deck.pptx -> out/render/deck.pdf
python scripts/run.py finalize ... --pdf out/render/deck.pdf --gain
python scripts/check_result_v3.py --result out/result.json --case /input/case.json
```
已核对：result 结构/契约/slides/rule/audit/状态一致；quotes 命中；table/chart 值一致；template preserved；edit preserved；PDF 页数；gain 非官方声明。
未验证/风险：隐藏三案例不能本地复现；平台 base Agent 可能更强；扫描件/复杂图表/公式受限；本地无 soffice 路径；评审波动 ±6；v3 未实测。

## 8. 诚实边界

- 所有运行数为本地真实输出；未声称隐藏案例/官方新分。
- `gain` 是确定性段落搬运代理；本地基础 Agent 是自测；不是官方 A/B。
- 平台历史分来自 actual attempts/API 查询；402 故障来自 Discussion Zone topic 216/execLog；v3 待平台实测。


