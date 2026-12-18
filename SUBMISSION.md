# SUBMISSION — academic-slide-template-adapter v3（ppt-710fbc72）

> 入口：[`SKILL.md`](SKILL.md) · 公开仓库：https://github.com/ACCESS-HH/academic-slide-template-adapter · 版本 **v3.0.0**（2026-12-18） · MIT。
> 本文分数/运行均为实际记录；**v3 尚未平台实测，不声称新官方分**；未接触隐藏案例。

## 1. 好任务：模板适配到底难在哪

“套模板”不是换配色/贴背景。指定模板的母版、版式、占位符几何、主题字体/配色、页脚/页码、图表比例和页内空间共同决定成稿；迁移时源 deck 的事实、原图、表格、图表值、备注、证据不能丢；局部改页又不能顺手改坏母版和其余页。交付必须是可编辑 PPTX + 真实预览，而且**逐页可核验**：每页用了哪个版式/占位符、模板原始值是什么、应用了什么、依据是什么、继承是否真实、导出后是否裁切/变形/塌版。

本 Skill 的 710 定位就是把这些做成 result-first 工作流：`prepare` 探查模板/材料/源 deck 并立 result 骨架；作者写 `outline.json`（adapt 保留源内容/图表值，edit 写 `ops.json`）；`deliver` 真实继承构建/定点编辑、渲染、校验、压缩 result；缺渲染器时用运行时 office 转 PDF 后 `finalize`。目标模板是唯一风格源；逐页 rule map + 字体/颜色/版式映射进 result.json；源事实/图表值/证据保留；未改页/母版字节保留。

## 2. 好作品：v3 做了什么

- **result-first + 模板规则映射**：`template_rule_map[]` 每页 `template_layout/placeholders_used/template_original`（版式占位符/主题字体/主题色/基字号/chrome）/`applied`（实际布局/字号/字体颜色策略/图 fit/视觉/备注）/`rationale`/`inheritance`；`font_color_layout_mapping` 字体/颜色/版式三组；`slides[]`、六要素 `page_audit`、`requirements`、阻断/咨询分层 `verification`、`edit_log`、`gain`；契约字段顶层镜像；完整调试在 `result_full.json`。v2.1 为 376KB 且无 slides/rule map 的结构已重做。
- **单命令 + 精简 SKILL**：执行协议置顶（prepare 立即写骨架、广度优先、48/700s 自熔断、写盘自检、状态四级），5 步主流程，典型 3–6 次命令；`auto_outline` 给角色序/逐字证据候选/原图/草稿；`run.py` 单命令编排；原确定性引擎保留。
- **真实模板继承与格式适配**：manifest 探查 masters/layouts/placeholders/theme/type ladders/chrome/safe roles；builder 用 `add_slide(target_layout)` + 真实占位符；目标 master/layout/theme 部件保留；容量阶梯/字号 floor、图片 contain、native 表/图数据绑定、全册模板/字体/几何/PDF 审计；footer/date/slide-number chrome 按目标 sample slide；PDF 页数/标题/图片/占位提示逐页核对。
- **源迁移与编辑**：adapt 抽取源 deck，保留事实/原图/表/图 categories-series/备注/证据；源样式不进入目标；source→final `page_deviations`；不支持图表类型保留源图/写限制。edit 只改点名页/项；未改页/母版/主题/部件字节保留；`edit_log` 列 preserved/edited/created/touched/ops/versions/diff。
- **内容丰度与语言**：源文支持时 2–4 个 exhibit、内容页 2–4 条逐字证据、结果页表/图承载数字、40–600 字讲稿；示例 8 页稿 3 原图/3 表/1 图、69 证据、2,649 字讲稿；中文 task.md 默认中文页面/讲稿（quote 留原文），英文任务全英文；auto meta/lint 提示。
- **校验与增益**：`verify_deck`/`check_deck`/`finalize_result`/`compact_result`/`check_result_v3` 自动跑；`gain` 用同模板/同 builder/同渲染器的段落搬运基线对比；明确不是平台 base Agent 对照。

## 3. 好效果：真实证据

**本地验证（2026-12-18，真实运行；非平台评分）**

| 场景 | 结果 | 关键指标 |
|---|---|---|
| generation 8 页中文丰富稿 | **complete，0 warnings** | 8/8 六要素 pass；verification pass；69 证据；2,649 字讲稿；3 原图/3 表/1 图；result 170,732 B；PDF 8 页；gain 8 vs 18 |
| adapt-chart 3 页源 deck→目标模板（保留 native chart） | **complete，0 warnings** | 3/3 audit pass；chart categories/series/caption/source_loc/evidence 校验通过；模板继承/保留；result 64,675 B；gain 3 vs 1 |
| edit-target 4 页定点改页+加图表 | **complete，0 warnings** | 4/4 audit pass；preserved [1,3]/edited [2]/created [4]；母版/主题保留；rule inheritance=real_edit_preserved；template_preserved=true；result 78,953 B；gain 4 vs 18 |

**本地基础 Agent 对照（自测，非官方 A/B）**：普通工具基础 Agent 8 页、3 图/3 表/1 图、83 证据、29,151 字讲稿；v3 示例同 3/3/1、69 证据、2,649 字讲稿，并额外有 result-first/逐页 rule map/字体颜色映射/六要素/page audit/gain。正式 base-vs-skill 对照与评分由平台运行裁定；不把自测当官方增益。

**平台历史（实际）**：v1 `166875` 66.67；v2 `167507` 70.0；v2.1 `167805` 64.33（LLM 评审波动/材料删减；平台 402 故障已统一重评）。v3 未实测；不保证涨分。

## 4. 量规映射

| 量规/分值 | 本包证据 |
|---|---|
| 实际效果 40 | 可编辑 pptx + 真实 PDF；真实目标母版/版式/主题继承与部件保留；逐页 rule map/字体颜色映射；native 表/图/原图+数据绑定；容量/几何/PDF 审计；adapt 源事实/图表值/证据保留；edit 未改页/母版保留；本地 generation/adapt-chart/edit-target 全 complete、0 warning、audit 全 pass |
| 使用增益 25 | `gain_report.json`/`result.gain`：同模板/同 builder/同渲染器段落搬运基线（generation 8 vs 18、视觉 7 vs 0；adapt-chart 3 vs 1；edit-target 4 vs 18）；官方 base-vs-skill 由平台固定案例运行；附本地基础 Agent 自测（非官方） |
| 创新/可核验 15 | 逐页模板规则映射（原始值→应用→依据→inheritance）；字体/颜色/版式映射；模板 manifest/部件保留；source→final page deviations；native 表/图存储值一致；逐字证据/数字 token；六要素 page audit；auto_outline/原图/证据候选；同运行 gain |
| 可靠性 10 | 单命令编排；先写 result 骨架；48/700s 熔断；缺渲染器/模板/材料/图数据/编辑 ops 的恢复；不伪造渲染；`check_result_v3`；本地 adapt-chart/edit-target/生成/路由测试全过 |
| 生态/复用 10 | 19 个文本脚本；README/SUBMISSION/VALIDATION/worklog；4 份参考；公开示例（非隐藏）；MIT；公开仓库；可脱离本平台复用 |
| GitHub 5 | 公开仓库（未登录可访问）：https://github.com/ACCESS-HH/academic-slide-template-adapter；`GITHUB_URL.txt` 第一行链接、第二行 `SKILL.md`；Tag `v3.0` |

## 5. 关键文件

- `SKILL.md`：result-first 工作流、模板/格式硬规则、内容丰度/语言、routes/edit、result/status、失败/自查。
- `scripts/run.py` + `auto_outline.py`/`compact_result.py`/`gain_audit.py`/`check_result_v3.py` + 原引擎（analyze_template/build_deck/edit_deck/verify_deck/check_deck/finalize_result…）。
- `references/`：content-and-outline / routes-and-edit / result-and-failure / engine-internals。
- `examples/`：公开 Attention 生成示例 + adapt-chart 3 页示例与 result 摘录（非隐藏）。
- 真实运行产物：`result.json`、`result_full.json`、`deck.pptx`、`render/deck.pdf`、`template_manifest.json`、`layout_mapping.json`、`verification.json`、`consistency_scan.json`、`edit_report.json`、`gain_report.json` 等。

## 6. 限制与诚实边界

- 隐藏案例无法本地运行；v3 收益为设计推断+本地验证，平台实测前不宣称新分；评审有波动（社区记录约 ±6）。
- 本地无 LibreOffice：需运行时 office 工具转 PDF 后 `finalize`；无渲染器时诚实 partial，不伪造。
- 扫描 PDF 无文本层/复杂图表类型/公式精度会受限，按 uncertainty 记录；不重算统计/不重画源图数据图/不迁移 SmartArt/OLE/音频。
- `gain` 是确定性代理；本地基础 Agent 是自测，不是官方 A/B；不声称隐藏案例/官方分/榜单。
- 平台历史分与 402 故障为实际 attempt/查询/Discussion Zone topic 216 记录；v3 结果待平台实测。


