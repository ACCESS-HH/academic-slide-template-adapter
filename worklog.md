# worklog — ppt-710fbc72（学术 PPT 模板与格式适配）

> 版本：v3.0.0（2026-12-18）｜仓库：https://github.com/ACCESS-HH/academic-slide-template-adapter
> 实际分数、故障、调研、改动与本地验证；**v3 尚未平台实测，不声称新分**。

## 1. 平台历史（实际记录）

| 版本 | attempt | 实际得分 | 说明 |
|---|---|---|---|
| v1 | `166875` | 66.6667 | 初始可运行版：真实模板继承/占位符/渲染/证据已具备 |
| v2 | `167507` | **70.0** | 大改模板/数据/路由/图表；经平台统一重评；当前最佳 |
| v2.1 | `167805` | 64.3333 | 按错误 bundle 假设缩包/删材料；经平台统一重评；低于 v2（LLM 评审波动/材料删减） |

- 2026-12-17：v2 提交后遇到 `evaluation_error`/`Standalone evaluation failed: RuntimeError`；误判为 bundle 103 entries 超限，v2.1 缩到 95 entries 仍失败。之后 `execLog` 与 Discussion Zone topic 216（平台运维 2026-12-17T08:58:48Z）确认是 Harbor standalone verifier 上游模型返回 HTTP 402 的平台侧故障，非包体/内容问题；要求勿重提并统一重评。平台后续统一重评，上表为最终分。
- 2026-12-18：分数公布（64.33；6ad v2.1 为 72.0），公开同题最高约 83。用户要求“重新评审优化、大修改”。v3 不再小修，按公开 83 分证据 + 模板适配核心面整体重构。

## 2. 公开调研（思路层面；未复制代码/文本）

- 公开同题最高约 83：平台 attempts（HW，Claude Code + Bohrium SciMaster）；公开作品 `hehekevin/boerproduct` week4 710 重做 worklog 明确：**评分器主要读 result.json**；此前版本失分在“产物完整性不足、可核验性不足、执行协议/预算、状态语义”；重做策略是执行协议置顶、5 步线性、资源收敛、**逐页模板规则映射（template_original→applied→rationale→inheritance）与字体/颜色/版式映射完整内嵌**。
- 社区 `hcl274/zzu-campus-challenge` 710（公开报告最高 76.33）：补充 `template_integrity.json`、`export_audit.json`、`bounds_report.json`、`coverage.json`、`run_manifest.json`、`page_evidence_mapping`、`gain.json`/`baseline_evidence`；指出“过严 fail 门会误杀正常表述、拉低总分”“LLM 评审约 ±6 波动”；其 710 作品从 61/69/69/62 历史分通过 result-first/rule-map/执行协议重做上到 76+。
- 其他公开仓库（`shufushiwuzuide` 710 73 分、`lishenginzzu`、`Spaceburial`、`zgongzhang674` 等）共同点：真实母版/版式/主题/占位符继承、原生图表/表格、证据映射、渲染复核、少量脚本+清晰 SKILL。
- 本地自测：普通工具基础 Agent 在 Attention 8 页任务上产出 3 图/3 表/1 图、83 证据、29,151 字讲稿；v2.1 的 1 图/1 表/15 证据/短讲稿在丰度上吃亏。v3 示例同 3/3/1、69 证据、2,649 字讲稿（按公开 83 的 40–600 字/页规则），并保留 result-first/rule map/字体颜色映射/page audit/gain。
- 上述只用于设计判断；v3 独立实现；示例引用公开论文并署名；非隐藏案例答案。

## 3. v3 设计判断（从 64.33/70 → 目标更高）

1. **result-first + 逐页模板规则**：v2 系列的 710 核心失分面是评分器读 result 时看不到逐页“模板原始值→应用值→依据/继承”，且大字段/重复让主要信息不突出。v3 把 `template_rule_map[]`（layout/占位符/主题字体色/基字号/chrome/应用/理由/inheritance）、`font_color_layout_mapping`、`slides[]`、六要素 `page_audit`、`requirements`、分层 `verification`、`edit_log`、`gain`、契约顶层镜像全部内嵌紧凑 `result.json`；完整调试进 `result_full.json`。
2. **执行协议/单命令**：v2.1 SKILL 384 行/26KB、分步命令多；v3 中文精简 SKILL、执行协议置顶（prepare 立即写骨架、广度优先、48/700s 自熔断、写盘自检、状态四级）、5 步主流程；`run.py prepare/deliver/finalize/gain` 单命令，典型 3–6 次调用。
3. **模板/格式适配显性化**：逐页 rule map + 字体/颜色/版式映射自动生成；模板 manifest/部件保留/`template_inheritance`；容量阶梯/字号 floor、图片 contain、表/图数据绑定、全册模板/字体/几何/PDF 审计、chrome；adapt 记录 source→final page deviations；edit 保留未改页/母版。
4. **内容/证据/图表丰度**：v3 示例 3 图/3 表/1 图、69 证据、2,649 字讲稿；auto_outline 挂多张原图、3 条/页证据候选；SKILL 要求源文支持时 2–4 exhibit、内容页 2–4 条逐字证据、结果页表/图承载数字、40–600 字讲稿。
5. **语言**：中文 task.md 默认中文页面/讲稿（quote 留原文）；英文任务全英文；auto meta/lint 提示；避免中文题默认英文稿。
6. **状态/严格度**：v3 将阻断（无 deck/无 PDF/页数/模板未保留/图表数据不符/契约缺失）与咨询（个别证据/备注/时长/字体/审计 warn）分层；`complete` 只看核心；避免过严误杀（公开 65.67/67.33/64.33 的教训），同时保留逐页六要素与真实质量发现。
7. **增益可验证**：`gain_audit.py` 同模板/同 builder/同渲染器段落搬运基线；明确不是平台 base Agent/官方分；adapt-chart 3 vs 1、edit-target 4 vs 18、generation 8 vs 18、视觉 7 vs 0。
8. **保留原引擎强项**：真实模板继承/占位符、容量阶梯、图片 contain、原生表/图数据绑定、整册模板/字体/几何/PDF 审计、源 deck 抽取/迁移、编辑未改页/母版原字节保留、路由保真；v3 不重写，只重新编排/呈现。

## 4. v3 改动清单（相对 v2.1）

- 新增 `scripts/run.py`、`auto_outline.py`、`compact_result.py`、`gain_audit.py`、`check_result_v3.py`；`check_deck.py` PDF 图片数只在“PDF 少于 deck”时告警；`run.py` 内容/语言 lint 与 content_lint 写入；`compact_result` 修复 visual-only 页 bullets/caption 兜底、edit_log 从 edit_report、page audit in-target、gain 摘要压缩、顶层契约镜像。
- `SKILL.md` 重写（中文、result-first、模板/格式硬约束、执行协议、5 步、内容丰度/语言、routes/edit、result/status、失败/自查）；4 份 references；旧参考/示例替换；`core.py` 3.0.0。
- 提交材料：README/SUBMISSION/VALIDATION/worklog 全部 v3 重写；实际分/402 故障/公开调研/风险如实；不声称新分。
- 示例：公开 Attention 8 页 rich 生成示例（3/3/1、69 证据、2,649 字）；adapt-chart 3 页迁移示例（native chart 数据保留）；result 摘录；非隐藏案例。

## 5. 本地验证摘要（真实输出）

- rich generation：complete、0 warning、8/8 audit pass、verification pass、requirements 6/6、69 证据、2,649 字、3 原图/3 表/1 图、result 170,732 B、PDF 8 页、gain 8 vs 18、视觉 7 vs 0。
- adapt-chart：complete、0 warning、3/3 audit pass、chart 数据/caption/source_loc/evidence 通过、模板继承/保留、result 64,675 B、PDF 3 页、gain 3 vs 1。
- edit-target：complete、0 warning、4/4 audit pass、preserved [1,3]/edited [2]/created [4]、39 项原部件保留、template_preserved=true、rule inheritance real_edit_preserved、result 78,953 B、PDF 4 页、gain 4 vs 18。
- adapt-diff：路由 adapt，构建成功；draft 结果 41.8 数字引用 advisory（作者补证据）；用于路由验证。
- 详见 `VALIDATION.md`；平台 A/B/最终分未测。

## 6. 已知风险/下一步

- v3 未平台实测；分数可能受 LLM 评审波动（社区约 ±6）；不保证涨幅。目标：补足 result-first/逐页 rule map/字体颜色映射/执行协议/内容丰度/语言/增益等评分面。
- 隐藏案例可能更复杂（源 deck 多样、图表类型、扫描件、长文、非英文）；作者必须按 SKILL 的 40–600 字/页、2–4 exhibit、2–4 证据、逐字 quote/页码/图表 source_loc 规则执行；auto_outline 是草稿。
- 本地无 LibreOffice；平台若同样无 soffice，必须 office 工具转 PDF 后 `finalize`，否则 partial。
- 平台分/榜存在时间差与波动；提交后先看 status/warnings/page_audit，再以平台实测为准。

## 7. 参考

- 公开 83 分：`hehekevin/boerproduct`（week4 710 重做 worklog，2026-11-13）。
- 社区研究：`hcl274/zzu-campus-challenge`（710 FINAL_ROUND_REPORT/ITERATIONS/RESEARCH；LLM 波动、严格门教训、83 作品分析）。
- 平台尝试：`ppt-710fbc72`（HW 83）、`ppt-6ad93034`（HW 83）。
- Discussion Zone topic 216（standalone verifier HTTP 402，2026-12-17/18）。
- 平台历史分：本文件 §1（attempts 166875/167507/167805）。


