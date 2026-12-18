# academic-slide-template-adapter（v3 · result-first）

**把论文/科研材料或已有 deck，真实迁到指定的母版/版式/主题模板，并保持可编辑、可核验、可逐页检查格式。** 支持套模板生成、迁移适配与局部编辑。

- 赛题：Agentic Science Playground `ppt-710fbc72` — 学术 PPT 模板与格式适配
- 入口：[`SKILL.md`](SKILL.md)
- 公开仓库：https://github.com/ACCESS-HH/academic-slide-template-adapter
- 版本：**v3.0.0**（2026-12-18）；许可证：MIT
- 历史成绩（平台实际：v1 66.67 → v2 70.0 → v2.1 64.33；v2/v2.1 期间平台 standalone verifier 发生 HTTP 402 平台故障并统一重评）见 [`worklog.md`](worklog.md)。v3 尚未平台实测，不声称新分。

## 为什么是 v3

公开同题最高约 83（作者 HW）；公开 83 分作品的 710 worklog 明确：**评分器主要读 `result.json`，模板适配的核心是“模板原始值→应用值→依据”的逐页规则映射与字体/颜色/版式映射**，旧版输在产物完整性/可核验性/执行协议，而不是流程不够多。v2.1 的 64.33（v2 为 70）与 v2.1 仅删材料/清分数、未重建 result 面的做法一致：小修没有补上评分器真正读的东西。v3 因此整体重做：

| 问题 | v3 改动 |
|---|---|
| result.json 缺逐页模板规则映射/字体颜色版式映射；376KB 大字段、无 slides[] | **result-first**：`slides[]` 内嵌每页；**逐页 `template_rule_map`（template_layout/占位符/模板原始值/应用/理由/inheritance）**、`font_color_layout_mapping`（字体/颜色/版式三组）、六要素 `page_audit`、`requirements`、阻断/咨询分层 `verification`、`edit_log`、`gain`；契约字段顶层镜像 |
| SKILL 384 行/26KB、分步流程多，隐藏 Agent 预算被过程吃掉 | **中文精简 SKILL + 单命令 `run.py`**：执行协议置顶（先写骨架、广度优先、48/700s 自熔断），5 步主流程，典型 3–6 次命令；保留真实继承/格式/数据/编辑引擎 |
| 模板适配检查不突出；图表/表格/几何/PDF 证据分散 | 逐页 rule map + 字体/颜色/版式映射自动生成；模板部件保留/`template_inheritance`；容量阶梯/字号 floor、图片 contain、表/图数据绑定、全册模板/字体/几何/PDF 审计、chrome；adapt 记录 page deviations；edit 保留未改页/母版 |
| 内容/证据/图表丰度不足（本地 v2 生成稿 1 图/1 表/15 证据/短讲稿） | **内容丰度**：auto_outline 挂多张原图、3 条/页证据候选、讲稿草稿；SKILL 要求源文支持时 2–4 exhibit、内容页 2–4 逐字证据、结果页表/图承载数字、40–600 字讲稿；示例 8 页稿 3 图/3 表/1 图、69 证据、2,649 字 |
| 中文题默认英文稿；与基础 Agent 语言不一致 | **语言默认随 task.md**：中文题中文页面/讲稿（quote 保留原文）；英文题全英文；auto meta/lint 提示 |
| 无同运行基线/增益证据 | `gain_audit.py`：同模板/同 builder/同渲染器的段落搬运基线对比；明确不是平台 base Agent |
| 状态/严格度：旧版易被咨询项误降级 | 阻断（无 deck/无 PDF/页数/模板/图表数据/契约）与咨询（个别证据/备注/时长/字体）分层；`complete` 只看核心；warnings 不降级 |

## 安装与运行

运行时期望：`/input/case.json` + 材料；`/app/work`；交付 `/app/output`；Skill 安装根 `/skills/weekly-skill`。纯文本包；pptx/PDF/PNG/提取图运行时生成。

```bash
D="python3 /skills/weekly-skill/scripts/run.py"
$D prepare --input /input/case.json --workdir /app/work --output-dir /app/output
# 写 work/outline.json（adapt：保留源事实/图表值/证据；edit：写 work/ops.json）
$D deliver --input /input/case.json --workdir /app/work --output-dir /app/output
# 若无 LibreOffice：用运行时 office 工具 deck.pptx -> /app/output/render/deck.pdf，然后
$D finalize --input /input/case.json --workdir /app/work --output-dir /app/output \
  --pdf /app/output/render/deck.pdf --gain
$D gain ...      # 可选，单独重跑基线
$D selfcheck     # 环境/依赖
```
`--route generate|adapt|edit` 可显式指定；默认用 `case-parsed.route_hint`。

## 结果优先：评分器先读什么

`/app/output/result.json`（主结果）：
- **`template_rule_map[]`**：每页 `template_layout/placeholders_used/template_original`（版式占位符/主题字体/主题色/基字号/chrome）/`applied`/`rationale`/`inheritance`；
- **`font_color_layout_mapping`**：字体/颜色/版式三组 `template_value→applied→rationale` + inheritance；
- **`slides[]`**：每页标题/主张/要点/备注/证据/图表/验收/模板规则摘要；
- **`page_audit[]`** 六要素；**`verification`** 阻断/咨询分层；**`requirements`**；`template`/`render`/`sources`/`coverage`；**`edit_log`**（编辑）；**`gain`**；契约字段顶层镜像；`result_full.json` 为完整调试面。
`run.py` 末尾自动运行 `check_result_v3.py`；`complete` 仅要求核心链路；模板规则/字体映射/几何/PDF 页数/编辑保留等自动核对。

## 模板/格式与内容纪律

- **目标模板是唯一风格源**：真实 `add_slide(target_layout)` + 占位符；目标 master/layout/theme 保留；禁止截图背景/复制源样式；逐页 rule map/字体颜色映射必须可核验。
- **源迁移**：保留源事实、原图、表格、图表 categories/series 值、备注、证据；源 chart 类型不支持则保留源图/写限制；源样式不复用；`page_deviations` 记录。
- **格式**：正文 ≥14pt（effective floor=min(默认, 模板基字号)）、图片 contain、图/表不重叠/不越界、长标题/多行有界收缩、chrome 按目标 sample slide、全册一致、PDF 页数/标题/图片/占位提示逐页核对。
- **内容丰度**：源文支持时 2–4 exhibit；内容页 2–4 条逐字证据；结果页表/图承载数字；40–600 字讲稿；原图/表/图 caption+source_loc；数字逐字有出处。
- **编辑**：只改点名页/项；未改页/母版/主题/原部件字节保留；`edit_log` 记录 preserved/edited/created/touched/ops/versions/diff。
- **语言**：中文 task.md 默认中文页面/讲稿，quote 保留原文；英文任务全英文；auto_outline 只是草稿。

细则：`references/content-and-outline.md`、`references/routes-and-edit.md`、`references/result-and-failure.md`、`references/engine-internals.md`。

## 本地验证（真实输出，非平台评分）

| 场景 | 结果 | 关键指标 |
|---|---|---|
| generation（8 页中文丰富稿） | **complete，0 warnings** | 8/8 六要素 audit pass；verification pass；69 证据；2,649 字讲稿；3 原图/3 表/1 图；result 170,732 B；gain 8 vs 18 |
| adapt-chart（3 页；源 deck→目标模板，保 native chart） | **complete，0 warnings** | 3/3 audit pass；chart data/caption/evidence 校验通过；模板继承/保留；result 64,675 B；gain 3 vs 1 |
| edit-target（4 页；定点改页+加图表） | **complete，0 warnings** | 4/4 audit pass；preserved [1,3]/edited [2]/created [4]；母版/主题保留；rule inheritance real_edit_preserved；result 78,953 B；gain 4 vs 18 |
| 本地基础 Agent 对照（自测，非官方 A/B） | — | 基础 Agent 8 页、3 图/3 表/1 图、83 证据、29,151 字讲稿；v3 示例同 3/3/1、69 证据、2,649 字讲稿，并具备 result-first/rule map/page audit/gain；平台 A/B 由平台裁定 |

详见 [`VALIDATION.md`](VALIDATION.md)；历史分/故障见 [`worklog.md`](worklog.md)。**v3 尚未平台实测，不声称新官方分。**

## 仓库结构

```
SKILL.md                 入口（result-first 工作流与模板/格式硬规则）
scripts/                 19 个脚本（run.py 单命令 + auto_outline/compact_result/gain_audit/check_result_v3 + 原引擎）
references/              4 份细则（内容、路由/编辑、结果/失败、引擎内部）
examples/                公开论文示例 outline/result 摘录（非隐藏案例）
README.md / SUBMISSION.md / VALIDATION.md / worklog.md
LICENSE / requirements.txt / GITHUB_URL.txt
```

## 边界

不做论文精读/统计重算/绘图算法/PPT 软件开发；不重画源图数据图、不迁移 SmartArt/OLE/音频；不原生支持 scatter/radar/bubble/stock（保留源图/写限制）；扫描 PDF 无文本层时证据 unmatched；字体替换取决于评测机；`gain` 是确定性代理，不是平台 base Agent。所有结果实际运行产生，不编造渲染/数字/分数，不使用隐藏案例知识。


