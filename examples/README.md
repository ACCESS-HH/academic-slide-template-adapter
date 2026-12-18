# Examples（公开演示；非隐藏案例）

- `example_adapt_outline.json`：3 页 adapt-chart 示例（synthetic data-binding fixture），演示“源 3 页 + native chart → 目标模板”的作者稿：保留 chart categories/series、caption、notes、evidence；target 页数 3；chart 与 evidence 的 source_loc（data.md 无分页 → 省略 page）。
- `example_adapt_result_excerpt.json`：该 3 页 adapt-chart 真实运行的 `result.json` 摘录：`slides[]`、`template_rule_map[]`、`font_color_layout_mapping`、`page_audit[]`、requirements、page_deviations、gain、契约摘要。展示评分器读的模板规则/字体颜色版式映射形状。
- `example_generation_outline.json` / `example_generation_result_excerpt.json`：公开论文 *Attention Is All You Need* 的 8 页中文 rich 生成示例（3 原图/3 表/1 图、69 证据、2,649 字讲稿）与 result 摘录；用于展示内容丰度、图表/数据、证据/讲稿、结果-first，以及生成场景下的 rule map/字体映射。
- 均为**公开演示/作者范本，不是隐藏案例答案**；论文图/引文仅作公开学术示例并署名。`figures` 路径写成 `/app/work/figures/...` 表示运行时提取；示例不带图片二进制。
- 复现真实结果（非官方分）：adapt-chart `complete`/0 warning/3/3 audit/result 64,675 B；rich generation `complete`/0 warning/8/8 audit/69 evidence/2,649 字/result 170,732 B。完整结果在运行时 `/app/output/result.json`。
- 请按当前 case 替换材料/模板/页数/受众/语言；`auto_outline` 与 `evidence_candidates` 只是草稿/候选，逐字证据与页码需自行核对。
