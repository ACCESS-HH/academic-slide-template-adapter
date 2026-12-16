# 学术 PPT 模板与格式适配 — 提交说明

- 题目：Agentic Science Playground「学术 PPT 模板与格式适配」（challenge `ppt-710fbc72`，ARMI:2611.000103v3）
- 作品名：`academic-slide-template-adapter`
- 入口：`SKILL.md`（运行时把技能根安装为 `/skills/weekly-skill`）
- 公开仓库：https://github.com/ACCESS-HH/academic-slide-template-adapter
- 许可：MIT（见 `LICENSE`）

> 本提交包只含文本文件。示例与验证使用公开演示材料和合成夹具，不含正式测试答案、隐藏案例材料、二进制文档或任何账号凭证。作者环境没有取得官方 3 个固定案例/白板，本文中的测试均为本地可复现结果；官方 3 案例 A/B 分数以平台评分为准，本提交不声称或编造该分数。

## 好任务

把一套学术演示稿迁到新模板，或把论文/研究材料按指定模板成稿，是科研组会、开题/中期、答辩和项目评审中真实且高频的工作。难点不是“把内容放进 PPT”或“换一套配色”，而是六类要素同时成立：

1. **模板是否真实套用**：母版、版式、占位符的继承关系可查，而不是重画一个相似外观；
2. **页结构与主线**：研究问题 → 方法 → 结果 → 限制，逐页有主张；
3. **图表引用**：文字、数字、图号、表号、图表数据与源材料一致；
4. **讲解逻辑**：时间/受众约束下的取舍、讲稿、页序；
5. **版式约束与字体颜色**：固定版心、过长标题、文本框溢出、多图/多表、字号下限、主题字体/配色、跨页一致；
6. **导出渲染**：PDF 与 PPTX 一致，不出现字体替换、图片丢失、空占位符提示。

现有通用 Agent 常见失败是：把源码段落灌进默认模板、母版/版式没有继承、文本框溢出后把字号压到不可读、图表被拉伸变形、只修封面和前三页、导出 PDF 后字体/图片异常，或者整册无法按记录复跑。这些失败让“看起来像 PPT”的产物难以进入真实科研流程。

本题要求交付一个可被 Agent 调用的 Skill，在组织方固定的 3 个案例上实际运行。`academic-slide-template-adapter` 把其中可检查、可复跑的部分做成确定性工作流：**真实目标模板能力清单 → 页级内容/版式映射 → 可读字号阶梯 → 原生图表/表格与等比图片 → 独立全册审计 → 逐页证据/讲稿 → 结构化 result 与版本/偏差记录**。它不声称替代作者对科学结论的判断，也不把隐藏案例的答案预置进包内。

## 好作品

### 怎么用

运行时由平台把技能安装到 `/skills/weekly-skill`，输入为 `/input/case.json` 和真实材料。推荐流程：

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /input/case.json --workdir /app/work --output-dir /app/output
```

`intake.py` 会分析文件角色、材料、目标模板能力、起始演示稿并写 `case_brief.md`、`case-parsed.json`、`materials_index.json`、`template_map.json`、`template_manifest.json`；若存在起始稿，还写 `outline_from_deck.json`、`source_deck_content.json` 和 `source_assets/`。

按案例走三条路线之一：

- **generate**（目标模板 + 论文/材料）：读能力和材料 → 写 `/app/work/outline.json`（页级主张、证据、讲稿、图表、叙事、取舍）→ `build_deck.py --template <目标模板> --manifest /app/work/template_manifest.json`。
- **adapt**（目标模板 + 起始演示稿）：读 `outline_from_deck.json`/`source_deck_content.json` 和 `template_manifest.json` → 编辑为最终内容/页序/证据（按案例页数补充真实内容）→ 用同一 `build_deck.py` 在**目标模板**中重建。不得用 `edit_deck.py` 保留源模板。
- **edit**（仅起始稿、无目标模板、局部修改）：`inspect_deck.py` → `final_outline.json` + `ops.json` → `edit_deck.py`，未改动页与包部件按原始字节恢复。

随后统一执行：

1. 用运行时 office/PDF 工具真实导出 PDF；
2. `render_preview.py` 登记并检查页数/字体/标题文本；
3. `check_deck.py --template ... --manifest ... --pdf ...` 做独立全册审计，按 findings 修复后重建/重导/重查；
4. `verify_deck.py` 做证据/引文/数字/图表/模板/渲染核验；
5. `finalize_result.py` 写 `result.json` 与全部复核产物，`check_result.py` 复核契约与产物路径。

### 关键流程与设计

1. **目标模板能力清单（`template_manifest.json`）**：读取真实母版、版式、占位符几何/类型、主题字体和主题色、master/layout 字号阶梯、可读性下限、页脚/日期/页码占位符及样例页使用情况、异常版式；给出 `role_mapping` 与默认安全映射 `role_preferred_safe`，并列出 `TEMPLATE_HAS_SAMPLE_SLIDES` 等异常。
2. **真实模板装配**：`build_deck.py` 移除目标模板样例页（保留母版/版式/主题），用目标模板的真实版式和占位符生成新页；保留主题字体/配色；捕获并回放目标样例页实际使用的页脚/日期/页码占位符（同步页码字段缓存）；在报告中记录每页 layout/master、模板哈希和 raw/canonical 保留比较。
3. **内容保持型容量阶梯**：以模板字号阶梯为基准，CJK 感知估算文本高度；超限时先按比例缩小字号但不低于下限（默认标题 20pt、正文 14pt、说明 10pt；表内不低于说明下限）；仍超限则标 `needs_split` 而不静默删证据。`assembly_report.json` 记录 base/final 字号、scale、overflow 和 needs_split 列表；Agent 通过拆页或有记录的删减解决。
4. **原生可编辑产物**：正文/标题写在真实 placeholders；图片按原比例 contain，保留 caption 和来源；表格为原生可编辑单元格；支持的图表（column/bar/line/pie/doughnut/area）由真实 categories/series 创建为原生图表；不写 hardcode 字体名/颜色，只通过字号阶梯写尺寸。
5. **起始稿迁移（adapt）**：`extract_deck.py` 从起始稿抽取标题、正文层级、图片（导出到 `source_assets/`，识别装饰候选）、表格行、原生图表数据、备注和 `[evidence]` 块；生成 `outline_from_deck.json`。该骨架不是答案：Agent 必须补齐/核对逐页引文，按案例 `target_slides` 增减真实页面，并处理不支持的图表类型/被跳过的图片。
6. **独立全册审计（`check_deck.py`）**：直接读回 PPTX（不信任 builder 自述），检查溢出/标题过长/讲稿、字号下限、run 级字体/颜色/buFont 覆盖、图片宽高比与裁切、表格字体/越界、目标模板 master/layout/theme/slide size 保留与额外/缺失部件、layout 使用、标题位置漂移、页脚/页码继承，以及 PDF 页数/字体/标题/图片/空占位符提示；输出带修复提示的 findings 和 `template_preserved`。
7. **证据/数字核验**：每页至少一条 `{locator, page, quote, supports}`；`verify_deck.py` 在真实解析文本中做逐字引文检索（容错 PDF 换行/连字符/标点），检查引文页码、可见数字 token 是否被引用证据/原文支持、图表/表格是否实际出现、讲稿覆盖率、图片几何和模板保留。
8. **结构化输出与契约映射**：`result.json` 顶层及 `output_contract` 镜像全部原始字段和 `case_id`；新增可复核字段 `template_manifest`、`layout_mapping`、`template_inheritance`、`consistency_scan`/`format_audit`、`font_audit`、`image_audit`、`page_deviations`。`check_result.py` 检查契约字段、null 理由、产物路径、页证据覆盖与状态一致性。
9. **可复核产物链**：`deck.pptx`、真实 PDF、`render-report.json`、`verification.json`、`consistency_scan.json`、`template_manifest.json`、`layout_mapping.json`、`evidence_map.json`、`speaker_notes.md`、`page_gold_standard.json`、`page_diff.json`（adapt 为源稿→终稿偏差）、`change_log.json`、`run.log`、版本化 deck、`assembly_report.json`/`source_deck_content.json` 等全部落盘。
10. **诚实状态**：无真实 PDF、缺逐页证据/讲稿、硬验证失败、全册审计有错误、模板继承未确认、页数不符合案例约束或契约字段无值，都会如实标 `partial` 并列出原因；没有渲染器时 `render_status: unavailable`，不伪造 PDF。

### 输入/输出、适用条件与边界

- 输入：`/input/case.json` + 实际材料（PDF/Markdown/DOCX/表格/图片）、目标 `.pptx`、可选起始 `.pptx`；工作目录 `/app/work`、输出 `/app/output`。
- 适用：指定模板的学术汇报生成；论文/研究材料按模板成稿；既有演示稿迁入新模板；需要真实母版/版式继承、字号下限、图表/图片适配、整册一致性、逐页证据和导出复核的案例。
- 不适用：文献综述/科学发现、数据分析建模、复杂科学绘图算法、视频/交互网页制作；也不替代作者对科学结论的判断。
- 已知边界：目标模板若含 PICTURE 占位符，默认安全策略避开（部分 office 渲染器会显示空占位符提示）；原生图表抽取/创建覆盖常见类别图，scatter/radar/bubble/stock/多 plot 组合图会记录为不支持；字体是否可用取决于运行环境；文本溢出/版式审美依赖估算+真实渲染目检；适配时源稿只在 notes 有 `[evidence]` 块时保留证据，否则需 Agent 补齐核对。

### 最小示例

见 `examples/README.md`：`example_case.json`（合成 spaced-repetition fixture，目标模板和新增契约字段）、`example_material.md`、`example_outline.json`（精确引文、原生表格、讲稿、叙事）、`example_result.json`（明确标注 illustrative 的示意 result）；`example_ops.json` 仅用于无目标模板的 legacy 局部编辑示例。示例不冒充正式案例。

## 好效果

### 本地可复现验证（非官方评分）

作者环境：Python 3.12.14、python-pptx 1.0.2、lxml 6.1.3、Pillow 12.3.0、pypdf 7.4.0；PDF 由作者环境的 office 工具转换；未访问官方隐藏案例。全部命令/数据见 `VALIDATION.md`。

| 测试 | 结果 |
|---|---|
| **生成路线**：公开 Attention 论文 + 公共演示目标模板（含 4 张样例页），合成 `generation-full` case（12 个 contract fields） | 8 页；模板样例页移除、母版/版式/主题保留；`template_preserved=true`；讲稿 8/8、证据 8/8；`verify_deck` **pass**；全册 `consistency_scan` **pass**（0 errors/0 warnings）；PDF 8 页、无空占位符提示；契约 **12/12**；`check_result` pass；`status=complete`。 |
| **适配路线（公共起始稿→不同目标模板）**：公共 `deck_edit` → 公共目标模板，合成 `adapt-full` case（13 个 contract fields，含论文） | 3 页；intake 识别 adapt，提取 `[evidence]` 和讲稿；把作用题/证据补齐（含 41.8 BLEU 的逐字引文）后重建；目标模板继承通过；源稿→终稿 `page_diff`；版本记录 source v1 + adapted v2；`verify_deck` **pass**、`consistency_scan` **pass**；契约 **13/13**；`check_result` pass；`status=complete`。 |
| **契约/边界测试（合成 adapt case）**：目标模板 + 起始稿 + 5 页目标 vs 3 页源稿，13 个 contract fields | 正确识别 `adapt`；提取、清单、重建、审计和 13/13 字段映射全部跑通（`contract_coverage=1.0`）；全册审计 pass、模板继承 true；因证据/讲稿未补齐且少于目标页数，结果如实 `partial`，`check_result` 仅报缺少页级证据。 |
| **原生图表**：合成带 column chart 的起始稿 → 目标模板 | 抽取 2 个 series × 3 categories 的真实值，重建为原生可编辑图表；`check_deck`（含 PDF）pass；PDF 中可读到类别/坐标轴，未出现占位符提示。 |
| **页脚/页码继承**：给公共目标模板的 4 张样例页加 footer + slide-number 占位符 | builder 捕获并在终稿回放；终稿三页页码字段为 1/2/3；`check_deck`（含 PDF）pass；PDF 可读到页码 1/2/3。 |
| **技能自带 selftest** | 生成 3 页、编辑 4 页；0 个硬验证失败；生成/编辑保留、page diff、版本记录和 `check_result` 通过。无外部渲染器时仅有 `rendered_preview` 为 null，结果如实 `partial`。 |

### 对比与增益

- **官方对照**：平台固定 3 案例 × 基础 Agent/加载 Skill × 3 次，由平台 Worker 运行；本提交没有运行或声称官方 A/B 分数。
- **本地前后对照（同一 Python 环境，同一份旧的 8 页 Attention 演示稿）**：
  - 旧装配稿（无容量阶梯）在 `check_deck.py` 下报告 **8 条 `OVERFLOW_EST` + 4 条 `TITLE_TOO_LONG`**，模板/继承本身通过；
  - 加入模板能力清单、容量阶梯、目标模板装配与页脚/页码回放后，用公共目标模板重建的 8 页稿在同一审计下 **0 error / 0 warning**，模板保留为 true，PDF 8 页且无提示；这说明改进是机械可测的，而不是文字自述。
  - 该对照是作者环境的本地技术验证，**不是**平台官方基础 Agent 对照。
- **效率**：intake、目标模板能力清单、材料解析、起始稿提取、原生图表/表格、容量阶梯、全册审计、证据/数字核验、契约映射和复核产物均由脚本一次完成；Agent 不需手工改 ZIP、重算字号层级或逐项复制契约字段。具体节省耗时/返工页数以平台正式对照为准，本提交不编造数值。
- **创新点**：
  - 目标模板 **能力清单 + 安全版式映射**：把母版/版式/占位符/主题/字号阶梯/页脚页码/异常一次提取，供装配和审计共同使用；
  - **内容保持型容量阶梯**：以模板字号阶梯为输入，向下只到可读下限，溢出标记 `needs_split`，不静默删证据；
  - **独立全册审计**：直接读回最终 PPTX 和 PDF，校验溢出、字号下限、字体/颜色覆盖、图片几何、表格、目标母版/版式/主题保留、额外/缺失部件、标题位置、页脚/页码和空占位符提示；
  - **目标模板样例页 chrome 回放**：捕获样例页的 footer/date/slide-number 占位符并回放到终稿，同步页码缓存；
  - **起始稿→目标模板迁移**：抽取图片/表格/原生图表数据/备注/`[evidence]`，重建为适配 outline，输出源稿→终稿逐页偏差和 v1/v2 版本记录；
  - **原生可编辑图表与表格**、图片 contain、精确证据/数字核验及契约镜像；
  - **可验证的契约与产物链**：模板清单、布局映射、模板继承、一致性和字体/图片审计、页偏差等全部进入 result/artifacts。

### 诚实限制与未完成项

- 作者环境没有访问官方 3 个固定案例/白板；本文“好效果”均为公开/合成材料的本地验证，官方实际得分以平台为准。
- 适配测试中 `verify_deck` 的引文回查依赖 `materials_index.json`；若工作目录不带材料索引，会如实给出证据无法回查的警告，而不是假装通过。真实运行由 intake 写入索引。
- 文本溢出与视觉审美是 CJK 感知估算 + 真实渲染目检，不是形式化证明；字体缺失/替换需要运行环境验证；表格/图表在部分渲染器中的字体/刻度可能不同。
- PICTURE 占位符在作者本地 office 渲染器中会出现提示，因此默认采用非 PICTURE 版式 + 自由图片；若目标模板只有 PICTURE 版式，需人工确认渲染安全。
- 原生图表支持常见类别图；scatter/radar/bubble/stock/多 plot 组合图未实现，会标记为不支持，需保留源图或记录限制。
- selftest 无 PDF 渲染器时结果故意为 `partial`；完整渲染路径由外层 office 工具在本地测试中验证。

---

**提交包结构（文本）**：`SKILL.md`、`README.md`、`SUBMISSION.md`、`VALIDATION.md`、`LICENSE`、`requirements.txt`、`references/`、`examples/`、`scripts/`、`GITHUB_URL.txt`。公开仓库根目录与本提交目录内容一致；`GITHUB_URL.txt` 第一行指向仓库，第二行指向 `SKILL.md`。
