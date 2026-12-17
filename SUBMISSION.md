# 学术 PPT 模板与格式适配 — 提交说明（v2）

- 题目：Agentic Science Playground「学术 PPT 模板与格式适配」（challenge `ppt-710fbc72`，ARMI:2611.000103v3）
- 作品名：`academic-slide-template-adapter`
- 入口：`SKILL.md`（运行时把技能根安装为 `/skills/weekly-skill`）
- 公开仓库：https://github.com/ACCESS-HH/academic-slide-template-adapter
- 许可：MIT（见 `LICENSE`）
- 版本：v2.1（2026-12-17）；在首版基础上重构，并把 v2 的 45 文件 / 103-entry 提交收敛回 38 个 Skill 文件 / 41 个输出文件（约 95 entries），以规避 v2 外部评估阶段的 `evaluation_error`。

> 本提交包只含 UTF-8 文本文件。本地验证使用公开演示材料和合成夹具，不含正式测试答案、隐藏案例材料、二进制文档或任何账号凭证。作者环境没有取得官方 3 个固定案例/白板；本文中的测试均为本地可复现结果；官方 3 案例 A/B 分数以平台评分为准，本提交不声称或编造新的官方分数。

## 好任务

把一套学术演示稿迁到新模板，或把论文/研究材料按指定模板成稿，是组会、开题/中期、答辩和项目评审中真实且高频的工作。难点不是“把内容放进 PPT”或“换一套配色”，而是六类要素同时成立：

1. **模板是否真实套用**：母版、版式、占位符的继承关系可查；不是重画相似外观；
2. **页结构与主线**：研究问题 → 方法 → 结果 → 限制，逐页有主张；
3. **图表引用**：文字、数字、图号、表号、图表数据与源材料一致；
4. **讲解逻辑**：固定受众/时间/页数下的取舍、讲稿与页序；
5. **版式约束与字体颜色**：固定版心、标题/正文溢出、多图多表、字号下限、主题字体/配色、跨页一致；
6. **导出渲染与局部编辑**：PDF 与 PPTX 一致；压缩/扩写/换页/加图表时，不破坏未改动页和模板。

通用 Agent 常见失败是：把段落灌进默认模板、母版/版式没有真正继承、溢出后把字号压到不可读、图表拉伸变形、只修封面和前三页、导出后字体/图片异常、整册无法按记录复跑。本题要求 Skill 在组织方固定 3 案例上实际运行。`academic-slide-template-adapter` 把其中可检查、可复跑的部分做成确定性流程：**真实目标模板能力清单 → 页级内容/版式映射 → 有效可读字号阶梯 → 原生图表/表格与等比图片 → 独立全册审计 → 逐页证据/讲稿 → 结构化 result 与版本/偏差记录**。

## 好作品

### 怎么用

运行时由平台把技能安装到 `/skills/weekly-skill`，输入为 `/input/case.json` 和真实材料。

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /input/case.json --workdir /app/work --output-dir /app/output
```

`intake.py` 分析题面、文件角色、材料与目标模板能力，写 `case_brief.md`、**紧凑的 `template_brief.md`**、`case-parsed.json`、`materials_index.json`、`template_map.json`、`template_manifest.json`；若存在起始稿，还写 `outline_from_deck.json`、`source_deck_content.json` 和 `source_assets/`。记录的 `template_relation`（`same_file` / `same_design` / `different_design`）配合两层意图信号——**migration**（`adapt/migrate/reformat/迁移/适配/重建`）与 **local edit**（`retitle/replace/leave untouched/add chart/局部修改`）——帮助区分重建与局部编辑；最终以题面为准。`case-parsed.json` 的 `route_evidence` 会列出命中的词和关系。

| 路线 | 输入 | 动作 |
|---|---|---|
| **generate** | 目标模板 + 论文/材料 | 写 `/app/work/outline.json`；用 `build_deck.py --template <目标模板> --manifest /app/work/template_manifest.json` 在目标模板中成稿。 |
| **adapt** | 目标模板 + **不同设计**的起始稿；或同设计目标模板但题面明确要求“适配/迁移/重排/重建” | 读 `outline_from_deck.json` / `source_deck_content.json`；编辑为最终内容/页序/证据/叙事；用 `build_deck.py` 在**目标模板**中重建；不保留源模板风格。 |
| **edit** | 目标模板与起始稿**同设计或同文件**且是局部修改（retitle/replace/leave untouched/add chart/局部修改）；或无目标模板的局部改写 | `inspect_deck.py` → `final_outline.json` + `ops.json` → `edit_deck.py`；未改页/母版/版式/主题/备注按原始字节恢复；同设计目标模板作为保留审计参照。 |

随后统一：

1. 用运行环境 office 工具真实导出 PDF；
2. `render_preview.py` 登记并检查页数/字体/标题文本；
3. `finalize_result.py` 自动重跑 `verify_deck.py` 与 `check_deck.py`，写结果与全部产物；`check_result.py` 复核契约和产物路径。  
   `check_deck.py` / `verify_deck.py` 也可单独提前跑用于修复循环。

### 关键能力

**v1 已有并保留的模板内核**：真实目标模板能力清单（母版/版式/占位符/主题/字号阶梯/页脚页码/异常）、样例页移除、真实占位符装配、主题字体/配色继承、目标样例页 chrome 回放、内容保持型 CJK 感知字号阶梯、原生图表/表格、图片 contain、起始稿迁移抽取、全册/PDF 独立审计、局部编辑字节保留、证据/数字核验、契约镜像和版本记录。

**v2 新增或修复**：

1. **路线保真（同设计目标模板不再被重建，且不误伤同设计迁移）**：`intake` 用母版/版式/主题摘要比较 `template_relation`，再分别识别 migration（`adapt/migrate/reformat/迁移/适配/重建`）与 local-edit（`retitle/replace/leave untouched/add chart/局部修改`）信号。不同设计 → adapt；同设计 + 显式 migration → adapt（按题面重建）；同设计 + 局部修改 → **edit**，未改页字节保持、目标模板仍作为审计参照。`adapt-chart` 的同设计“Adapt”案例仍走 adapt，`edit-target` 的同设计“Local edit”案例走 edit；v1 对两者都判 adapt，局部编辑场景会重排整册并失去未改页保留。
2. **表格/图表真实数据核验**：`verify_deck.py` 读回最终 PPTX 中**实际存储**的表格单元格与图表 categories/series，与 outline 逐项比较；图表/表格数值进入数字与引文支持检查；每张视觉数据检查来源与 caption/`source_loc`；密集多系列图表自动关闭重叠数据标签。负例测试中，被篡改的图表 v1 判通过，v2 判 `chart_data_mismatch`。
3. **有效字号下限**：`analyze_template.py` 记录 requested floors、模板 base 与 **effective = min(default, template base)**（默认标题 20 / 正文 14 / 说明 10）。12pt 密排模板在 v2 中保持 12pt，不再被默认 14pt 强行抬高；同时记录模板 base、请求值与实际使用值，便于复核。
4. **版式/图注/PDF 修复**：图注高度从粗略字符估算改为词/CJK 感知估行（表头最小列宽 v1 已有），密集图表标签防重叠；重建后向 finalize 传入新 `--render-pdf` 时会重新登记，不再被旧渲染报告遮蔽（标题/正文去重与 PDF 换行匹配 v1 已有并保留）。
5. **局部编辑与图表**：同设计目标模板进入 edit；`add_slide` 可将 `charts` 转为原生可编辑图表；源稿→最终页 diff、source v1 / edited v2 版本记录、未改页 raw-identical 统计齐全。
6. **结果完整性与讲稿预算**：当 outline 只有 slides 时，叙事四项会补全缺失部分并显式标记 `derived_from_slides`（v1 仅按 role 分桶，可能留下缺口）；新增 `constraint_audit`（受众/页数/时长与基于讲稿的讲话时间估算）、`source_coverage`、页面金标准的表格/图表数据、per-visual 引文、caption/source 与数字检查；讲稿指导改为按 `D/N` 分钟/页分配（2–4 句只是最低 cue，不是固定时长演讲的目标）；契约字段逐项映射到顶层与 `output_contract`。
7. **易用性和可复核**：`template_brief.md` 提供选版式所需紧凑事实；`finalize_result.py` 自动验证+全册审计；新增不同设计 adapt、图表迁移、同设计 edit 的本地夹具与 v2.1 bundle 规模验证。

### 输入/输出、适用条件与边界

- 输入：`/input/case.json` + 实际材料（PDF/Markdown/DOCX/表格/图片）、目标 `.pptx`、可选起始 `.pptx`；工作目录 `/app/work`、输出 `/app/output`。
- 适用：指定模板的学术汇报生成；既有演示稿迁入不同目标模板；目标模板与源稿同设计时的局部修改；需要真实母版/版式继承、字号下限、图表/图片适配、整册一致性、逐页证据、导出复核和可回退版本的案例。
- 不适用：文献综述/科学发现、数据分析建模、复杂科学绘图算法、视频/交互网页制作；也不替代作者对科学结论的判断。
- 已知边界：PICTURE 占位符默认安全避开（部分 office 渲染器会显示提示）；原生图表覆盖常见类别图，scatter/radar/bubble/stock/多 plot 组合图不支持，会保留源图或记录限制；字体是否可用取决于运行环境；文本溢出/视觉审美是估算+真实渲染目检；同一设计的目标模板如果题面明确要求“全册重建”仍应按题面走 adapt；本包不预置隐藏案例答案。

### 最小示例

见 `examples/README.md`：`example_case.json`（合成 fixture、目标模板与契约字段）、`example_material.md`、`example_outline.json`（精确引文、原生表格、讲稿、叙事）、`example_result.json`（明确标注 illustrative 的示意 result）、`example_ops.json`（局部编辑）。示例不冒充正式案例；原生图表/表格数据绑定由脚本、验证记录与负例覆盖，不另附夹具。

## 好效果

### 本地可复现验证（非官方评分）

作者环境：Python 3.12.14、python-pptx 1.0.2、lxml 6.1.3、Pillow 12.3.0、pypdf 7.4.0；PDF 由作者环境的 office 工具真实转换；未访问官方隐藏案例。详细命令/数据见 `VALIDATION.md`。

| 测试 | 结果 |
|---|---|
| **generation-full**：公开 Attention 论文 + 公共目标模板（4 样例页），8 页，12 个 contract fields | 8 页；样例页移除、母版/版式/主题保留；`template_preserved=true`；讲稿/证据 8/8；`verify` pass、`consistency_scan` pass（0 errors/0 warnings）；PDF 8 页、无空占位符；契约 **12/12**；`check_result` pass；**complete**；18 个 artifacts。 |
| **adapt-full**：公共起始稿 → 同设计目标模板（题面要求 adapt），13 个 contract fields | 3 页；目标模板继承通过；源稿→终稿 page diff；source v1 + adapted v2；`verify` pass、一致性 pass；契约 **13/13**；**complete**。 |
| **adapt-diff**：公共起始稿 → **不同设计**目标模板（默认 Office 母版），13 个 contract fields | `template_relation=different_design`；3 页；目标母版/版式/主题保留；源版式未泄漏；`verify` pass、一致性 pass；契约 **13/13**；**complete**。 |
| **chart-full**：合成数据 + 原生图表，12 个 contract fields | 3 页；实际存储的 categories/series 与 outline 一致；图表值进入数字/来源检查；`verify` pass；契约 **12/12**；**complete**。 |
| **adapt-chart**：带原生 column chart 的起始稿 → 同设计目标模板，题面“Adapt”，12 个 contract fields | `template_relation=same_design`、migration 信号命中、route adapt；抽取到源图表 2 series × 3 categories；重建原生图表；目标模板保留；source v1 + adapted v2；`verify` pass；契约 **12/12**；**complete**。 |
| **edit-target**：同设计目标模板 + 起始稿局部编辑，11 个 contract fields | 4 页；2/2 未改页 raw-identical；目标模板保留；`add_slide` 新增原生图表；source v1 + edited v2；`verify` pass、一致性 pass；契约 **11/11**；**complete**。 |
| **edit-full**：无目标模板的局部编辑，9 个 contract fields | 4 页；未改页保留、图表新增、source v1 + edited v2；契约 **9/9**；**complete**。 |
| **selftest.py** | 生成 3 页、编辑 4 页；0 个硬错误、exit 0；仅因作者环境在 selftest 中无 PDF 渲染器而如实 partial。 |

### v1 → v2 针对性对照（同一输入/模板/环境）

- **同设计局部编辑路由**：同一 `edit-target` case，v1 `route_hint=adapt`，没有 `template_relation`；v2 `route_hint=edit`、`template_relation=same_design`，并保留 2/2 未改页。另一个同设计但题面写“Adapt”的 `adapt-chart` case，v2 `route_hint=adapt`（migration 信号），说明 edit 修复没有把真正的迁移误判成局部编辑。
- **篡改图表数据**：同一被篡改的原生图表，v1 `verify_deck` 返回 `warn` 且没有图表数据错误；v2 返回 `fail`，报 `chart_data_mismatch`（期望的 2 series×3 categories 未匹配任何存储图表），并产生数字支持警告。
- **12pt 模板字号下限**：同一 12pt 母版模板，v1 有效正文下限为 14pt；v2 为 12pt（`min(default, template base)`），不把密排模板强行抬高。
- **格式回归检查**：710 v1 的 8 页 generation 终稿用 v2 全册审计仍是 **0 errors / 0 warnings**；v2 不制造不存在的格式回归。
- 这些是本地技术前后对照，不是平台官方基础 Agent 对照；官方对照由平台按固定案例运行。

### 使用增益（可验证记录）

- **效率**：模板能力清单/紧凑摘要、材料解析、起始稿抽取、原生图表/表格、容量阶梯、全册/数据审计、证据/数字核验、契约镜像与 ~20 个 artifacts 均由脚本完成；Agent 不需手工改 ZIP、重算字号层级或逐项复制契约字段。实际节省耗时/返工页数以平台正式 A/B 为准，本提交不编造数值。
- **质量**：v2 修复了“同设计局部编辑被误重建”“表格/图表数据只查放置、不查值”“密排模板被默认下限抬高”“旧渲染报告导致 PDF 标题误报”等会影响真实交付的缺陷；证据/数字/图注/数据绑定与模板继承都有可复核产物。
- **创新点**：目标模板**能力清单+安全版式映射+样例 chrome 回放**；**有效字号下限**与内容保持型阶梯；**原生图表/表格真实数据绑定与负例检测**；**同设计 edit / 不同设计 adapt 的路由与未改页字节保留**；独立全册/PDF 审计与页面金标准数据检查；完整契约与版本/偏差记录。
- 与 python-pptx、Marp/Slidev、Gamma/Copilot 类方案及普通学术模板包相比，本作品补齐的是“真实母版/版式继承 + 源级证据/数据核验 + 未改页字节保持 + 可复跑审计”这一组合；边界与限制见上。

### 诚实限制与未完成项

- 作者环境没有访问官方 3 个固定案例/白板；官方效果/分数以平台为准，本提交不声称新的官方分数。
- 本地 generation/adapt/adapt-diff/chart/edit 测试使用公开论文、公共演示模板和合成夹具；`constraint_audit` 对短 cue 讲稿的估算低于目标时长，已作为 informative 字段保留，未伪造 `within_time_budget=true`。
- 文本溢出/审美/时间匹配是估算+真实渲染/目检；不是形式化证明；字体替换取决于运行环境。
- 原生图表覆盖常见类别图；复杂图表/扫描页/矢量图/位图表格仍需运行环境渲染/OCR 或保留源图。
- 目标模板与起始稿的路由以题面为准；`intake` 的 `template_relation` 与 route hint 是证据，不是替代 Agent 的判断。若把同设计目标模板误用于 rebuild，会丢失局部保留优势；因此 v2 把同设计+局部修改明确归 edit。
- 本提交包为 38 个 Skill UTF-8 文本文件 / 41 个输出文件（50 文件/500KB 每文件/2MB 总计限制内；根目录另有 SUBMISSION.md、README.md、GITHUB_URL.txt），无二进制文档、无凭证、无隐藏案例答案。bundle entries 约 95，低于失败 v2 的 103；v1 的 41 文件 / 95 entries 包此前成功出分。

---

**提交包结构**：`SKILL.md`、`README.md`、`SUBMISSION.md`、`VALIDATION.md`、`LICENSE`、`requirements.txt`、`GITHUB_URL.txt`、`references/`、`examples/`、`scripts/`。公开仓库根目录与本提交包一致；`GITHUB_URL.txt` 第一行为仓库，第二行为 `SKILL.md`。
