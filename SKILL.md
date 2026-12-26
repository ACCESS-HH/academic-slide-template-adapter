---
name: academic-slide-template-adapter
description: "Generate, adapt or locally edit evidence-traceable academic presentations inside a supplied master/layout template. Analyzes real template masters, layouts, placeholders, themes and type ladders; plans page-level claims and notes; fills real slots with content-preserving size logic; recreates source tables and native charts from real data; audits overflow, template inheritance, chart/table values, captions, images and PDF rendering; and returns an editable deck plus per-slide evidence, version/page diffs and a contract-complete result.json. Use for paper-to-slides generation inside a target template, migrating an existing deck into a different target template, batch format/layout consistency, chart/data insertion, and local edits that must preserve untouched slides and the template."
---

# Academic Slide Template Adapter

Build or edit an **editable** academic deck that genuinely follows the supplied
master/layout template and stays truthful to the research material. The agent
owns content decisions (claims, cuts, order, evidence, notes, layout choices and
local-edit instructions). The scripts handle template capability analysis,
deterministic assembly, the readable size ladder, native charts/tables,
evidence/number/data checks, render audits, version/page diffs and contract
mirroring. Never invent a number, figure, citation or render.

## Runtime paths

- Input: `/input/case.json` and the case's `task.md` (plus files it references).
- Work: `/app/work`.
- Final artifacts and result: `/app/output`, especially `/app/output/result.json`.
- Skill root in the evaluation runtime: `/skills/weekly-skill`. All commands below use that absolute root; substitute if your runtime installs it elsewhere.
- The skill itself is text-only. Decks, PDFs, images and extracted assets are produced at runtime, never pre-baked into the submission.

## When to use

Use for academic slide **generation**, **template adaptation**, **content
editing**, **chart/table insertion**, and **iterative edits** where a real
`.pptx` deliverable is required and any of these matter: page-level claims and
speaker notes, source-grounded numbers/figures/tables/charts, real master/layout
inheritance, local edits that preserve untouched slides, and a reviewable result.

The deliverable is a native editable `.pptx`, a real rendered PDF/PNG preview,
per-slide evidence and notes, template/layout inheritance evidence, whole-deck
and data-binding audits, version/page diffs, and a structured result.

It does not do paper review, literature search, scientific data analysis, or
PowerPoint software development. A supplied target template is binding; a
starting deck is not allowed to override that target style.

## Non-negotiables

1. **Read the actual files** — `case_brief.md`, its compact template quick facts / `template_brief.md`, the real `task.md`, `materials_index.json`, and, when a starting deck exists, `outline_from_deck.json` / `source_deck_content.json`. Open `template_manifest.json` only when you need its full layout/font-ladder detail; do not trust labels alone.
2. **The target template is binding.** Final slides must use the target template's real masters, layouts and theme. Keep target masters/layouts/themes intact; do not rebuild the visual style from scratch or preserve the starting deck's template when a target template with a different design is provided. If the starting deck already uses the target design and the task asks for local changes (retitle/replace/leave untouched/add chart), use the edit route and preserve untouched slides; if the task explicitly says adapt/migrate/reformat/rebuild, follow that migration instruction even when the designs match.
3. **Theme inheritance.** Use layout placeholders and theme fonts/colors. Do not write run-level font names or RGB colors. The builder only writes sizes through the readability ladder; `check_deck.py` flags other overrides.
4. **Evidence is factual.** Every slide needs at least one evidence item with `locator`, `page` when available, a verbatim `quote` and `supports`. Quotes are checked against the source. Numbers on visible slides—including table cells and chart values—must occur in the cited evidence/page, a case constraint, or the source material.
5. **Speaker notes for every slide**, substantive rather than a copy of the visible bullets, and mentioning evidence locators where useful. Notes should fit the fixed audience/time; for a target duration `D` and `N` content slides, aim for roughly `D/N` minutes of talk per slide (2–4 sentences is only a minimum cue, not the target). `constraint_audit` reports a rough notes-based estimate (notes may be cues rather than a full script); if it is far under the budget, add substantive notes rather than padding the slide text.
6. **Do not invent visuals or data.** Use original figures, source tables and native charts built from real values. A chart's categories/series and a table's rows must match the outline and be traceable to the source/evidence; captions and `source_loc` are required. If a source visual cannot be extracted or its chart type is unsupported, preserve the source image or state the limitation—never draw a fake curve, invent values or show a placeholder screenshot.
7. **Respect the manifest's effective readability floors.** The analyzer computes `effective = min(default, template base)` per category (default title 20pt, body 14pt, caption 10pt) so a dense template is never forced *up*. The builder shrinks the template's type ladder only down to that floor and records every override. It never silently trims evidence text. If a page still overflows, split it or cut content with a recorded decision.
8. **Case constraints win.** The case's `target_slides`/`max_slides` are binding over outline hints. An extraction skeleton may have fewer slides than the case target; add real, sourced pages—never filler. Treat the fixed audience and duration as quality constraints; `constraint_audit` reports the slide count and a rough talk-time estimate.
9. **Real preview only.** Produce a PDF/PNG with the runtime office renderer. If no renderer is available, record `render_status: unavailable` and mark the result partial; never fake a preview.
10. **Honest result.** Fill every original `output_contract` field plus `case_id`; describe missing/unavailable values with reasons in `null_reasons` and `uncertainty`. Keep partial work safe early and improve incrementally. Report source coverage, narrative completeness and constraint audit; do not claim benchmark scores or hidden-case knowledge.
11. **Content and template completeness for review.** When the source supports it, aim for 2–4 exhibits per content page (original figures, native tables, native charts) and 2–4 verbatim evidence items per content page; use tables/charts for the key numbers rather than bullets alone. Write substantive notes (40–600 characters per slide is a useful target, not a cap). This is a quality target, not permission to add filler, unsupported numbers or fake visuals. Use the language of `task.md` for visible slide text and notes, but keep quoted evidence verbatim in its original language. For template work, the original→applied layout/font/color mapping must stay inspectable.

## Preflight

```bash
python -c "import pptx, lxml, PIL; print('pptx', pptx.__version__)"
```

`build_deck.py`, `edit_deck.py`, `analyze_template.py` and `extract_deck.py`
need `python-pptx`, `lxml` and `Pillow`; `pypdf` or PyMuPDF is optional for PDF
checks. If an import fails, use the runtime's scientific-Python or the supplied
office tools. Do not pretend an editable deck was produced.

## Workflow

### 1. Intake

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /input/case.json --workdir /app/work --output-dir /app/output
```

This writes a source-grounded `case_brief.md`, compact `template_brief.md` (safe
role mapping, floors, theme fonts, chrome and anomalies; the full manifest is
still written for scripts), `case-parsed.json`, `materials_index.json`,
`template_map.json`, `template_manifest.json`, a `result.json` skeleton, and for
a starting deck an `outline_from_deck.json` and `source_deck_content.json`
(plus `source_assets/`). `case-parsed.json` records `route_evidence` with
`template_relation`, migration terms and local-edit terms. Read the brief +
compact facts, the actual task wording and the relevant materials.

Confirm the route from the files and wording. `intake` records `template_relation`
(`same_design` / `different_design` / `same_file`) and separate **migration**
signals (`adapt`, `migrate`, `reformat`, `适配`, `迁移`, `重建`) and **local-edit**
signals (`retitle`, `replace`, `leave ... untouched`, `add chart`, `局部修改`).
The hint is evidence, not a verdict.

| Inputs | Route | What to do |
|---|---|---|
| target template + paper/material, no starting deck | **generate** | Author `/app/work/outline.json`, then build into the target template. |
| target template + starting deck with a different master/layout/theme | **adapt** | Read `outline_from_deck.json` and `source_deck_content.json`; edit the outline to the final content/evidence/order/narrative; rebuild into the target template with `build_deck.py`. Do not use `edit_deck.py` to preserve the source template. |
| target template + starting deck with the same design, but the task explicitly says adapt/migrate/reformat/rebuild/适配/迁移 | **adapt** | Follow the explicit migration instruction and rebuild into the target. Do not treat a same-design target as a reason to edit if the task asks for migration. |
| target template + starting deck already using that template's design (or the same file), with local-edit wording (retitle/replace/leave untouched/add chart/局部修改) | **edit** | Use `edit_deck.py` with `/app/work/ops.json`; preserve untouched slides byte-for-byte. If a target template is present, it remains the preservation reference. Do **not** rebuild the whole deck just because a template file is also supplied. |
| starting deck only, no target template, local-edit/rewrite wording | **edit** | Same local-edit route; preserve the starting master/layout/theme and all untouched slides. |

If route or slide count is ambiguous, read `task.md`, decide, and record the
decision in the outline's `decisions` field. The case's numeric constraints win
over keyword hints. For an edit route with a target template, pass the target
template/manifest to the final audit so template preservation is checked too.

### 2A. Generate route

1. Read the compact facts in `case_brief.md` / `template_brief.md` (safe role mapping, effective floors, theme fonts, chrome, anomalies). Use the full manifest only for details you need. Sample template slides are removed by the builder; their masters/layouts/themes remain.
2. Read relevant pages in `materials_index.json`. Use the actual source for numeric claims and captions, not the abstract alone.
3. Write `/app/work/outline.json` (see `references/outline-schema.md`). Minimum shape:

```json
{
  "meta": {"title": "Deck title", "target_slides": 8, "max_slides": 8, "duration_min": 10, "audience": "seminar", "template": "/input/template.pptx"},
  "narrative": {"problem": {"statement": "...", "evidence": []}, "method": {}, "results": {}, "limitations": {}},
  "slides": [
    {"role": "title", "title": "...", "subtitle": "...", "claim": "...", "bullets": [], "evidence": [], "notes": "..."},
    {"role": "content", "title": "...", "claim": "...", "bullets": ["..."], "figures": [], "tables": [], "charts": [], "evidence": [], "notes": "..."}
  ],
  "decisions": [{"action": "keep", "item": "...", "reason": "..."}],
  "open_issues": []
}
```

Every slide—including title and closing—needs at least one evidence item and
non-empty authored notes. For a figure/table/chart slide include a caption and
`source_loc`.

4. Build:

```bash
python /skills/weekly-skill/scripts/build_deck.py \
  --outline /app/work/outline.json \
  --template "<target template>" \
  --out /app/output/deck.pptx \
  --report /app/work/assembly_report.json \
  --workdir /app/work --manifest /app/work/template_manifest.json
```

The builder uses real target layouts and placeholders, inherits master/theme,
places original images aspect-true (contain), builds native editable tables and
native editable charts from extracted values, applies the size ladder, writes
notes and records every adaptation. It removes template sample slides before
building.

### 2B. Adapt route (existing deck → target template)

1. Read `/app/work/outline_from_deck.json` (extracted source content) and `/app/work/source_deck_content.json` (inventory: source layouts, figures, tables, charts, notes, any `[evidence]` blocks, skipped decorative images). Read `template_brief.md` for the target's safe role mapping, effective floors, chrome and anomalies; use the full manifest for detail.
2. Decide the **final** slide order and content. Add slides that the source deck lacks to satisfy the case's target slide count; remove sample/placeholder source slides if they are not content. Keep source facts, figures, tables and chart values; fill/verify evidence and notes for every final slide against the paper/material.
3. Edit `/app/work/outline_from_deck.json` (or write `/app/work/outline.json`) and build it into the target template with the same `build_deck.py` command as 2A. The source deck's masters/layouts/theme must not be copied; the target template is the only style source.
4. If a source image was skipped as a logo/decorative candidate, it is listed in the report—do not silently discard an important figure. If a source native chart type is unsupported (currently scatter/radar/bubble/stock), state the limitation or render/crop the source chart as a figure; never fabricate values.
5. For an adapt result, `finalize_result.py` records source-deck→final page deviations, version records (source v1, adapted v2), and target-template inheritance.

### 2C. Edit route (local changes; first-class content-editing route)

Use when the task asks for local changes to an existing deck—either with no
target template, or with a target template that already uses the same
master/layout/theme design. This is the route for compression/expansion,
audience/language changes (`replace_text`/`set_title`/`find_replace`), adding a
slide/table/chart (`add_slide` now forwards `charts`), and iterative revisions
that must preserve untouched slides byte-for-byte. Do not rebuild the deck for
these cases.

If a starting deck has no `final_outline.json` yet, first run `inspect_deck.py` or
start from `/app/work/outline_from_deck.json`; then author the final evidence plan
and `/app/work/ops.json` (see `references/edit-operations.md`). Sample ops:

```bash
python /skills/weekly-skill/scripts/inspect_deck.py \
  --deck "<starting deck>" --out /app/work/deck_inventory.json \
  --brief /app/work/deck_brief.md --outline /app/work/final_outline.json \
  --workdir /app/work

python /skills/weekly-skill/scripts/edit_deck.py \
  --deck "<starting deck>" --ops /app/work/ops.json \
  --out /app/output/deck.pptx --report /app/work/edit_report.json \
  --workdir /app/work
```

When both a target template and a same-design starting deck are supplied, use
`edit_deck.py` on the starting deck (not `build_deck.py`); the target template
remains the audit reference for template preservation. When the target has a
different master/layout/theme, use the adapt route instead.

`edit_deck.py` restores untouched original parts byte-for-byte after python-pptx
writes the package. Do not use this route to simulate template adaptation.

### 3. Render a real preview

If the runtime has the office tool family (for example `office_convert` and
`office_render`):

1. Convert `/app/output/deck.pptx` to PDF and save it under `/app/output/render/deck.pdf`.
2. Register and check it:

```bash
python /skills/weekly-skill/scripts/render_preview.py \
  --pptx /app/output/deck.pptx --pdf /app/output/render/deck.pdf \
  --outdir /app/output/render
```

Use the office rendering/inspection tool to look at representative pages: title,
dense content, figures, tables and charts. Check overflow, clipping, font
substitution, chart/table readability and any picture-placeholder prompts. If
a renderer is unavailable, keep `render_status: unavailable` and mark the result
partial; never fake a PDF.

### 4. Whole-deck format and template audit (fix loop)

Run the independent audit with the target template, manifest and rendered PDF:

```bash
python /skills/weekly-skill/scripts/check_deck.py \
  /app/output/deck.pptx --out /app/output/consistency_scan.json \
  --template "<target template>" \
  --manifest /app/work/template_manifest.json \
  --pdf /app/output/render/deck.pdf
```

It reports machine-readable findings with fix hints. Run it after every rebuild
and render; fix errors before finalizing. Main codes:

- `OVERFLOW_EST` / `OVERFLOW_AUX`, `TITLE_TOO_LONG`, `MISSING_TITLE`, `MISSING_NOTES`;
- `FONT_SIZE_FLOOR`, `FONT_OVERRIDE`, `COLOR_OVERRIDE`, `BULLET_FONT_OVERRIDE`;
- `IMAGE_DISTORTION`, `TABLE_FONT_FLOOR`, `TABLE_OFF_SLIDE`, `SHAPE_OFF_SLIDE`;
- `LAYOUT_NOT_IN_TEMPLATE`, `MISSING_TARGET_LAYOUT`, `EXTRA_LAYOUT`, `EXTRA_MASTER`,
  `THEME_MISMATCH`, `SLIDE_SIZE_MISMATCH`, `TEMPLATE_PART_MISSING/MODIFIED`;
- `TITLE_POSITION_DRIFT`, `FOOTER_NOT_INHERITED`, `SLIDENUM_NOT_INHERITED`;
- `PDF_PAGE_MISMATCH`, `PDF_PLACEHOLDER_PROMPT`, `PDF_IMAGES_MISSING`,
  `PDF_IMAGE_COUNT_DIFF`, `PDF_TITLE_MISSING`, `PDF_EMPTY_PAGE`,
  `THEME_FONT_NOT_IN_PDF`.

The audit does not trim or shrink your deck; it only reports. Rebuild with
revised content/size choices, then re-render and re-check.

Then run the evidence/template verifier:

```bash
python /skills/weekly-skill/scripts/verify_deck.py \
  --deck /app/output/deck.pptx \
  --outline /app/work/built_outline.json \
  --workdir /app/work --out /app/output/verification.json \
  --render-report /app/output/render/render-report.json
```

`verify_deck.py` checks per-slide evidence/quotes/numbers, notes, figure/table/
chart placement, **stored table/chart data vs the outline**, per-visual source
provenance, captions/source_loc, image geometry, template preservation (edit
preservation too), constraint/time audit and the rendered preview. Fix hard
failures; investigate unsupported-number or data-provenance warnings (add a
verbatim quote, correct the data, or remove the unsupported claim). Chart data
labels are suppressed automatically on dense multi-series/many-category charts to
avoid overlap; this is recorded in the assembly report.

### 5. Finalize and contract-check

```bash
# finalize_result.py selects the route-specific default outline:
#   generate/adapt -> built_outline.json;  edit -> final_outline.json.
# Pass --outline only when you deliberately need a different file.
python /skills/weekly-skill/scripts/finalize_result.py \
  --case /input/case.json --deck /app/output/deck.pptx \
  --workdir /app/work --output-dir /app/output \
  --render-pdf /app/output/render/deck.pdf

python /skills/weekly-skill/scripts/check_result.py \
  --result /app/output/result.json --case /input/case.json
```

`finalize_result.py` re-runs verification, registers the preview, auto-runs
`check_deck.py`, maps every `output_contract` field, and writes
`evidence_map.json`, `speaker_notes.md`, `page_gold_standard.json`, `page_diff.json`,
`consistency_scan.json`, `template_manifest.json`, `layout_mapping.json`,
`change_log.json`, `run.log`, version records, `constraint_audit`,
`source_coverage` and the contract mirror. It also adds the review fields
`slides[]` (full per-slide content), `template_rule_map[]` (per-page target
layout, template original values, applied values, rationale, inheritance) and
`font_color_layout_mapping` to `result.json`; these are **additive** and preserve
every original v2/v2.1 field. Inspect `result["status"]`,
`result["status_reasons"]`, `result["template_rule_map"]` and
`result["consistency_scan"]`.
Use `--route adapt` only if you did not run intake. If you rebuilt the deck after
an old render, pass the fresh `--render-pdf`; finalize re-registers a newer PDF
instead of trusting a stale render report.

`check_result.py` should exit 0. It checks baseline fields, every contract field,
null reasons, artifact paths, slide map coverage, evidence coverage and status
consistency. Do not finish while it has hard errors.

## What "good" looks like

- The final `.pptx` opens and is editable; title/body text, tables and charts are
  native objects; images are original and aspect-true.
- Every slide uses a real target-template layout and the target master/theme; the
  target masters/layouts/themes are preserved and no source-template layout leaked
  in (adapt route). On a local edit, untouched slides and the target/starting
  template must be preserved; the target audit is also run when a target template
  is supplied.
- Each page has a claim-bearing title, readable size (within the floors), speaker
  notes, and evidence with locator + verbatim quote; numbers are supported.
  Table/chart data matches the outline and its values are traceable to cited
  evidence/pages; captions are rendered and have a source locator.
- `consistency_scan` reports no errors: no overflow, no sub-floor text, no theme
  font/color override, no image distortion, no missing PDF pages/images, no
  placeholder prompts, no target-template mismatch. PDF title extraction accounts
  for wrapped titles.
- Narrative coverage, source coverage, time/audience constraints and version/page
  diffs are explicit; the result mirrors all contract fields, has honest
  status/uncertainty, and points to real source files, preview, evidence map,
  audits, page deviations and version records.
- `result.json` carries the full per-slide review surface in `slides[]` and the
  template original → applied mapping in `template_rule_map[]` /
  `font_color_layout_mapping` (additive to the proven v2/v2.1 fields). These
  fields make the template adaptation inspectable without opening every artifact.

## Key design choices and boundaries

- **Target template, real inheritance.** The builder analyzes and uses target
  masters/layouts/placeholders/theme. It never copies the source deck's style when
  a different target template is supplied. A compact `template_brief.md` gives the
  planning facts without forcing the agent to read the full manifest.
- **Route fidelity.** Different-design target + starting deck => adapt/rebuild.
  Same-design target + explicit migration wording => adapt; same-design target
  (or same file) + local-edit wording => first-class edit with byte-preserved
  untouched slides. The intake records `template_relation`, migration terms and
  local-edit terms; the final audit also checks target-template preservation when
  one is supplied.
- **Content-preserving ladder.** Images use contain; text is shrunk only within
  the template's type ladder down to effective readability floors. Floors are
  `min(default, template base)` so dense templates are not forced upward; overflowing
  pages are flagged `needs_split` rather than silently losing evidence. Cut/split
  decisions are recorded; chart data labels are suppressed on dense charts.
- **Native editable exhibits with data binding.** Figures are original images;
  tables are native tables; supported charts are native charts from real
  categories/series. `verify_deck.py` compares stored table/chart data to the
  outline, includes chart values in numeric-support checks, checks per-visual
  source citations, and warns on missing captions/source_loc. Unsupported source
  chart types are reported, not faked. `add_slide` on the edit route also accepts
  native charts.
- **Picture-placeholder safety.** Some office renderers draw “Double-click to add
  an Image” on PICTURE placeholders. `role_preferred_safe` excludes them by default;
  the builder uses non-picture target layouts and overlays original images. If you
  opt into picture layouts, visually verify the rendered PDF for prompts.
- **Chrome.** The target manifest lists footer/slide-number placeholders and
  whether the template's sample slides use them. The builder captures target
  sample-slide footer/date/slide-number placeholders before removing sample
  slides and replays them on the final slides (slide-number cached values are
  synced); `check_deck.py` reports missing chrome. If the target template has no
  sample-slide chrome, the builder does not invent footer text.
- **No hidden-case assumptions.** The skill was authored without access to the
  official hidden cases. All examples are synthetic or clearly attributed public
  demo material. Run on the runtime's real files and contract; report actual
  outcomes, not invented benchmark scores.

## Reference map

Load only what you need:

- `references/workflow.md` — route tree, file map, end-to-end sequence.
- `references/input-and-route.md` — case shapes, constraints, route evidence, contract extraction.
- `references/outline-schema.md` — outline/evidence/figure/table/chart/notes schema and authoring rules.
- `references/edit-operations.md` — first-class local-edit/rewrite op schema, chart add_slide and preservation guarantees.
- `references/evidence-and-numbers.md` — quote policy, numeric checks, page locators, uncertainty.
- `references/template-render-preservation.md` — template manifest, role mapping, placeholders, theme/font/color, image/chart/table handling, font floors, render checks.
- `references/result-and-contract.md` — result.json fields (including template/layout/consistency/font/page-deviation fields), mapping, status, artifacts.
- `references/failure-playbook.md` — recovery for missing software, PDFs, figures, renderers, overflow, chart/font/template failures and contract gaps.
- `references/quick-prompt.md` — compact prompt you can paste into a fresh agent session.

Examples (synthetic, clearly labelled): `examples/README.md`.

## Minimum end-to-end shape

Generation:

```text
intake.py -> author outline.json -> build_deck.py -> [office convert] -> render_preview.py
-> finalize_result.py (auto-runs verify + check_deck) -> check_result.py
```

Adaptation (different-design target template, or same-design target with explicit migration wording):

```text
intake.py -> edit outline_from_deck.json (target slide count + evidence + narrative)
-> build_deck.py --template target.pptx -> [office convert] -> render_preview.py
-> finalize_result.py (source-deck page deviations + version records) -> check_result.py
```

Local edit (same-design target optional):

```text
intake.py -> inspect_deck.py / author final_outline.json + ops.json -> edit_deck.py
-> [office convert] -> render_preview.py -> finalize_result.py -> check_result.py
```

`check_deck.py` and `verify_deck.py` can be run separately for earlier diagnosis,
but finalize re-runs both automatically. If the request/time budget is nearly
exhausted, run `finalize_result.py` and `check_result.py` immediately and report
partial results with missing pieces identified. Never leave a case without
`result.json` if the runtime allows writing it.
