---
name: academic-slide-template-adapter
description: "Adapt a paper, research material or an existing deck into a GIVEN PowerPoint template. Analyzes real template masters, layouts, placeholders, themes and font ladders; maps content roles to target layouts; applies a content-preserving size ladder with readability floors; adapts figures, tables and native charts; audits overflow, theme-font/color inheritance, image geometry and export rendering; and returns an editable deck plus per-slide evidence, layout mapping and a contract-complete result.json. Use when the task provides a target template with paper/material to generate from, or an existing deck to migrate/reformat into the target template."
---

# Academic Slide Template Adapter

Build an **editable** academic deck that genuinely uses the supplied target
template's masters, layouts, placeholders and theme, while staying truthful to
the research material. The agent owns content decisions (claims, cuts, order,
evidence, layout choices). The scripts handle template capability analysis,
assembly, the readability ladder, native charts/tables, validation, rendering
checks and contract mirroring. Never invent a number, figure, citation or render.

## Runtime paths

- Input: `/input/case.json` and the case's `task.md` (plus files it references).
- Work: `/app/work`.
- Final artifacts and result: `/app/output`, especially `/app/output/result.json`.
- Skill root in the evaluation runtime: `/skills/weekly-skill`. All commands below use that absolute root; substitute if your runtime installs it elsewhere.
- The skill itself is text-only. Decks, PDFs, images and extracted assets are produced at runtime, never pre-baked into the submission.

## When to use

Use when the task supplies a target `.pptx`/`.potx` template (possibly containing
sample slides) and asks for academic slides that **inherit that template**, or
when a supplied existing deck must be **migrated into a new target template**.
The deliverable is a native editable `.pptx`, a real rendered PDF/PNG preview,
per-slide evidence and notes, template/layout inheritance evidence, a whole-deck
format audit, and a structured result.

It does not do paper review, literature search, scientific data analysis, or
PowerPoint software development. It does not use a source deck's masters when a
separate target template is supplied.

## Non-negotiables

1. **Read the actual files** — `case_brief.md`, `template_manifest.json`, the real `task.md`, `materials_index.json`, and (for adaptation) `outline_from_deck.json` / `source_deck_content.json`. Do not trust labels alone.
2. **The target template is binding.** Final slides must use the target template's real masters, layouts and theme. Keep target masters/layouts/themes intact; do not rebuild the visual style from scratch or preserve the starting deck's template when a target template is provided.
3. **Theme inheritance.** Use layout placeholders and theme fonts/colors. Do not write run-level font names or RGB colors. The builder only writes sizes through the readability ladder; `check_deck.py` flags other overrides.
4. **Evidence is factual.** Every slide needs at least one evidence item with `locator`, `page` when available, a verbatim `quote` and `supports`. Quotes are checked against the source. Numbers on visible slides must occur in the cited evidence/page or source material.
5. **Speaker notes for every slide**, substantive rather than a copy of the visible bullets, and mentioning evidence locators where useful.
6. **Do not invent visuals or data.** Use original figures, source tables and native charts built from extracted values. If a source visual cannot be extracted, state the limitation; never draw a fake curve or placeholder screenshot.
7. **Respect readability floors.** Default floors are title 20pt, body 14pt, caption 10pt; use the manifest's values. The builder shrinks the template's type ladder only down to the floor and records every override. It never silently trims evidence text. If a page still overflows, split it or cut content with a recorded decision.
8. **Case constraints win.** The case's `target_slides`/`max_slides` are binding over outline hints. An extraction skeleton may have fewer slides than the case target; add real, sourced pages—never filler.
9. **Real preview only.** Produce a PDF/PNG with the runtime office renderer. If no renderer is available, record `render_status: unavailable` and mark the result partial; never fake a preview.
10. **Honest result.** Fill every original `output_contract` field plus `case_id`; describe missing/unavailable values with reasons in `null_reasons` and `uncertainty`. Keep partial work safe early and improve incrementally.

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

This writes a source-grounded `case_brief.md`, `case-parsed.json`,
`materials_index.json`, `template_map.json`, `template_manifest.json`,
`result.json` skeleton, and for a starting deck an `outline_from_deck.json` and
`source_deck_content.json` (plus `source_assets/`). Read the brief, the actual
task wording, and the target manifest.

Classify the route:

| Inputs | Route | What to do |
|---|---|---|
| target template + paper/material, no starting deck | **generate** | Author `/app/work/outline.json`, then build into the target template. |
| target template + starting deck (+ optional paper) | **adapt** | Read `outline_from_deck.json` and `source_deck_content.json`; edit the outline to the final content/evidence/order; rebuild into the target template with `build_deck.py`. Do not use `edit_deck.py` to preserve the source template. |
| starting deck only, no target template, local-edit wording | **edit** | Use `edit_deck.py` with `/app/work/ops.json`; preserve untouched slides byte-for-byte. Legacy route for local-only edits. |

If route or slide count is ambiguous, read `task.md`, decide, and record the
decision in the outline's `decisions` field. The case's numeric constraints win
over keyword hints.

### 2A. Generate route

1. Read the manifest's `role_preferred_safe`, readability floors, theme fonts/colors, anomalies and (if the template has sample slides) which sample layouts exist. Sample template slides are removed by the builder; their masters/layouts/themes remain.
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

1. Read `/app/work/outline_from_deck.json` (extracted source content) and `/app/work/source_deck_content.json` (inventory: source layouts, figures, tables, charts, notes, any `[evidence]` blocks, skipped decorative images). Read `template_manifest.json` for the target's role mapping and readability floors.
2. Decide the **final** slide order and content. Add slides that the source deck lacks to satisfy the case's target slide count; remove sample/placeholder source slides if they are not content. Keep source facts, figures, tables and chart values; fill/verify evidence and notes for every final slide against the paper/material.
3. Edit `/app/work/outline_from_deck.json` (or write `/app/work/outline.json`) and build it into the target template with the same `build_deck.py` command as 2A. The source deck's masters/layouts/theme must not be copied; the target template is the only style source.
4. If a source image was skipped as a logo/decorative candidate, it is listed in the report—do not silently discard an important figure. If a source native chart type is unsupported (currently scatter/radar/bubble/stock), state the limitation or render/crop the source chart as a figure; never fabricate values.
5. For an adapt result, `finalize_result.py` records source-deck→final page deviations, version records (source v1, adapted v2), and target-template inheritance.

### 2C. Edit route (local edits only, no target template)

Use only when there is no target template and the task asks for local changes to
an existing deck. Write `/app/work/ops.json` (see `references/edit-operations.md`)
and run:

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
chart placement, image geometry, template preservation and the rendered preview.
Fix hard failures; investigate unsupported-number warnings (add a verbatim quote,
correct the number, or remove the claim).

### 5. Finalize and contract-check

```bash
python /skills/weekly-skill/scripts/finalize_result.py \
  --case /input/case.json --deck /app/output/deck.pptx \
  --outline /app/work/built_outline.json \
  --workdir /app/work --output-dir /app/output \
  --render-pdf /app/output/render/deck.pdf

python /skills/weekly-skill/scripts/check_result.py \
  --result /app/output/result.json --case /input/case.json
```

`finalize_result.py` re-runs verification, registers the preview, auto-runs
`check_deck.py`, maps every `output_contract` field, and writes
`evidence_map.json`, `speaker_notes.md`, `page_gold_standard.json`, `page_diff.json`,
`consistency_scan.json`, `template_manifest.json`, `layout_mapping.json`,
`change_log.json`, `run.log`, version records and the contract mirror. Inspect
`result["status"]`, `result["status_reasons"]` and `result["consistency_scan"]`.
Use `--route adapt` only if you did not run intake.

`check_result.py` should exit 0. It checks baseline fields, every contract field,
null reasons, artifact paths, slide map coverage, evidence coverage and status
consistency. Do not finish while it has hard errors.

## What "good" looks like

- The final `.pptx` opens and is editable; title/body text, tables and charts are
  native objects; images are original and aspect-true.
- Every slide uses a real target-template layout and the target master/theme; the
  target masters/layouts/themes are preserved and no source-template layout leaked
  in (adapt route).
- Each page has a claim-bearing title, readable size (within the floors), speaker
  notes, and evidence with locator + verbatim quote; numbers are supported.
- `consistency_scan` reports no errors: no overflow, no sub-floor text, no theme
  font/color override, no image distortion, no missing PDF pages/images, no
  placeholder prompts, no target-template mismatch.
- The result mirrors all contract fields, has honest status/uncertainty, and points
  to real source files, preview, evidence map, audits, page deviations and version
  records.

## Key design choices and boundaries

- **Target template, real inheritance.** The builder analyzes and uses target
  masters/layouts/placeholders/theme. It never copies the source deck's style when
  a target template is supplied.
- **Content-preserving ladder.** Images use contain; text is shrunk only within
  the template's type ladder down to readability floors; overflowing pages are
  flagged `needs_split` rather than silently losing evidence. Cut/split decisions
  are recorded.
- **Native editable exhibits.** Figures are original images; tables are native
  tables; supported charts are native charts from extracted categories/series.
  Unsupported source chart types are reported, not faked.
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
- `references/edit-operations.md` — local-edit op schema and preservation guarantees.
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
-> check_deck.py (fix loop) -> verify_deck.py -> finalize_result.py -> check_result.py
```

Adaptation:

```text
intake.py -> edit outline_from_deck.json (target slide count + evidence)
-> build_deck.py --template target.pptx -> [office convert] -> render_preview.py
-> check_deck.py --template target.pptx --manifest ... --pdf ... -> verify_deck.py
-> finalize_result.py (source-deck page deviations + version records) -> check_result.py
```

If the request/time budget is nearly exhausted, run `finalize_result.py` and
`check_result.py` immediately and report partial results with missing pieces
identified. Never leave a case without `result.json` if the runtime allows writing it.
