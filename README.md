# academic-slide-template-adapter

**Evidence-traceable academic deck generation, target-template adaptation, native data-bound charts and surgical local editing.**

- Challenge: Agentic Science Playground `ppt-710fbc72` — 学术 PPT 模板与格式适配 (Academic Presentation Template and Layout Adaptation)
- Skill entry: [`SKILL.md`](SKILL.md)
- Public repository: https://github.com/ACCESS-HH/academic-slide-template-adapter
- License: MIT
- Version: **v2.1** (2026-12-17), a corrected optimization of the first scored submission. The v2 bundle (45 outputs) returned an external `evaluation_error`; v2.1 keeps the improved engine but returns the submission to the previously scored footprint (41 outputs, 38 Skill files) and removes non-required extras.

The skill turns real research material or an existing deck into an **editable** academic `.pptx` that follows the supplied master/layout template, keeps per-slide evidence and speaker notes, builds native tables and charts from real data, audits the rendered result, and returns a contract-complete `result.json`. It targets the three things academic presenters do repeatedly: **making a deck inside a given template, migrating an existing deck into a target template, and making local revisions without breaking the rest.**

---

## v2 at a glance

The v1 adapter already had the real target-template capability manifest, sample-slide removal and chrome replay, target-template adaptation, native charts/tables, a content-preserving type ladder, whole-deck/PDF audit and byte-preserving local edits. v2 keeps that template kernel and closes the gaps most likely to fail on real cases and the rubric:

| Area | v2 improvement |
|---|---|
| Route fidelity | `intake` compares master/layout/theme digests and records `template_relation` (`same_design`, `different_design`, `same_file`), plus separate **migration** (`adapt/migrate/reformat/重建/适配`) and **local-edit** (`retitle/replace/leave untouched/add chart/局部修改`) signals. Different-design target → adapt; same-design target + explicit migration → adapt; same-design target + local-edit wording → first-class **edit** with byte-identical untouched slides and the target template as preservation reference. The two signals keep an adapt case with a same-design target from being over-corrected into an edit. v1 sent target+starting-deck to adapt unconditionally. |
| Real table/chart data binding | `verify_deck.py` reads the **stored** table rows and native chart categories/series and compares them to the outline; chart/table values are included in numeric and citation checks; every visual is checked for source provenance and caption/`source_loc`. Dense chart labels are suppressed to avoid overlap. A corrupted-chart negative test passes in v1 and fails in v2 with `chart_data_mismatch`. |
| Readable type floors for dense templates | The analyzer records requested floors, template base sizes and the **effective** floor `min(default, template base)` (title 20 / body 14 / caption 10 defaults). A 12pt template body stays 12pt in v2; v1 forced 14pt. Floors, bases and overrides are recorded. |
| Layout fit and PDF fidelity | Word/CJK-aware caption height (v1 used a raw character estimate), dense-chart label suppression, and finalize re-registering a fresh `--render-pdf` instead of letting a stale report mask it. Title/body-overflow de-duplication and wrapped-title normalization were already in v1 and remain. |
| Local editing | `add_slide` can add native charts; same-design target templates are accepted as the preservation reference; page/source diffs and version records remain. |
| Result completeness | `constraint_audit` (audience/time/talk-time estimate), `source_coverage`, page-gold checks for table/chart data, per-visual citations and captions, and a narrative fallback that now completes all four parts explicitly flagged `derived_from_slides`. Speaker-note guidance now budgets `D/N` minutes per slide (2–4 sentences is only a minimum cue). Complete contract mirroring remains. |
| Usability | Compact `template_brief.md` in addition to the full manifest; finalize auto-runs verify + whole-deck audit; explicit route/local validation fixtures and a broader local validation suite. |

The v1 generation deck remains clean under the v2 whole-deck audit; v2's local evidence is therefore **targeted**: route (v1 `adapt` → v2 `edit`), data integrity (v1 pass → v2 fail on tampered charts), and dense-template floors (v1 14pt → v2 12pt). See [`VALIDATION.md`](VALIDATION.md).

---

## Use it

Runtime layout expected by Playground: input at `/input/case.json` + real materials, work directory `/app/work`, final artifacts `/app/output`, skill installed at `/skills/weekly-skill`. Substitute paths in another runtime.

### 1. Intake and route check

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /input/case.json --workdir /app/work --output-dir /app/output
```

This writes:

- `case_brief.md` and compact `template_brief.md` (safe roles, effective floors, theme fonts, sample chrome, anomalies)
- `case-parsed.json`, `materials_index.json`, `template_map.json`, `template_manifest.json`
- for a starting deck: `outline_from_deck.json`, `source_deck_content.json`, and extracted source assets
- `result.json` skeleton and the per-slide/page data

Read the actual `task.md` and `case_brief.md`; confirm the route (the intake hint is not a verdict):

| Inputs | Route |
|---|---|
| target template + material, no starting deck | **generate** |
| target template + starting deck with a different master/layout/theme | **adapt** (rebuild into the target) |
| target template + starting deck with the same design, but explicit adapt/migrate/reformat/rebuild/适配/迁移 wording | **adapt** (follow the migration instruction; rebuild into target) |
| target template + starting deck already using that design, or the same file, with local-edit wording | **edit** (preserve untouched slides; target is an audit reference) |
| starting deck only, local-edit/rewrite wording | **edit** |

`case-parsed.json` records `route_evidence.template_relation`.

### 2A. Generate

Author `/app/work/outline.json` (schema in [`references/outline-schema.md`](references/outline-schema.md)), then:

```bash
python /skills/weekly-skill/scripts/build_deck.py \
  --outline /app/work/outline.json \
  --template "<target template>" --out /app/output/deck.pptx \
  --report /app/work/assembly_report.json --workdir /app/work \
  --manifest /app/work/template_manifest.json
```

The builder removes target sample slides, uses real target layouts/placeholders, inherits master/theme, applies the effective size ladder, places images with contain, builds native tables and charts, writes notes, and captures/replays target sample chrome.

### 2B. Adapt an existing deck to a different target template

Read `outline_from_deck.json` + `source_deck_content.json`, edit the outline for final slide count/order/evidence/narrative, then run the same `build_deck.py --template <target>` command. Do not use `edit_deck.py` to preserve the source template when the target design differs.

### 2C. Local edit (same-design target optional)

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

Ops cover rewrite/compression/expansion (`replace_text`, `set_title`, `append_bullets`), notes, find/replace, slide add/delete/move/duplicate, images, tables, and (in `add_slide`) native charts. Untouched slides, masters, layouts, themes and notes are restored byte-for-byte from the source package. `finalize_result.py` writes source-vs-final page diffs, version records and the edit preservation audit.

### 3. Render, audit and finalize

Render with the runtime's office tool (for example `office_convert`) to `/app/output/deck.pdf`, register it, then finalize:

```bash
python /skills/weekly-skill/scripts/render_preview.py \
  --pptx /app/output/deck.pptx --pdf /app/output/deck.pdf \
  --outdir /app/output/render

python /skills/weekly-skill/scripts/finalize_result.py \
  --case /input/case.json --deck /app/output/deck.pptx \
  --outline /app/work/built_outline.json \
  --workdir /app/work --output-dir /app/output \
  --render-pdf /app/output/deck.pdf

python /skills/weekly-skill/scripts/check_result.py \
  --result /app/output/result.json --case /input/case.json
```

`finalize_result.py` re-runs verification, registers a newer supplied PDF, auto-runs `check_deck.py`, maps every contract field, and writes the audit/evidence/version artifacts. `check_deck.py` and `verify_deck.py` can be run separately for earlier diagnosis.

---

## What the adapter checks

- **Target-template inheritance**: masters, layouts, theme parts, slide size, sample-slide chrome (footer/date/slide-number), target-layout usage and missing/extra template parts; source layouts are not allowed to leak in the adapt route. `template_preserved` and `batch_consistency` are evidence, not self-assertion.
- **Content truth**: every slide needs `{locator, page, quote, supports}`; quotes are checked against parsed sources. Numbers—including table cells and chart values—must occur in cited evidence/page, a case constraint, or the source material. Visual values need provenance; captions and `source_loc` are required/checked.
- **Native data binding**: stored table rows and chart categories/series are compared to the outline; chart data is checked in a negative test that v1 missed.
- **Layout/fonts/images**: effective type floors, no run-level font/colour/bullet overrides, image aspect/crop, table fonts, dense-chart labels, caption fit, title/body estimates and PDF page count/title/image checks.
- **Case constraints**: slide count, audience, duration and a rough notes-based talk-time estimate are audited; notes should fit the fixed duration. Missing/unverified pieces are reported as `partial` with reasons.
- **Local-edit preservation**: untouched slides and package parts are raw-identical; target template preservation is checked when a same-design target is supplied; version records and source→final diffs are written.

## Local validation (public/synthetic fixtures, not official results)

Full details and commands are in [`VALIDATION.md`](VALIDATION.md). The official 3-case A/B score is the platform's and is not claimed here.

| Fixture | Route | Result |
|---|---|---|
| `generation-full`: Attention paper + public target template (4 sample slides), 8 target slides, 12 fields | generate | **8 slides**, verification **pass**, consistency **pass**, template preserved, contract **12/12**, **complete**, 0 warnings, 18 artifacts |
| `adapt-full`: public starting deck + public target template + paper, 13 fields | adapt | **3 slides**, target template inherited, source→final deviations, source v1 + adapted v2, verification **pass**, consistency **pass**, contract **13/13**, **complete**, 0 warnings |
| `adapt-diff`: public starting deck + **different-design** target (default Office master), 13 fields | adapt | `template_relation=different_design`, route adapt, **3 slides**, target masters/layouts/theme preserved, no source-layout leak, contract **13/13**, **complete**, 0 warnings |
| `chart-full`: synthetic target case with native chart data, 12 fields | generate | **3 slides**, stored chart categories/series match outline, chart values supported, contract **12/12**, **complete**, 0 warnings |
| `adapt-chart`: starting deck with a native column chart + same-design target, migration wording, 12 fields | adapt | **3 slides**, extraction found the source chart (2 series × 3 categories), rebuilt native chart, target preserved, source v1 + adapted v2, contract **12/12**, **complete**, 0 warnings |
| `edit-target`: same-design target template + starting deck, local edit, 11 fields | edit | **4 slides**, untouched slides raw-identical (2/2), target template preserved, chart added, source v1 + edited v2, contract **11/11**, **complete**, 0 warnings |
| `edit-full`: local edit with no target template, 9 fields | edit | **4 slides**, untouched slides preserved, chart added, source v1 + edited v2, contract **9/9**, **complete**, 0 warnings |
| `selftest.py` | generate + edit | exit 0, no errors; final status partial only because the authoring environment has no PDF renderer in selftest |

Targeted v1→v2 checks:

- `edit-target` route: v1 `route_hint=adapt` with no `template_relation`; v2 `route_hint=edit`, `template_relation=same_design`, local-edit terms (`Local edit`, `Retitle`, `leave slide 1 untouched`, `replace`, `add ... chart`).
- `adapt-chart` route: v2 `route_hint=adapt` with `template_relation=same_design` and migration term `Adapt`, confirming the edit fix does not over-correct a same-design migration; extraction found the native chart and the rebuilt deck passed the data check.
- Tampered native chart: v1 `verify_deck` returns `status=warn` with no chart-data finding; v2 returns `status=fail` with `chart_data_mismatch` and a numeric-support warning.
- 12pt template: v1 reports effective body floor 14pt; v2 reports effective body floor 12pt (`min(default, template base)`), keeping the template base.
- 710 v1 generation deck audited by v2: still 0 errors / 0 warnings; v2 does not manufacture a format regression.

Representative rendered pages were visually inspected (title, figure, table, different-design adapt) for fit, caption, table header, chart labels and placeholder prompts during development.

---

## Boundaries and related work

The skill is deliberately **not** a paper-review, literature-search, data-analysis or scientific-visualization algorithm. It uses the real values, figures, tables and document structure given in the case.

Compared with common alternatives:

- **python-pptx** gives editable native objects but no template-capability audit, evidence/number/data checks, surgical edit preservation or contract/result packaging.
- **Marp/Slidev** are productive Markdown-to-slides systems, typically HTML/PDF-first; they do not natively preserve a supplied PowerPoint master/layout/placeholder hierarchy or unchanged-slide byte identity.
- **Gamma/Copilot/Beautiful.ai** generate designed slides; they do not enforce a supplied academic master with evidence-level source binding, chart/table data comparison, local untouched-slide preservation and a replayable audit trail.
- **Academic template kits** provide designs; they do not turn a paper's claims into a target-template deck with per-slide evidence, chart data binding and reviewable records.

The distinctive contribution is the combination of real target-template execution, source-grounded evidence/number/table/chart checks, effective readable type floors, batch consistency audits, byte-preserving local edits with same-design target preservation, and a contract-complete, replayable result.

## Package map

- `SKILL.md` — runtime instructions and route/quality rules
- `scripts/` — 16 deterministic scripts (intake, template analysis, extraction, build/edit, render/verify/audit, finalize, result check, selftest)
- `references/` — 9 focused references (workflow, input/route, outline schema, edit ops, evidence/numbers, template/render, result contract, failure recovery, quick prompt)
- `examples/` — synthetic generation, edit and illustrative-result fixtures
- `README.md`, `SUBMISSION.md`, `VALIDATION.md`, `LICENSE`, `requirements.txt`, `GITHUB_URL.txt`

Text-only package: no pre-baked decks, no binary test outputs, no credentials. The Skill has 38 files and the submitted output root 41 files; this restores the ARM bundle to the previously scored v1 footprint (bundle entries 95, versus 103 for the failed 45-file v2 bundle).

## Known limits

- Native chart reconstruction covers column/bar/line/pie/doughnut/area; scatter/radar/bubble/stock and complex multi-plot charts are flagged and should be preserved as source images. Chart values must originate from real source values.
- Pictures are raster; vector-only figure regions may need the runtime's PDF rendering/OCR tools.
- Text fit is estimate-based (word/CJK-aware); visual inspection of the actual render remains the final check. Office renderers differ in PICTURE-placeholder behavior; the safe role map avoids PICTURE layouts by default.
- PDF title/font checks are heuristic and depend on the renderer's text extraction; wrapped titles are normalized.
- Effective floors keep a dense template's own base; very dense templates may still need page splits.
- The talk-time audit is a rough notes-based estimate, not a timing proof; audience/language fit is not machine-verified.
- This repository and its validation do not contain or claim access to the official hidden cases or official A/B scores.

## Environment

Python 3.12.14; python-pptx 1.0.2; lxml 6.1.3; Pillow 12.3.0; pypdf 7.4.0 (optional PyMuPDF for rendering checks). See `requirements.txt`.
