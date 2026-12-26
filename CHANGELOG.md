# Changelog

## v4 — 2026-12-26 (independent rebuild from the v2 70.0 base)

- **Base decision**: v2 (`167507`, **70.0**) is this challenge's best score. v2.1
  and v3 both scored 64.3333. The 710 v2 and v2.1 packages have the same SKILL and
  scripts; v2.1 removed the chart example files and CHANGELOG. v4 restores the v2
  package including those files and does not carry the shared v3 result-first /
  Chinese / auto-outline experiment.
- **Additive review fields**: `finalize_result.py` now calls
  `augment_result.py` and adds `slides[]`, `template_rule_map[]` and
  `font_color_layout_mapping` near the top of `result.json` (per-page target layout,
  template original → applied → rationale/inheritance; full content/evidence/visuals).
  Every original v2 field and the contract mirror are preserved.
- **Edit-route fix**: finalize defaults to `final_outline.json` on edit (the old
  generic `built_outline.json` path is absent on edit runs); edit results also get an
  additive `edit_log` (preserved/edited/created/removed slides, ops, version records).
- **Content guidance**: 2–4 exhibits and 2–4 verbatim evidence items per content
  page when supported; tables/charts carry key numbers; substantive notes; follow
  `task.md` language while keeping quotes verbatim.
- Local validation (not hidden cases): generation 8 slides, adapt-chart 3 slides,
  edit-target 4 slides all complete/0 warnings with verification pass and
  `check_result.py` exit 0.

## v2.1 / v3 — 2026-12-17/18 (historical)

- v2.1 (`167805`): removed `CHANGELOG.md` and the three chart example files from the
  v2 package; scored 64.3333. The 710 SKILL/scripts were unchanged.
- v3 (`169023`): shared result-first/compact/Chinese/auto-outline pipeline; scored
  64.3333. Reverted for v4.

## v2 — 2026-12-17 (optimization of the scored template adapter)

v1 already had the target-template capability manifest, sample-slide removal and
chrome replay, target-template adaptation, native charts/tables, a content-
preserving type ladder, whole-deck/PDF audit, evidence/number checks, local-edit
byte preservation and contract mirroring. v2 fixes gaps found by testing the
route, data-integrity, dense-template and PDF-freshness paths:

- **Route fidelity**: `intake` compares master/layout/theme digests and records
  `template_relation` (`same_design`, `different_design`, `same_file`), plus
  separate **migration** (`adapt/migrate/reformat/迁移/适配/重建`) and **local-edit**
  (`retitle/replace/leave untouched/add chart/局部修改`) signals. A same-design
  target + local-edit wording is a first-class **edit** route: untouched slides
  remain raw-identical and the target template remains the preservation reference.
  A same-design target + explicit migration wording still goes to **adapt**; a
  different-design target always goes to adapt. v1 always sent target+starting-deck
  to adapt. The extra signal prevents the edit fix from over-correcting genuine
  same-design migration cases.
- **Table/chart data binding**: `verify_deck.py` reads stored table cells and
  native chart categories/series and compares them to the outline, includes chart
  values in numeric/citation checks, and checks caption/`source_loc` and per-visual
  provenance. A tampered chart that v1 accepted now fails `chart_data_mismatch`.
- **Effective type floors**: `analyze_template.py` records requested floors,
  template base sizes and `effective = min(default, template base)`. A 12pt
  template body stays 12pt in v2 (v1 forced the 14pt default). The template base is
  never raised to satisfy an external floor.
- **Fit and PDF handling**: word/CJK-aware caption height (v1 used a raw character
  estimate); dense multi-series chart label suppression; finalize re-registers a
  fresh `--render-pdf` instead of letting a previous render report mask it.
  Title/body-overflow de-duplication and wrapped-title normalization were already
  in v1 and remain.
- **Local edit + charts**: `add_slide` forwards native `charts`; same-design target
  templates are accepted for the edit preservation audit; version/page diffs remain.
- **Completeness and notes/time**: narrative fallback fills all four parts when an
  outline only supplies slides and flags `derived_from_slides`; new
  `constraint_audit`, `source_coverage`, and page-gold checks for table/chart data,
  per-visual citations and captions. Speaker-note guidance now budgets notes by
  `D/N` minutes per slide (2–4 sentences is only a minimum cue, not a target for a
  fixed-duration talk). Finalize auto-runs verify + whole-deck audit.
- **Usability**: compact `template_brief.md`; chart data-binding example;
  adapt-different-design and same-design edit fixtures; a changelog and a broader
  local validation suite.

## v1 — initial target-template adapter

- Real target-template capability manifest (masters/layouts/placeholders/theme/
  type ladders/chrome/anomalies), safe role mapping, sample-slide removal, target
  master/layout/theme preservation, footer/date/slide-number replay.
- Generate, adapt (extract existing deck content into an outline and rebuild inside
  the target), and local-edit (byte-preserving untouched slides) routes.
- Native editable tables and charts, aspect-true images, content-preserving CJK
  type ladder, whole-deck/PDF audit, evidence/number verification, page gold
  standard, version records and contract mirroring.
- Public demo validation: 8-slide Attention generation, 3-slide public-deck
  adaptation, native chart rebuild, chrome replay and packaged selftest.
