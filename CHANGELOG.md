# Changelog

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
