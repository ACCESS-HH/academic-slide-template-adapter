# academic-slide-template-adapter

A text-only Agent Skill for **academic presentation template and layout
adaptation**: turn a paper/research material or an existing deck into an editable
academic presentation that genuinely inherits a **target PowerPoint template's**
masters, layouts, placeholders and theme — while keeping page-level evidence,
speaker notes, native tables/charts, and a whole-deck format/export audit.

- Challenge: Agentic Science Playground `ppt-710fbc72` — 学术 PPT 模板与格式适配
  (*Academic Presentation Template and Layout Adaptation*)
- ARMI: `ARMI:2611.000103v3`
- Skill entry: [`SKILL.md`](SKILL.md)
- Public repository: https://github.com/ACCESS-HH/academic-slide-template-adapter
- License: MIT (see [`LICENSE`](LICENSE))

## The problem it addresses

Adapting an academic deck to a new template is not a colour swap. Master and
layout inheritance, placeholder geometry, theme fonts/colours, type-size ladders,
image/chart proportions, tables, footer/page-number chrome and export rendering
all interact. A common agent failure is to rebuild a look-alike deck, paste long
paragraphs, shrink text below readability, stretch figures, or leave the source
template in place.

This skill makes the target template the **source of truth** for visual style and
the paper/existing material the source of truth for content and evidence. It
measures the target's real capabilities, maps content roles to real layouts,
rebuilds through target placeholders, and checks the result independently.

## Two main routes

| Inputs | Route | Output |
|---|---|---|
| target template + paper/material | **generate** | New editable deck built inside the target template |
| target template + existing starting deck (+ optional paper) | **adapt** | Source content extracted, re-authored and rebuilt inside the target template; source template is not copied |
| starting deck only + local-edit wording | **edit** (legacy) | Surgical local edit; untouched slides preserved byte-for-byte |

The main challenge focus is the first two routes. The target template may contain
sample slides; they are removed, but their masters/layouts/themes and sample
footer/date/slide-number chrome are preserved and replayed.

## What is included

### Capability manifest and layout mapping

`analyze_template.py` (also called by `intake.py`) writes
`template_manifest.json` with:

- slide size, masters, layouts and **real placeholder geometry/types**;
- role→layout candidates and `role_preferred_safe` (avoids picture placeholders
  when the runtime may draw prompts);
- primary theme palette and major/minor theme fonts; all theme parts;
- master/layout text-size ladders and readability floors;
- footer/date/slide-number availability and sample-slide usage;
- anomalies (missing title/body, no picture layout, sub-floor style, sample
  slides, multiple masters).

### Formatted, editable assembly

`build_deck.py`:

- opens the target template and removes sample slides;
- uses real target layouts/placeholders and inherits the target master/theme;
- places original images with **contain** (aspect-true, captions kept);
- creates **native editable tables** and **native editable charts** from real
  values (column/bar/line/pie/doughnut/area; unsupported chart types are reported);
- runs a **content-preserving size ladder** (shrink to floors, record overrides,
  flag `needs_split` rather than silently dropping evidence);
- captures and replays target sample-slide chrome;
- writes notes, evidence locators and a detailed assembly report;
- preserves target masters/layouts/themes and records raw/canonical comparisons.

### Source-deck extraction for adaptation

`extract_deck.py` (called by `intake.py` for the adapt route) reads an existing
deck and writes `outline_from_deck.json` + `source_deck_content.json`:
titles/subtitles, bullet levels, figures exported to `source_assets/`, native
tables, native chart categories/series, notes, parsed `[evidence]` blocks, role
guesses, skipped decorative images and auto-actions. Evidence is only preserved
when the source notes contain it; the agent must fill/verify every final slide.

### Independent whole-deck audit

`check_deck.py` reads the saved deck and optional target template/manifest/PDF and
reports machine-readable findings with fix hints:

- overflow/title length/notes; font-size floors; explicit font/colour/bullet
  overrides;
- image aspect/crop distortion, table fonts/geometry, off-slide shapes;
- target template / layout / master / theme / slide-size inheritance and extra or
  missing package parts;
- layout usage, title geometry drift and footer/slide-number chrome;
- PDF page count, fonts, title text, image presence and **picture-placeholder
  prompts**;
- `template_preserved` and detailed target/final comparisons.

`verify_deck.py` separately verifies evidence quotes, page locators, numeric
support, per-slide notes, figure/table/chart placement, template preservation and
render checks.

### Structured result

`finalize_result.py` writes `result.json` mirroring every original
`output_contract` field plus `case_id`, and adds reviewable fields:

- `template_manifest`, `layout_mapping`, `template_inheritance`;
- `consistency_scan` / `format_audit`, `font_audit`, `image_audit`;
- `page_deviations`, source-vs-final diff for adapt/edit, version records;
- evidence map, speaker notes, page gold standard, verification, render report,
  template-preserved version copy, change log and run log;
- honest status/uncertainty/null reasons; partial check_deck errors or missing
  evidence/target-slide count make the result partial.

## Quick start (evaluation runtime)

```bash
# 1. Intake: manifests, materials, source-deck extraction, result skeleton.
python /skills/weekly-skill/scripts/intake.py \
  --input /input/case.json --workdir /app/work --output-dir /app/output

# 2. Generate: author /app/work/outline.json then build.
python /skills/weekly-skill/scripts/build_deck.py \
  --outline /app/work/outline.json \
  --template "<target template>" --out /app/output/deck.pptx \
  --report /app/work/assembly_report.json --workdir /app/work \
  --manifest /app/work/template_manifest.json

#    Adapt: edit /app/work/outline_from_deck.json (target slide count + evidence)
#    and use the same build command with the target template. Do not preserve
#    the source template.

# 3. Real render, then whole-deck audit + evidence verifier.
python /skills/weekly-skill/scripts/render_preview.py \
  --pptx /app/output/deck.pptx --pdf /app/output/render/deck.pdf \
  --outdir /app/output/render

python /skills/weekly-skill/scripts/check_deck.py /app/output/deck.pptx \
  --out /app/output/consistency_scan.json \
  --template "<target template>" --manifest /app/work/template_manifest.json \
  --pdf /app/output/render/deck.pdf

python /skills/weekly-skill/scripts/verify_deck.py \
  --deck /app/output/deck.pptx --outline /app/work/built_outline.json \
  --workdir /app/work --out /app/output/verification.json \
  --render-report /app/output/render/render-report.json

# 4. Finalize and contract-check.
python /skills/weekly-skill/scripts/finalize_result.py \
  --case /input/case.json --deck /app/output/deck.pptx \
  --workdir /app/work --output-dir /app/output
python /skills/weekly-skill/scripts/check_result.py \
  --result /app/output/result.json --case /input/case.json
```

See [`SKILL.md`](SKILL.md), [`references/`](references/) and
[`examples/`](examples/) for schemas and failure recovery.

## Package map

```
SKILL.md                    Skill entry (valid name/description frontmatter)
scripts/
  intake.py                 case, routes, manifest, extraction, materials, result skeleton
  analyze_template.py       target capability manifest
  extract_deck.py           source deck -> adaptation outline + content report
  build_deck.py             target-template assembly, ladder, native charts/tables
  check_deck.py             whole-deck format/template/PDF audit
  verify_deck.py            evidence/notes/number/template/render verification
  render_preview.py         register/render PDF, page/font/title checks
  finalize_result.py        result.json, contract mapping, review artifacts
  check_result.py           result/contract/artifact validation
  edit_deck.py, inspect_deck.py, page_diff.py, parse_sources.py
  pptx_common.py, core.py, selftest.py
references/                 workflow, outline schema, evidence, rendering, failure playbook...
examples/                   synthetic minimum call examples and sample result
README.md, SUBMISSION.md, VALIDATION.md, requirements.txt, LICENSE, GITHUB_URL.txt
```

## Local validation

See [`VALIDATION.md`](VALIDATION.md). Validation used public demo material and
synthetic fixtures, **not** the official hidden cases. No official score is
claimed. Tests covered generation, target adaptation, native charts, template
sample-slide chrome, output-contract mapping, overflow/font audits and rendered
PDF checks.

## Known limits

- The official hidden cases and whiteboard were not accessible in the authoring
  environment; no official A/B score is claimed.
- Picture placeholder layouts can trigger prompt text in some office renderers;
  the default route avoids them (`role_preferred_safe`). Use them only after
  inspecting the rendered PDF.
- Native chart extraction/creation covers common category charts
  (column/bar/line/pie/doughnut/area). Scatter/radar/bubble/stock/multi-plot
  charts are reported as unsupported; preserve a source image or record the gap.
- Text fit and title-length estimates are conservative proxies; visually inspect
  the rendered pages, especially tables/charts and non-Latin fonts.
- Chrome inheritance applies only when the target template's own sample slides
  use footer/date/slide-number placeholders; no footer text is invented.
- Font availability depends on the runtime. The audit reports theme fonts not
  seen in the PDF; confirm with the supplied font-discovery tool.

## License

MIT © 2026 ACCESS-HH. See [`LICENSE`](LICENSE).
