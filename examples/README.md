# Examples — synthetic fixtures

Everything here is **illustrative**. `example_material.md` and
`example_chart_material.md` are invented fixtures, not real studies;
`example_result.json` is a schematic output, not an official test result. Do not
copy these values or claims into an official case. The package is text-only, so
it does not ship a `.pptx` target template or starting deck; use any real
template/deck to exercise those parts.

**v4 note:** the `example_result.json` here is the old schematic shape. Real v4
runs are additionally enriched by `finalize_result.py` with `slides[]`,
`template_rule_map[]`, `font_color_layout_mapping` (and `edit_log` on edit) near
the top of `result.json`; all original fields remain.

## Files

| File | What it shows |
|---|---|
| `example_case.json` | A 3-slide, 4-minute generate case with a target-template constraint and template/layout/audit contract fields. |
| `example_material.md` | A clearly synthetic research fixture with an abstract, method, results and limitations. |
| `example_outline.json` | A valid generation plan with exact evidence quotes, a native table, notes, narrative, decisions and an open issue. |
| `example_ops.json` | Illustrative local-edit operations for a separate synthetic starting deck (title/problem/method → result page). |
| `example_result.json` | A schematic result shape with contract mirror, page evidence map and abbreviated template/layout/audit fields. It notes that a run without a renderer is partial. |
| `example_chart_case.json` | A synthetic 3-slide chart case (12 contract fields) that exercises native data-bound chart checks. |
| `example_chart_material.md` | The clearly labelled synthetic values/statements used by the chart example. |
| `example_chart_outline.json` | The matching outline with a native column chart, caption, `source_loc`, evidence and notes. |

## Minimal generate call

The example case points to `template.pptx`. Copy any real target `.pptx` to
`/tmp/example-in/template.pptx` to exercise real layout/theme inheritance.
If the target is absent, remove `--template` and allow the builder's recorded
fallback (some template fields will be unavailable).

```bash
mkdir -p /tmp/example-in /tmp/example-work /tmp/example-out
cp /skills/weekly-skill/examples/example_case.json \
   /skills/weekly-skill/examples/example_material.md /tmp/example-in/
# Optional but recommended: copy a real target template
cp /path/to/template.pptx /tmp/example-in/template.pptx

python /skills/weekly-skill/scripts/intake.py \
  --input /tmp/example-in/example_case.json \
  --workdir /tmp/example-work --output-dir /tmp/example-out

python /skills/weekly-skill/scripts/build_deck.py \
  --outline /skills/weekly-skill/examples/example_outline.json \
  --template /tmp/example-in/template.pptx \
  --out /tmp/example-out/deck.pptx \
  --report /tmp/example-work/assembly_report.json --workdir /tmp/example-work \
  --manifest /tmp/example-work/template_manifest.json
```

Render `/tmp/example-out/deck.pptx` with the runtime office tool to a PDF, copy
it to `/tmp/example-out/deck.pdf`, register it, then finalize:

```bash
python /skills/weekly-skill/scripts/render_preview.py \
  --pptx /tmp/example-out/deck.pptx --pdf /tmp/example-out/deck.pdf \
  --outdir /tmp/example-out/render

python /skills/weekly-skill/scripts/finalize_result.py \
  --case /tmp/example-in/example_case.json --deck /tmp/example-out/deck.pptx \
  --workdir /tmp/example-work --output-dir /tmp/example-out \
  --render-pdf /tmp/example-out/deck.pdf

python /skills/weekly-skill/scripts/check_result.py \
  --result /tmp/example-out/result.json --case /tmp/example-in/example_case.json
```

`finalize_result.py` auto-runs verification and the whole-deck/PDF audit. To
diagnose earlier, run `check_deck.py --template ... --manifest ... --pdf ...` or
`verify_deck.py` first. If no PDF renderer is available, the preview stays null
and the result is honestly `partial`.

## Adapt call (different target design, or explicit migration wording)

Use the **adapt** route when a target template and a starting deck have different
masters/layouts/themes, or when the task explicitly says adapt/migrate/reformat/
rebuild even if the designs match. `intake.py` writes `outline_from_deck.json` and
`source_deck_content.json`; edit that outline for final slide count/order,
evidence and narrative, then rebuild into the target:

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /tmp/adapt-in/case.json --workdir /tmp/adapt-work --output-dir /tmp/adapt-out

# Read template_brief.md, outline_from_deck.json and source_deck_content.json.
# Edit the outline for final slide count/evidence/roles/narrative, then:
python /skills/weekly-skill/scripts/build_deck.py \
  --outline /tmp/adapt-work/outline_from_deck.json \
  --template /tmp/adapt-in/target_template.pptx \
  --out /tmp/adapt-out/deck.pptx \
  --report /tmp/adapt-work/assembly_report.json --workdir /tmp/adapt-work \
  --manifest /tmp/adapt-work/template_manifest.json
```

Then render, finalize (records source→final page deviations and source v1 /
adapted v2 records) and check. Do not run `edit_deck.py` in this
different-design case; it would preserve the source template.

## Local edit call (first-class route)

`example_ops.json` assumes a synthetic 3-slide starting deck with
title/problem/method slides. It works with no target template, or with a target
template already using the same master/layout/theme design. Do **not** rebuild
the whole deck for local changes.

```bash
python /skills/weekly-skill/scripts/inspect_deck.py \
  --deck /tmp/example-in/starting_deck.pptx \
  --outline /tmp/example-work/final_outline.json \
  --out /tmp/example-work/deck_inventory.json \
  --brief /tmp/example-work/deck_brief.md --workdir /tmp/example-work

python /skills/weekly-skill/scripts/edit_deck.py \
  --deck /tmp/example-in/starting_deck.pptx \
  --ops /skills/weekly-skill/examples/example_ops.json \
  --out /tmp/example-out/deck.pptx \
  --report /tmp/example-work/edit_report.json --workdir /tmp/example-work
```

Read `edit_report.json` for preservation and overlap warnings, then verify with
`final_outline.json`, render, finalize and check. `add_slide` accepts `charts` in
v2, so a local edit can add a native chart like the target-template edit case.

## Chart data-binding example

Copy `example_chart_case.json`, `example_chart_material.md` and a target template
to `/tmp/example-in/`, then use `example_chart_outline.json`. This is the
corresponding reproducible fixture for the native chart path:

```bash
cp /skills/weekly-skill/examples/example_chart_case.json \
   /skills/weekly-skill/examples/example_chart_material.md /tmp/example-in/
cp /path/to/template.pptx /tmp/example-in/template.pptx

python /skills/weekly-skill/scripts/intake.py \
  --input /tmp/example-in/example_chart_case.json \
  --workdir /tmp/example-work --output-dir /tmp/example-out

python /skills/weekly-skill/scripts/build_deck.py \
  --outline /skills/weekly-skill/examples/example_chart_outline.json \
  --template /tmp/example-in/template.pptx \
  --out /tmp/example-out/deck.pptx \
  --report /tmp/example-work/assembly_report.json --workdir /tmp/example-work \
  --manifest /tmp/example-work/template_manifest.json
```

The chart is a native column chart from the cited synthetic values; the caption
and `source_loc` are visible. `verify_deck.py` compares the stored categories and
series against the outline, includes the chart values in numeric checks and
checks the values against the cited evidence. Dense multi-series labels are
suppressed and recorded as an adaptation.

## What the examples demonstrate

- Evidence objects use verbatim sentences from the synthetic fixtures.
- The generation example has a title page, problem/method page and a result page
  with a native table and a limitation caveat.
- Speaker notes are on every slide and do not merely repeat bullets.
- The chart example shows a real native chart, data-bound to cited values,
  rather than a placeholder image or a curve invented from nothing.
- The claims are only what the fixtures state; synthetic nature is repeated and
  recorded in `open_issues`.
- The result schema mirrors contract fields and keeps the evidence map/page notes
  explicit; template/layout/audit fields are shown in abbreviated form in
  `example_result.json`.
