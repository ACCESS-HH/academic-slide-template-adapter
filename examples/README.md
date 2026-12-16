# Example: synthetic spaced-repetition fixture

Everything here is **illustrative**. `example_material.md` is an invented fixture,
not a real study; `example_result.json` is a schematic output, not an official
test result. Do not copy these values into an official case. The package is
text-only, so it does not ship a `.pptx` target template or starting deck; use any
real template/deck to exercise those parts.

## Files

| File | What it shows |
|---|---|
| `example_case.json` | A 3-slide, 4-minute generate case with a target-template constraint and the new template/layout/audit contract fields. |
| `example_material.md` | A clearly synthetic research fixture with an abstract, method, results and limitations. |
| `example_outline.json` | A valid generation plan with exact evidence quotes, a native table, notes, narrative, decisions and an open issue. |
| `example_ops.json` | Illustrative **legacy local-edit** operations for a separate synthetic starting deck (no target template). |
| `example_result.json` | A schematic result shape with the contract mirror, page evidence map and abbreviated template/layout/audit fields. The note explains that a run without a renderer is partial. |

## Minimal generate call

The example case points to `template.pptx`. Copy any real target `.pptx` to
`/tmp/example-in/template.pptx` to exercise real layout/theme inheritance. If the
target is absent, the builder falls back to its clean default style and records a
warning; some template-contract fields will be unavailable/partial.

```bash
mkdir -p /tmp/example-in /tmp/example-work /tmp/example-out
cp /skills/weekly-skill/examples/example_case.json \
   /skills/weekly-skill/examples/example_material.md /tmp/example-in/
# Optional but recommended: copy a real target template to /tmp/example-in/template.pptx

python /skills/weekly-skill/scripts/intake.py \
  --input /tmp/example-in/example_case.json \
  --workdir /tmp/example-work --output-dir /tmp/example-out

python /skills/weekly-skill/scripts/build_deck.py \
  --outline /skills/weekly-skill/examples/example_outline.json \
  --template /tmp/example-in/template.pptx \
  --out /tmp/example-out/deck.pptx \
  --report /tmp/example-work/assembly_report.json --workdir /tmp/example-work \
  --manifest /tmp/example-work/template_manifest.json

# Render /tmp/example-out/deck.pptx with the runtime office tool to a PDF,
# copy it to /tmp/example-out/render/deck.pdf, then register it:
python /skills/weekly-skill/scripts/render_preview.py \
  --pptx /tmp/example-out/deck.pptx --pdf /tmp/example-out/render/deck.pdf \
  --outdir /tmp/example-out/render

python /skills/weekly-skill/scripts/check_deck.py /tmp/example-out/deck.pptx \
  --out /tmp/example-out/consistency_scan.json \
  --template /tmp/example-in/template.pptx \
  --manifest /tmp/example-work/template_manifest.json \
  --pdf /tmp/example-out/render/deck.pdf

python /skills/weekly-skill/scripts/verify_deck.py \
  --deck /tmp/example-out/deck.pptx --outline /tmp/example-work/built_outline.json \
  --workdir /tmp/example-work --out /tmp/example-out/verification.json \
  --render-report /tmp/example-out/render/render-report.json

python /skills/weekly-skill/scripts/finalize_result.py \
  --case /tmp/example-in/example_case.json --deck /tmp/example-out/deck.pptx \
  --workdir /tmp/example-work --output-dir /tmp/example-out

python /skills/weekly-skill/scripts/check_result.py \
  --result /tmp/example-out/result.json --case /tmp/example-in/example_case.json
```

If the target template is absent, remove `--template` (or leave it pointing at a
missing file; the builder records the fallback). If no PDF renderer is available,
the preview stays null and the final status is partial—that is the honest path.

## Minimal adapt call

For a target template + existing deck, use the **adapt** route rather than legacy
`edit_deck.py`. `intake.py` writes `outline_from_deck.json` and
`source_deck_content.json`; edit that outline for the final content and rebuild
with `build_deck.py`:

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /tmp/adapt-in/case.json --workdir /tmp/adapt-work --output-dir /tmp/adapt-out

# Read template_manifest.json, outline_from_deck.json and source_deck_content.json.
# Edit the outline for final slide count/evidence/roles, then:
python /skills/weekly-skill/scripts/build_deck.py \
  --outline /tmp/adapt-work/outline_from_deck.json \
  --template /tmp/adapt-in/target_template.pptx \
  --out /tmp/adapt-out/deck.pptx \
  --report /tmp/adapt-work/assembly_report.json --workdir /tmp/adapt-work \
  --manifest /tmp/adapt-work/template_manifest.json

# Then render, check_deck.py --template target --manifest ... --pdf ..., verify,
# finalize (records source-vs-final page deviations and v1/v2 version records) and
# check_result.py.
```

Do not run `edit_deck.py` when a target template is present; it preserves the
source template, which is the wrong outcome.

## Legacy local-edit call

`example_ops.json` assumes a synthetic 3-slide starting deck with
title/problem/method slides and **no target template**:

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
`final_outline.json`, render, finalize and check as above.

## What the example demonstrates

- Evidence objects use verbatim sentences from the synthetic fixture.
- The deck has a title page, a problem/method page and a result page with a
  native table and a limitation caveat.
- Speaker notes are on every slide and do not merely repeat bullets.
- The claims are only what the fixture states; the synthetic nature is stated
  repeatedly and in `open_issues`.
- The result schema mirrors contract fields and keeps the evidence map/page notes
  explicit; new fields (`template_manifest`, `layout_mapping`,
  `template_inheritance`, `consistency_scan`, `font_audit`, `page_deviations`)
  are shown in abbreviated form in `example_result.json`.
