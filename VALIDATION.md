# Local validation record

This document records local, reproducible validation of
`academic-slide-template-adapter` on **public demo material and synthetic
fixtures**. It is **not** the official 3-case Playground A/B evaluation. The
official hidden cases and whiteboard were not accessible in the authoring
environment, and no official score is claimed here.

## Environment

- Python 3.12.14
- python-pptx 1.0.2
- lxml 6.1.3
- Pillow 12.3.0
- pypdf 7.4.0
- PDF conversion for the documented tests: the authoring runtime's office tool
  (not a PDF invented by the skill)
- No network access to the official hidden cases.

## Public demo fixtures used

The tests used, as public reference/demo material:

- the public Attention paper PDF (arXiv:1706.03762) and an Attention outline;
- the public `pku-efficiency3-skills` demo decks (`deck_example.pptx`,
  `deck_edit.pptx`, `bad_deck.pptx`) for target-template/starting-deck testing;
- synthetic fixtures created for the adapt-contract, native-chart and chrome
  tests.

None of these is an official hidden case. The synthetic adapt fixture's
`case.json` included 13 output-contract fields (editable deck, evidence map,
speaker notes, preview, template manifest, layout mapping, template inheritance,
consistency scan, font audit, page deviations, uncertainty, changes, version
records) to exercise the new mapping.

## Results

### 1. Target manifest and template inheritance (public demo target)

- `analyze_template.py` on the public target template (4 sample slides,
  11 layouts, 1 master, theme major Georgia/minor Verdana, Office defaults):
  - extracted 11 layout records with placeholder geometry/types, role candidates,
    master/layout font ladders, readability floors, chrome availability and
    anomalies (`TEMPLATE_HAS_SAMPLE_SLIDES`, `TITLE_ONLY_LAYOUT`), and
    `role_preferred_safe`.
- `check_deck.py` on the existing public demo output: `pass`, 0 findings.
- A legacy draft deck (no capacity ladder) checked with the same audit reported
  **8 `OVERFLOW_EST` + 4 `TITLE_TOO_LONG`** findings; this is the before state
  used to validate the ladder.

### 2. Generate route

Input: synthetic `generation-full` case: public Attention paper/outline + public
demo target template (4 sample slides) + 12 output-contract fields. Workflow:
intake/manifest -> build -> office PDF -> check_deck -> verify_deck -> finalize ->
check_result.

Result:

- 8 slides; 4 sample slides removed; target layouts used
  (`Title Slide`, `Title and Content`, `Two Content`);
- target masters/layouts/themes preserved, `template_inheritance.template_preserved=true`;
- `consistency_scan`: **pass** (0 errors, 0 warnings, 0 infos), PDF 8 pages,
  no placeholder prompts, image checks clean;
- notes 8/8, evidence 8/8; `verification`: **pass**, 0 warnings;
- `result.status=complete`; contract 12/12; `check_result.py` exit 0, no errors;
- `template_manifest`, `layout_mapping`, `template_inheritance`,
  `consistency_scan`, `font_audit`, `image_audit`, `page_deviations` present;
- visual inspection of representative pages: title page, the architecture/figure
  page and the table page. The first conservative-estimator pass revealed clipped
  body text on the figure page; the estimator was changed to word/CJK-aware
  wrapping with bullet indentation and the table columns got minimum widths. The
  rebuilt page fits all three bullets, and the table header no longer wraps
  mid-word. The final check/verify passes.
- `check_deck` independently found 0 font/colour/bullet overrides and no image
  distortion.

### 3. Adapt route (target template + starting deck)

Test A (adapt-full: public `deck_edit.pptx` + public target template + Attention
paper + 13-field contract, 3 target slides):

- intake correctly classified the route as `adapt`, wrote the target manifest,
  `outline_from_deck.json`, `source_deck_content.json` and `source_assets/`;
- the extraction preserved one evidence quote per source note and notes on all
  slides; after editing the outline to remove placeholder wording, write action
  titles and add the paper's verbatim 41.8-BLEU sentence, all 3 slides kept
  evidence and notes;
- rebuilt into the target template (3 slides); target layouts/master/theme
  inherited; source-template layouts did not leak; sample target slides removed;
- `consistency_scan`: pass; `template_preserved=true`; PDF 3 pages;
- `verification`: **pass**, 0 warnings; `result.status=complete`;
- contract 13/13 (`contract_coverage=1.0`), including non-null
  `template_manifest`, `layout_mapping`, `template_inheritance`,
  `consistency_scan`, `font_audit`, `page_deviations`;
- `check_result.py` exit 0; version records source v1 + adapted v2; source-deck→
  final page deviations written;
- visual inspection of all 3 pages: text fits, titles wrap cleanly, no prompt.

Test B (boundary fixture: synthetic adapt case, target 5 slides, extracted 3
slides, no evidence filled):

- intake identified `adapt`; the builder correctly reported
  `under_target`/`within_target=false` and did not fabricate slides;
- `result.status=partial` for the honest reasons (under target; missing evidence/
  notes), while all 13 contract fields were mapped, `consistency_scan` passed,
  `template_preserved=true`, version records and page deviations were written,
  and `check_result.py` reported only the missing page evidence (no path/contract
  errors).

### 4. Native charts

Synthetic source deck containing a native column chart (2 series × 3 categories)
was extracted and rebuilt into the target template:

- `extract_deck.py` produced 1 chart with categories `Set A/Set B/Set C`, series
  `Ours` (78.2, 84.5, 91.0) and `Baseline` (70.1, 73.4, 77.8);
- `build_deck.py` created a native `COLUMN_CLUSTERED` chart with those values;
- `check_deck.py --pdf` passed (3 pages, no prompts, no image issues);
- PDF text contained the category labels and axis; chart count was 1;
- `verify_deck.py` recorded chart placement success (the test outline had no
  evidence, so evidence remains an honest gap).

### 5. Chrome (footer / slide number) inheritance

A copy of the public target template's 4 sample slides was augmented with
footer + slide-number placeholders (sample chrome counts: 4 each):

- `analyze_template.py` reported sample chrome 4/4 and layout chrome availability;
- `build_deck.py` captured the target chrome before removing sample slides and
  replayed it on all 3 final slides; cached slide-number fields were 1, 2, 3;
- `check_deck.py --pdf` passed; PDF text showed page numbers 1/2/3 and no prompt;
- target template preservation remained true.

### 6. Packaged selftest

`scripts/selftest.py` (exit 0, no errors):

- generation: 3 slides, notes/evidence 3/3, 0 hard verification failures,
  `check_result` exit 0; final status partial only because no PDF renderer was
  available in the selftest environment;
- legacy edit: 4 slides, notes/evidence 4/4, untouched slides raw-identical,
  `check_result` exit 0; final status partial only for the missing renderer;
- route labels after the finalize route fix: generation `generate`, legacy edit
  `edit`;
- contract coverage 0.929 in each (only `rendered_preview` null), which is the
  designed honest result without a renderer.

### 7. Contract mapping and checks

- Generation-full 12/12 fields; adapt-full 13/13 fields; default finalize case
  17 fields filled;
- template/layout/consistency/font/image/page-deviation fields are non-null and
  present at top level and in the contract mirror when requested;
- `check_result.py` passed both the generation-full and adapt-full results with no
  errors; the boundary adapt fixture only reported the expected missing-evidence
  gap;
- no credentials, hidden-case answers or binary assets are included in the
  package.

## What is not validated / known limits

- Official 3-case × 3-repetition A/B scoring and the official whiteboard were not
  available; the public leaderboard/other teams' results are not our score.
- No formal proof of visual aesthetics; overflow/title metrics are conservative
  estimates and still require visual inspection of real renders.
- Native chart support covers column/bar/line/pie/doughnut/area; scatter/radar/
  bubble/stock/multi-plot charts are not implemented and are reported.
- Picture-placeholder layouts are avoided by default because a local office
  renderer showed prompts; official runtime rendering must be verified if opted
  in.
- Font availability/substitution depends on the runtime's fonts; the skill reports
  theme fonts not seen in the PDF and provides a fix hint.
- Chrome is replayed only when the target template's own sample slides use it;
  latent layout placeholders alone are not invented as footer text.
- The local demo target/source decks are public reference fixtures, not the
  official hidden cases; results may differ on the official inputs.

## Reproduction

The high-level commands are in `SKILL.md` and `README.md`; the packaged
`scripts/selftest.py` reproduces the generation and legacy-edit checks without a
PDF renderer. Re-run the office conversion with the runtime's real tool before
judging visual quality. Do not treat this document as an official score.
