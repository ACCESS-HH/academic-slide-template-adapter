# Local validation record — template adapter v2.1

This records what was actually run in the authoring environment for
`academic-slide-template-adapter` v2.1. It uses **public demo material and
synthetic fixtures**. The official three fixed cases, whiteboard and A/B scores
were not available; no official v2.1 score is claimed here.

## Environment

- Python 3.12.14; python-pptx 1.0.2; lxml 6.1.3; Pillow 12.3.0; pypdf 7.4.0
- PDF conversion: the authoring runtime's office tool (real exported PDFs; not
  fabricated by the skill)
- No access to official hidden cases or the official whiteboard

## Fixtures

- **Public demo target/source**: the public `pku-efficiency3-skills` demo target
  template (4 sample slides, 11 layouts, 1 master) and `deck_edit.pptx` starting
  deck, plus the public Attention paper (arXiv:1706.03762).
- **Synthetic**: a different-design default-Office target (4:3, two sample slides),
  a 12pt master-style target, a synthetic chart case, a same-design migration
  starting deck containing a native chart, local-edit cases and a tampered-chart
  negative fixture. These are not official cases.

## Final results (v2 scripts, fresh PDFs)

| Fixture | Route | Slides | Verification | Consistency | Contract | Outcome |
|---|---|---:|---|---|---|---|
| `generation-full`: Attention paper + public target template; 12 fields | generate | 8 | pass | pass | 12/12 | complete; 18 artifacts; template preserved; 0 warnings |
| `adapt-full`: public starting deck + target template + paper; 13 fields | adapt | 3 | pass | pass | 13/13 | complete; 20 artifacts; target preserved; source v1 + adapted v2; 0 warnings |
| `adapt-diff`: public starting deck + different-design Office target; 13 fields | adapt | 3 | pass | pass | 13/13 | complete; 20 artifacts; `template_relation=different_design`; target preserved; 0 warnings |
| `chart-full`: synthetic target-template case with native chart; 12 fields | generate | 3 | pass | pass | 12/12 | complete; 18 artifacts; stored chart data matched; 0 warnings |
| `adapt-chart`: same-design starting deck with a native column chart + migration wording; 12 fields | adapt | 3 | pass | pass | 12/12 | complete; 20 artifacts; extraction found the chart (2 series × 3 categories); target preserved; source v1 + adapted v2; 0 warnings |
| `edit-target`: same-design target template + starting deck; 11 fields | edit | 4 | pass | pass | 11/11 | complete; 19 artifacts; 2/2 untouched slides raw-identical; target preserved; chart added; source v1 + edited v2; 0 warnings |
| `edit-full`: local edit with no target template; 9 fields | edit | 4 | pass | pass | 9/9 | complete; 18 artifacts; source v1 + edited v2; 0 warnings |
| `selftest.py` (packaged self-test) | generate + edit | 3 / 4 | warn (no renderer) | n/a | 0.929 each | exit 0, no errors; `partial` only because the selftest environment has no PDF renderer; `check_result` exit 0 |

All `check_result.py` runs exited 0. The deck/result self-check summaries reported
`ready_for_delivery=true`, missing_artifacts `[]`, and template preservation where
applicable.

### PDF/render and evidence checks

- Every final case above has a real rendered PDF whose page count matches the
  deck; `check_deck` reported no empty-placeholder prompts and no missing image
  pages. Target sample slides were removed; target masters/layouts/themes remain.
- `generation-full`: notes and evidence on 8/8 slides; 15 evidence items;
  four-part narrative complete; `source_coverage` 8/8; target template preserved.
- `adapt-full`: 3/3 slides with evidence; source-deck→final page diff changed
  title/notes/body as expected; version records source v1 + adapted v2; 4 evidence
  items.
- `adapt-diff`: intake recorded `template_relation=different_design` and route
  adapt; final master/layout names match the default Office target; target
  masters/layouts/theme preserved; target layouts used; no source-layout leak;
  contract 13/13. The 4:3 target caused different title wrapping than the 16:9
  source, exercising the fit path.
- `chart-full`: 2 series × 3 categories, values 78.2/84.5/91.0 and
  70.1/73.4/77.8; actual stored chart data matched the outline; chart values
  appeared in cited evidence; `chart_data` and numeric checks passed; dense chart
  labels were suppressed to avoid overlap and the page was visually inspected.
- `adapt-chart`: the source deck's native column chart was extracted to
  categories `Set A/Set B/Set C` and series `Ours`/`Baseline`; the rebuilt deck
  preserved the target and the same stored chart values; route was adapt via the
  migration signal; version records source v1 + adapted v2; contract 12/12.
- `edit-target`: 2/2 untouched slides raw-identical; masters/layouts/themes raw
  preserved; target template preservation true; chart added via `add_slide`; page
  diff changed slide 2 and added slide 4.
- `edit-full`: same local-edit evidence with no target template; output complete
  and no warnings.
- `verify_deck.py` compares stored table rows and chart data to the outline; the
  generation table matched and the final runs produced no table/caption/source
  warnings.

### Constraint/time audit

Each final local case includes `constraint_audit` (audience, target slide count,
duration and a rough notes-based talk-time estimate). For the synthetic fixtures
the speaker notes are short cues, so estimates are below target duration (e.g.
2.09 min of notes for the 10-minute generation fixture). The audit is
informational and stored, not a fabricated claim that the talk fits. `SKILL.md`
and `references/outline-schema.md` now tell the agent to budget notes by `D/N`
minutes per slide (2–4 sentences is only a minimum cue); real case notes should be
authored to fit. No `within_time_budget=true` was forged.

## Targeted v1 → v2 comparisons

These isolate changes that were not present in the v1 adapter. They are local
technical comparisons, not the official base-Agent/Skill-Agent A/B.

### 1. Same-design local edit route

Same `edit-target` case (target template and starting deck share the pku design;
instruction asks for a local edit):

- v1 `intake.py`: `route_hint=adapt`, no `template_relation`. The v1 route table
  sends target+starting-deck to adapt, so it would rebuild the whole deck and not
  preserve untouched slides.
- v2 `intake.py`: `route_hint=edit`, `template_relation=same_design`; local-edit
  terms (`Local edit`, `Retitle`, `leave slide 1 untouched`, `replace`,
  `add ... chart`) and no migration term; the final v2 run is a 4-slide edit with
  2/2 untouched slides raw-identical and target template preserved.
- Same-design **migration** control: `adapt-chart` says `Adapt ... into
  target_template.pptx`; v2 records `template_relation=same_design` plus migration
  term `Adapt`, keeps `route_hint=adapt`, and rebuilds a 3-slide deck with the
  target preserved. This confirms the edit fix does not over-correct a genuine
  same-design migration.

### 2. Chart data tampering

A copy of the `chart-full` deck had the first stored chart series replaced with
`[99.9, 99.9, 99.9]` (outline/source still expect 78.2/84.5/91.0):

- v1 `verify_deck.py`: exit 0, status `warn`, **no chart-data finding**; it did not
  read back chart values.
- v2 `verify_deck.py`: exit 1, status `fail`; `chart_data_mismatch` on slide 2
  ("expected chart 1 (2 series, 3 categories) did not match any stored chart")
  and a numeric-support warning for the unsupported values.

### 3. Dense-template type floors

A synthetic target template was created with master title/body/other styles at
24/12/10pt:

- v1 `analyze_template.py`: effective `readability_floors_pt` body = **14pt**
  (the default floor), which would force the dense template upward.
- v2: requested floors title 20/body 14/caption 10; template base title 24/body
  12/other 10; effective floors title **20**/body **12**/caption **10**
  (`min(default, template base)`), with the note explaining the rule.

### 4. No manufactured regression

The 710 v1 8-slide generation final deck was re-audited by the v2
`check_deck.py`: still **0 errors / 0 warnings**, template preserved. v2's local
evidence is therefore targeted at route, data integrity and dense-template
floors, not a claim that v1 generation output was visually broken.

## Visual QA

Representative pages (generation pages 1, 4 and 7; different-design adapt pages 1
and 2) were rendered and inspected:

- generation title page, architecture/figure page and table page fit within the
  target template; caption and table header are readable; no placeholder prompt;
- the different-design 4:3 target wrapped the long Chinese title and body text
  within the 4:3 placeholders; no clipping or empty-placeholder prompts;
- the earlier v1 generation final had already passed visual inspection; v2's
  whole-deck audit remains clean.

The local office renderer is not the official renderer; fonts can differ in the
official environment.

## v2.1 resubmission fixes (bundle/compliance)

- The v2 submission (45 output files / 42 Skill files) and the sibling 6ad v2
  submission both returned `evaluation_error` from the external Harbor verifier;
  their ARM bundles reported **103 entries**, while the scored 710 v1 bundle had
  **95 entries**. The verifier log is not readable to this account, so the exact
  cause is not proven, but 103 > 100 is the concrete common difference.
- v2.1 removes the non-required `CHANGELOG.md` and the three synthetic chart
  example files, returning the package to **38 Skill files / 41 output files** and
  an ARM bundle of **95 entries**. No engine capability or validation fixture was
  removed; chart/table data binding and tests remain in `scripts/` and this record.
- v2.1 also removes previous-score claims from submission materials and keeps the
  corrected migration/local route signals and `D/N` speak-note guidance. No new
  official score is claimed.

## What was not validated

- Official three-case × repetition A/B, custom scoring breakdown and hidden
  whiteboard: not available to the author.
- A real official base-Agent vs Skill-Agent local A/B: not run; the platform owns
  the official comparison.
- Scan/OCR-heavy PDFs, non-Latin templates, multi-master templates, every
  renderer/font combination, and arbitrary chart types: the engine handles the
  visible fixtures; these need runtime-specific inspection. Effective-floor logic
  was validated on a synthetic 12pt master, not on a full matrix of templates.
- Exact talk-time/audience fit: `constraint_audit` is a rough notes estimate, not
  a proof of presentation duration.
- Visual aesthetics and title line-break balance: estimated fits and rendered
  inspection catch overflow/prompt issues, not all typographic taste.

## Reproduction

The packaged `scripts/selftest.py` runs generation and local-edit checks without a
PDF renderer and reports honest `partial` when no render is available. The public
`examples/README.md` gives the minimal generate/adapt/edit calls. For full
validation, provide real material/template/starting-deck inputs, produce a real
PDF with the runtime office tool, then run:

```text
intake.py -> [build_deck.py | edit_deck.py] -> render_preview.py
-> finalize_result.py (auto verify + check_deck) -> check_result.py
```

Do not treat this document as an official score. The official score is assigned
by the Playground worker from its own fixed cases and comparison.
