# Workflow

Operational map for `academic-slide-template-adapter`. The evaluation runtime
installs the skill at `/skills/weekly-skill` and provides `/input/case.json`,
`/app/work`, and `/app/output`.

## Route decision

Read `task.md` and `/app/work/case_brief.md`. Use the actual wording, not only
filenames.

| Inputs / wording | Route | Action |
|---|---|---|
| Target template + paper/material (no starting deck), or an explicit "generate inside this template" instruction | **generate** | Author `/app/work/outline.json`, then `build_deck.py` with the target template/manifest. |
| Target template + slide-bearing starting deck with a **different** master/layout/theme, with "adapt / migrate / reformat / 迁移 / 适配" wording | **adapt** | Read `template_brief.md`, `outline_from_deck.json` and `source_deck_content.json`; edit the outline to the final content/evidence/order/narrative; build into the **target** template. |
| Target template + starting deck with the **same** design, but the task explicitly says "adapt / migrate / reformat / rebuild / 迁移 / 适配 / 重建" | **adapt** | Follow the migration instruction; rebuild into the target template. Do not downgrade it to an edit merely because the designs match. |
| Target template + starting deck already using that template's design (or the same file), with local-edit wording (`retitle / replace / leave ... untouched / add chart / 局部修改`) | **edit** | Use `edit_deck.py` with `ops.json`; preserve untouched slides. The target template remains the preservation reference for the final audit. |
| Slide-bearing starting deck with no target template and local-edit wording | **edit** | Use `edit_deck.py` with `ops.json`; preserve untouched slides. |

A target template may contain sample slides; those are removed before building
but their masters/layouts/themes are preserved. A zero-slide presentation is a
template; a deck with content slides plus a target template is an adaptation
source deck, not a style template. Record ambiguous decisions in the outline's
`decisions`.

## Files

| Path | Producer | Purpose |
|---|---|---|
| `/app/work/case-parsed.json` | `intake.py` | Normalized case, constraints, route evidence, contract spec, files, warnings. |
| `/app/work/materials_index.json` | `intake.py` | Parsed sources: pages, headings, captions, images, tables, warnings. |
| `/app/work/template_map.json` | `intake.py` | Presentations/layout/theme inventory, including target template and starting deck. |
| `/app/work/template_manifest.json` | `intake.py` / `analyze_template.py` | Target capabilities: layouts, real placeholders, role mapping, safe role mapping, theme, font ladders, effective/reference floors, chrome, anomalies. |
| `/app/work/template_brief.md` | `intake.py` | Compact planning facts (safe roles, effective floors, theme fonts, sample chrome, anomalies) for the agent; full manifest remains for scripts. |
| `/app/work/deck_inventory.json` | `intake.py` / `inspect_deck.py` | Detailed starting-deck inventory. |
| `/app/work/outline_from_deck.json` | `intake.py` / `extract_deck.py` | Extracted source content as an editable adaptation outline, with figures/tables/charts/notes/evidence. |
| `/app/work/source_deck_content.json` | `extract_deck.py` | Detailed source-deck extraction report (skipped images, captions, roles, evidence parsing). |
| `/app/work/source_assets/` | `extract_deck.py` | Exported source images referenced by the outline. |
| `/app/work/case_brief.md` | `intake.py` | Route, constraints, template capabilities, materials, captions, warnings, next steps. |
| `/app/work/outline.json` | agent | Final outline for generation/adaptation (may be an edited copy of `outline_from_deck.json`). |
| `/app/work/final_outline.json` | agent (edit) | Final evidence plan for the edited slide order. |
| `/app/work/ops.json` | agent (edit) | Ordered local edits. |
| `/app/work/built_outline.json` | `build_deck.py` | Normalized plan actually assembled (used by verification/finalization). |
| `/app/work/assembly_report.json` | `build_deck.py` | Target source, layouts, size ladder, fit, chrome, preservation, warnings. |
| `/app/work/edit_report.json` | `edit_deck.py` | Edit log, touched parts, preservation matrix, warnings. |
| `/app/work/pipeline_log.jsonl` | scripts | Timestamped run history; copied into `run.log`. |
| `/app/output/deck.pptx` | builder/editor | Final editable deliverable. |
| `/app/output/render/deck.pdf` | office tool / `render_preview.py` | Real rendered preview. |
| `/app/output/consistency_scan.json`, `template_manifest.json`, `layout_mapping.json`, `verification.json` | finalize/scripts | Whole-deck format/template audit, target capabilities, actual layout map, evidence verifier. |
| `/app/output/page_diff.json` (aliased as page deviations), `page_gold_standard.json`, `evidence_map.json` | finalize | Per-page deviation/gold-standard records and evidence map. |
| `/app/output/result.json` | finalize | Contract-mirrored structured result. |

## Sequence

Common first step:

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /input/case.json --workdir /app/work --output-dir /app/output
```

### Generate

```bash
# 1. Author /app/work/outline.json (see outline-schema.md and template_manifest.json).

# 2. Assemble inside the target template.
python /skills/weekly-skill/scripts/build_deck.py \
  --outline /app/work/outline.json \
  --template "$TARGET_TEMPLATE" --out /app/output/deck.pptx \
  --report /app/work/assembly_report.json --workdir /app/work \
  --manifest /app/work/template_manifest.json

# 3. Convert with the provided office tool and save /app/output/render/deck.pdf,
#    then register/check the preview.
python /skills/weekly-skill/scripts/render_preview.py \
  --pptx /app/output/deck.pptx --pdf /app/output/render/deck.pdf \
  --outdir /app/output/render

# 4. Optional early diagnosis: whole-deck/PDF audit and evidence/template verifier.
python /skills/weekly-skill/scripts/check_deck.py \
  /app/output/deck.pptx --out /app/output/consistency_scan.json \
  --template "$TARGET_TEMPLATE" --manifest /app/work/template_manifest.json \
  --pdf /app/output/render/deck.pdf

python /skills/weekly-skill/scripts/verify_deck.py \
  --deck /app/output/deck.pptx --outline /app/work/built_outline.json \
  --workdir /app/work --out /app/output/verification.json \
  --render-report /app/output/render/render-report.json

# 5. Finalize and contract-check. Finalize re-runs verify + check_deck.
python /skills/weekly-skill/scripts/finalize_result.py \
  --case /input/case.json --deck /app/output/deck.pptx \
  --workdir /app/work --output-dir /app/output \
  --render-pdf /app/output/render/deck.pdf
python /skills/weekly-skill/scripts/check_result.py \
  --result /app/output/result.json --case /input/case.json
```

### Adapt

```bash
# 1. intake.py already wrote outline_from_deck.json, source_deck_content.json,
#    template_manifest.json and source_assets/. Read the case constraints.

# 2. Edit the extracted outline to the final slide order/content/evidence.
#    Use /app/work/outline.json for the final version; add sourced slides when
#    the case target_slides exceeds the extraction count.

# 3. Build into the target template exactly as in Generate (step 2).

# 4. Render, check_deck, verify, finalize and check_result as in Generate.
```

For adapt, finalization writes source-deck→final page deviations, source v1 and
adapted v2 version records, and target-template inheritance evidence. Do not use
`edit_deck.py` to preserve the source template when the target design differs.

### Edit (local changes; same-design target optional)

```bash
python /skills/weekly-skill/scripts/inspect_deck.py \
  --deck "$STARTING_DECK" --out /app/work/deck_inventory.json \
  --brief /app/work/deck_brief.md --outline /app/work/final_outline.json \
  --workdir /app/work
# author final_outline.json + ops.json (rewrite/compress/add chart/etc.)
python /skills/weekly-skill/scripts/edit_deck.py \
  --deck "$STARTING_DECK" --ops /app/work/ops.json \
  --out /app/output/deck.pptx --report /app/work/edit_report.json \
  --workdir /app/work
# render/register, finalize (auto verify + check_deck), check_result.
# If a same-design target template is supplied, finalize checks its preservation;
# the target template must not be rebuilt away.
```

## Decision points

1. **Case constraints win**: explicit `target_slides`/`max_slides`/audience/time
   from the case; then verified instruction hints; then outline hints. Extraction
   skeletons carry the source count and must not override a case target.
2. **Target template vs source deck**: the target's masters/layouts/themes are
   the output style when its design differs; never preserve source masters in
   the adapt route. If target and source share the same design (or are the same
   file), local-edit wording makes the edit route the preservation-preserving
   choice; explicit migration wording still means adapt/rebuild. Check
   `route_evidence.template_relation`, `migration_terms` and `local_edit_terms`.
3. **Template manifest/brief**: use the compact `template_brief.md` and
   `role_preferred_safe` for default layout choices; `role_mapping` lists
   picture-placeholder layouts for reference. Effective floors are
   `min(default, template base)`. Sample slides are removed; their
   masters/layouts/themes remain.
4. **Evidence and data binding**: every final slide needs at least one traceable
   source location. Table rows and chart categories/series are compared to the
   outline; their values must also be traceable to the cited evidence/page or
   source material. Captions need `source_loc`. A limitations page may include
   presenter inference, but mark it as such rather than as a paper finding.
   `constraint_audit` reports a rough talk-time estimate; notes should fit the
   fixed duration.
5. **Renderer**: use the runtime office tool for conversion/visual inspection.
   `render_preview.py` can use LibreOffice if installed; otherwise pass the PDF
   the office tool produced. Never write a synthetic PDF.
6. **Budget**: if requests/time run low, run finalize/check_result with honest
   partial status, then improve. A documented partial result beats no result.

## Practical efficiency

- Read `case_brief.md` and `template_manifest.json` first; use
  `materials_index.json` for exact page text/captions/tables and
  `source_deck_content.json` for existing deck content.
- Use the scripts rather than re-implementing layout, package or contract logic.
- Fix `consistency_scan.json` error findings and `verification.json` hard failures
  before declaring completion. `check_deck.py` warnings are useful—resolve them
  when they affect readability/template fidelity.
- Keep `/app/output/deck.pptx` canonical; finalize creates versioned copies and
  all review artifacts.
