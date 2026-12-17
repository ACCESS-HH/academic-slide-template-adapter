# Quick prompt for a fresh agent session

Paste this after the skill is installed and `/input/case.json` is available. It
assumes the evaluation runtime root `/skills/weekly-skill`; substitute if different.

```text
Use the academic-slide-template-adapter skill to complete this case end-to-end.

Inputs: /input/case.json and the actual files under /input. Work under /app/work;
final artifacts go under /app/output. The skill root is /skills/weekly-skill.

1. Run intake.py with the case. Read /app/work/case_brief.md, the compact
   template facts in /app/work/template_brief.md, the actual task.md and the
   relevant materials. Confirm the route:
   - target template + material, no starting deck -> generate;
   - target template + starting deck with a DIFFERENT master/layout/theme ->
     adapt (migrate content into the target; do not preserve the source template);
   - target template + starting deck with the same design, but explicit
     adapt/migrate/reformat/rebuild/迁移/适配 wording -> adapt (follow the
     migration instruction; do not downgrade to edit);
   - target template + starting deck already using the same design, or the same
     file, with local-edit wording (retitle/replace/leave untouched/add chart) ->
     edit (first-class edit_deck; preserve untouched slides);
   - starting deck only + local edits -> edit.
   Note the template_relation, case target_slides/time/audience, and the
   output_contract.

2. Generate: author /app/work/outline.json with exact evidence quotes, action
   titles, notes, figures/tables/charts (real values), narrative, decisions and
   open issues. Use role_preferred_safe from template_manifest.json. Build with
   build_deck.py --template <target> --manifest /app/work/template_manifest.json.

   Adapt: read outline_from_deck.json + source_deck_content.json; edit a copy to
   the FINAL content/order/evidence/narrative (honor case target_slides; add
   sourced pages if needed); build into the target template with build_deck.py.
   Do not use edit_deck.py when the target design differs.

   Edit: use inspect_deck.py/outline_from_deck.json, author final_outline.json
   and ops.json (rewrite/compress/add chart/etc.), then edit_deck.py. Preserve
   untouched slides byte-for-byte; if a same-design target template is supplied
   it is the audit reference.

3. Read the actual parsed source. Never invent a number, citation, figure, chart
   value, or render. Use original figures, native tables and native charts from
   extracted values. Table/chart data is checked against the outline and cited
   source values; captions and source_loc are required. For unsupported native
   chart types, preserve a source image or record the limitation. Do not use
   picture-placeholder layouts unless you visually confirm the renderer does not
   show a prompt. Speaker notes should fit the fixed duration: budget roughly
   `duration_min / content_slides` minutes per slide (2–4 sentences is only a
   minimum cue); `constraint_audit` reports a rough notes estimate.

4. Render a real preview with the runtime office tool; register it with
   render_preview.py. If no renderer exists, keep an honest partial result.

5. Run check_deck.py with --template, --manifest and --pdf. Fix all error findings
   (overflow, font floors/overrides, image distortion, theme/template mismatch,
   PDF page/image/prompt issues). Rebuild/render/re-check as needed. Run
   verify_deck.py to inspect quote/number/table/chart-data/caption/provenance
   warnings; fix hard failures and investigate warnings.

6. Run finalize_result.py (it re-runs verify_deck and check_deck), then
   check_result.py. Ensure result.json has every output_contract field and
   case_id, honest status, sources, source_coverage, uncertainty, constraint_audit,
   changes, page evidence map, speaker notes, narrative summary, template
   manifest/inheritance, layout mapping, consistency/font audits, page deviations
   and version records. On an edit route, pass/ensure target preservation audit if
   a same-design target template is supplied; use the fresh --render-pdf after a
   rebuild.

7. If the budget is short, finalize early as partial and improve incrementally.
   Never stop without result.json if the runtime allows writing it.
```

Detailed schemas and recovery steps are in this skill's `references/` directory.
