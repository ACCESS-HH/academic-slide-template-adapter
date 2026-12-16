# Quick prompt for a fresh agent session

Paste this after the skill is installed and `/input/case.json` is available. It
assumes the evaluation runtime root `/skills/weekly-skill`; substitute if different.

```text
Use the academic-slide-template-adapter skill to complete this case end-to-end.

Inputs: /input/case.json and the actual files under /input. Work under /app/work;
final artifacts go under /app/output. The skill root is /skills/weekly-skill.

1. Run intake.py with the case. Read /app/work/case_brief.md, the actual task.md,
   and /app/work/template_manifest.json. Confirm the route:
   - target template + material -> generate;
   - target template + starting deck -> adapt (migrate content into the target
     template; do not preserve the source template);
   - starting deck only + local edits -> edit (legacy edit_deck route).
   Note the target/master/layout/theme, case target_slides/time/audience, and the
   output_contract.

2. Generate: author /app/work/outline.json with exact evidence quotes, action
   titles, notes, figures/tables/charts (real values), narrative, decisions and
   open issues. Use role_preferred_safe from template_manifest.json. Build with
   build_deck.py --template <target> --manifest /app/work/template_manifest.json.

   Adapt: read outline_from_deck.json + source_deck_content.json; edit a copy to
   the FINAL content/order/evidence (honor case target_slides; add sourced pages
   if needed); build into the target template with build_deck.py. Do not use
   edit_deck.py when a target template is present.

3. Read the actual parsed source. Never invent a number, citation, figure, chart
   value, or render. Use original figures, native tables and native charts from
   extracted values. For unsupported native chart types, preserve a source image
   or record the limitation. Do not use picture-placeholder layouts unless you
   visually confirm the renderer does not show a prompt.

4. Render a real preview with the runtime office tool; register it with
   render_preview.py. If no renderer exists, keep an honest partial result.

5. Run check_deck.py with --template, --manifest and --pdf. Fix all error findings
   (overflow, font floors/overrides, image distortion, theme/template mismatch,
   PDF page/image/prompt issues). Rebuild/render/re-check as needed. Then run
   verify_deck.py; fix hard failures and investigate numeric/quote warnings.

6. Run finalize_result.py (it also runs check_deck) and check_result.py. Ensure
   result.json has every output_contract field and case_id, honest status,
   sources, uncertainty, changes, page evidence map, speaker notes, template
   manifest/inheritance, layout mapping, consistency/font audits, page deviations
   and version records.

7. If the budget is short, finalize early as partial and improve incrementally.
   Never stop without result.json if the runtime allows writing it.
```

Detailed schemas and recovery steps are in this skill's `references/` directory.
