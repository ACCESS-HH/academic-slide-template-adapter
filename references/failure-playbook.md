# Failure playbook

The correct response to a limitation is a **specific, honest partial result** with a clear next action. Do not fabricate software state, source text, figures, numbers, or a rendered preview.

## Environment problems

### `No module named pptx` / Pillow / lxml
The scripts need `python-pptx`, `lxml`, and `Pillow`. Try the runtime's scientific-Python interpreter or activate its environment. `requirements.txt` lists the versions. If no interpreter has these packages, do not claim an editable deck was produced. Save what you can (intake evidence, source notes, a result skeleton) and report the missing dependency. Some runtimes provide `office-pptx`/`dsh-ppt` tools for editing; use them only if the instruction says so and verify the artifact with the office tool.

### `soffice` not found
Use the runtime's office tool (`office_convert`/`office_render` or equivalent) to produce the PDF, then register it with `render_preview.py --pdf ...`. If no renderer exists at all, record `render_status: unavailable`; the result will be partial. Never create a fake PDF. After a rebuild, pass the fresh `--render-pdf` to finalize; v2 re-registers a newer/different PDF instead of trusting a previous render report.

### `python` not found
Try `python3`. The scripts are plain Python; any interpreter with the dependencies and the same working paths works.

### PDF text backend unavailable
- `parse_sources.py` reports `needs_text_extraction` or uses a sidecar. Use the provided PDF-text/OCR tool to extract text for each page and save it where the failure message says (for example `/app/work/extracted/<stem>.txt`), then rerun `intake.py`.
- For scanned pages, use OCR; mark low-confidence text and verify key numbers/quotes manually against the page image.
- Do not invent page text from the paper title or prior knowledge.

### `template_manifest.json` missing or stale
- Run `python /skills/weekly-skill/scripts/analyze_template.py <target.pptx> --out /app/work/template_manifest.json` or rerun intake. It also writes the compact `template_brief.md`.
- Stale manifests cause wrong floor/chrome/layout advice. Check the manifest's `template.sha256` against the target template you pass to `build_deck.py`/`check_deck.py`; use one consistent target.
- Effective floors are `min(default, template base)`; a manifest generated for a different target may use different floors/chrome.
- If the target template cannot be opened, do not claim template compliance; record the fallback/limitation and mark partial.

### Model/path restrictions
The skill's commands use absolute paths. If the runtime uses a different skill root, substitute the root, not relative paths. Do not write outside `/app/work` and `/app/output` (except reading the input/case directory).

## Source/material problems

### No research material found
Do not create a scientific deck from the title alone. The case may have put materials under a nested directory or an unusual extension. Inspect `/input` and `case.json`; rerun intake with the actual input dir. If nothing exists, record the absence and produce a partial result that states no scientific claims can be made.

### The PDF is scanned / columns are interleaved / hyphenation
- Use the provided page-image/OCR tool; verify numbers and captions against the page image.
- Quotes that span columns/pages may not match. Use a contiguous sentence from one column/page; split quotes if needed.
- Use page numbers/locators from the actual PDF, not from the paper's printed numbering if they differ. Our verification uses the parsed 1-based page index; confirm with the page render.
- If extraction is unreliable, keep the evidence and page image in the work directory and state the limitation.

### Missing/ambiguous figure
- Try the caption's `region_image`, then `embedded_images`, then page renders. Inspect the image.
- If the figure is vector-only and no renderer can extract it, do not invent a replacement. Drop the visual or present the source table/text with a locator; record the limitation.
- Never use a placeholder box, decorative AI image, or synthetic curve.
- Verify the crop contains the intended figure; a region may include body text or a neighboring caption.

### Table values not extractable
- Prefer the extracted CSV and verify each value against the page/table image.
- If only an image/vector table exists, use the original table image as a figure and cite the table label/page. Do not type values from a blurry image.
- A presenter-compiled table must be labeled and cite every source.

### No limitations section
Use a final "Caveats/limitations" slide or note with the exact presenter framing; mark these as presenter inference, not a paper claim. More generally, do not manufacture a limitation from an unrelated paper section.

### Missing/incorrect citation
Use the source label/page/table/figure from the actual material. Do not invent a DOI, arXiv id, year, or page. If a citation number is not visible, use a section/figure/table locator; record the uncertainty.

## Constraint and content problems

### Slide count over/under target
- Plan within target; one claim per slide.
- Cut/merge the least essential result pages first; record cuts in `decisions`.
- A too-few-slide deck can add a genuinely useful page (method detail, results breakdown, caveat) rather than filler. Never add a slide with invented content to hit a number.
- The builder can drop low-priority excess slides if `--target-slides`/`--max-slides` is passed; read `assembly_report.json` and `built_outline.json` to see what was dropped. Agent-authored cuts are preferable.

### Tempting to fill empty space
Do not fill with invented data, fake logos, decorative generated charts, or generic stock text. Use whitespace, a meaningful quote, or a smaller visual. The task penalizes inauthentic content more than empty space.

### Bullets overflow / title too long
- The builder runs a content-preserving ladder: shrink to the manifest's effective floors (`min(default, template base)`), then flag `needs_split`. It does not silently trim evidence text and does not force a dense template's base upward.
- Shorten bullets, split slides, reduce text, or move detail to notes. Record cuts in `decisions`.
- Use action titles with a result/claim; avoid paragraphs in the title placeholder. Titles should fit in about two lines.
- The verifier warns over five bullets and high notes/slide overlap; `check_deck.py` independently estimates overflow and title length. Visual inspection catches font metrics.
- For tables, prefer fewer rows/columns or split into two slides; do not shrink table text below the caption floor.
- If `needs_split_slides` is non-empty, rebuild with a split page or recorded content cut; do not declare the page fit.

### Template has too few layouts or only picture-placeholder layouts
- Use the closest content/two-content layout and free pictures. Do not enable picture placeholders unless you have visually confirmed the renderer does not draw prompts.
- If the only available layouts cannot represent the content without breaking style, record the limitation. A clean content deck inside the template's master/theme is better than a hand-rebuilt "clone" that loses the template.

### Picture placeholder prompt appears
- Rebuild using a non-picture layout; `build_deck.py` avoids these by default. Check `assembly_report.json` for layout choices.
- Use `edit_deck.py` with a free picture rect/empty body placeholder, or add a figure slide.
- Inspect the rendered page; do not ship the prompt.

### Image overlaps body text
- The edit report warns when an inserted picture overlaps a text shape. Move the picture to a free rectangle, use an empty placeholder, or create a separate figure slide.
- Do not hide the body text behind the image or rely on transparency.

## Adapt-route problems

### Source content extracted, but target template ignored
- Re-read the route and `case-parsed.json` `route_evidence` (`template_relation`, `migration_terms`, `local_edit_terms`). A target template plus a starting deck with a **different** design is **adapt**; a same-design target plus explicit migration wording is also **adapt**; a same-design target plus local-edit wording is **edit**.
- Do not run `edit_deck.py` on a different-design source when a target template is present; use `build_deck.py --template <target>` with an outline derived from `outline_from_deck.json`.
- Check `template_inheritance` in `consistency_scan.json`/`result.json`: target layouts/masters/themes must be preserved and all final slides must use target layouts. If source layouts leaked, rebuild from the target.

### Extraction has fewer slides than case target
- `outline_from_deck.json` carries the source count; the case's `target_slides` is binding. The builder reports `under_target`/`within_target=false` and finalize marks partial.
- Add real pages from the paper/material (e.g., method detail, result breakdown, caveat) with evidence and notes. Never add filler or duplicate pages.
- If the case target is lower than source count, cut/merge with a recorded decision in `decisions`.

### Evidence lost during adaptation
- Source notes are parsed for `[evidence]` blocks only; an old deck often has no such blocks. Evidence is not inferred from slide text.
- Fill/verify every final slide's locator and verbatim quote from `materials_index.json`; run `verify_deck.py`. Do not reuse a stale slide locator that the paper does not support.

### Extracted image wrong/skipped
- Inspect `source_deck_content.json` for `skipped_images` and `auto_actions`. Small/logo-like images are skipped as decorative candidates; restore a genuine figure by moving it into the outline's `figures` with `missing: false`.
- Check `image_audit` in `consistency_scan.json` for aspect/crop and `check_deck` findings for distortion. Do not stretch an image to fill a slot.
- Template chrome in the source deck is not content; do not carry source logos/backgrounds into the target template.

### Target sample slides have chrome, final slides do not
- The builder captures footer/date/slide-number placeholders from target sample slides and replays them. The manifest's `chrome` section reports layout availability vs sample-slide usage.
- If `check_deck.py` reports `FOOTER_NOT_INHERITED`/`SLIDENUM_NOT_INHERITED`, confirm the target template's sample slides actually use chrome and that the sample slides were readable before capture. Rebuild; do not hand-edit masters.
- If the target has latent placeholders but its sample slides do not use them, do not invent footer text.

### Native chart extracted but not supported
- Supported: column, bar, line, pie, doughnut, area. Scatter/radar/bubble/stock are flagged unsupported.
- For unsupported types, preserve the source chart as an image (render/crop from the source deck) with its caption/source locator, or report the limitation. Do not fake chart values or switch chart type silently.
- Multi-plot/combo charts may need manual authoring; inspect `source_deck_content.json` and verify categories/series.

## Whole-deck audit findings

- `OVERFLOW_EST`/`OVERFLOW_AUX`/`TITLE_TOO_LONG`: shorten/split/reflow; rebuild and re-render. Do not lower fonts below floors to hide overflow.
- `FONT_SIZE_FLOOR`/`TABLE_FONT_FLOOR`: raise size, reduce content, or split; table text must meet the caption floor.
- `FONT_OVERRIDE`/`COLOR_OVERRIDE`/`BULLET_FONT_OVERRIDE`: remove explicit run fonts/colors/bullet fonts; use placeholders/theme. If a case-specific template uses an explicit font that is part of the target, report it rather than overriding it with a new arbitrary font.
- `IMAGE_DISTORTION`: re-place with contain/aspect-true geometry; `IMAGE_READ_ERROR` means fix the image file/relationship.
- `LAYOUT_NOT_IN_TEMPLATE`/`MISSING_TARGET_LAYOUT`/`EXTRA_LAYOUT`/`EXTRA_MASTER`/`TEMPLATE_PART_MISSING`: rebuild from the actual target template; do not rewrite XML by hand. `THEME_MISMATCH`/`SLIDE_SIZE_MISMATCH` mean the wrong template or theme was used.
- `TITLE_POSITION_DRIFT`: use consistent target layouts/placeholders; do not move title shapes manually.
- `PDF_PAGE_MISMATCH`/`PDF_IMAGES_MISSING`/`PDF_IMAGE_COUNT_DIFF`/`PDF_TITLE_MISSING`/`PDF_EMPTY_PAGE`: re-export with the real office renderer and inspect the PDF; check fonts/glyphs and image relationships. Vector charts/tables may explain some image-count differences; do not assume missing images.
- `PDF_PLACEHOLDER_PROMPT`: rebuild with a non-picture layout; never ship the prompt. `PDF_TITLE_MISSING` must account for titles that wrap; v2 normalizes title whitespace before matching.
- `THEME_FONT_NOT_IN_PDF`: check font availability/substitution with the supplied font tool; if the theme font is unavailable, record the limitation and avoid claiming font preservation. Do not silently swap fonts.
- `table_data_mismatch`/`chart_data_mismatch`: the stored table rows or chart categories/series differ from the outline. Rebuild from the final outline; do not hand-edit chart XML unless you also rebuild the outline and verify the data.
- `visual_data_source`/`visual_data_citation`: a table/chart value is not in any source or not tied to the cited evidence/page. Add a verbatim quote/page, correct the value, label a presenter-compiled derivation honestly, or remove it.
- `visual_caption_missing`/`caption_not_rendered`/`visual_source_loc_missing`: add a real caption/source_loc; ensure the builder rendered it. Do not rely on the chart title alone as the source citation.
- `time_budget`/`constraint_audit`: notes may be cues; if far under the fixed duration, add substantive speaker notes (not slide padding). This is informational, not a fake timing proof.

## Edit-route problems

### Op target not found
- Run `inspect_deck.py` and inspect `deck_brief.md`/`deck_inventory.json`.
- Use the right target syntax: `title`, `body`, `subtitle`, `idx:N`, `shape_id:N`, or the literal shape name.
- Remember indices change after add/delete/move.
- If the target is a placeholder with a specific role, use `idx:N` from the inventory.
- Do not rebuild the deck to avoid a target problem; fix the op.

### Op fails partway
`edit_deck.py` writes no output and reports `saved: false`; the source deck remains untouched. Fix the op, re-inspect the current deck state, and rerun. Ops are not transactional across runs; a fresh run applies the entire list to the source again.

### Untouched slide in final outline has no evidence
Fill evidence for every final slide, including untouched ones. Use the source paper's section/figure/table; if the untouched slide's claim is not supported by the paper, add a caveat note or revise the slide (but do not silently change untouched content if the instruction says preserve it).

### Template preservation failed
Do not edit master/layout/theme XML manually. Use `build_deck.py`/`edit_deck.py`. If the verifier reports a hard preservation failure, report it and do not claim template compliance. `edit_deck.py`'s raw merge should preserve untouched parts; if it fell back to a plain python-pptx save, read `edit_report.warnings` and report the loss.

### Target template + starting deck: edit or adapt?
- If `intake` reports `template_relation: same_design` (or `same_file`) and the wording asks for local changes (`retitle/replace/leave untouched/add chart`), use `edit_deck.py`; the target template remains the final audit reference and untouched slides stay byte-identical.
- If the target design differs, use adapt (`build_deck.py --template target`). If the task explicitly says adapt/migrate/reformat/rebuild, use adapt even when the designs match; do not downgrade a migration instruction to a local edit.
- Check `route_evidence.migration_terms` and `.local_edit_terms`; the broad `edit_intent`/`adapt_intent` flags overlap by design (adapt/reformat are in both), so use the precise terms and the actual task wording.
- A target `template_manifest` is produced for the target audit in either case. If a same-design target edit yields missing template fields, ensure `case-parsed.json` records the template and that finalize can resolve it from `route_evidence.templates`.

### Version diff needed
`finalize_result.py` creates `page_diff.json` (source-vs-final text diff for edit routes) and copies `version_diff.json`/`edit_report.json`. If you run finalize before editing, rerun it after. Use `page_diff.py` explicitly for any two decks if needed.

## Contract and output problems

### Unknown output_contract field
Do not guess. Leave it null with a clear `null_reason`; include the gap in `unanswered`/`uncertainty`. If the case description makes the meaning clear and you can fill it from an actual artifact, add the field at top level after finalize and rerun `check_result.py`; keep the top-level and nested mirrors aligned. Do not fabricate a value for a field whose meaning you do not understand.

### `status: complete` but preview/evidence/notes missing
Fix the underlying gap, or accept partial. The finalizer and checker are designed to prevent a false complete. A missing preview cannot be papered over.

### `check_result.py` fails on an artifact path
Inspect the message. A path from a different run or a missing `edit_report.json` may be stale. Rerun finalize with the current workdir/deck. If a relative path is used, ensure it resolves to an existing file.

### `result.json` missing / torn
Run `finalize_result.py` again. It reads the current deck/outline/workdir and rewrites the result. For a quick honest partial, run it before all improvements; later reruns replace it. Never hand-write a result if you can use finalize.

### Contract has a nested wrapper
`core.contract_fields` supports `fields`/`properties` wrappers and list forms. If a future case uses another wrapper, inspect `output_contract_spec` and add a mapping or fill the fields explicitly after finalize with true values.

## Time and budget exhaustion

If time/requests are nearly exhausted:
1. Ensure `/app/output/deck.pptx` exists and is valid.
2. Run `verify_deck.py` with whatever outline exists to capture current failures.
3. Run `finalize_result.py` and `check_result.py`.
4. Report the result as partial if necessary, with the exact missing pieces (preview, evidence, contract field, edit target, etc.).
5. Do not leave a case with no `result.json` if the runtime allows writing one.

## Credential hygiene

Never put API tokens, `PLAYGROUND_TOKEN` values, GitHub tokens, or private keys into the skill, examples, docs, outline, result, or trace. The final result and submissions should be free of credentials. The Playground CLI itself redacts trace secrets; do not rely on that as the only protection—do not echo tokens into files you author.
