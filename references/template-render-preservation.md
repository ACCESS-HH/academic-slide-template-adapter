# Template, layout, rendering, and preservation

## Template inheritance

An academic deck is judged partly on whether it truly stays inside the target
template. A look-alike deck is not enough.

`build_deck.py` opens the target template, removes its existing sample slides by
default (unless `--keep-template-slides`), and adds new slides using the
template's own layouts and placeholders. It inherits:

- slide size and margins;
- master shapes and theme fonts/colors/effects;
- layout geometry and the placeholder hierarchy;
- title/body/subtitle/body placeholder styles and type ladders;
- footer/date/slide-number placeholders when the template's own sample slides use
  them (captured before sample slides are removed and replayed on final slides);
- notes master.

It does not rewrite masters/layouts/themes, copy font names by hand, or recreate a
style from a screenshot. `assembly_report.json` records template hashes, each
layout used, floors, size-ladder overrides, removed sample slides, chrome and a
raw/canonical preservation comparison. `check_deck.py` independently compares the
final package's masters/layouts/themes/theme and chrome against the target.

Read `template_brief.md` (or the quick-facts section in `case_brief.md`) before
authoring/editing an outline; open `template_manifest.json` for the full detail. It contains:

- `layouts` with real placeholder geometry/types and master names;
- `role_mapping` and `role_preferred_safe` (safe excludes picture-placeholder
  layouts; used by default);
- `theme.primary` colors/fonts and all theme parts;
- `text_style_ladders_pt` (master/body/title/other ladders and sample runs);
- `readability_floors_pt` (effective `min(default, template base)`; defaults title 20, body 14, caption 10), plus requested floors and template bases;
- `chrome` (layout availability and target sample-slide usage);
- `anomalies` (no title, no body, no picture layout, style below default floors,
  multiple masters, sample slides present).

Use explicit `layout` names only from the manifest; otherwise let the builder
pick by role/content.

### Target template vs source deck

- A zero-slide `.pptx` is a style target.
- A target template may contain sample slides. Sample slides are removed; their
  masters/layouts/themes and sample chrome remain the style source.
- A separate slide-bearing deck in the adapt route is the **content source**.
  Its masters/layouts/themes are not copied into the output. The target template
  is the only visual style source.
- A deck with slides and no target template, with local-edit wording, is a
  first-class edit source; use `edit_deck.py` and preserve untouched slides.
  If a target template is also supplied and already uses the same design (or is
  the same file), the edit route remains correct and the target is the audit
  reference; when the target design differs, use adapt.
- A picture in a template master/layout is chrome, not case science.
- If the target template is unreadable, the builder can fall back to default
  presentation style as a last resort and records a warning. Mark the result
  partial; do not claim template compliance.

### Picture-placeholder safety

Some office renderers (notably the LibreOffice path used in our local tests) draw
a “Double-click to add an Image” prompt on empty PICTURE placeholders and can
leave it overlapping an inserted image even after filling. By default the builder
avoids picture-placeholder layouts, using content/two-content/other non-picture
target layouts and placing images as free pictures with captions. `role_preferred_safe`
encodes this safe default. If you opt into a picture layout, verify the rendered
PDF for prompts; `check_deck.py` and `verify_deck.py` report picture-placeholder
layout risk. Do not ship a visible prompt.

## Images

- Use the actual source figure from `materials_index.json` (the caption's
  `region_image` is best for vector figures; a specific `embedded_images` entry
  may be better for a subfigure) or from `source_assets/` for an adapt route.
- Inspect the image. Verify it contains the intended figure and not caption body
  text. Do not use an unviewed crop.
- The builder fits images with **contain** inside the available rectangle; it
  never stretches or crops. `check_deck.py` reports aspect distortion and crop.
- Keep the source label, caption and page/section locator with every figure.
  Evidence should cite the caption and the claim it supports.
- A source image skipped as a small/logo/decorative candidate is listed in
  `source_deck_content.json`; restore it if it is an important figure.
- If a figure cannot be extracted, state the limitation. Never use a decorative
  placeholder or invent a curve.

## Tables

- Tables are native editable PowerPoint tables, not screenshots. Rows/csv are
  normalized; the first row is a header by default.
- Values must match the source exactly. A presenter-compiled table must be
  labeled and cite all source values.
- Larger tables are compacted (row/column limits) with an explicit truncation
  note; prefer fewer rows/columns or split across slides.
- `check_deck.py` enforces a table font floor (at least the caption floor, default
  10pt) and checks tables do not spill off-slide. Do not shrink table text below
  that floor to make a table fit; cut rows or split.
- If a table exists only as an unreadable image/vector region, use the original
  table image as a figure and cite the table label/page rather than guessing.

## Charts

- `charts` outline objects create native editable charts from real categories and
  series values. Supported kinds: column, bar, line, pie, doughnut, area.
- The builder uses the target theme defaults (no hardcoded font names/colors), adds
  title/axis titles/legend/data labels when supplied, and a caption below.
- Values must be exact; do not invert or silently smooth data. `verify_deck.py`
  compares stored categories/series to the outline, includes chart values in
  numeric/citation checks, and checks caption/source_loc. Dense multi-series or
  many-category charts suppress data labels automatically to avoid overlap.
- Every chart needs a visible caption and `source_loc`; values must be traceable to
  cited evidence/pages or source tables. If values cannot be recovered, keep the
  source image and report the limitation.
- `extract_deck.py` extracts the first plot's categories/series and chart title/
  axis titles/legend. Multi-plot/combo/scatter/radar/bubble/stock charts are a
  known limitation; preserve a source visual as an image or report the gap.
  Never fabricate chart values.

## Capacity ladder and text fitting

`build_deck.py` reads the manifest's effective floors and base text styles. It is
content-preserving by default:

1. Estimate word/CJK-aware wrapped text height against the placeholder box
   (including bullet indentation).
2. Shrink the title/body type ladder proportionally down to the effective
   readable floor (`min(default, template base)`; it never raises a dense
   template's base).
3. If still over, flag the page `needs_split` and record the ratio; do not silently
   remove bullets or shrink below the floor.
4. A page with `needs_split` needs a split or a recorded content cut—do not ship
   it as "fit".

The report records base/final sizes, scale, line estimates, overrides and
`needs_split_slides`. `check_deck.py` independently estimates overflow and larger
titles. Visual inspection of the rendered PDF is still required for tables,
charts and font metrics.

- Keep content slides to a handful of bullets; the verifier warns above five.
- Use action titles that fit in about two lines; the builder shrinks titles to
  the floor and flags remaining overflow.
- Inspect rendered pages for title wrapping, bullet overflow, caption clipping,
  table compression and image overlap.

## Fonts and export

- The builder uses theme fonts/colors through target placeholders. Do not write
  run-level font names or RGB colors. `check_deck.py` flags explicit overrides.
- `check_deck.py` checks explicit run sizes below the title/body/caption floors,
  table cell fonts, and bullets with explicit buFont. `verify_deck.py` and
  `render_preview.py` check PDF page count/title text/font declarations.
- Theme fonts not present in the PDF are flagged as a heuristic for substitution;
  inspect rendered pages. Prefer the template's fonts. If the runtime lacks them,
  record the limitation; do not silently embed unknown fonts.
- Use the runtime's real office/PDF renderer (`office_convert`, `office_render`,
  `pdf-render-tool` or equivalent). `render_preview.py` can invoke LibreOffice if
  available; otherwise pass the PDF produced by the office tool with `--pdf`.
- No renderer → `render_status: unavailable`, no fake PDF, result partial.

## Whole-deck format audit

`check_deck.py` is an independent read-back of the saved deck (not the builder's
claims). It reports:

- overflow/title/notes; font-size floors; font/color/bullet overrides;
- image distortion, table geometry/fonts, off-slide shapes;
- target-template layout/master/theme/slide-size preservation and extra/missing
  parts;
- layout usage, title geometry drift, chrome inheritance;
- PDF page count, fonts, title text, images and placeholder prompts.

Exit code 0 means usable (warnings allowed), 1 means error findings, 2 unreadable.
Run it after every rebuild and fix errors before finalizing. The finalizer also
auto-runs it and embeds its summary/fields in `result.json`.

## Preservation and versioning

### Generation / adaptation

`assembly_report.json` records template hashes, layout usage, fit, chrome,
preservation (raw/canonical), existing sample slides removed and adaptations.
The verifier compares final masters/layouts/themes with the target; the audit
compares them independently. Keep the target style intact.

### Edit (local changes; same-design target optional)

`edit_deck.py` writes a new PPTX with python-pptx, then merges original ZIP bytes
back for untouched slides/rels/notes/masters/layouts/themes. The report records
untouched-slide raw-identical counts, preservation, created/deleted parts and
merge info. `finalize_result.py` writes source-vs-final `page_diff.json` plus the
op-level `version_diff.json`.

### Version records and page deviations

- Generation copies the final deck to `versions/deck_v1.pptx`; adapt and edit use
  `deck_v2.pptx` and record source v1 when identifiable (source deck path/sha/
  slide count) plus the new version.
- Adapt/edit finalize compares the source deck with the final deck and writes
  source-deck→final `page_diff.json` (aliased `page_deviations`); generation
  writes plan-vs-final reconciliation.
- `version_records` include path, sha256, slide count, kind, version and timestamp.
- `change_log.json` includes changes and version records; `run.log` includes
  pipeline events and key artifacts.
- Source decks/templates are never modified. Roll back by rerunning from the input
  with a revised outline/ops; keep candidates if doing multiple rounds.

## Acceptance checks this supports

A reviewer should be able to verify:

1. slide count/order, titles/claims, notes, target layouts and export exist;
2. every slide's evidence locator/quote is accurate; no invented numbers/citations/figures/charts;
3. the target template's masters/layouts/themes/fonts/colors/chrome are preserved;
   no source-template style leaked in adapt; target sample slides were removed;
4. capacity-ladder floors were respected; overflow/font/image/chart findings were
   addressed or honestly reported;
5. the rendered PDF matches the slide count and shows titles/images/charts;
6. source files, target manifest, layout mapping, consistency scan, evidence map,
   page deviations, run log and version records are present and linked from
   `result.json`.
