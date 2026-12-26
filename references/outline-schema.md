# Outline schema and authoring rules

`outline.json` is the agent-authored plan. The builder does not invent claims; it places this plan into the target template and records what it had to adapt. `built_outline.json` is the normalized plan actually assembled and is the right file for verification/finalization.

For the **adapt** route, `intake.py`/`extract_deck.py` writes an `outline_from_deck.json` skeleton with the same schema plus source metadata (`meta.source_deck`, `source_slide`, `evidence_pending`, `source_layout`, `left`/`right`, figures/tables/charts). Edit a copy to the final plan; do not treat the extraction as a finished answer. The target template is the only visual style source.

## Top-level object

```json
{
  "meta": {
    "title": "Deck title",
    "audience": "graduate seminar",
    "duration_min": 10,
    "target_slides": 8,
    "max_slides": 8,
    "min_slides": 8,
    "language": "en",
    "template": "template.pptx"
  },
  "narrative": {
    "problem": {"statement": "...", "evidence": []},
    "method": {"statement": "...", "evidence": []},
    "results": {"statement": "...", "evidence": []},
    "limitations": {"statement": "...", "evidence": []}
  },
  "slides": [],
  "decisions": [
    {"action": "keep", "item": "main quantitative result", "reason": "supports the thesis"}
  ],
  "open_issues": [
    "The paper has no explicit limitations section; the final caveat is presenter inference."
  ]
}
```

- `meta` is optional but helps. `target_slides`/`max_slides`/`min_slides` must not contradict the case; the builder gives case constraints priority. `template` can be a path to the target template; the builder also checks `--template`, `template_map.json`, and case route evidence. For adaptation, `meta.source_deck` and `meta.target_slides` are informative; the target template is passed explicitly with `--template`; inspect `template_manifest.json` for the target's real layouts, theme, floors and safe role mapping.
- `narrative` is used in `result.narrative_summary`. If absent, finalize derives a conservative one from slide claims/roles and marks it as derived. Author it properly when possible.
- `decisions` records cuts, merges, role changes, or presenter inferences. finalize includes it in `changes`/`decisions`.
- `open_issues` becomes result uncertainty. Include real limitations only; do not pad.

## Slide object

```json
{
  "role": "result",
  "title": "The Transformer reaches 28.4 BLEU on English-to-German",
  "claim": "The architecture improves translation quality while lowering training cost.",
  "bullets": [
    {"text": "28.4 BLEU on WMT 2014 English-to-German", "level": 0},
    {"text": "41.8 BLEU on English-to-French", "level": 0}
  ],
  "figures": [],
  "tables": [],
  "charts": [],
  "evidence": [
    {
      "type": "quote",
      "locator": "Abstract, p.1",
      "page": 1,
      "quote": "Our model achieves 28.4 BLEU on the WMT 2014 English-to-German translation task",
      "supports": "headline result"
    }
  ],
  "notes": "Lead with the two BLEU values, then explain the lower training cost. The number comes from the abstract and Table 2.",
  "qa": []
}
```

### Fields

| Field | Meaning |
|---|---|
| `role` | Narrative role. Useful values: `title`, `problem`, `method`, `result`, `figure`, `table`, `two_column`/`comparison`, `section`, `closing` (`summary`/`conclusion`/`takeaways`). Roles guide layout selection. |
| `title` | Visible slide title. Use a specific action title, not a generic label such as "Methods". Title turns and closing warnings are reported by verification. |
| `claim` | The one-sentence assertion the slide supports. Defaults to the title. Used for narrative/result structure and page gold standard. |
| `subtitle` | Title/closing subtitle, author/venue, or audience/time context. |
| `bullets` | List of strings, or objects `{text, level}`. Level 0 is top level; nested levels are supported. Keep each content slide to a handful of points. |
| `notes` | Speaker notes. Write enough to cover the slide's share of the target duration (roughly `duration_min / content_slides` minutes; 2–4 sentences is only a minimum cue): what this slide does, what to emphasize, the transition, what it does not prove. Do not paste the bullets. The builder/finalizer may append `Evidence:` locators to notes. |
| `evidence` | List of source mappings. **Required for every final slide.** |
| `figures` | List of original source figures. See below. |
| `tables` | List of native tables. See below. |
| `charts` | List of native chart specs with real categories/series values. See below. |
| `left` / `right` | For two-column slides: each side has `bullets`, `figures`, `tables` (and optional `title`). |
| `layout` / `layout_hint` / `layout_index` | Optional explicit target-template layout choice. Prefer letting the builder pick from role/content unless a layout is clearly required. Use names from `template_manifest.json`; for default choices use `role_preferred_safe`. |
| `priority` | Optional priority for slide-budget decisions; the builder may drop lower-priority slides if over the cap and records it. |
| `qa` | Optional anticipated questions/answers (included in the built plan; notes remain the main speaker script). |

### Evidence objects

```json
{
  "type": "quote",
  "locator": "Section 5.3, p.7",
  "page": 7,
  "quote": "We used the Adam optimizer",
  "supports": "optimization setup",
  "file": "paper.pdf"
}
```

- `type`: `quote`, `figure`, `table`, `section`, or `data`.
- `locator`: human-meaningful location, e.g. `Abstract p.1`, `Figure 1 caption p.3`, `Table 2 p.8`, `Section 5.3 p.7`, `CSV rows 12–18`. Include the section/table/figure label and page when available.
- `page`: 1-based source page. It can be null or omitted for section-only/text materials; add it whenever the source has pages.
- `quote`: **verbatim** text from the source. For a figure/table reference, use its caption/label text or the source sentence that supports the claim. A locator without a quote is allowed only as a weaker reference; verification warns and may not verify it.
- `supports`: why the evidence supports the slide's claim.
- `file`: use when multiple source materials exist and the locator is ambiguous; value can be a basename or path as given in the materials index.
- Every final slide—including title, section, and closing—needs at least one item. A title slide can cite the title/abstract; a closing slide can cite the conclusion section and any numbers it repeats. For repeated numbers, cite the original results page as well.

Evidence is checked against the actual source text. Quotes are matched with whitespace/punctuation-tolerant normalization to survive PDF line breaks and hyphenation, but **do not intentionally paraphrase quotes** or change values. If the verifier reports a quote not found, correct the quote or locator; do not "fix" it by inventing different text.

### Figure objects

```json
{
  "image": "/app/work/figures/region_p03_Figure_1_1.png",
  "paper_ref": "Figure 1",
  "caption": "The Transformer - model architecture",
  "source_loc": "Figure 1 caption, p.3",
  "page": 3,
  "alt": "Encoder and decoder stacks of the Transformer",
  "missing": false
}
```

- `image` is required and must be an existing **raster** file. Use the path from the material caption's `region_image` or a specific `embedded_images` entry. `paper_ref`/`label` is not a substitute for the image; use the actual path. `region_image` is the best default for figures with vector artwork; a specific embedded image may be better for a subfigure.
- `caption`: write the source caption (or a faithful short form) and keep the figure label. The builder includes it under the figure; the evidence object should also cite the caption. `verify_deck.py` warns if a visual caption is missing or not found in the rendered slide text.
- `source_loc`, `page`: location metadata used in captions/evidence. Keep them aligned with the actual figure.
- `alt`: accessible alternative text.
- Set `missing: true` only to record a figure you could not extract; the builder will not invent it. Prefer dropping the visual or marking it explicitly rather than shipping a placeholder. If the visual cannot be extracted, record the limitation in `open_issues` and in the affected slide's notes/evidence.
- Do not include a figure you have not inspected, especially if a caption region might contain surrounding body text. Page renders/figures are in `/app/work/pages`/`figures`; use the provided image viewer if available.

### Table objects

```json
{
  "caption": "Headline BLEU values from the abstract. Presenter-compiled; not a reproduction of Table 2.",
  "source_loc": "Abstract, p.1; Table 2, p.8",
  "page": 1,
  "header": true,
  "rows": [
    ["Task", "BLEU"],
    ["WMT 2014 English-to-German", "28.4"],
    ["WMT 2014 English-to-French", "41.8"]
  ]
}
```

- Provide `rows` or `csv` (the builder can read the extracted table CSV). `header` defaults to true; the first row is the header.
- Keep numbers exactly as in the source. If the values are compiled across sources, say so in the caption (`presenter-compiled from ...`) and cite every source.
- If a paper table is an image/vector region without reliable extracted rows, use a figure with the original table image and cite the table label/page, or use a native table only with values you have actually verified. Do not guess values from a blurry image.
- Use a compact table: many rows/columns will be shrunk to fit. Prefer a few key rows or split across slides.
- The stored table cells are compared against the outline's rows; numeric cells and table values are included in the source/citation checks. Keep `caption` and `source_loc` on every table.

### Chart objects

```json
{
  "kind": "column",
  "title": "Accuracy improves across datasets",
  "categories": ["Set A", "Set B", "Set C"],
  "series": [
    {"name": "Ours", "values": [78.2, 84.5, 91.0]},
    {"name": "Baseline", "values": [70.1, 73.4, 77.8]}
  ],
  "x_title": "Dataset",
  "y_title": "Accuracy (%)",
  "legend": true,
  "data_labels": false,
  "caption": "Presenter-compiled from the source table; values not rounded.",
  "source_loc": "Table 2, p.8",
  "page": 8
}
```

- `kind`: `column`, `bar`, `line`, `pie`, `doughnut`, `area`. Scatter, radar, bubble and stock are flagged unsupported by the extractor/builder; preserve them as an image or record the limitation.
- `categories` must align by index with each series' `values`. Values must be the real source values; do not round or invert axes silently.
- `title`, `x_title`, `y_title`, `legend`, `data_labels` are optional; captions and `source_loc` follow the same rules as figures/tables.
- The builder creates a native editable chart using the target theme defaults (no hardcoded font names/colors) and a caption below. `verify_deck.py` compares the **stored** categories/series against this outline, includes chart values in numeric/citation checks, and warns on missing/unrendered captions. Dense multi-series or many-category charts have data labels suppressed automatically to avoid overlap (recorded in the assembly report).
- `extract_deck.py` extracts the first plot's categories/series and the chart's title/axis titles/legend. Inspect the source chart before trusting a complex multi-plot/combo chart. If chart values cannot be recovered, preserve the source image and record the limitation instead of inventing values.

### Two-column slides

```json
{
  "role": "comparison",
  "title": "Encoder and decoder roles differ",
  "left": {
    "title": "Encoder",
    "bullets": [{"text": "Bidirectional self-attention", "level": 0}]
  },
  "right": {
    "title": "Decoder",
    "bullets": [{"text": "Masked self-attention", "level": 0}]
  },
  "evidence": [],
  "notes": "..."
}
```

`left`/`right` accept bullets, figures, tables, and (if you use the optional `side` field) charts. The builder chooses a two-column layout and fills each side. The slide still needs evidence and notes. Unassigned exhibits on a two-column slide are reported and may be skipped; assign them to a side or use a figure/table slide.

## Authoring rules

### Story and page order

1. Start with the paper's main question/claim, not a generic "Background" page.
2. Give the deck a spine: title → problem/why → key idea/method → evidence/results → limitations/closing. Adjust to the paper type (method paper, empirical paper, theory paper, system paper).
3. Each slide has one job and one top-line claim. Use action titles that state the takeaway.
4. Put the most decision-relevant number/figure first. Do not dump the abstract or whole paragraphs.
5. Maintain the audience/time constraint. At ~10 minutes, fewer, sharper slides beat a 15-slide dump. The target count is a hard constraint unless the case says otherwise.
6. Use section dividers only if they add orientation. A title slide plus content is enough for short talks.
7. In the closing, separate paper findings from presenter implications. If the paper has no limitations section, mark any caveats as presenter inference.

### Evidence and numbers

- Every slide needs at least one evidence object. For a claim-heavy slide, one per major claim or figure/table is better.
- Verify each numeric claim against the cited page/quote. Do not round 28.4 to 28, do not turn 10^-9 into 10^-8, and do not add percentages that are not in the source.
- Numeric tokens in visible slide text—including table cells and chart values—are checked against cited evidence/pages and the source. The verifier also compares actual stored table rows and chart categories/series against this outline and reports per-visual values that are uncited or absent from the source. Tokens that appear only in a caption or metadata can still be flagged; include a source locator or remove the unsupported number.
- Give every evidence item a meaningful `locator` and `supports`; for paginated sources include `page` when it is known. A locator-only item is a weaker reference and should not substitute for a numeric quote.
- Use exact units, symbols, and notation. If the source uses "28.4 BLEU" use that form. For a value extracted with unusual notation (e.g. `10−9` in PDF text), copy the source notation or verify the equivalence; the verifier may flag a non-identical token.
- Never invent a citation, figure label, or page number. If a page number is uncertain, use a section/figure/table locator and record the uncertainty; do not guess.
- If evidence cannot be found for a slide, cut the claim or mark it as presenter framing with no scientific evidence. A missing evidence mapping fails verification.

### Template and layout

- Read `template_brief.md` (or the compact facts appended to `case_brief.md`) before writing layout hints; open the full `template_manifest.json` only for detailed font ladders/geometry. It contains real layouts, placeholder geometry/types, role→layout candidates, `role_preferred_safe`, theme fonts/colors, font ladders, chrome and anomalies.
- Use `role_preferred_safe` for default layout choices: those candidates avoid PICTURE placeholders, which some office renderers draw placeholder prompts on. `role_mapping` lists picture layouts for reference; use one only if you verify the rendered PDF does not show prompts.
- Do not set font names or RGB colors. Use target placeholders/theme; the builder writes only explicit sizes through the ladder. Scene/section/title/cover/closing roles should map to target layouts, not a fixed Office theme.
- Respect the manifest's **effective** floors: `min(default, template base)` per category (defaults title 20pt, body 14pt, caption 10pt; table text at least the caption floor). A dense template's own base is never forced upward. The builder shrinks the template type ladder to fit, and flags `needs_split` when content still overflows; split the page or cut content with a recorded decision rather than going below the effective floors.
- The case's `target_slides` is binding. The builder will not fabricate filler; add real sourced pages and verify the count. Target template sample slides are removed; target masters/layouts/themes remain.
- If the target template's sample slides use footer/date/slide-number chrome, the builder captures and replays it; `check_deck.py` verifies it. If the target has no sample chrome, do not invent footer text.

### Figures and tables

- Use the paper's actual figure; do not redraw a qualitative diagram from memory. If you build a chart/table from data, label it "presenter-compiled from [source]" and include the source rows/values.
- Figures are placed with aspect-preserving contain. Do not pass arbitrary dimensions or allow crops. The verifier reports crop rectangles; fix them.
- Captions must match the source label and content. Do not relabel Figure 3 as Figure 1 or change units.
- A table is for precise values; a figure is for visual structure/trends. Do not use a table to hide that a figure is missing, or a figure to avoid reading values from a source table you can inspect.
- Keep the caption/source locator with the visual. Prefer the template's caption conventions; our builder adds the caption text and evidence locators to notes.

### Speaker notes

- Write actual speaker guidance, not just 2–4 short sentences: for each slide say what the audience should look at, why it matters, the transition, and any caveat. Budget enough content for its share of the fixed duration (roughly `duration_min / content_slides` minutes per slide; 2–4 sentences is only a minimum cue).
- Do not repeat the bullet text verbatim. Verification warns when note/slide text overlap is high.
- Include or rely on the evidence locators appended by the builder (`Evidence: ...`). The finalize speaker-note bundle includes evidence per slide.
- For an audience mismatch (e.g. a review panel vs. graduate seminar), adjust depth and emphasis, not just vocabulary. Use the `audience` constraint.
- Budget notes to the fixed duration: for `D` minutes and `N` content slides, aim for roughly `D/N` minutes of talk per slide. `constraint_audit` reports a rough 130-English-words/min + 220-CJK-chars/min estimate; it is informative because notes are often cues, but large gaps should be addressed with substantive notes.

### Cut and uncertainty log

- Record major cuts/merges in `decisions`: action, item, reason. This is what reviewers use to see why a result was dropped or compressed.
- Record genuine limitations in `open_issues`: missing data, unsupported inference, unreadable figure, presenter interpretation, missing renderer. Do not write "no uncertainty" unless the checks and source truly support that.
- If the paper's limitations are not explicit, write presenter-inference caveats in the closing slide and flag them as inference.

## Minimal two-slide example

```json
{
  "meta": {"title": "A toy finding", "target_slides": 2, "duration_min": 2},
  "narrative": {
    "problem": {"statement": "The toy task is unsolved", "evidence": []},
    "method": {"statement": "We test one intervention", "evidence": []},
    "results": {"statement": "Recall improves by 17 points", "evidence": []},
    "limitations": {"statement": "This is a synthetic fixture", "evidence": []}
  },
  "slides": [
    {
      "role": "title", "title": "A toy finding",
      "claim": "One synthetic intervention improves recall.",
      "subtitle": "Synthetic fixture | 2 min",
      "evidence": [{"type": "quote", "locator": "Abstract", "page": null,
                    "quote": "This synthetic fixture is for interface testing only."}],
      "notes": "Open by saying this is a fixture, not a scientific finding."
    },
    {
      "role": "result", "title": "Recall improves from 61% to 78%",
      "claim": "The synthetic intervention raises week-four recall.",
      "bullets": ["Recall rose from 61% to 78%"],
      "evidence": [{"type": "quote", "locator": "Results", "page": null,
                    "quote": "Recall rose from 61% to 78% in the synthetic fixture."}],
      "notes": "State the 17-point difference and remind the audience the data are synthetic."
    }
  ],
  "decisions": [], "open_issues": ["Synthetic fixture; not evidence about real learners."]
}
```

This is a shape example, not a required minimum number of slides or a substitute for citing the actual case.
