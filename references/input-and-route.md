# Input, resources, and route

## What the runtime gives you

`/input/case.json` is the structured case. The case directory normally also has
`task.md` and the actual material, target template, or starting deck. The task
text is part of the contract; read it, not just the JSON.

Typical `case.json` for this challenge:

```json
{
  "case_id": "example-case",
  "instruction": "Adapt the existing deck into the target template and preserve page-level evidence.",
  "materials": ["paper.pdf"],
  "template": "template.pptx",
  "starting_deck": "starting_deck.pptx",
  "constraints": {
    "audience": "graduate ML seminar",
    "duration_minutes": 10,
    "slide_count": 8,
    "template": "template.pptx",
    "starting_deck": "starting_deck.pptx"
  },
  "output_contract": {
    "editable_pptx": "Path to the editable .pptx deck",
    "slide_evidence_map": "Per-slide evidence with locator and verbatim quote",
    "speaker_notes": "Speaker notes for every slide",
    "rendered_preview": "Rendered PDF preview path",
    "template_manifest": "Target-template capability manifest",
    "layout_mapping": "Actual layout mapping for every slide",
    "template_inheritance": "Evidence that the target masters/layouts/theme were inherited",
    "consistency_scan": "Whole-deck format/readability/template audit",
    "font_audit": "Font/theme-font audit",
    "page_deviations": "Per-page source-vs-final deviations",
    "uncertainty": "Honest uncertainties",
    "changes": "Version/change records"
  }
}
```

Real cases can vary:

- `case_id` / `id` / `caseId`;
- `materials` as a list of paths or objects; the directory is also scanned;
- constraint names such as `slide_count`, `target_slides`, `max_slides`, `min_slides`,
  `audience`, `duration_minutes`, `duration_min`, `language`, `template`, `starting_deck`;
- target template can be a zero-slide `.pptx`, or a styled deck containing sample
  slides; a separate starting deck can also be present;
- `output_contract` can be a dict, a list, a string, or absent; metadata wrappers
  such as `{"schema_version": 1, "fields": {...}}` are recognized. Unknown fields
  are recorded honestly, never guessed.

## Intake

```bash
python /skills/weekly-skill/scripts/intake.py \
  --input /input/case.json --workdir /app/work --output-dir /app/output
```

`intake.py` discovers files (excluding its own work/output dirs), classifies
target-template vs starting-deck roles, analyzes presentations, parses
materials, builds a target capability manifest, and writes:

- `case_brief.md`: route, constraints, roles, template capabilities, materials,
  captions/tables, warnings, next steps. **Read this first.** It also appends a
  compact template quick-facts section.
- `template_brief.md`: compact safe role mapping, effective floors, theme fonts,
  sample chrome and anomalies; read this before the much larger manifest.
- `case-parsed.json`: normalized fields, `route_hint`, `route_evidence`
  (including `template_relation`), `constraints`, `constraint_evidence`,
  `keyword_scan` (includes `adapt_intent`), contract fields/spec, file roles,
  warnings.
- `materials_index.json`: pages, headings, title/abstract, figure/table captions,
  embedded images, extracted tables, warnings.
- `template_map.json`: all presentations and their target/starting roles,
  layouts, placeholders, themes and sizes.
- `template_manifest.json`: **target capability manifest** — masters, layouts,
  real placeholder geometry/types, role→layout candidates, `role_preferred_safe`,
  theme colors/fonts, master/layout text-size ladders, requested/effective
  readability floors (`min(default, template base)`), footer/date/slide-number
  chrome, anomalies, sample-slide layout summary.
- `deck_inventory.json`: detailed starting-deck inventory.
- `outline_from_deck.json` and `source_deck_content.json` (+ `source_assets/`) for
  a starting deck: source content as an editable adaptation outline and a full
  extraction report (images/tables/charts/notes/[evidence] blocks/roles).
- `result.json` skeleton in the output directory.
- `case_brief.md` copied into the output directory.

## Route classification

The classifier uses presentation presence/roles, template design relation and
wording. It records `edit_intent`, `generate_intent` and `adapt_intent` as broad
hints, plus two more precise route signals:

- `migration_intent`: `adapt`, `migrate`, `reformat`, `restyle`, `redesign`,
  `rebuild`, `convert`, `apply template`, `迁移`, `适配`, `套用`, `重建`, `改版`;
- `local_edit_intent`: `local edit`, `retitle`, `replace`, `leave ... untouched`,
  `add/remove slide`, `add chart`, `局部修改`, `只改`, `替换`, `插入`, `删除`, etc.

For target template + starting deck it compares canonical master/layout/theme
digests and records `template_relation` (`same_file`, `same_design`,
`different_design`, `unknown`).

| Inputs / wording | Route | Action |
|---|---|---|
| Target template + material, no starting deck | **generate** | Author an outline, build into the target template. |
| Target template + starting deck with a different master/layout/theme | **adapt** | Extract/edit the source outline and rebuild inside the target template. |
| Target template + starting deck with the same design, but explicit migration wording | **adapt** | Follow the migration instruction; rebuild into the target template. |
| Target template + starting deck already using that design, or the same file, with local-edit wording | **edit** | Use `edit_deck.py`; preserve untouched slides; target template remains an audit reference. |
| Starting deck only, no target template, local-edit wording | **edit** | Use `edit_deck.py`; preserve untouched slides. |
| Ambiguous | read `task.md` and decide | Record the decision in the outline. |

`case-parsed.json` includes `route_evidence.presentation_files`, `.templates`,
`.starting_decks`, `.ambiguous_presentations`, `.same_template_starting_file`,
`.template_relation`, `.migration_intent_keywords`, `.local_edit_intent_keywords`,
`.migration_terms`, `.local_edit_terms`, intent flags, instruction sources and a
note. These are evidence for the decision, not a substitute for reading the
instruction. A target template plus a **different-design** starting deck is the
adaptation route; do not preserve the source template there. A same-design target
is an edit reference only when the task asks for local changes; explicit
adapt/migrate wording still means rebuild.

## Constraint handling

1. Explicit case fields win (`target_slides`, `max_slides`, audience, duration...).
2. If no explicit target exists, unambiguous instruction hints are recorded as
   `*_hint` with `constraint_evidence`; use them only when clear.
3. Outline `meta` may restate the target but must not contradict the case. The
   builder enforces case constraints before outline hints. Extraction skeletons
   carry source slide count; do not let that override a case target.
4. If no count is available, choose a defensible count and record the assumption
   in `decisions`.
5. Under-target is reported by the builder. Add real, sourced pages or cut with a
   recorded decision; never add filler to reach a count. Over-limit pages are
   dropped by the builder if they cannot fit, but agent-authored cuts are better.

## Output contract

`core.contract_spec_from_case` finds `output_contract` (and common alternative
names) at top level or nested. `contract_fields()` accepts dict/list/string and
`fields`/`properties` wrappers.

`finalize_result.py` maps common names/descriptions to real values:

- deck/presentation path, slide count, title, case id, status, route;
- page evidence map, speaker notes, rendered preview, verification;
- narrative summary, sources, uncertainty, changes, decisions, version records;
- template manifest, layout mapping, template inheritance, consistency scan,
  font/image audit, page deviations;
- page gold standard, template summary, fonts, page/version diff, artifacts;
- constraint_audit, source_coverage/full-source coverage, and Chinese equivalents.

Each contract field is written at top level and under `output_contract` as
`{"value": ..., "null_reason": ...}`. Unmapped fields stay null with reasons;
status becomes partial. Do not invent a value for an unknown field. Add a clearer
alias only when the case description genuinely determines the meaning.

## Material parsing

`parse_sources.py` handles PDFs, text/Markdown, DOCX, PPTX, CSV, XLSX and images.

- PDF: prefers PyMuPDF for text, images, captions, tables and page renders; falls
  back to pypdf. If no text backend is available it can use a sidecar text file.
- Other documents: paragraph/text extraction, DOCX tables, CSV/XLSX previews.
- Images: dimensions, mode, OCR hints; use images as source figures only after
  confirming their content.

Useful `materials_index.json` fields:

```json
{
  "path": "paper.pdf", "kind": "pdf_document", "status": "ok",
  "backend": "pymupdf",
  "pages": [{"page": 1, "text": "..."}],
  "title_guess": "...", "abstract": "...",
  "headings": [{"text": "3 Model Architecture", "page": 3}],
  "captions": [
    {"kind": "figure", "label": "Figure 1", "page": 3,
     "caption": "The Transformer - model architecture",
     "region_image": ".../figures/region_p03_Figure_1_1.png",
     "embedded_images": [".../figures/embedded_p03_xref12.png"]}
  ],
  "tables": [
    {"label": "Table 2", "page": 8, "rows": 5, "cols": 4,
     "csv": ".../tables/paper_p08_table1.csv", "preview": [["..."]]}
  ],
  "images": [{"path": "...", "page": 3, "width": 1000, "height": 600}],
  "warnings": []
}
```

- For a paper figure, use the caption's `region_image` (figure area including
  vector artwork) or a specific `embedded_images` path; confirm it visually.
- For a paper table, prefer `tables[].csv` and a native table; use the table page
  and label for the locator. If extraction is incomplete, use the caption/region
  image and record the limitation; do not guess numbers.
- Text/Markdown may have no page numbers; use a section locator and `page: null`.
- Multiple materials: add a `file` (basename/path) to evidence to scope the search.
- OCR/scanning: use the supplied OCR/text tools to create a sidecar or extracted
  images, rerun intake, and cite the actual page; never invent page text.

## Source-deck extraction (adapt route)

`extract_deck.py` (also called by intake) reads a real starting deck and writes
an `outline_from_deck.json` skeleton plus `source_deck_content.json`:

- title/subtitle/body paragraphs with levels;
- images exported to `source_assets/` (with alt text, geometry, captions,
  decorative-candidate filtering);
- native tables (rows, captions), native charts (kind, categories, series,
  title, axes, legend; currently scatter/radar/bubble/stock are flagged unsupported);
- notes and parsed `[evidence]` blocks (when the source notes contain them);
- source role guesses, skipped chrome, skipped decorative images and auto actions.

The extraction is a **starting point**, not a finished answer. Evidence is only
preserved when the source notes contain `[evidence]` blocks; fill/verify every
final slide's source locators and quotes against the paper/material. Source
images that were skipped as small/decorative are listed; do not silently drop an
important figure. Native charts are extracted as values, not screenshots.

## Template/starting deck roles

- A target `.pptx` may contain sample slides. Those sample slides are removed when
  building; the target's masters/layouts/themes and sample chrome (footer, date,
  slide number placeholders actually used on sample slides) remain the style
  source.
- A slide-bearing deck without a target template, or with a same-design target template under local-edit wording, is an edit source. Its untouched slides are preserved only by `edit_deck.py`; with a different-design target, or explicit migration wording, it is adapt content.
- A target template may have latent footer/slide-number placeholders that its
  sample slides do not use. The manifest reports both layout availability and
  sample-slide usage. The builder replays chrome only when sample slides use it;
  `check_deck.py` reports missing chrome.
- A picture in a template master/layout is style chrome, not case science. Do not
  map it as a scientific figure.
- The builder removes target sample slides by default; `--keep-template-slides`
  keeps them. Record this adaptation in `assembly_report.json`.

## Warnings and honesty

Intake records route/contract ambiguities, missing files, extraction errors,
missing renderers and OCR needs in `case_brief.md`/`case-parsed.json`. Carry
material limitations into `uncertainty`; do not turn a warning into a factual
claim. A result with missing preview/evidence or an unresolved contract field
must be `partial` with reasons.
