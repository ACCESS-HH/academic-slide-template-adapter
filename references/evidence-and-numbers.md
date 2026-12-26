# Evidence and number integrity

The task's hardest requirements are not visual: a slide can look excellent while a number is rounded, a caption is wrong, or a claim has no source. This skill treats evidence as a first-class output and verifies it against the actual parsed material.

## What "evidence" means here

For each final slide, `evidence` is a list of source mappings:

```json
{
  "type": "quote",
  "locator": "Abstract, p.1",
  "page": 1,
  "quote": "Our model achieves 28.4 BLEU on the WMT 2014 English-to-German translation task",
  "supports": "headline result",
  "file": "paper.pdf"
}
```

- `type` is `quote`, `figure`, `table`, `section`, or `data`.
- `locator` identifies the paper/figure/table/section/data row. Include page and label where possible.
- `quote` is verbatim source text. For a figure/table, use its caption or a sentence that reports the value/claim. A pure locator/URL is not enough to verify a claim; our verifier warns if the quote is absent.
- `page` is 1-based. For a text/Markdown source with no meaningful pages, omit it or set null and rely on the section locator.
- `file` disambiguates when multiple materials are parsed. Without it, all sources are searched.
- `supports` explains the mapping; it is for reviewers, not a substitute for the quote.

The final result's `page_evidence_map`/`evidence_map.json` carries these per slide, along with the title, claim, role, figures/tables/charts and notes. Every slide—including title/section/closing—needs at least one mapping. A chart is evidence only when its values and caption are tied to a source table/figure/data row; the native chart object itself is not a citation.

## How quotes are verified

`verify_deck.py` searches the parsed source pages for each quote. Matching tolerates:

- whitespace differences and line breaks;
- punctuation differences and PDF hyphenation artifacts;
- a small punctuation-insensitive fallback for cases such as "English- to-German" vs "English-to-German";
- ellipsis-separated fragments (each fragment must be found).

It does **not** accept semantic paraphrases or changed numbers. If the quote is not found:

1. Re-read the actual page text in `materials_index.json`.
2. Copy the source sentence again (including symbols/units).
3. If the sentence spans a line break/column and cannot be matched, use a shorter contiguous sentence.
4. If the quote is on a different page than stated, correct `page`/`locator`.
5. If the material text was extracted poorly, use the provided PDF/OCR tool and a sidecar text file.

A quote found in the source but not on the cited page is a warning; a quote not found anywhere is a verification failure. Both need attention.

## How numbers are verified

Visible slide text—including table cell text and native chart series values—is scanned for numeric tokens. The checker also reads back stored table rows and chart categories/series and compares them to the outline (`table_data`/`chart_data` failures), then checks per-visual source provenance (`visual_data_source`/`visual_data_citation`). It:

1. removes slide-number/footer placeholders and citation-like labels (`Figure 1`, `Table 2`, `p.3`, `Section 3.2`) from the token context;
2. extracts numbers and normalizes equivalent forms (commas, leading signs, trailing zeros, scientific notation values); case constraint numbers such as a 10-minute duration are accepted;
3. compares each numeric token with:
   - the evidence quotes and the cited pages (strong support), or
   - the source material elsewhere (present but not in the cited evidence), or
   - nowhere in the source (unsupported).
4. reports a warning for tokens that are not tied to the cited evidence/page or are unsupported.

Examples:

- The paper says `28.4 BLEU`; a slide says `28 BLEU` → unsupported/inexact. Do not round.
- The paper says `10−9` in extracted text and the slide says `1e-9` → the verifier may flag a notation mismatch. Use the source notation or verify/quote the line; a notation conversion should be explained, not hidden.
- A presenter-compiled summary uses values from two pages → cite both pages/quotes; otherwise the number is only "in source elsewhere".
- A year/venue in a caption can be flagged if it is not in the cited evidence. Include the paper's title/abstract or venue page as evidence, or avoid extra metadata numbers in captions.

Warnings are advisory in `verify_deck.py` (they do not make the process exit 1), but the task's scoring checks correctness directly. Treat an unsupported number as a defect: add a verbatim quote in `evidence`, correct the number, or remove the unsupported claim. The finalizer carries verification warnings into `uncertainty`; do not ignore them silently.

## Evidence for figures and tables

- Figures: cite the **caption** (e.g. `Figure 1 caption, p.3`) and include a quote such as `The Transformer - model architecture` or the full caption. This ties the visual to a source location. Use the original image path in the slide's `figures` object.
- Tables: cite the table label/page and, for specific values, the source sentence or table row. If the slide's table is presenter-compiled, say so and cite every source row/page.
- Do not use a figure/table label alone as the quote for a numeric claim. A label confirms identity, not values.
- Every figure/table/chart needs a visible `caption` and a `source_loc`; `verify_deck.py` warns when a caption is missing or not found in the rendered slide, or when the source metadata is absent. Table rows and chart categories/series are compared to the outline; their numeric values are included in the source/citation checks.
- If a figure cannot be extracted, drop it or replace the slide with a text/table treatment that cites the source. Do not generate a substitute curve/chart.

## Page-level and source-level uncertainty

Record honest limits:

- paper has no explicit limitations section; caveats are presenter inference;
- a figure is vector-only and could not be extracted;
- a table was manually transcribed from a low-quality image;
- a number is reported only in a figure/axis, not in text;
- a page/reference is uncertain;
- a renderer was unavailable, so visual inspection was incomplete;
- a source is behind a license/paywall and only an abstract/text extract was available (if applicable).

Put these in `open_issues` in the outline and/or in the final result uncertainty. They must be specific and traceable—not a generic "some uncertainty".

## The page gold standard

`finalize_result.py` writes `/app/output/page_gold_standard.json` (and includes the list in `result.json`). For each slide it records:

- role, claim, title;
- required evidence (locators/quotes) and required visuals (figures/tables);
- acceptance checks: title present, notes present, evidence present, quotes verified, numeric tokens supported, figure/table/chart counts, actual table/chart data matches the outline, per-visual data is cited, and captions/source locators are present/rendered;
- the per-slide verification status and speaker notes.

This is the page-level standard a reviewer can use to audit the deck without re-deriving the plan. It is generated from the final deck and the outline; do not edit it to hide a failure.

## Example: fixing a weak claim

Suppose a slide says:

> "Accuracy improves by 12%."

The source says:

> "Accuracy improved from 61% to 78% in the 120-participant synthetic fixture."

A good evidence object is:

```json
{
  "type": "quote",
  "locator": "Results",
  "page": 4,
  "quote": "Accuracy improved from 61% to 78% in the 120-participant synthetic fixture."
}
```

Then the slide should state the two values (or the 17-point difference if that is explicitly derived and labeled), not an invented 12%. If the slide says "12%", the verifier cannot tie it to the source. Correct the number or remove the claim.

## Sources and artifacts

- Evidence is authored in the outline and written into the PPTX notes locators by the builder.
- `evidence_map.json` and `result.slide_evidence_map` are generated by finalize from the final outline/deck.
- `verification.json` holds the full per-slide evidence, quote, number, figure, table, chart, template, and render checks. `consistency_scan.json` independently holds font/overflow/image/theme/template/PDF findings.
- `page_gold_standard.json` holds the reviewer-facing per-slide acceptance summary.
- `null_reasons`/`unanswered` identify contract fields that could not be filled; never replace them with invented values.
