# Edit operations

> **First-class content-editing route.** Use this when the case provides a
> slide-bearing starting deck and asks for local changes (rewrite/compress/expand,
> change audience/language, add a table/chart/image, add/delete/reorder slides,
> iterative revisions). A target template may be present when it already uses the
> same master/layout/theme design (or is the same file); it remains the final
> preservation reference. If the target design is different, use the **adapt**
> route instead: edit `outline_from_deck.json` and rebuild with `build_deck.py`.
> If the task explicitly says adapt/migrate/reformat/rebuild even though the
> designs match, follow the migration instruction (adapt), not this local-edit
> route.

The goal is surgical editing: change only the requested slides and prove that the
untouched slides, masters, layouts, themes, and their relationships stayed
byte-identical.

## Workflow

1. `intake.py` with the case. It identifies the starting deck (`route_evidence.starting_decks`) and writes `outline_from_deck.json` for edit routes.
2. `inspect_deck.py --deck <starting> --outline /app/work/final_outline.json` to get a slide-order skeleton and target information.
3. Fill `/app/work/final_outline.json` for the **final** deck. Every final slide needs evidence and notes. If a slide is untouched, its title in the final outline should still match the deck; add evidence for it too (find a source locator that supports its content). If you add slides, place them at their final positions.
4. Author `/app/work/ops.json`.
5. `edit_deck.py --deck <starting> --ops /app/work/ops.json --out /app/output/deck.pptx --report /app/work/edit_report.json --workdir /app/work`.
6. Read `edit_report.json`. Fix any failed op and rerun.
7. Render, verify with `final_outline.json`, finalize, and check.

`edit_deck.py` refuses to overwrite the source deck in place. Use a new output path. It applies ops in order and then merges original ZIP entries back for every untouched part.

## Target syntax

An op's `slide` is a **1-based index in the deck state at that moment**. Earlier `add_slide`, `delete_slide`, and `move_slide` ops change later indices.

`target` accepts:

| Target | Resolves to |
|---|---|
| `title` | Title placeholder. |
| `body` | Largest body placeholder (also the default when target is omitted). |
| `subtitle` | Subtitle placeholder. |
| `picture` | Picture placeholder (used by image ops). |
| `idx:N` | Placeholder by its placeholder idx (inspect the deck). |
| `shape_id:N` | A shape by numeric shape id. |
| literal name | A shape by `name`, e.g. `Content Placeholder 2`. |

If unsure, run `inspect_deck.py` and read `deck_inventory.json`/`deck_brief.md`.

## Operations

### Text operations

```json
{"op": "set_title", "slide": 2, "title": "New action title"}
```

```json
{"op": "replace_text", "slide": 2, "target": "body",
 "bullets": [{"text": "First point", "level": 0}, {"text": "Second point", "level": 1}]}
```

- `replace_text` (aliases: `replace_bullets`, `set_bullets`) replaces the target text frame with `bullets`/`paragraphs`, or with `text` if supplied. Each bullet is a string or `{text, level}`.
- With `target: "subtitle"` and `"text": "..."`, this replaces a title-slide subtitle.
- `append_bullets` appends new blocks to the existing text frame.
- Formatting is preserved as much as python-pptx allows; template fonts/colors remain inherited. Do not use this to change the theme.

```json
{"op": "set_notes", "slide": 2, "notes": "Speaker guidance, including why this slide matters."}
```

- Creates a notes slide if absent. Notes are part of the edited slide's touched scope.

```json
{"op": "find_replace", "slide": 2, "target": "body",
 "find": "old term", "replace": "new term", "count": 1}
```

- `count` is optional; omit to replace all occurrences. Use `"target": "notes"` to edit speaker notes.
- Fails if no occurrence is found, so your assumption is explicit.

### Slide-level operations

```json
{"op": "delete_slide", "slide": 7}
```

```json
{"op": "move_slide", "from": 3, "to": 2}
```

```json
{"op": "duplicate_slide", "slide": 1}
```

- `duplicate_slide` appends a clone at the end (then use `move_slide` if needed). Relationships including images/notes are cloned; verify the clone's content if it had media.
- Do not delete the title slide unless the instruction explicitly requires it.

### Adding a slide

```json
{
  "op": "add_slide", "after": 3,
  "role": "result",
  "title": "Recall improves from 61% to 78%",
  "claim": "The synthetic intervention raises week-four recall.",
  "bullets": [
    {"text": "Recall rose from 61% to 78%", "level": 0},
    {"text": "Same total review time", "level": 0}
  ],
  "tables": [{
    "caption": "Synthetic recall values (presenter-compiled from the fixture).",
    "source_loc": "Results",
    "rows": [["Schedule", "Week-four recall"], ["Fixed", "61%"], ["SweetSpot", "78%"]]
  }],
  "evidence": [{
    "type": "quote", "locator": "Results",
    "quote": "Recall rose from 61% to 78% in the synthetic fixture."
  }],
  "notes": "Add the caveat that this fixture is synthetic."
}
```

- `after` is 0-based in the same sense as the builder's slide budget: `after: 3` inserts after the third slide. To append, use the current slide count as `after`.
- The builder selects a template layout from `role`/content (`title`, `section`, `closing`, `figure`, `table`, `two_column`, or content), fills placeholders, adds figures/tables/charts, and writes notes. It avoids picture-placeholder layouts by default.
- `add_slide` accepts native `charts` (same schema as the outline: real categories/series, caption, `source_loc`, evidence). The chart is editable; the same stored-data, numeric, caption and provenance checks apply. Unsupported chart types should be preserved as source images rather than fabricated.
- If you need a title slide mid-deck, use `role: "title"` only when the narrative calls for it; a section/closing role is usually better.
- The added slide is in the raw-package new-parts set; its relationships are new. If its part name collides with a deleted slide, the edit tool tracks created paths and uses the new bytes.

### Images

```json
{"op": "insert_image", "slide": 2, "image": "/app/work/figures/region_p03_Figure_1_1.png",
 "rect_in": [0.8, 1.6, 5.0, 3.8], "caption": "Figure 1: The Transformer architecture (p.3)",
 "source_loc": "Figure 1, p.3"}
```

- `image`/`path` must exist. `rect_in` is `[left, top, width, height]` in inches. Alternatively use `rect_emu`, or target an empty placeholder with `target`.
- `replace_placeholder: true` removes the target shape after inserting the picture (use for a body placeholder you intend to replace). Without it, the picture is added as a new shape; overlapping existing text is reported in `edit_report.warnings`.
- `caption` is added as a separate text box under the image. Keep the caption/source locator accurate.
- **Overlap warning**: if the picture rectangle overlaps a text shape, the report warns. Fix it by using an empty placeholder, a free rectangle, or a separate figure slide. Do not ship an image on top of body text.
- The image is fitted with contain within the rectangle; it is never stretched/cropped by this op. The verifier also checks final picture crop/aspect.
- Some renderers draw prompts on empty PICTURE placeholders. Prefer a content slide with a free picture unless you have visually tested the runtime.

```json
{"op": "replace_image", "slide": 4, "target": "picture", "image": "/app/work/figures/new.png",
 "caption": "Figure 2: ...", "source_loc": "Figure 2, p.4"}
```

- Replaces an existing picture (or fills a picture placeholder) at the same geometry. Without a target, `target: "picture"` is the default.
- For a non-placeholder picture, the old shape is removed and a new picture is added in its rectangle; the caption is optional. If the slide had an old caption text box, update or remove it explicitly so the page does not carry two captions. Use `find_replace` or `delete_slide`/`add_slide` if the structure is complex.

### Avoid these mistakes

- Rebuilding an edited deck from scratch instead of using `edit_deck.py` (destroys untouched bytes).
- Guessing slide indices after a delete/move; recompute the state or split ops carefully.
- Targeting a body placeholder and inserting an image in the same rectangle without `replace_placeholder` (overlap warning).
- Editing the template/master/layout/theme through python-pptx (the raw merge protects them, but do not rely on this for intentional design changes).
- Forgetting to update `final_outline.json` after adding/removing/reordering slides.
- Leaving notes/evidence only in the outline when the final deck needs notes in the PPTX; use `set_notes`/`add_slide.notes`.

## What the edit report proves

`edit_report.json` includes:

- `ops_log`: per-op index, slide, target, status, counts, and warnings;
- `slide_count_before`/`after`;
- `touched_slides`, `touched_notes`, `created_slides`, `created_notes`, `deleted_slides`;
- `preservation`: `untouched_slides_expected`, raw-identical count, master/layout/theme raw and canonical preservation, and missing/extra original parts; it also notes generated parts;
- `merge`: whether the raw package merge was applied;
- `version_diff`: before/after titles and slide counts;
- `warnings` and `adaptations`.

`finalize_result.py` copies this report and `version_diff.json` to `/app/output`, and writes a detailed `page_diff.json` comparing the source deck with the final deck (titles, text, notes, added/removed/changed slides). The verifier independently checks the preservation matrix.

## Rollback and iterations

- The source deck is never modified. To roll back, rerun `edit_deck.py` from the source with the previous or revised `ops.json`.
- Use separate output names for iterative candidates (`/app/output/candidates/deck_v2.pptx`) if needed; the canonical deliverable is `/app/output/deck.pptx`.
- Each finalization writes `/app/output/versions/deck_vN.pptx` and records hashes. Keep the source deck path/hash in `version_records` (the finalize script does when the edit report identifies it).
- If a later edit fails, the prior `/app/output/deck.pptx` remains intact until a successful run overwrites it. Check the report before finalizing.
