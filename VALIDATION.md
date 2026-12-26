# VALIDATION — academic-slide-template-adapter v4（ppt-710fbc72）

> Local tests run 2026-12-26 (Windows, Python 3.12.14, python-pptx 1.0.2, lxml 6.1.3, Pillow 12.3.0, pypdf 7.4.0). These are local fixtures, **not the platform's hidden cases and not a platform score**. v4 has not been scored yet.

## 1. Version comparison that drove v4 (actual attempts)

| version | attempt | score | note |
|---|---|---|---|
| v1 | 166875 | 66.6667 | initial |
| v2 | 167507 | **70.0** | best; 45 outputs, chart examples + CHANGELOG |
| v2.1 | 167805 | 64.3333 | 710 SKILL/scripts were identical to v2; cleanup removed chart examples + CHANGELOG |
| v3 | 169023 | 64.3333 | shared result-first/auto-outline experiment |

The 710 v2 vs v2.1 comparison is the cleanest signal: same engine and SKILL, only documentation/file-footprint changes, yet 70.0 vs 64.3333. v4 uses the v2 package as its base, restores the removed chart example material, and does not carry the shared v3 rewrite.

## 2. What was changed and tested

- Base: exact v2 submission files (`SKILL.md`, scripts, references, chart examples, CHANGELOG, docs).
- `scripts/augment_result.py` added; called automatically at the end of `finalize_result.py`:
  - adds full `slides[]`, per-page `template_rule_map[]`, and `font_color_layout_mapping` to the existing result;
  - on `edit`, adds `edit_log` (preserved/edited/created/removed slides, ops, version records, page diff);
  - preserves all original v2 keys, contract mirror and status semantics; orders the new review fields near the top.
- `finalize_result.py`: route-specific default outline selection; edit uses `final_outline.json`, generate/adapt use `built_outline.json`. The SKILL now omits `--outline` by default and notes the route default.
- `SKILL.md`: content completeness and language guidance; finalize description updated. Original five-step flow, English style, scripts and chart/table adaptation rules remain.
- No auto-outline, no forced language switch, no result compression.

## 3. Local test matrix (v4 scripts)

| case | status | result | findings |
|---|---|---|---|
| generation, 8 slides | **complete**, 0 warnings | 446,177 B | verification pass; 12/12 contract; 8 slides; 8 rule maps; 15 evidence; 1,711 notes chars; check_result exit 0 |
| adapt-chart, 3 slides, native chart | **complete**, 0 warnings | 352,726 B | verification pass; 12/12 contract; 3 slides; 3 rule maps; 6 evidence; 703 notes chars; check exit 0 |
| edit-target, 4 slides, chart added | **complete**, 0 warnings | 369,688 B | verification pass; 11/11 contract; 4 slides; 4 rule maps; 6 evidence; `edit_log` preserved [1,3], edited [2], created [4]; check exit 0 |

The edit evidence is a concrete fix: with the old generic `built_outline.json` path (absent on edit runs) the result had no slide evidence and the checker failed; with the route-specific `final_outline.json` selection the same deck gives complete, evidence-bearing results.

## 4. Template/format mapping now embedded in `result.json`

Top-level review order after augmentation:

```text
case_id, status, generated_at, route, title,
slides, template_rule_map, font_color_layout_mapping, augmentation,
constraints, ... (all original v2 fields), output_contract, ...
```

For each slide, `template_rule_map[]` records:

- `template_layout`, `template_master`, `placeholders_used`;
- `template_original`: layout placeholders, theme fonts/colors, title/body base pt, effective floors, chrome;
- `applied`: layout, title, counts, notes, font/color policy, visual fit, edit preservation;
- `rationale`, `inheritance` (e.g., `real`, `real_edit_preserved`).

`font_color_layout_mapping` records fonts, colors, layout sequence and template preservation with template value → applied → rationale.

`slides[]` contains full per-slide content (including table rows/chart data payloads, evidence, notes, visuals, acceptance, verification status). All old result fields are still present; `check_result.py` exits 0.

## 5. Commands

```bash
# adapt-chart example (validated deck/PDF/work tree)
python scripts/finalize_result.py \
  --case test/adapt-chart/input/case.json \
  --deck out/deck.pptx \
  --workdir work \
  --output-dir out \
  --render-pdf out/render/deck.pdf \
  --route adapt

# edit-target example: omit --outline; finalize selects final_outline.json
python scripts/finalize_result.py \
  --case test/edit-target/input/case.json \
  --deck out/deck.pptx \
  --workdir work \
  --output-dir out \
  --render-pdf out/render/deck.pdf \
  --route edit

python scripts/check_result.py --result out/result.json --case test/.../input/case.json
```

(Development-tree paths are illustrative; runtime paths are `/input`, `/app/work`, `/app/output`.)

## 6. Limits / honesty

- Local fixtures only; the platform's hidden cases, base/skill comparison and LLM/harness judgment decide the score.
- 710 v2's 70.0 and v2.1/v3's 64.3333 are actual records, but a single scored package can have variance; v4 is a comparison-driven rebuild, not a guarantee.
- Additive fields enlarge the result; local results remain under 500 KB, and all original fields are preserved.
- No hidden-case knowledge, fabricated previews, credentials or score claims are included.
