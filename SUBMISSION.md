# SUBMISSION — academic-slide-template-adapter v4（ppt-710fbc72）

> Entry: [`SKILL.md`](SKILL.md) · Repository: https://github.com/ACCESS-HH/academic-slide-template-adapter · Tag `v4.0` · MIT.
> Independent rebuild from this challenge's own best-scoring package (v2, 70.0); v4 has not been platform-scored yet. Historical scores are actual attempt records.

## 1. What this challenge needs

The task is **target-template and format adaptation**: the supplied master/layouts/placeholders/theme/chrome must be the real style source; source facts, original figures, native tables/charts and their values must survive migration; generated/adapted pages must be editable, fit the template's geometry/type floors, have real evidence and notes, and be verifiable page by page. Editing must preserve untouched slides and the template while changing only the requested pages.

The 710 evidence is stark: **v2 scored 70.0**, while v2.1 and v3 both scored **64.3333**. The v2 and v2.1 710 packages have the **same SKILL and scripts**; the footprint cleanup removed `CHANGELOG.md` and three chart-example files. v4 therefore restores the v2 base instead of carrying the shared v3 result-first experiment.

## 2. Version comparison

| version | attempt | score | what changed / learned |
|---|---|---|---|
| v1 `166875` | 66.6667 | initial template/adapt/edit engine |
| **v2 `167507`** | **70.0** | best; complete 45-output package with chart examples + changelog |
| v2.1 `167805` | 64.3333 | built from the same engine/SKILL; removed chart examples/changelog and docs |
| v3 `169023` | 64.3333 | shared result-first/compact/Chinese/auto-outline experiment; no gain |
| v4 | pending | v2 base + additive template/rule/font mappings, edit hand-off fix, content guidance |

## 3. What v4 changes (additive, not a rewrite)

1. **Per-page template mapping in `result.json`**:
   - `slides[]`: complete per-slide title/claim/bullets/notes/evidence/figures/tables/charts/acceptance.
   - `template_rule_map[]`: target layout/master, placeholders, template original values (layout placeholders, theme fonts/colors, title/body base sizes, effective floors, chrome), applied record, rationale and inheritance.
   - `font_color_layout_mapping`: fonts/colors/layout original → applied → rationale, including template preservation and edit-route status.
   These are inserted near the top and every original v2 result field is retained.
2. **Edit hand-off fix**: `finalize_result.py` defaults to `final_outline.json` on edit; the old generic example pointed at `built_outline.json`, which edit runs do not produce. Local edit validation changed from partial/no evidence to complete with all evidence.
3. **Additive `edit_log`** on edit results: preserved/edited/created/removed slides, ops, version records, template preservation, page diff.
4. **Content completeness guidance**: 2–4 exhibits and 2–4 verbatim evidence items per content page when supported; tables/charts carry key numbers; substantive notes; follow `task.md` language while keeping quotes verbatim.
5. **Restored v2 material**: `CHANGELOG.md` and the chart example files are back. No shared v3 flow, auto-outline draft, forced language switch or result compression.

## 4. Local evidence (actual; not an official score)

| case | result | evidence |
|---|---|---|
| generation, 8 slides | **complete**, 0 warnings | verification pass; 12/12 contract; check_result exit 0; 446,177 B; 8 slides + 8 rule maps |
| adapt-chart, 3 slides, native chart | **complete**, 0 warnings | verification pass; 12/12 contract; check exit 0; 352,726 B; chart data/caption/evidence checks pass |
| edit-target, 4 slides, chart added | **complete**, 0 warnings | verification pass; 11/11 contract; check exit 0; 369,688 B; `edit_log` preserved [1,3], edited [2], created [4] |

These are local fixtures, not hidden cases. The route-specific outline selection and additive result fields were exercised on all three routes. See `VALIDATION.md`.

## 5. Contract and footprint

- Output root: `GITHUB_URL.txt` (repo + `submission/SKILL.md`), `README.md`, `SUBMISSION.md`; Skill under `submission/`.
- 43 Skill files (42 v2 files + `scripts/augment_result.py`); 46 output files; text-only; each file under 500 KB; package under 2 MB.
- `result.json` keeps the complete v2 schema and adds the review fields; the original `check_result.py` accepts it (exit 0).
- No credentials, binaries, hidden-case answers, fabricated evidence or claimed new scores.

## 6. Honest limits

- v4 has not been platform-scored. The 70.0 is v2's actual score, not a promise for v4.
- The 710/base comparison and LLM judging vary; v2.1/v3 both landed at 64.3333 with different packages.
- Hidden templates/content may expose layout or evidence issues not in local fixtures; the Skill instructs the agent to inspect the actual template/contract.
- Additive fields enlarge `result.json`; local results stay under 500 KB and all original fields remain.
