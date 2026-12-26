# Playground submission — academic-slide-template-adapter v4（ppt-710fbc72）

Academic presentation template and format adaptation, built from the **v2 package that scored 70.0** (the best score for this challenge so far), not from the v2.1/v3 packages that both scored 64.3333. v4 keeps v2's English SKILL, original five-step workflow, complete result schema and its chart example material; it adds only low-risk review fields and a route fix. It is independent of the sibling 6ad package.

- Challenge: Agentic Science Playground `ppt-710fbc72` — 学术 PPT 模板与格式适配
- Skill entry: `SKILL.md` (installed as `/skills/weekly-skill`)
- Public work: https://github.com/ACCESS-HH/academic-slide-template-adapter (branch main; tag `v4.0`)
- Submission notes: `SUBMISSION.md`
- Local validation: `VALIDATION.md`
- Changelog: `CHANGELOG.md`
- Examples/references: `examples/`, `references/`
- GitHub pointer: `GITHUB_URL.txt` (line 1 repo; line 2 `SKILL.md` in the repository, `submission/SKILL.md` in the output bundle)

## Honest score history

| version | attempt | actual score | note |
|---|---|---|---|
| v1 | 166875 | 66.6667 | initial scored package |
| v2 | 167507 | **70.0** | best score so far; this is v4's base (45 outputs, chart examples + CHANGELOG) |
| v2.1 | 167805 | 64.3333 | footprint cleanup removed chart examples/CHANGELOG; lower |
| v3 | 169023 | 64.3333 | shared v3 result-first experiment; no improvement |

v4 has not been scored yet. Historical scores are actual attempt records; no new score is claimed.

## Why v4

The 710 evidence is unusually clear:

- v2 and v2.1 contain the **same SKILL and scripts** (the 710 comparison found only documentation changes); v2 scored **70.0** and v2.1 **64.3333**.
- The main concrete difference was that v2.1 removed `CHANGELOG.md` and the three synthetic chart-example files. The 710 challenge is about format adaptation and chart/table fidelity, so v4 **restores those v2 files** and uses the v2 package as its base.
- v3's shared result-first/Chinese/auto-outline rewrite scored no better than v2.1; there is no evidence for that direction on 710, so v4 does not carry it.

On top of the v2 base, v4 adds:

1. **Inspectable template mapping** in `result.json`: full `slides[]`, `template_rule_map[]` (per-page target layout; template original values including layout placeholders/theme fonts/colors/base sizes/effective floors/chrome; applied record; rationale; inheritance) and `font_color_layout_mapping` (fonts/colors/layout original → applied → rationale). These are **additive**; every original v2 field stays.
2. **Edit-route hand-off fix**: finalize now defaults to `final_outline.json` for edit instead of the generic `built_outline.json` path (which edit runs do not have). The local edit test goes from partial/no evidence to complete with all evidence.
3. **Additive `edit_log`** for edit results: preserved/edited/created/removed slides, ops, version records, template preservation, page diff.
4. **Content completeness guidance**: when the source supports it, 2–4 exhibits and 2–4 verbatim evidence items per content page, tables/charts for key numbers, substantive notes; follow `task.md` language while keeping quotes verbatim.
5. **No new flow, no automatic outline draft, no forced language switch, no result compression.** The original v2 five-step path and all original scripts remain.

## What the Skill does

The full v2 engine is retained:

- target-template analysis (masters/layouts/placeholders/theme/type ladders/chrome), route-faithful generation/adaptation/local editing;
- original figures with aspect-true contain, native tables/charts bound to real values, data read-back, captions/source locators, effective readability floors;
- evidence and numeric support checks, notes, whole-deck template/format/PDF audit, `constraint_audit`, source coverage, page gold standard, version/page diffs, contract mapping;
- edit preservation and version records; explicit render step; automatic verify/check in finalize.

`scripts/augment_result.py` is invoked at the end of `finalize_result.py`; it is additive and idempotent. A reviewer can inspect per-slide content and template/font/color/layout mappings without opening every artifact.

## Workflow (unchanged v2 path)

```bash
# 1. Intake / route / template scan; generate, adapt or extract source.
python scripts/intake.py --case /input/case.json --workdir /app/work --output-dir /app/output
# author work/outline.json (or final_outline.json + ops.json on edit)

# 2. Build / edit; render the real PDF with the runtime office tool.
# 3. Verify + finalize (auto audit); outline is selected by route:
python scripts/finalize_result.py \
  --case /input/case.json --deck /app/output/deck.pptx \
  --workdir /app/work --output-dir /app/output \
  --render-pdf /app/output/render/deck.pdf

# 4. Contract check.
python scripts/check_result.py --result /app/output/result.json --case /input/case.json
```

See `SKILL.md` for the five-step protocol, references and failure handling. Pass `--outline` only when deliberately overriding the route-specific default (`built_outline.json` for generate/adapt, `final_outline.json` for edit).

## Local validation (actual output; not a platform score)

| case | status | result size | slides / rule maps | checks |
|---|---|---|---|---|
| generation (8 slides) | complete, 0 warnings | 446,177 B | 8 / 8 | verification pass; 12/12 contract; check exit 0 |
| adapt-chart (3 slides, native chart) | complete, 0 warnings | 352,726 B | 3 / 3 | verification pass; 12/12 contract; check exit 0 |
| edit-target (4 slides, chart added) | complete, 0 warnings | 369,688 B | 4 / 4 | verification pass; 11/11 contract; check exit 0; preserved [1,3], edited [2], created [4] |

These are local fixtures, not the hidden cases. Full details are in `VALIDATION.md`. v4 has not been submitted or scored at the time of this README.

## Package footprint

- 43 Skill files (42 v2 files + additive `augment_result.py`), including the restored `CHANGELOG.md` and chart examples, plus `GITHUB_URL.txt` / `README.md` / `SUBMISSION.md` at the output root.
- Text only; no binaries, credentials, hidden-case answers or benchmark claims.
- The complete v2 result schema is preserved; the new fields are additive.

## Boundaries

No paper-comprehension/statistics/plotting engine, no SmartArt/OLE/audio migration, no reconstruction of unsupported chart types, no fabricated previews or numbers. Follow the source and runtime contract; report uncertainty honestly. Historical scores are real attempt records; v4's score will be whatever the platform evaluates.
