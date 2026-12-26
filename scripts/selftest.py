#!/usr/bin/env python3
"""Self-test for the academic-slide-template-adapter skill.

It exercises:
  1. the synthetic generation example (intake -> build -> verify -> finalize -> check);
  2. a synthetic edit route (intake -> inspect -> edit with preservation -> verify -> finalize).

The fixture is generated at runtime in a temporary directory and is clearly
synthetic.  No binary files are shipped with the skill.  Rendering is attempted
with the runtime's LibreOffice if available; without a renderer the final
result is expected to be partial and the render step is reported honestly.

Usage:
  python selftest.py [--keep] [--timeout 300]
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
SKILL_ROOT = HERE.parent
EXAMPLES = SKILL_ROOT / "examples"

try:
    from pptx import Presentation  # type: ignore
except Exception as exc:  # noqa: BLE001
    print(json.dumps({"status": "error", "reason": "python-pptx not importable: %s" % exc}, ensure_ascii=False))
    raise SystemExit(3)

sys.path.insert(0, str(HERE))
import core as C  # noqa: E402


def _load(path: Path) -> Any:
    with path.open(encoding="utf-8") as f:
        return json.load(f)


def _write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _run(script: str, args: list[Any], timeout: int) -> dict[str, Any]:
    cmd = [sys.executable, str(HERE / script)] + [str(a) for a in args]
    try:
        cp = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                            errors="replace", timeout=timeout, check=False)
        return {"script": script, "returncode": cp.returncode, "stdout": cp.stdout,
                "stderr": cp.stderr}
    except Exception as exc:  # noqa: BLE001
        return {"script": script, "returncode": -1, "stdout": "", "stderr": str(exc)}


def _make_template(path: Path) -> None:
    prs = Presentation()
    prs.core_properties.title = "Synthetic self-test template"
    prs.core_properties.author = "academic-slide-template-adapter selftest"
    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(path))


def _set_notes(slide: Any, notes: str) -> None:
    slide.notes_slide.notes_text_frame.text = notes


def _make_starting_deck(template: Path, path: Path) -> None:
    prs = Presentation(str(template))
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "SweetSpot (draft)"
    for ph in s1.placeholders:
        if int(ph.placeholder_format.idx) == 1:
            ph.text = "Old draft"
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Problem"
    s2.placeholders[1].text = "Fixed schedules are inefficient."
    s3 = prs.slides.add_slide(prs.slide_layouts[1])
    s3.shapes.title.text = "Method"
    s3.placeholders[1].text = "We compare schedules."
    _set_notes(s3, "Method notes: compare schedules with identical total review time.")
    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(path))


def _write_case_and_outline(root: Path) -> None:
    example_case = _load(EXAMPLES / "example_case.json")
    example_outline = _load(EXAMPLES / "example_outline.json")
    example_material = EXAMPLES / "example_material.md"
    template = root / "generated_template.pptx"
    _make_template(template)

    # ---- generation fixture ------------------------------------------------
    gi = root / "gen_in" / "input"
    gi.mkdir(parents=True, exist_ok=True)
    gen_case = copy.deepcopy(example_case)
    gen_case["case_id"] = "selftest-generate"
    gen_case["instruction"] = ("Create a 3-slide academic presentation for an undergraduate seminar "
                               "from the synthetic fixture. Use the provided template. Include speaker "
                               "notes and per-slide evidence. This is a synthetic self-test.")
    _write_json(gi / "case.json", gen_case)
    shutil.copyfile(example_material, gi / "example_material.md")
    shutil.copyfile(template, gi / "template.pptx")
    # The example outline is used as-is.
    _write_json(root / "gen_outline.json", example_outline)

    # ---- edit fixture ------------------------------------------------------
    ei = root / "edit_in" / "input"
    ei.mkdir(parents=True, exist_ok=True)
    _make_starting_deck(template, ei / "starting_deck.pptx")
    edit_case = copy.deepcopy(example_case)
    edit_case["case_id"] = "selftest-edit"
    edit_case["instruction"] = ("Edit the starting deck: update the title and the problem slide, "
                                "add a results slide, and leave the existing method slide untouched. "
                                "Preserve the template. This is a synthetic self-test.")
    edit_case["constraints"]["slide_count"] = 4
    edit_case["constraints"]["duration_minutes"] = 4
    _write_json(ei / "case.json", edit_case)
    shutil.copyfile(example_material, ei / "example_material.md")
    shutil.copyfile(template, ei / "template.pptx")

    # ---- final outline for the edit route ---------------------------------
    title_notes = ("Open by saying this is a synthetic fixture. The untouched method slide remains "
                   "from the source deck.")
    problem_notes = "Frame the problem; leave the method slide untouched for the preservation check."
    method_notes = "Method notes: compare schedules with identical total review time."
    result_notes = "Report both synthetic values and repeat the caveat."
    title_text = "SweetSpot: a synthetic spaced-repetition study"
    subtitle_text = "Synthetic fixture | edit example"
    problem_title = "Fixed schedules ignore forgetting curves"
    problem_bullets = ["Fixed schedules ignore forgetting curves", "Keep total review time identical"]
    result_slide = copy.deepcopy(example_outline["slides"][2])
    result_slide["notes"] = result_notes
    final_outline = {
        "meta": {
            "title": title_text, "audience": "undergraduate seminar",
            "duration_min": 4, "target_slides": 4, "max_slides": 4, "min_slides": 4,
            "language": "en", "template": "template.pptx",
        },
        "narrative": copy.deepcopy(example_outline.get("narrative") or {}),
        "slides": [
            {
                "role": "title", "title": title_text,
                "claim": "A synthetic fixture for exercising an evidence-traceable academic slide workflow.",
                "subtitle": subtitle_text,
                "evidence": copy.deepcopy(example_outline["slides"][0]["evidence"]),
                "notes": title_notes,
            },
            {
                "role": "problem", "title": problem_title,
                "claim": "The fixture compares a fixed schedule with a schedule that spaces reviews.",
                "bullets": [{"text": x, "level": 0} for x in problem_bullets],
                "evidence": copy.deepcopy(example_outline["slides"][1]["evidence"]),
                "notes": problem_notes,
            },
            {
                "role": "method", "title": "Method",
                "claim": "We compare two schedules with identical total review time.",
                "bullets": [{"text": "We compare schedules.", "level": 0}],
                "evidence": [{
                    "type": "quote", "locator": "Abstract",
                    "quote": "We compare two schedules with identical total review time.",
                    "supports": "method (this slide is left untouched)",
                }],
                "notes": method_notes,
            },
            result_slide,
        ],
        "decisions": copy.deepcopy(example_outline.get("decisions") or []) + [
            {"action": "preserve", "item": "method slide",
             "reason": "untouched source page used to verify byte-level preservation"}
        ],
        "open_issues": copy.deepcopy(example_outline.get("open_issues") or []),
    }
    _write_json(root / "edit_final_outline.json", final_outline)
    ops = {"ops": [
        {"op": "set_title", "slide": 1, "title": title_text},
        {"op": "replace_text", "slide": 1, "target": "subtitle", "text": subtitle_text},
        {"op": "set_notes", "slide": 1, "notes": title_notes},
        {"op": "set_title", "slide": 2, "title": problem_title},
        {"op": "replace_text", "slide": 2, "target": "body",
         "bullets": [{"text": x, "level": 0} for x in problem_bullets]},
        {"op": "set_notes", "slide": 2, "notes": problem_notes},
        {"op": "add_slide", "after": 3, "role": "result",
         "title": result_slide["title"], "bullets": result_slide.get("bullets") or [],
         "tables": result_slide.get("tables") or [],
         "evidence": result_slide.get("evidence") or [],
         "notes": result_notes},
    ]}
    _write_json(root / "edit_ops.json", ops)


def _slide_metrics(deck_path: Path) -> dict[str, Any]:
    prs = Presentation(str(deck_path))
    notes_covered = 0
    notes = []
    for slide in prs.slides:
        text = ""
        if getattr(slide, "has_notes_slide", False):
            text = (slide.notes_slide.notes_text_frame.text or "").strip()
        notes.append(text)
        if text:
            notes_covered += 1
    return {"slide_count": len(prs.slides), "notes_covered": notes_covered,
            "notes": notes, "titles": [s.shapes.title.text if s.shapes.title is not None else "" for s in prs.slides]}


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--keep", action="store_true", help="keep the temporary fixture directory")
    ap.add_argument("--timeout", type=int, default=300)
    args = ap.parse_args()
    td = None
    if args.keep:
        root = Path(tempfile.mkdtemp(prefix="academic-slide-template-adapter-selftest-"))
    else:
        td = tempfile.TemporaryDirectory(prefix="academic-slide-template-adapter-selftest-")
        root = Path(td.name)
    try:
        _write_case_and_outline(root)
        gen_work, gen_out = root / "gen_work", root / "gen_out"
        edit_work, edit_out = root / "edit_work", root / "edit_out"
        gen_work.mkdir(); gen_out.mkdir(); edit_work.mkdir(); edit_out.mkdir()
        gi, ei = root / "gen_in" / "input", root / "edit_in" / "input"
        commands: dict[str, list[dict[str, Any]]] = {"generate": [], "edit": []}

        def call(route: str, script: str, argv: list[Any]) -> dict[str, Any]:
            res = _run(script, argv, args.timeout)
            commands[route].append(res)
            return res

        # ---------------- generation ---------------------------------------
        call("generate", "intake.py", ["--input", gi / "case.json", "--workdir", gen_work, "--output-dir", gen_out])
        call("generate", "build_deck.py", ["--outline", root / "gen_outline.json",
                                            "--template", gi / "template.pptx", "--out", gen_out / "deck.pptx",
                                            "--report", gen_work / "assembly_report.json", "--workdir", gen_work])
        call("generate", "render_preview.py", ["--pptx", gen_out / "deck.pptx",
                                                "--outdir", gen_out / "render"])
        verify_args = ["--deck", gen_out / "deck.pptx", "--outline", gen_work / "built_outline.json",
                       "--workdir", gen_work, "--out", gen_out / "verification.json"]
        rr = gen_out / "render" / "render-report.json"
        if rr.is_file():
            verify_args += ["--render-report", rr]
        call("generate", "verify_deck.py", verify_args)
        fin_args = ["--case", gi / "case.json", "--deck", gen_out / "deck.pptx",
                    "--outline", gen_work / "built_outline.json", "--workdir", gen_work,
                    "--output-dir", gen_out, "--no-auto-verify", "--no-auto-render",
                    "--verification", gen_out / "verification.json"]
        if rr.is_file():
            fin_args += ["--render-report", rr]
        call("generate", "finalize_result.py", fin_args)
        call("generate", "check_result.py", ["--result", gen_out / "result.json", "--case", gi / "case.json"])
        gen_result = _load(gen_out / "result.json") if (gen_out / "result.json").is_file() else {}
        gen_ver = _load(gen_out / "verification.json") if (gen_out / "verification.json").is_file() else {}

        # ---------------- edit ---------------------------------------------
        call("edit", "intake.py", ["--input", ei / "case.json", "--workdir", edit_work, "--output-dir", edit_out])
        call("edit", "edit_deck.py", ["--deck", ei / "starting_deck.pptx", "--ops", root / "edit_ops.json",
                                       "--out", edit_out / "deck.pptx",
                                       "--report", edit_work / "edit_report.json", "--workdir", edit_work])
        call("edit", "render_preview.py", ["--pptx", edit_out / "deck.pptx",
                                            "--outdir", edit_out / "render"])
        edit_rr = edit_out / "render" / "render-report.json"
        edit_verify_args = ["--deck", edit_out / "deck.pptx", "--outline", root / "edit_final_outline.json",
                            "--workdir", edit_work, "--out", edit_out / "verification.json"]
        if edit_rr.is_file():
            edit_verify_args += ["--render-report", edit_rr]
        call("edit", "verify_deck.py", edit_verify_args)
        edit_fin = ["--case", ei / "case.json", "--deck", edit_out / "deck.pptx",
                    "--outline", root / "edit_final_outline.json", "--workdir", edit_work,
                    "--output-dir", edit_out, "--no-auto-verify", "--no-auto-render",
                    "--verification", edit_out / "verification.json"]
        if edit_rr.is_file():
            edit_fin += ["--render-report", edit_rr]
        call("edit", "finalize_result.py", edit_fin)
        call("edit", "check_result.py", ["--result", edit_out / "result.json", "--case", ei / "case.json"])
        edit_result = _load(edit_out / "result.json") if (edit_out / "result.json").is_file() else {}
        edit_ver = _load(edit_out / "verification.json") if (edit_out / "verification.json").is_file() else {}
        edit_report = _load(edit_work / "edit_report.json") if (edit_work / "edit_report.json").is_file() else {}
        edit_before = _slide_metrics(ei / "starting_deck.pptx")
        edit_after = _slide_metrics(edit_out / "deck.pptx") if (edit_out / "deck.pptx").is_file() else {}
        # Starting deck has no page-evidence map; count its evidence-like notes as 0.
        edit_before_evidence = 0

        def route_summary(route: str, result: dict[str, Any], ver: dict[str, Any]) -> dict[str, Any]:
            pages = result.get("page_evidence_map") or []
            notes_ok = sum(1 for p in pages if p.get("notes_present"))
            ev_ok = sum(1 for p in pages if p.get("evidence"))
            return {
                "result_status": result.get("status"),
                "route": result.get("route"),
                "slide_count": result.get("slide_count"),
                "contract_coverage": result.get("contract_coverage"),
                "contract_fields_filled": (result.get("self_check") or {}).get("contract_fields_filled"),
                "contract_fields_null": (result.get("self_check") or {}).get("contract_fields_null_with_reason"),
                "notes_coverage": "%d/%d" % (notes_ok, len(pages)),
                "evidence_coverage": "%d/%d" % (ev_ok, len(pages)),
                "verification_status": ver.get("status"),
                "verification_summary": ver.get("summary"),
                "verification_failures": [c for c in (ver.get("checks") or []) if c.get("level") == "fail"][:10],
                "template_preservation": {
                    "raw": (ver.get("template") or {}).get("raw"),
                    "canonical": (ver.get("template") or {}).get("canonical"),
                },
                "render_status": (result.get("render") or {}).get("status"),
                "page_diff": (result.get("page_diff_summary") or {}),
                "artifact_count": len(result.get("artifacts") or {}),
                "check_result_exit": next((c["returncode"] for c in commands[route] if c["script"] == "check_result.py"), None),
            }

        gen_sum = route_summary("generate", gen_result, gen_ver)
        edit_sum = route_summary("edit", edit_result, edit_ver)
        edit_sum["preservation"] = (edit_report or {}).get("preservation")
        edit_sum["version_records_count"] = len(edit_result.get("version_records") or [])
        edit_sum["before"] = {
            "slide_count": edit_before.get("slide_count"),
            "notes_covered": edit_before.get("notes_covered"),
            "evidence_map_coverage": edit_before_evidence,
            "titles": edit_before.get("titles"),
        }
        edit_sum["after"] = {
            "slide_count": edit_after.get("slide_count"),
            "notes_covered": edit_after.get("notes_covered"),
            "titles": edit_after.get("titles"),
        }
        # Failures
        errors = []
        for route in ("generate", "edit"):
            for step in commands[route]:
                if step["script"] in ("build_deck.py", "edit_deck.py") and step["returncode"] != 0:
                    errors.append("%s %s failed (exit %s): %s" % (route, step["script"], step["returncode"], step["stderr"][-400:]))
        if gen_ver.get("status") == "fail":
            errors.append("generate verification has hard failures")
        if edit_ver.get("status") == "fail":
            errors.append("edit verification has hard failures")
        for route, res in (("generate", gen_result), ("edit", edit_result)):
            if res.get("status") not in ("complete", "partial"):
                errors.append("%s result status is %r" % (route, res.get("status")))
        if gen_sum.get("check_result_exit") != 0:
            errors.append("generate check_result failed")
        if edit_sum.get("check_result_exit") != 0:
            errors.append("edit check_result failed")
        # Structural assertions independent of the renderer.
        if gen_sum.get("slide_count") != 3:
            errors.append("generate slide count is not 3")
        if edit_sum.get("slide_count") != 4:
            errors.append("edit slide count is not 4")
        if gen_sum.get("notes_coverage") != "3/3":
            errors.append("generate notes coverage is not 3/3")
        if gen_sum.get("evidence_coverage") != "3/3":
            errors.append("generate evidence coverage is not 3/3")
        if edit_sum.get("notes_coverage") != "4/4":
            errors.append("edit notes coverage is not 4/4")
        if edit_sum.get("evidence_coverage") != "4/4":
            errors.append("edit evidence coverage is not 4/4")
        pres = edit_sum.get("preservation") or {}
        if pres and (pres.get("untouched_slides_raw_identical") != pres.get("untouched_slides_expected")):
            errors.append("edit did not preserve all untouched slides")
        if pres and not all(pres.get(k) for k in ("masters_untouched_raw", "layouts_untouched_raw", "themes_untouched_raw")):
            errors.append("edit did not preserve master/layout/theme bytes")
        if edit_sum.get("version_records_count", 0) < 2:
            errors.append("edit result lacks source/final version records")
        if not (edit_result.get("page_diff")):
            errors.append("edit result lacks page_diff")
        summary = {
            "status": "ok" if not errors else "fail",
            "fixture": "synthetic self-test, not an official case",
            "renderer": {
                "generate_status": gen_sum.get("render_status"),
                "edit_status": edit_sum.get("render_status"),
                "note": "without a renderer the final result is partial by design; this is not a pipeline failure",
            },
            "generation": gen_sum,
            "edit": edit_sum,
            "commands": {r: [{"script": c["script"], "returncode": c["returncode"]} for c in v] for r, v in commands.items()},
            "errors": errors,
            "temp_root": str(root) if args.keep else None,
            "python_pptx": getattr(__import__("pptx"), "__version__", None),
        }
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return 0 if not errors else 1
    finally:
        if td is not None:
            td.cleanup()


if __name__ == "__main__":
    raise SystemExit(main())
