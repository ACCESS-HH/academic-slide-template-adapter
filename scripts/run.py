#!/usr/bin/env python3
"""Single-command entrypoint for the v3 result-first academic slide Skill.

  run.py prepare  -> read the case, probe template/materials, write an immediate
                     result skeleton, and (generation/adaptation) produce an
                     auto_outline + verbatim evidence candidates for authoring.
  run.py deliver  -> build/edit the deck, render when a renderer is present,
                     run verification/whole-deck audits, finalize, compress the
                     result-first result.json, optionally run the same-run gain
                     comparison, and validate the contract.
  run.py finalize -> re-run finalize/compact after an external office render
                     (e.g. the runtime office_convert tool produced the PDF).
  run.py gain     -> rerun the same-run paragraph-dump baseline comparison and
                     attach it to result.json.
  run.py selfcheck-> environment / dependency / renderer check.

The heavy lifting stays in the existing deterministic engine scripts; this
wrapper only sequences them and enforces the budget/result-first protocol.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
SCHEMA = "academic-result/v3"
GENERIC_TITLES = {
    "introduction", "background", "method", "methods", "methodology", "results",
    "result", "experiments", "experiment", "discussion", "conclusion",
    "conclusions", "summary", "overview", "agenda", "outline", "limitations",
    "limitation", "future work", "takeaways", "takeaway", "title", "content",
    "acknowledgements", "references", "背景", "方法", "结果", "讨论", "结论",
    "总结", "展望", "介绍", "引言", "实验",
}


def now_utc() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def load_json(path: str | Path | None, default: Any = None) -> Any:
    if not path:
        return default
    p = Path(path)
    if not p.is_file():
        return default
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return default


def write_json(path: str | Path, obj: Any) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def py() -> str:
    return sys.executable or "python3"


def run_cmd(args: list[str], *, label: str, cwd: Path | None = None, check: bool = False) -> dict:
    cmd = [py(), *args]
    try:
        proc = subprocess.run(
            cmd, cwd=str(cwd) if cwd else None, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=840,
        )
        out = proc.stdout.strip()
        err = proc.stderr.strip()
        res = {"label": label, "ok": proc.returncode == 0, "returncode": proc.returncode,
               "stdout": out[-4000:], "stderr": err[-4000:], "cmd": cmd}
        if check and proc.returncode != 0:
            raise RuntimeError("%s failed (%s): %s" % (label, proc.returncode, (err or out)[-1200:]))
        return res
    except Exception as exc:
        return {"label": label, "ok": False, "returncode": -1, "stdout": "", "stderr": str(exc), "cmd": cmd}


def resolve_route(args_route: str | None, parsed: dict, starting_deck: str | None) -> str:
    if args_route and args_route != "auto":
        return args_route
    hint = str(parsed.get("route_hint") or "").strip().lower()
    if hint in ("generate", "adapt", "edit"):
        return hint
    return "edit" if starting_deck else "generate"


def resolve_template(parsed: dict, full: dict | None = None, explicit: str | None = None) -> str | None:
    if explicit:
        return str(Path(explicit))
    for cand in (
        (parsed.get("template_manifest") or {}).get("template", {}).get("path")
        if isinstance(parsed.get("template_manifest"), dict) else None,
        ((parsed.get("route_evidence") or {}).get("templates") or [None])[0],
        ((parsed.get("template_manifest") or {}).get("path") if isinstance(parsed.get("template_manifest"), dict) else None),
        (full or {}).get("target_template"),
    ):
        if cand and Path(str(cand)).is_file():
            return str(Path(str(cand)))
    return None


def resolve_starting_deck(parsed: dict, explicit: str | None = None) -> str | None:
    if explicit and Path(explicit).is_file():
        return str(Path(explicit))
    decks = (parsed.get("route_evidence") or {}).get("starting_decks") or []
    if decks and Path(str(decks[0])).is_file():
        return str(Path(str(decks[0])))
    # fall back to a non-template presentation only when route evidence is missing
    return None


def resolve_input_dir(parsed: dict, case_path: str | None) -> str:
    if parsed.get("input_dir"):
        return str(parsed["input_dir"])
    if case_path:
        return str(Path(case_path).resolve().parent)
    return "/input"


def contract_fields(parsed: dict, case: dict) -> list[str]:
    fields = parsed.get("output_contract_fields") or case.get("output_contract_fields") or []
    if not fields:
        spec = parsed.get("output_contract_spec") or case.get("output_contract") or {}
        if isinstance(spec, dict):
            fields = list(spec.keys())
    return [str(f) for f in fields]


def write_skeleton(od: Path, wd: Path, case: dict, parsed: dict, route: str) -> None:
    fields = contract_fields(parsed, case)
    od.mkdir(parents=True, exist_ok=True)
    skel = {
        "schema": SCHEMA,
        "skeleton": True,
        "generated_at": now_utc(),
        "case_id": case.get("case_id") or parsed.get("case_id"),
        "status": "in_progress",
        "status_label": "in_progress",
        "route": route,
        "slides": [],
        "contract_fields": fields,
        "contract_coverage": {"total": len(fields), "filled": 0, "null": len(fields)},
        "uncertainty": [],
        "warnings": ["result skeleton written immediately; run deliver/finalize to fill it"],
    }
    for f in fields:
        skel[f] = None
    write_json(od / "result.json", skel)


def skeleton_for_state(od: Path, wd: Path, case: dict, parsed: dict, route: str,
                       state: str, reasons: list[str], extra: dict | None = None) -> None:
    fields = contract_fields(parsed, case)
    base = {
        "schema": SCHEMA,
        "generated_at": now_utc(),
        "case_id": case.get("case_id") or parsed.get("case_id"),
        "status": state,
        "status_label": state,
        "status_reasons": reasons,
        "route": route,
        "slides": [],
        "contract_fields": fields,
        "contract_coverage": {"total": len(fields), "filled": 0, "null": len(fields)},
        "uncertainty": [],
        "warnings": [],
    }
    if extra:
        base.update(extra)
    write_json(od / "result.json", base)


def lint_outline(outline: dict, auto: dict | None, route: str) -> tuple[dict, list[str]]:
    """Apply bounded content-discipline normalizations for generation/adaptation.

    The adapter is deliberately conservative: it only removes generic titles,
    caps bullets at five and trims bullets to a 420-character page budget, and
    fills completely missing notes from the draft outline (never invents facts).
    All changes are logged in the returned notes so the author can review them.
    """
    notes: list[str] = []
    if not isinstance(outline, dict):
        return outline, ["outline is not an object"]
    slides = outline.get("slides")
    if not isinstance(slides, list):
        return outline, ["outline has no slides array"]
    auto_slides = {i: s for i, s in enumerate((auto or {}).get("slides") or []) if isinstance(s, dict)}
    for i, s in enumerate(slides):
        if not isinstance(s, dict):
            continue
        no = i + 1
        claim = str(s.get("claim") or "").strip()
        title = str(s.get("title") or "").strip()
        a = auto_slides.get(i, {})
        a_role = str(a.get("role") or "").strip().lower()
        s_role = str(s.get("role") or "").strip().lower()
        a_text = " ".join([str(a.get("title") or ""), str(a.get("claim") or "")]).lower()
        s_text = " ".join([title, claim]).lower()
        aw = set(re.findall(r"[a-z0-9\u4e00-\u9fff]{2,}", a_text))
        sw = set(re.findall(r"[a-z0-9\u4e00-\u9fff]{2,}", s_text))
        overlap = len(aw & sw) / max(1, len(sw | aw)) if (aw or sw) else 0.0
        similar = (bool(a_role) and a_role == s_role) or overlap >= 0.25
        # generic title rescue using the authored claim (or matching draft title)
        if (not title or title.strip().lower() in GENERIC_TITLES) and claim:
            new_title = claim[:62].rstrip(".,;: ") + ("…" if len(claim) > 62 else "")
            if new_title:
                notes.append("slide %s: generic/missing title %r replaced by claim draft %r" % (no, title, new_title))
                s["title"] = new_title
                title = new_title
        # bullets cap
        bullets = s.get("bullets")
        if isinstance(bullets, list) and bullets:
            if len(bullets) > 5:
                dropped = [str(x)[:80] for x in bullets[5:]]
                s["bullets"] = bullets[:5]
                notes.append("slide %s: capped %s bullets to 5 (dropped: %s)" % (no, len(bullets), "; ".join(dropped)))
                bullets = s["bullets"]
            # page text budget (title excluded, body bullets only)
            total = sum(len(str(x.get("text") if isinstance(x, dict) else x)) for x in bullets)
            while len(bullets) > 2 and total > 420:
                dropped = str(bullets[-1])
                bullets.pop()
                total = sum(len(str(x.get("text") if isinstance(x, dict) else x)) for x in bullets)
                notes.append("slide %s: trimmed bullet to keep body under 420 chars (%r)" % (no, dropped[:80]))
        # notes fallback only when entirely missing and the draft is for a matching role/claim
        if not str(s.get("notes") or "").strip() and similar:
            an = str(a.get("notes") or "").strip()
            if an:
                s["notes"] = an
                notes.append("slide %s: notes were empty; filled from the matching draft outline" % no)
        # bullets fallback only when the page would otherwise have neither bullets nor visuals,
        # and the draft slide matches this slide's role/claim.
        if similar and not (s.get("bullets") or []) and not (s.get("figures") or s.get("tables") or s.get("charts")):
            ab = a.get("bullets") or []
            if ab:
                s["bullets"] = list(ab)[:5]
                notes.append("slide %s: bullets were empty; borrowed matching draft bullets" % no)
        # evidence: never invent a quote. Only borrow the draft's verbatim candidates
        # when the slide role/claim still matches; otherwise leave the gap visible.
        if similar and not (s.get("evidence") or []):
            if a.get("evidence"):
                s["evidence"] = a["evidence"]
                notes.append("slide %s: evidence was empty; borrowed matching draft verbatim evidence (verify support)" % no)
        # ensure layout hint exists
        if not s.get("layout_hint"):
            if s.get("figures"):
                s["layout_hint"] = "figure"
            elif s.get("tables"):
                s["layout_hint"] = "table"
            elif s.get("charts"):
                s["layout_hint"] = "content"
            elif str(s.get("role") or "").lower() == "title":
                s["layout_hint"] = "title"
            elif str(s.get("role") or "").lower() in ("conclusion", "closing", "summary"):
                s["layout_hint"] = "closing"
            else:
                s["layout_hint"] = "content"
    # Language lint: auto_outline sentences are extracted English; the task meta
    # says which language the authored slide text/notes should use.  We do not
    # translate, but surface a clear signal in content_lint/result warnings.
    target_lang = ((auto or {}).get("meta") or {}).get("language")
    all_text = []
    for s in slides:
        if not isinstance(s, dict):
            continue
        all_text.append(str(s.get("title") or ""))
        all_text.append(str(s.get("claim") or ""))
        all_text.append(str(s.get("notes") or ""))
        for b in s.get("bullets") or []:
            all_text.append(str(b.get("text") if isinstance(b, dict) else b))
    joined = "\n".join(all_text)
    cjk = len(re.findall(r"[\u4e00-\u9fff]", joined))
    en_words = len(re.findall(r"\b[A-Za-z]{3,}\b", joined))
    if target_lang == "zh" and cjk < 20:
        notes.append("LANGUAGE: target language is zh (task.md/instruction) but authored slide text/notes are almost entirely English; translate slide text and notes while keeping evidence quotes verbatim.")
    elif target_lang == "en" and cjk >= 20 and cjk >= 0.4 * max(1, cjk + en_words):
        notes.append("LANGUAGE: target language is en but authored slide text/notes are largely Chinese; consider using English for slide text and notes.")
    return outline, notes


def find_pdf(od: Path, explicit: str | None = None) -> str | None:
    if explicit and Path(explicit).is_file():
        return str(Path(explicit).resolve())
    for cand in (od / "render" / "deck.pdf", od / "deck.pdf", od / "presentation.pdf"):
        if cand.is_file():
            return str(cand.resolve())
    return None


def render_deck(od: Path, deck: Path, *, explicit_pdf: str | None = None,
                no_pdf: bool = False) -> tuple[str | None, dict]:
    existing = find_pdf(od, explicit_pdf)
    if existing:
        return existing, {"label": "render", "ok": True, "source": "provided/existing", "pdf": existing}
    if no_pdf:
        return None, {"label": "render", "ok": False, "source": "disabled", "error": "--no-pdf was requested"}
    rr = run_cmd([str(HERE / "render_preview.py"), "--pptx", str(deck), "--outdir", str(od / "render")],
                 label="render_preview")
    pdf = find_pdf(od)
    return pdf, rr


def run_finalize(wd: Path, od: Path, case_path: str, outline: str, deck: Path,
                 route: str, pdf: str | None) -> dict:
    args = [
        str(HERE / "finalize_result.py"), "--case", case_path, "--deck", str(deck),
        "--outline", outline, "--workdir", str(wd), "--output-dir", str(od),
        "--route", route,
    ]
    if pdf:
        args += ["--render-pdf", pdf]
    return run_cmd(args, label="finalize_result")


def compact_and_check(wd: Path, od: Path, case_path: str, outline: str, route: str,
                      gain_path: str | None = None) -> dict:
    # Preserve the full reviewer/debug surface before replacing result.json.
    full = od / "result.json"
    full_copy = od / "result_full.json"
    if full.is_file():
        try:
            shutil.copy2(full, full_copy)
        except Exception:
            pass
    args = [
        str(HERE / "compact_result.py"), "--case", case_path, "--workdir", str(wd),
        "--output-dir", str(od), "--outline", outline, "--full-result", str(full_copy),
        "--route", route,
    ]
    if gain_path:
        args += ["--gain-report", gain_path]
    comp = run_cmd(args, label="compact_result")
    check = None
    checker = HERE / "check_result_v3.py"
    if checker.is_file() and (od / "result.json").is_file():
        check = run_cmd([str(checker), "--result", str(od / "result.json"),
                         "--case", case_path], label="check_result_v3")
    return {"compact": comp, "check": check}


def attach_gain(wd: Path, od: Path, case_path: str, outline: str, route: str,
                template: str | None, pdf: str | None) -> tuple[str | None, dict]:
    args = [
        str(HERE / "gain_audit.py"), "--case", case_path, "--workdir", str(wd),
        "--output-dir", str(od), "--outline", outline, "--route", route,
    ]
    if template:
        args += ["--template", template]
    if pdf:
        args += ["--final-pdf", pdf]
    res = run_cmd(args, label="gain_audit")
    gp = od / "gain_report.json"
    return (str(gp) if gp.is_file() else None), res


def _case_path(args: argparse.Namespace, wd: Path) -> str:
    return str(Path(args.input)) if args.input else "/input/case.json"


def cmd_prepare(args: argparse.Namespace) -> int:
    wd = Path(args.workdir)
    od = Path(args.output_dir)
    wd.mkdir(parents=True, exist_ok=True)
    od.mkdir(parents=True, exist_ok=True)
    case_path = _case_path(args, wd)
    case = load_json(case_path, {}) or {}
    log: list[dict] = []
    intake = run_cmd([str(HERE / "intake.py"), "--input", case_path, "--workdir", str(wd),
                      "--output-dir", str(od)], label="intake")
    log.append(intake)
    parsed = load_json(wd / "case-parsed.json", {}) or {}
    route = resolve_route(args.route, parsed, None)
    if not parsed:
        skeleton_for_state(od, wd, case, parsed, route, "failed",
                           ["intake failed: %s" % (intake.get("stderr") or intake.get("stdout"))[:500]])
        print(json.dumps({"ok": False, "stage": "prepare", "error": "intake failed", "log": log[-1]}, ensure_ascii=False, indent=2))
        return 1
    # edit route: create the final-outline / inventory skeleton for the author.
    starting = resolve_starting_deck(parsed)
    if route == "edit" and starting:
        inspect = run_cmd([
            str(HERE / "inspect_deck.py"), "--deck", starting,
            "--out", str(wd / "deck_inventory.json"), "--brief", str(wd / "deck_brief.md"),
            "--outline", str(wd / "final_outline.json"), "--workdir", str(wd),
        ], label="inspect_deck")
        log.append(inspect)
        # Edit route with no target template: analyze the starting deck as the
        # inherited template so rule maps / font-color-layout mappings are real.
        if not (wd / "template_manifest.json").is_file():
            am = run_cmd([str(HERE / "analyze_template.py"), starting,
                          "--out", str(wd / "template_manifest.json")], label="analyze_template")
            log.append(am)
    # auto-outline + evidence candidates (for edit only evidence candidates are written).
    auto = run_cmd([
        str(HERE / "auto_outline.py"), "--workdir", str(wd), "--case", case_path,
        "--route", route,
        "--out", str(wd / "auto_outline.json"),
        "--evidence-out", str(wd / "evidence_candidates.json"),
    ], label="auto_outline")
    log.append(auto)
    write_skeleton(od, wd, case, parsed, route)
    target = (parsed.get("constraints") or {}).get("target_slides") or (parsed.get("constraints") or {}).get("max_slides")
    deck_hint = None
    if route == "edit":
        deck_hint = "edit work/final_outline.json if needed; author work/ops.json, then run: run.py deliver --route edit"
    else:
        deck_hint = ("read work/case_brief.md, template_brief.md, auto_outline.json and evidence_candidates.json; "
                     "write work/outline.json (you may start from auto_outline.json), then run: run.py deliver")
    summary = {
        "ok": True, "stage": "prepare", "case_id": case.get("case_id") or parsed.get("case_id"),
        "route": route, "target_slides": target,
        "template": resolve_template(parsed),
        "starting_deck": starting,
        "artifacts": {
            "case_brief": str(wd / "case_brief.md"),
            "template_brief": str(wd / "template_brief.md"),
            "materials_index": str(wd / "materials_index.json"),
            "auto_outline": str(wd / "auto_outline.json") if (wd / "auto_outline.json").is_file() else None,
            "evidence_candidates": str(wd / "evidence_candidates.json") if (wd / "evidence_candidates.json").is_file() else None,
            "final_outline": str(wd / "final_outline.json") if (wd / "final_outline.json").is_file() else None,
            "result_skeleton": str(od / "result.json"),
        },
        "next": deck_hint,
        "log": [{"label": x.get("label"), "ok": x.get("ok"), "returncode": x.get("returncode")} for x in log],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


def cmd_deliver(args: argparse.Namespace) -> int:
    wd = Path(args.workdir)
    od = Path(args.output_dir)
    od.mkdir(parents=True, exist_ok=True)
    case_path = _case_path(args, wd)
    case = load_json(case_path, {}) or {}
    parsed = load_json(wd / "case-parsed.json", {}) or {}
    if not parsed:
        skeleton_for_state(od, wd, case, {}, args.route, "failed", ["case not prepared; run prepare first"])
        print(json.dumps({"ok": False, "error": "case not prepared; run run.py prepare first"}, ensure_ascii=False, indent=2))
        return 1
    route = resolve_route(args.route, parsed, resolve_starting_deck(parsed, getattr(args, "starting_deck", None)))
    template = resolve_template(parsed, explicit=args.template)
    starting = resolve_starting_deck(parsed, getattr(args, "starting_deck", None))
    steps: list[dict] = []
    lint_notes: list[str] = []
    deck = od / "deck.pptx"
    outline_path: Path | None = None
    build: dict | None = None
    if route == "edit":
        ops = Path(args.ops) if args.ops else (wd / "ops.json")
        if not starting:
            skeleton_for_state(od, wd, case, parsed, route, "failed", ["edit route but no readable starting deck was found"])
            print(json.dumps({"ok": False, "error": "edit route but no readable starting deck", "route": route}, ensure_ascii=False, indent=2))
            return 1
        if not ops.is_file():
            skeleton_for_state(od, wd, case, parsed, route, "partial",
                               ["edit route requires %s; no deck was produced" % ops],
                               {"route": route})
            print(json.dumps({"ok": False, "error": "missing ops.json for edit route", "ops": str(ops),
                              "hint": "author /app/work/ops.json (see references/edit-operations.md) and rerun"},
                             ensure_ascii=False, indent=2))
            return 1
        build = run_cmd([
            str(HERE / "edit_deck.py"), "--deck", starting, "--ops", str(ops),
            "--out", str(deck), "--report", str(wd / "edit_report.json"),
            "--workdir", str(wd), "--input-dir", resolve_input_dir(parsed, case_path),
        ], label="edit_deck")
        steps.append(build)
        if not build.get("ok") or not deck.is_file():
            skeleton_for_state(od, wd, case, parsed, route, "failed",
                               ["edit_deck failed: %s" % (build.get("stderr") or build.get("stdout"))[:700]],
                               {"route": route})
            print(json.dumps({"ok": False, "stage": "edit", "build": build}, ensure_ascii=False, indent=2))
            return 1
        for cand in (Path(args.outline) if args.outline else None, wd / "final_outline.json", wd / "outline_from_deck.json", wd / "outline.json"):
            if cand and cand.is_file():
                outline_path = cand
                break
        if not outline_path:
            skeleton_for_state(od, wd, case, parsed, route, "partial",
                               ["edit deck built but no final_outline/outline_from_deck for verification"],
                               {"route": route, "editable_pptx": str(deck)})
            print(json.dumps({"ok": False, "error": "edit deck built but no outline for verification"}, ensure_ascii=False, indent=2))
            return 1
    else:
        # generate / adapt: choose or draft the outline
        explicit_outline = Path(args.outline) if args.outline else None
        candidates = [explicit_outline] if explicit_outline else [
            wd / "outline.json", wd / "auto_outline.json",
        ]
        outline_path = next((p for p in candidates if p and p.is_file()), None)
        if not outline_path:
            skeleton_for_state(od, wd, case, parsed, route, "partial",
                               ["no outline.json or auto_outline.json; run prepare and author work/outline.json"],
                               {"route": route})
            print(json.dumps({"ok": False, "error": "no outline found; author work/outline.json first",
                              "candidates": [str(p) for p in candidates]}, ensure_ascii=False, indent=2))
            return 1
        outline = load_json(outline_path, {}) or {}
        auto = load_json(wd / "auto_outline.json", {}) or {}
        linted, lint_notes = lint_outline(outline, auto, route)
        auto_direct = outline_path.name == "auto_outline.json"
        if auto_direct and not any("auto_outline" in str(x).lower() for x in lint_notes):
            lint_notes = list(lint_notes) + [
                "auto_outline.json used directly: verify that its generic draft claims/bullets/notes were authored."
            ]
        # Always rewrite content_lint.json so a previous run's notes never leak
        # into the new result; the normalized outline is what actually gets built.
        write_json(wd / "content_lint.json", {"generated_at": now_utc(), "notes": lint_notes})
        if lint_notes:
            write_json(wd / "outline.normalized.json", linted)
            outline_path = wd / "outline.normalized.json"
        else:
            try:
                (wd / "outline.normalized.json").unlink()
            except FileNotFoundError:
                pass
        # auto-outline used directly: keep a warning but allow build so a complete
        # low-quality result still exists if the agent runs out of budget.
        build_args = [
            str(HERE / "build_deck.py"), "--outline", str(outline_path),
            "--out", str(deck), "--report", str(wd / "assembly_report.json"),
            "--workdir", str(wd), "--manifest", str(wd / "template_manifest.json"),
        ]
        if template:
            build_args += ["--template", template]
        build = run_cmd(build_args, label="build_deck")
        steps.append(build)
        if not build.get("ok") or not deck.is_file():
            skeleton_for_state(od, wd, case, parsed, route, "failed",
                               ["build_deck failed: %s" % (build.get("stderr") or build.get("stdout"))[:700]],
                               {"route": route, "outline": str(outline_path)})
            print(json.dumps({"ok": False, "stage": "build", "build": build, "lint": lint_notes}, ensure_ascii=False, indent=2))
            return 1
        for cand in (wd / "built_outline.json", outline_path):
            if cand and cand.is_file():
                outline_path = cand
                break
    # render (provided PDF, existing, or soffice if available)
    pdf, render_res = render_deck(od, deck, explicit_pdf=getattr(args, "pdf", None),
                                  no_pdf=bool(getattr(args, "no_pdf", False)))
    steps.append(render_res if isinstance(render_res, dict) else {"label": "render", "ok": bool(pdf)})
    # finalize/compact
    fin = run_finalize(wd, od, case_path, str(outline_path), deck, route, pdf)
    steps.append(fin)
    if not fin.get("ok"):
        # finalize is the contract writer; keep going only if it still produced a result
        pass
    # same-run gain baseline (best-effort, standard on by default only when asked)
    gain_path = None
    gain_res = None
    if getattr(args, "gain", False) and not getattr(args, "no_gain", False):
        gain_path, gain_res = attach_gain(wd, od, case_path, str(outline_path), route, template, pdf)
        steps.append(gain_res)
    comp = compact_and_check(wd, od, case_path, str(outline_path), route, gain_path)
    steps.extend([comp.get("compact"), comp.get("check")])
    result = load_json(od / "result.json", {}) or {}
    status = result.get("status") or "unknown"
    summary = {
        "ok": bool(deck.is_file() and result),
        "stage": "deliver", "case_id": case.get("case_id") or parsed.get("case_id"),
        "route": route, "deck": str(deck), "pdf": pdf,
        "status": status,
        "blocking_reasons": result.get("status_reasons") or [],
        "warnings": result.get("warnings") or [],
        "content_lint": lint_notes,
        "result": str(od / "result.json"),
        "full_result": str(od / "result_full.json"),
        "gain": str(gain_path) if gain_path else None,
        "steps": [{"label": s.get("label"), "ok": s.get("ok"), "returncode": s.get("returncode")} for s in steps if isinstance(s, dict)],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if summary["ok"] else 1


def cmd_finalize(args: argparse.Namespace) -> int:
    wd = Path(args.workdir)
    od = Path(args.output_dir)
    case_path = _case_path(args, wd)
    case = load_json(case_path, {}) or {}
    parsed = load_json(wd / "case-parsed.json", {}) or {}
    route = resolve_route(args.route, parsed, resolve_starting_deck(parsed, getattr(args, "starting_deck", None)))
    deck = Path(args.deck) if args.deck else (od / "deck.pptx")
    if not deck.is_file():
        skeleton_for_state(od, wd, case, parsed, route, "failed", ["deck not found: %s" % deck])
        print(json.dumps({"ok": False, "error": "deck not found", "deck": str(deck)}, ensure_ascii=False, indent=2))
        return 1
    outline_path = None
    for cand in (Path(args.outline) if args.outline else None,
                 wd / "built_outline.json", wd / "final_outline.json", wd / "outline.json",
                 wd / "outline.normalized.json", wd / "outline_from_deck.json"):
        if cand and cand.is_file():
            outline_path = cand
            break
    if not outline_path:
        skeleton_for_state(od, wd, case, parsed, route, "partial", ["no outline found for finalize"],
                           {"route": route, "deck": str(deck)})
        print(json.dumps({"ok": False, "error": "no outline found for finalize"}, ensure_ascii=False, indent=2))
        return 1
    pdf = find_pdf(od, getattr(args, "pdf", None))
    if not pdf and not getattr(args, "no_pdf", False):
        pdf, render_res = render_deck(od, deck, explicit_pdf=getattr(args, "pdf", None), no_pdf=False)
    fin = run_finalize(wd, od, case_path, str(outline_path), deck, route, pdf)
    gain_path = None
    if getattr(args, "gain", False) and not getattr(args, "no_gain", False):
        gain_path, _ = attach_gain(wd, od, case_path, str(outline_path), route,
                                   resolve_template(parsed), pdf)
    comp = compact_and_check(wd, od, case_path, str(outline_path), route, gain_path)
    result = load_json(od / "result.json", {}) or {}
    out = {"ok": bool(result), "stage": "finalize", "status": result.get("status"),
           "result": str(od / "result.json"), "pdf": pdf,
           "steps": [{"label": s.get("label"), "ok": s.get("ok")} for s in
                     [fin, comp.get("compact"), comp.get("check")] if isinstance(s, dict)]}
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0 if result else 1


def cmd_gain(args: argparse.Namespace) -> int:
    wd = Path(args.workdir)
    od = Path(args.output_dir)
    case_path = _case_path(args, wd)
    parsed = load_json(wd / "case-parsed.json", {}) or {}
    route = resolve_route(args.route, parsed, None)
    outline = None
    for cand in (Path(args.outline) if args.outline else None,
                 wd / "built_outline.json", wd / "outline.json", wd / "final_outline.json",
                 wd / "outline.normalized.json"):
        if cand and cand.is_file():
            outline = str(cand)
            break
    if not outline:
        print(json.dumps({"ok": False, "error": "no outline for gain comparison"}, ensure_ascii=False, indent=2))
        return 1
    template = resolve_template(parsed, explicit=getattr(args, "template", None))
    pdf = find_pdf(od, getattr(args, "pdf", None))
    gp, res = attach_gain(wd, od, case_path, outline, route, template, pdf)
    if gp and (od / "result.json").is_file():
        # re-run compact with gain so result.json carries the summary
        full = od / "result_full.json"
        if full.is_file():
            comp = run_cmd([
                str(HERE / "compact_result.py"), "--case", case_path, "--workdir", str(wd),
                "--output-dir", str(od), "--outline", outline, "--full-result", str(full),
                "--route", route, "--gain-report", gp,
            ], label="compact_result")
            res2 = comp
        else:
            res2 = None
    else:
        res2 = None
    print(json.dumps({"ok": bool(gp), "gain_report": gp, "steps": [
        {"label": x.get("label"), "ok": x.get("ok"), "returncode": x.get("returncode")}
        for x in [res, res2] if isinstance(x, dict)
    ], "error": None if gp else (res.get("stderr") or res.get("stdout"))[-1200:]}, ensure_ascii=False, indent=2))
    return 0 if gp else 1


def cmd_selfcheck(args: argparse.Namespace) -> int:
    import importlib
    checks = {}
    for mod in ("pptx", "lxml", "PIL"):
        try:
            importlib.import_module(mod)
            checks[mod] = "ok"
        except Exception as exc:
            checks[mod] = "missing: %s" % exc
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        for cand in ("/usr/bin/soffice", "/opt/libreoffice/program/soffice",
                     r"C:\Program Files\LibreOffice\program\soffice.exe"):
            if Path(cand).is_file():
                soffice = cand
                break
    checks["renderer"] = soffice or "not found (provide a PDF via --pdf or office_convert)"
    checks["python"] = sys.version.split()[0]
    checks["skill_root"] = str(HERE.parent)
    ok = all(not str(v).startswith("missing") for k, v in checks.items() if k in ("pptx", "lxml", "PIL"))
    print(json.dumps({"ok": ok, "checks": checks}, ensure_ascii=False, indent=2))
    return 0 if ok else 1


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("prepare")
    p.add_argument("--input", default="/input/case.json")
    p.add_argument("--workdir", default="/app/work")
    p.add_argument("--output-dir", default="/app/output")
    p.add_argument("--route", default="auto")
    p.set_defaults(func=cmd_prepare)
    d = sub.add_parser("deliver")
    d.add_argument("--input", default="/input/case.json")
    d.add_argument("--workdir", default="/app/work")
    d.add_argument("--output-dir", default="/app/output")
    d.add_argument("--route", default="auto")
    d.add_argument("--outline", default=None)
    d.add_argument("--ops", default=None)
    d.add_argument("--template", default=None)
    d.add_argument("--starting-deck", default=None)
    d.add_argument("--pdf", default=None)
    d.add_argument("--no-pdf", action="store_true")
    d.add_argument("--gain", action="store_true", help="run the same-run baseline gain comparison")
    d.add_argument("--no-gain", action="store_true")
    d.set_defaults(func=cmd_deliver)
    f = sub.add_parser("finalize")
    f.add_argument("--input", default="/input/case.json")
    f.add_argument("--workdir", default="/app/work")
    f.add_argument("--output-dir", default="/app/output")
    f.add_argument("--route", default="auto")
    f.add_argument("--deck", default=None)
    f.add_argument("--outline", default=None)
    f.add_argument("--pdf", default=None)
    f.add_argument("--no-pdf", action="store_true")
    f.add_argument("--starting-deck", default=None)
    f.add_argument("--gain", action="store_true")
    f.add_argument("--no-gain", action="store_true")
    f.set_defaults(func=cmd_finalize)
    g = sub.add_parser("gain")
    g.add_argument("--input", default="/input/case.json")
    g.add_argument("--workdir", default="/app/work")
    g.add_argument("--output-dir", default="/app/output")
    g.add_argument("--route", default="auto")
    g.add_argument("--outline", default=None)
    g.add_argument("--template", default=None)
    g.add_argument("--pdf", default=None)
    g.set_defaults(func=cmd_gain)
    s = sub.add_parser("selfcheck")
    s.set_defaults(func=cmd_selfcheck)
    args = ap.parse_args()
    try:
        return int(args.func(args))
    except Exception as exc:
        print(json.dumps({"ok": False, "error": str(exc), "stage": getattr(args, "cmd", "run")}, ensure_ascii=False, indent=2))
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
