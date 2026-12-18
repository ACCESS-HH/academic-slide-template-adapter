#!/usr/bin/env python3
"""Same-run baseline comparison for the "use gain" rubric evidence.

Builds a deterministic paragraph-dump baseline with the same target template,
same builder and same renderer (when available), then compares structural
properties against the final deck.  It is explicitly not the platform's base
Agent; the official A/B is run by the platform.  No official score is claimed.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
GENERIC_TITLES = {
    "introduction", "background", "method", "methods", "methodology", "results",
    "result", "experiments", "discussion", "conclusion", "conclusions", "summary",
    "overview", "agenda", "outline", "limitations", "limitation", "future work",
    "takeaways", "title", "content", "background", "方法", "结果", "讨论", "结论", "总结",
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


def run_cmd(args: list[str], label: str) -> dict:
    try:
        proc = subprocess.run([sys.executable or "python3", *args], capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=480)
        return {"label": label, "ok": proc.returncode == 0, "returncode": proc.returncode,
                "stdout": proc.stdout[-3000:], "stderr": proc.stderr[-3000:]}
    except Exception as exc:
        return {"label": label, "ok": False, "returncode": -1, "stdout": "", "stderr": str(exc)}


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def paragraphs_from_materials(wd: Path, limit: int = 18) -> list[dict]:
    m = load_json(wd / "materials_index.json", {}) or {}
    out: list[dict] = []
    for it in m.get("items") or []:
        if not isinstance(it, dict) or it.get("kind") in ("presentation", "image", "json", "config_or_metadata"):
            continue
        pages = it.get("pages") or []
        text_parts: list[tuple[str, int | None]] = []
        sections = it.get("sections") or []
        if sections:
            for sec in sections:
                if not isinstance(sec, dict):
                    continue
                heading = norm(str(sec.get("heading") or ""))
                if re.match(r"^(references|acknowledg|bibliography|appendix)", heading, re.I):
                    continue
                txt = norm(str(sec.get("text") or ""))
                if heading and txt.lower().startswith(heading.lower()):
                    txt = txt[len(heading):].lstrip()
                for para in re.split(r"\n\s*\n", txt):
                    para = norm(para)
                    if len(para) >= 90:
                        text_parts.append((para, None))
        if not text_parts:
            for p in pages:
                if not isinstance(p, dict):
                    continue
                txt = norm(str(p.get("text") or ""))
                if not txt:
                    continue
                for para in re.split(r"\n\s*\n", txt):
                    para = norm(para)
                    if len(para) >= 90:
                        text_parts.append((para, p.get("page")))
        for para, page in text_parts:
            if len(out) >= limit:
                break
            out.append({"text": para, "page": page})
        if len(out) >= limit:
            break
    return out


def baseline_title(para: str, idx: int) -> str:
    t = norm(para)
    # strip a leading section number/heading fragment, then take the first clause
    t = re.sub(r"^\d+(?:\.\d+)*\s+[A-Z][A-Za-z0-9 ,&/+\-]{1,60}\s+", "", t)
    t = re.split(r"(?<=[.!?])\s+", t)[0]
    t = shorten(t, 58)
    return t or "Source paragraph %s" % idx


def shorten(text: str, limit: int) -> str:
    text = norm(text)
    if len(text) <= limit:
        return text.rstrip(".,;:")
    cut = text[:limit]
    if " " in cut:
        cut = cut[:cut.rfind(" ")]
    return cut.rstrip(".,;:") + "…"


def split_bullets(para: str, max_chars: int = 360) -> list[str]:
    sents = re.split(r"(?<=[.!?])\s+", norm(para))
    bullets = []
    used = 0
    for s in sents:
        s = s.strip()
        if not s:
            continue
        if used + len(s) > max_chars and bullets:
            break
        bullets.append(s)
        used += len(s)
        if len(bullets) >= 4:
            break
    return bullets or [shorten(para, max_chars)]


def build_baseline_outline(wd: Path, template: str | None, title: str) -> dict | None:
    paras = paragraphs_from_materials(wd)
    if not paras:
        return None
    slides = []
    for i, p in enumerate(paras, 1):
        slides.append({
            "index": i,
            "role": "content",
            "layout_hint": "content",
            "title": baseline_title(p["text"], i),
            "claim": "",
            "bullets": [{"text": b, "level": 0} for b in split_bullets(p["text"])],
            "figures": [], "tables": [], "charts": [], "evidence": [],
            "notes": "",
            "semantic_role": "content",
            "_baseline": True,
        })
    return {
        "schema_version": "baseline-outline/v1",
        "generated_at": now_utc(),
        "case_id": "baseline",
        "meta": {
            "title": "Paragraph-dump baseline: %s" % title,
            "target_slides": len(slides),
            "max_slides": len(slides),
            "template": template,
            "auto_generated": True,
        },
        "slides": slides,
        "decisions": [{"action": "paragraph_dump", "item": "source text", "reason": "deterministic naive baseline; no claims, evidence, notes, tables or charts"}],
        "open_issues": ["Deterministic paragraph-dump proxy; not the platform base Agent."],
    }


def count_text(slides: list[dict]) -> tuple[int, int, int, int]:
    action = evidence = notes = notes_chars = 0
    for s in slides:
        title = str(s.get("title") or "").strip()
        claim = str(s.get("claim") or "").strip()
        if title and claim and title.lower() not in GENERIC_TITLES:
            action += 1
        if s.get("evidence"):
            evidence += 1
        n = str(s.get("notes") or "").strip()
        if n:
            notes += 1
            notes_chars += len(n)
    return action, evidence, notes, notes_chars


def over_budget(slides: list[dict]) -> int:
    count = 0
    for s in slides:
        bullets = s.get("bullets") or []
        texts = [str(x.get("text") if isinstance(x, dict) else x) for x in bullets]
        if len(texts) > 5 or sum(len(x) for x in texts) > 420:
            count += 1
    return count


def visual_count(slides: list[dict]) -> int:
    n = 0
    for s in slides:
        n += len(s.get("figures") or []) + len(s.get("tables") or []) + len(s.get("charts") or [])
    return n


def find_overflow_slides(consistency: dict) -> list[int]:
    out = set()
    for f in consistency.get("findings") or []:
        if not isinstance(f, dict):
            continue
        code = str(f.get("code") or f.get("id") or "").upper()
        if "OVERFLOW" in code and f.get("slide") is not None:
            out.add(int(f.get("slide")))
    for s in consistency.get("layout_sequence") or []:
        if isinstance(s, dict) and s.get("fit", {}).get("needs_split"):
            out.add(int(s.get("slide")))
    return sorted(out)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--workdir", default="/app/work")
    ap.add_argument("--output-dir", default="/app/output")
    ap.add_argument("--outline", default=None)
    ap.add_argument("--route", default=None)
    ap.add_argument("--template", default=None)
    ap.add_argument("--final-pdf", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    wd = Path(args.workdir)
    od = Path(args.output_dir)
    parsed = load_json(wd / "case-parsed.json", {}) or {}
    case = load_json(args.case, {}) or {}
    manifest = load_json(wd / "template_manifest.json", {}) or {}
    consistency = load_json(od / "consistency_scan.json", {}) or {}
    outline_path = Path(args.outline) if args.outline else None
    if not outline_path or not outline_path.is_file():
        for cand in (wd / "built_outline.json", wd / "outline.json", wd / "final_outline.json", wd / "outline.normalized.json"):
            if cand.is_file():
                outline_path = cand
                break
    outline = load_json(outline_path, {}) or {}
    final_slides = outline.get("slides") or []
    if not final_slides:
        print(json.dumps({"ok": False, "error": "final outline has no slides for gain comparison"}, ensure_ascii=False, indent=2))
        return 1
    constraints = parsed.get("constraints") or {}
    target = constraints.get("target_slides")
    max_s = constraints.get("max_slides")
    min_s = constraints.get("min_slides")
    final_count = len(final_slides)
    fa, fe, fn, fnc = count_text(final_slides)
    template = args.template or ((parsed.get("template_manifest") or {}).get("template", {}).get("path") if isinstance(parsed.get("template_manifest"), dict) else None) or ((manifest.get("template") or {}).get("path"))
    title = (outline.get("meta") or {}).get("title") or case.get("case_id") or "presentation"
    baseline_outline = build_baseline_outline(wd, template, title)
    if not baseline_outline:
        report = {
            "schema": "gain-report/v1", "generated_at": now_utc(), "case_id": case.get("case_id") or parsed.get("case_id"),
            "status": "skipped", "kind": "same-run deterministic paragraph-dump baseline",
            "reason": "no readable paragraphs found in materials_index for a baseline",
            "official_score": None,
        }
        gp = Path(args.out) if args.out else od / "gain_report.json"
        write_json(gp, report)
        print(json.dumps({"ok": True, "status": "skipped", "gain_report": str(gp), "reason": report["reason"]}, ensure_ascii=False, indent=2))
        return 0
    bwd = wd / "gain_work"
    bwd.mkdir(parents=True, exist_ok=True)
    b_outline_path = bwd / "baseline_outline.json"
    b_deck_path = bwd / "baseline.pptx"
    write_json(b_outline_path, baseline_outline)
    b_slides = baseline_outline["slides"]
    b_count = len(b_slides)
    ba, be, bn, bnc = count_text(b_slides)
    b_over = over_budget(b_slides)
    # build the baseline with the same builder/template
    build_args = [
        str(HERE / "build_deck.py"), "--outline", str(b_outline_path), "--out", str(b_deck_path),
        "--report", str(bwd / "baseline_assembly_report.json"), "--workdir", str(bwd),
        "--manifest", str(wd / "template_manifest.json"),
        "--target-slides", str(b_count), "--max-slides", str(b_count),
    ]
    if template and Path(template).is_file():
        build_args += ["--template", template]
    build = run_cmd(build_args, "build_baseline")
    # optional baseline render, same renderer as final
    b_pdf = None
    if build.get("ok") and b_deck_path.is_file():
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            for cand in ("/usr/bin/soffice", "/opt/libreoffice/program/soffice",
                         r"C:\Program Files\LibreOffice\program\soffice.exe"):
                if Path(cand).is_file():
                    soffice = cand
                    break
        if soffice:
            r = run_cmd([str(HERE / "render_preview.py"), "--pptx", str(b_deck_path),
                         "--outdir", str(bwd / "baseline_render")], "render_baseline")
            for cand in (bwd / "baseline_render" / "deck.pdf", bwd / "baseline_render" / "baseline.pdf"):
                if cand.is_file():
                    b_pdf = str(cand)
                    break
    # baseline consistency audit for overflow estimates
    b_check = None
    if build.get("ok") and b_deck_path.is_file():
        chk_args = [str(HERE / "check_deck.py"), str(b_deck_path), "--out", str(bwd / "baseline_consistency.json"),
                    "--manifest", str(wd / "template_manifest.json")]
        if template and Path(template).is_file():
            chk_args += ["--template", template]
        if b_pdf:
            chk_args += ["--pdf", b_pdf]
        b_check = run_cmd(chk_args, "check_baseline")
    b_consistency = load_json(bwd / "baseline_consistency.json", {}) or {}
    b_overflow = find_overflow_slides(b_consistency)
    f_overflow = find_overflow_slides(consistency)
    final_visuals = visual_count(final_slides)
    baseline_visuals = 0
    # structural comparisons
    def cmp(name: str, final: Any, baseline: Any, discriminates: bool, note: str) -> dict:
        delta = None
        if isinstance(final, (int, float)) and isinstance(baseline, (int, float)):
            delta = round(final - baseline, 2)
        return {"final": final, "baseline": baseline, "delta": delta,
                "discriminates": discriminates, "note": note}
    comparisons = {
        "slides": cmp("slides", final_count, b_count, True, "final vs paragraph-dump slide count; target=%s max=%s min=%s" % (target, max_s, min_s)),
        "slides_over_constraint": cmp("slides_over_constraint",
                                      max(0, final_count - int(max_s or target)) if (max_s or target) else 0,
                                      max(0, b_count - int(max_s or target)) if (max_s or target) else 0,
                                      True, "pages outside the task slide constraint"),
        "action_title_pages": cmp("action_title_pages", fa, ba, True, "slides with a claim-bearing, non-generic title"),
        "evidence_pages": cmp("evidence_pages", fe, be, True, "slides carrying at least one evidence item"),
        "notes_pages": cmp("notes_pages", fn, bn, True, "slides carrying speaker notes"),
        "notes_chars": cmp("notes_chars", fnc, bnc, True, "total speaker-notes characters"),
        "visual_count": cmp("visual_count", final_visuals, baseline_visuals, True, "original figures + native tables/charts"),
        "estimated_overflow_pages": cmp("estimated_overflow_pages", len(f_overflow), len(b_overflow), True, "pages flagged by the same overflow estimator"),
        "page_text_over_budget_pages": cmp("page_text_over_budget_pages", over_budget(final_slides), b_over, True, "pages over 5 bullets or 420 body characters"),
    }
    final_render = load_json(od / "render" / "render-report.json", {}) or {}
    report = {
        "schema": "gain-report/v1",
        "generated_at": now_utc(),
        "case_id": case.get("case_id") or parsed.get("case_id"),
        "route": args.route or outline.get("meta", {}).get("route") or (parsed.get("route_hint")),
        "status": "ok" if build.get("ok") else "baseline_build_failed",
        "kind": "same-run deterministic paragraph-dump baseline",
        "official_score": None,
        "baseline": {
            "path": str(b_deck_path) if b_deck_path.is_file() else None,
            "outline": str(b_outline_path),
            "pdf": b_pdf,
            "method": "one slide per source paragraph, raw paragraph text split into bullets; no claims, evidence, notes, tables, charts or figures; same target template and builder where available",
            "build_ok": bool(build.get("ok")),
            "build_error": None if build.get("ok") else (build.get("stderr") or build.get("stdout"))[-800:],
            "template": template,
            "render_ok": bool(b_pdf),
        },
        "final": {
            "outline": str(outline_path),
            "slides": final_count,
            "target_slides": target,
            "max_slides": max_s,
            "min_slides": min_s,
            "template_preserved": (consistency.get("template_inheritance") or {}).get("template_preserved"),
            "render_ok": bool(final_render.get("render_status") in ("ok", "ok_with_issues")),
            "notes_est_min": (load_json(od / "result.json", {}) or {}).get("requirements", {}).get("notes_est_min"),
        },
        "comparison": comparisons,
        "discriminates": {
            k: v["discriminates"] and (v["final"] != v["baseline"])
            for k, v in comparisons.items()
        },
        "not_claimed": [
            "page aesthetics or scientific quality",
            "return-to-work rounds",
            "the platform base Agent vs Skill Agent comparison",
            "any official or hidden-case score",
        ],
        "notes": [
            "Same-run deterministic proxy, not the platform base Agent.",
            "Official quality/gain is adjudicated by the platform's fixed-case base-vs-skill comparison and whiteboard review.",
            "Metrics are structural and reproducible from the packaged scripts; see gain_work/baseline_outline.json and gain_work/baseline.pptx in the work directory.",
        ],
    }
    gp = Path(args.out) if args.out else od / "gain_report.json"
    write_json(gp, report)
    print(json.dumps({
        "ok": True, "status": report["status"], "gain_report": str(gp),
        "final_slides": final_count, "baseline_slides": b_count,
        "discriminates": [k for k, v in report["discriminates"].items() if v],
        "baseline_build_ok": report["baseline"]["build_ok"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

