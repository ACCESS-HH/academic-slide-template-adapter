#!/usr/bin/env python3
"""Assemble the final result.json and the reproducibility artifacts.

Typical call (after building/editing and rendering a preview):
  python finalize_result.py --deck /app/output/deck.pptx \
      --outline /app/work/built_outline.json \
      --render-report /app/output/render/render-report.json \
      --workdir /app/work --output-dir /app/output

The script re-runs the deck verifier when it is available, maps every
output_contract field from case.json, writes the evidence map, speaker notes,
page gold standard, change log, version record and run log, and mirrors the
contract fields at the top level and under `output_contract`.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402
import page_diff as PD  # noqa: E402
import pptx_common as P  # noqa: E402
try:
    import check_deck as CD  # noqa: E402
except Exception:
    CD = None  # type: ignore

try:
    from pptx import Presentation  # type: ignore
except Exception:
    Presentation = None  # type: ignore

DEFAULT_FIELDS = [
    "presentation", "slide_evidence_map", "speaker_notes", "rendered_preview",
    "narrative_summary", "sources", "uncertainty", "changes", "decisions",
    "version_records", "template_manifest", "layout_mapping",
    "template_inheritance", "consistency_scan", "font_audit",
    "image_audit", "page_deviations",
]


def _load(path: str | Path | None) -> Any:
    if not path:
        return None
    try:
        return C.load_json(path)
    except Exception:
        return None


def _find_deck(args: argparse.Namespace, outdir: Path, case_id: str | None) -> Path | None:
    if args.deck:
        p = Path(args.deck)
        return p if p.is_file() else None
    names = ["deck.pptx", "presentation.pptx", "slides.pptx"]
    if case_id:
        names.insert(1, "%s.pptx" % case_id)
    for n in names:
        p = outdir / n
        if p.is_file():
            return p
    cands = [p for p in outdir.glob("*.pptx") if p.is_file()]
    if cands:
        return max(cands, key=lambda p: p.stat().st_mtime)
    return None


def _find_outline(args: argparse.Namespace, workdir: Path, route: str) -> Path | None:
    if args.outline:
        p = Path(args.outline)
        return p if p.is_file() else None
    names = ["final_outline.json", "outline.json", "built_outline.json", "outline_from_deck.json"] if route.startswith("edit") else \
            ["built_outline.json", "outline.json", "final_outline.json", "outline_from_deck.json"]
    for n in names:
        p = workdir / n
        if p.is_file():
            return p
    return None


def _norm_slide(s: dict[str, Any]) -> dict[str, Any]:
    title = str(s.get("title") or "").strip()
    claim = str(s.get("claim") or s.get("message") or title).strip()
    bullets = []
    for b in s.get("bullets") or []:
        if isinstance(b, str):
            bullets.append({"text": b, "level": 0})
        elif isinstance(b, dict):
            bullets.append({"text": str(b.get("text") or b.get("content") or ""), "level": int(b.get("level", 0) or 0)})
    evidence = s.get("evidence") or []
    if isinstance(evidence, (str, dict)):
        evidence = [evidence]
    ev_norm = []
    for e in evidence if isinstance(evidence, list) else []:
        if isinstance(e, str):
            ev_norm.append({"type": "quote", "locator": e, "quote": ""})
        elif isinstance(e, dict):
            x = dict(e)
            x.setdefault("type", x.get("kind") or "quote")
            x["locator"] = x.get("locator") or x.get("loc") or x.get("location") or x.get("source") or ""
            x["quote"] = x.get("quote") or x.get("verbatim") or x.get("text") or ""
            ev_norm.append(x)
    figures = s.get("figures") or []
    tables = s.get("tables") or []
    charts = s.get("charts") or []
    if isinstance(figures, dict):
        figures = [figures]
    if isinstance(tables, dict):
        tables = [tables]
    if isinstance(charts, dict):
        charts = [charts]
    return {
        "title": title, "claim": claim, "role": str(s.get("role") or s.get("type") or ""),
        "bullets": bullets, "evidence": ev_norm, "figures": figures, "tables": tables,
        "charts": charts, "notes": str(s.get("notes") or ""), "qa": s.get("qa") or [],
    }


def _fallback_from_deck(analysis: dict[str, Any]) -> list[dict[str, Any]]:
    out = []
    for s in analysis.get("slides") or []:
        bullets = []
        for sh in s.get("shapes") or []:
            if "body" in str(sh.get("kind") or "") and sh.get("text"):
                for line in str(sh.get("text")).splitlines():
                    if line.strip():
                        bullets.append({"text": line.strip(), "level": 0})
        out.append({
            "title": s.get("title") or "", "claim": s.get("title") or "", "role": "",
            "bullets": bullets, "evidence": [], "figures": [], "tables": [],
            "notes": s.get("notes") or "", "qa": [],
            "derived_from_deck": True,
        })
    return out


def _fig_summary(fig: Any) -> dict[str, Any]:
    if isinstance(fig, str):
        fig = {"image": fig}
    if not isinstance(fig, dict):
        return {}
    img = fig.get("image") or fig.get("requested_image") or fig.get("path")
    return {
        "ref": fig.get("paper_ref") or fig.get("label") or fig.get("ref") or "",
        "caption": fig.get("caption") or fig.get("caption_note") or "",
        "source_loc": fig.get("source_loc") or fig.get("source") or fig.get("locator") or "",
        "page": fig.get("page"),
        "image": Path(str(img)).name if img else None,
        "missing": bool(fig.get("missing")),
    }


def _tab_summary(tab: Any) -> dict[str, Any]:
    if isinstance(tab, str):
        tab = {"csv": tab}
    if not isinstance(tab, dict):
        return {}
    csvp = tab.get("csv") or tab.get("path")
    return {
        "caption": tab.get("caption") or tab.get("caption_note") or "",
        "source_loc": tab.get("source_loc") or tab.get("source") or tab.get("locator") or "",
        "page": tab.get("page"),
        "csv": Path(str(csvp)).name if csvp else None,
        "rows": len(tab.get("rows") or tab.get("data") or []) if isinstance(tab.get("rows") or tab.get("data"), list) else tab.get("rows"),
        "missing": bool(tab.get("missing")),
    }


def _chart_summary(ch: Any) -> dict[str, Any]:
    if not isinstance(ch, dict):
        return {}
    return {
        "kind": ch.get("chart_kind") or ch.get("kind"),
        "title": ch.get("title") or "",
        "caption": ch.get("caption") or ch.get("caption_note") or "",
        "source_loc": ch.get("source_loc") or ch.get("source") or ch.get("locator") or "",
        "categories": len(ch.get("categories") or []),
        "series": [str(s.get("name") or "") for s in (ch.get("series") or []) if isinstance(s, dict)],
        "missing": bool(ch.get("missing")),
    }


def _build_page_map(analysis: dict[str, Any], slides: list[dict[str, Any]]) -> list[dict[str, Any]]:
    pages = []
    for i, s in enumerate(analysis.get("slides") or [], 1):
        o = slides[i - 1] if i - 1 < len(slides) else {}
        title = str(s.get("title") or o.get("title") or "").strip()
        claim = str(o.get("claim") or title).strip()
        ev = o.get("evidence") or []
        figures = o.get("figures") or []
        tables = o.get("tables") or []
        charts = o.get("charts") or []
        pic_count = sum(1 for sh in s.get("shapes") or []
                        if sh.get("kind") in ("picture", "picture-in-placeholder"))
        tab_count = sum(1 for sh in s.get("shapes") or [] if sh.get("kind") == "table")
        chart_count = sum(1 for sh in s.get("shapes") or [] if sh.get("kind") == "chart")
        notes = str(s.get("notes") or o.get("notes") or "").strip()
        page = {
            "slide": i, "page": i, "title": title, "claim": claim,
            "role": o.get("role") or ("title" if i == 1 else ""),
            "evidence": ev,
            "evidence_status": "present" if ev else "missing",
            "figures_used": [_fig_summary(f) for f in figures if not (isinstance(f, dict) and f.get("missing"))],
            "tables_used": [_tab_summary(t) for t in tables if not (isinstance(t, dict) and t.get("missing"))],
            "charts_used": [_chart_summary(c) for c in charts if not (isinstance(c, dict) and c.get("missing"))],
            "unplaced_or_unlisted": {
                "actual_pictures": pic_count, "actual_tables": tab_count, "actual_charts": chart_count,
                "outline_figures": sum(1 for f in figures if not (isinstance(f, dict) and f.get("missing"))),
                "outline_tables": sum(1 for t in tables if not (isinstance(t, dict) and t.get("missing"))),
                "outline_charts": sum(1 for c in charts if not (isinstance(c, dict) and c.get("missing"))),
            },
            "speaker_notes": notes, "notes_present": bool(notes),
        }
        if o.get("title") and C.norm_match(str(o.get("title"))) != C.norm_match(title):
            page["outline_title"] = o.get("title")
        pages.append(page)
    return pages


def _derive_narrative(outline_doc: dict[str, Any] | None, pages: list[dict[str, Any]]) -> dict[str, Any]:
    """Return the four-part spine, filling missing parts from slide roles/order.

    The agent should author the narrative.  If an adapt/edit outline only supplies
    slides, we still return a complete (and explicitly marked) derived summary
    instead of null/partial fields; the limitation entry says when none was
    supplied rather than inventing one.
    """
    out: dict[str, Any] = {}
    if isinstance(outline_doc, dict):
        n = outline_doc.get("narrative")
        if isinstance(n, dict):
            out.update({k: v for k, v in n.items() if v})
        for key in ("problem", "method", "results", "limitations"):
            if not out.get(key) and outline_doc.get(key):
                out[key] = outline_doc.get(key)
    derived = False

    def add(key: str, ps: list[dict[str, Any]]) -> None:
        nonlocal derived
        if out.get(key) or not ps:
            return
        text = " ".join(str(p.get("claim") or p.get("title") or "") for p in ps).strip()
        if not text:
            return
        out[key] = {"statement": text,
                    "evidence": [e for p in ps for e in (p.get("evidence") or [])]}
        derived = True

    buckets: dict[str, list[dict[str, Any]]] = {"problem": [], "method": [], "results": [], "limitations": []}
    for p in pages:
        r = str(p.get("role") or "").casefold()
        if r in ("problem", "motivation", "background"):
            bucket = "problem"
        elif r in ("method", "methodology", "architecture", "approach"):
            bucket = "method"
        elif r in ("result", "results", "figure", "table", "data"):
            bucket = "results"
        elif r in ("limitation", "limitations", "closing", "summary", "conclusion"):
            bucket = "limitations"
        else:
            continue
        buckets[bucket].append(p)
    for key, ps in buckets.items():
        add(key, ps)

    content = [p for p in pages[1:] if (p.get("claim") or p.get("title"))]
    if content:
        add("problem", [content[0]])
        if len(content) > 1:
            add("method", [content[1]])
        result_candidates = [p for p in content
                             if str(p.get("role") or "").casefold() in ("figure", "table", "result", "results", "data")]
        add("results", result_candidates or content[-1:])
    if not out.get("limitations"):
        out["limitations"] = {
            "statement": "No explicit limitations section was supplied by the outline; presenter-inferred limitations and source uncertainties are recorded in uncertainty.",
            "evidence": [],
        }
        derived = True
    if derived:
        out["derived_from_slides"] = True
    return out


def _collect_sources(case_parsed: Any, materials_index: Any, prev_result: Any,
                     deck: Path | None, edit_report: Any) -> list[dict[str, Any]]:
    sources = []
    seen = set()
    def add(path: Any, role: str = "", sha: str | None = None, kind: str = "") -> None:
        if not path:
            return
        p = str(Path(str(path)))
        if p in seen:
            return
        seen.add(p)
        if not sha and Path(p).is_file():
            try:
                sha = C.sha256_file(p)
            except Exception:
                pass
        sources.append({"path": p, "sha256": sha, "role": role, "kind": kind or C.file_kind(p)})
    if isinstance(case_parsed, dict):
        for f in case_parsed.get("files") or []:
            if not isinstance(f, dict):
                continue
            if f.get("role") in ("material", "template", "starting_deck", "presentation_ambiguous"):
                add(f.get("path"), f.get("role"), f.get("sha256"), f.get("kind"))
    mi = materials_index.get("items") if isinstance(materials_index, dict) else []
    for item in mi or []:
        if isinstance(item, dict):
            add(item.get("path"), "material", item.get("sha256"), item.get("kind"))
    if isinstance(prev_result, dict):
        for s in prev_result.get("sources") or []:
            if isinstance(s, dict):
                add(s.get("path"), s.get("role") or "source", s.get("sha256"), s.get("kind"))
    if isinstance(edit_report, dict) and edit_report.get("deck"):
        add(edit_report["deck"], "starting_deck")
    return sources


def _source_deck_path(case_parsed: Any, edit_report: Any, assembly: Any) -> str | None:
    if isinstance(edit_report, dict) and edit_report.get("deck"):
        return str(edit_report["deck"])
    if isinstance(assembly, dict) and assembly.get("source_deck"):
        return str(assembly["source_deck"])
    if isinstance(case_parsed, dict):
        starts = (case_parsed.get("route_evidence") or {}).get("starting_decks") or []
        if starts:
            return str(starts[0])
        for f in case_parsed.get("files") or []:
            if isinstance(f, dict) and f.get("role") == "starting_deck":
                return str(f.get("path"))
    return None


def _collect_changes(outline_doc: Any, assembly: Any, edit_report: Any, render_report: Any,
                     pages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    if isinstance(outline_doc, dict):
        for d in outline_doc.get("decisions") or outline_doc.get("cut_log") or []:
            if isinstance(d, dict):
                out.append({"step": "plan", "change": (str(d.get("action") or "") + " " + str(d.get("item") or "")).strip(),
                            "why": d.get("reason") or ""})
            elif isinstance(d, str):
                out.append({"step": "plan", "change": d, "why": ""})
    if isinstance(assembly, dict):
        for a in assembly.get("adaptations") or []:
            out.append({"step": "assemble", "change": str(a), "why": "template adaptation"})
        for d in (assembly.get("budget") or {}).get("dropped") or []:
            out.append({"step": "budget", "change": "dropped: %s" % d.get("title"),
                        "why": d.get("reason") or ""})
        for n in assembly.get("notes_missing") or []:
            out.append({"step": "notes", "change": "speaker notes fallback on slide %s" % n,
                        "why": "no authored notes supplied"})
    if isinstance(edit_report, dict):
        for op in edit_report.get("ops_log") or []:
            if not isinstance(op, dict):
                continue
            out.append({"step": "edit", "change": "%s on slide %s" % (op.get("op"), op.get("slide", "")),
                        "why": "requested local edit; status=%s" % op.get("status")})
        for w in edit_report.get("warnings") or []:
            out.append({"step": "edit", "change": str(w), "why": "edit warning"})
        if edit_report.get("slide_count_before") is not None or edit_report.get("slide_count_after") is not None:
            out.append({"step": "edit", "change": "slide count %s -> %s" % (
                edit_report.get("slide_count_before"), edit_report.get("slide_count_after")),
                "why": "version diff"})
    if isinstance(render_report, dict):
        out.append({"step": "render", "change": "render_status=%s; page_count_match=%s" % (
            render_report.get("render_status"), render_report.get("page_count_match")),
            "why": "rendered preview check",
            "renderer": render_report.get("renderer")})
    out.append({"step": "finalize", "change": "compiled result.json, evidence map, speaker notes, verification and version records",
                "why": "delivery"})
    return out


def _summary_verification(ver: Any) -> dict[str, Any]:
    if not isinstance(ver, dict):
        return {"status": "unavailable", "summary": {}, "failures": [], "warnings": []}
    checks = ver.get("checks") or []
    failures = [c for c in checks if c.get("level") == "fail"]
    warnings = [c for c in checks if c.get("level") == "warn"]
    return {
        "status": ver.get("status"),
        "summary": ver.get("summary") or {},
        "failures": [{"id": c.get("id"), "message": c.get("message"), "slide": c.get("slide")} for c in failures[:30]],
        "warnings": [{"id": c.get("id"), "message": c.get("message"), "slide": c.get("slide")} for c in warnings[:40]],
    }


def _render_summary(rr: Any, rr_path: Any) -> dict[str, Any]:
    if not isinstance(rr, dict):
        return {"status": "unavailable", "pdf": None, "report": str(rr_path) if rr_path else None}
    return {
        "status": rr.get("render_status"),
        "pdf": rr.get("pdf"),
        "page_count": rr.get("pdf_page_count"),
        "slide_count": rr.get("slide_count"),
        "page_count_match": rr.get("page_count_match"),
        "renderer": rr.get("renderer"),
        "render_report": str(rr_path) if rr_path else None,
        "fonts_declared": rr.get("fonts_declared"),
        "pdf_fonts": rr.get("pdf_fonts"),
        "declared_fonts_not_seen": rr.get("declared_fonts_not_seen"),
        "issues": rr.get("issues") or [],
        "warnings": rr.get("warnings") or [],
        "pngs": rr.get("pngs") or [],
    }


def _plan_page_diff(pages: list[dict[str, Any]], gold: list[dict[str, Any]],
                    outline_slides: list[dict[str, Any]], slide_count: int, case_id: str) -> dict[str, Any]:
    gmap = {g.get("slide"): g for g in gold}
    slides = []
    changed, added, removed = [], [], []
    for i, p in enumerate(pages, 1):
        o = outline_slides[i - 1] if i - 1 < len(outline_slides) else {}
        g = gmap.get(i) or {}
        actual = p.get("unplaced_or_unlisted") or {}
        expected_figs = o.get("expected_figures")
        expected_tabs = o.get("expected_tables")
        expected_charts = o.get("expected_charts")
        if expected_figs is None:
            expected_figs = sum(1 for f in (o.get("figures") or []) if not (isinstance(f, dict) and f.get("missing")))
        if expected_tabs is None:
            expected_tabs = sum(1 for t in (o.get("tables") or []) if not (isinstance(t, dict) and t.get("missing")))
        if expected_charts is None:
            expected_charts = sum(1 for c in (o.get("charts") or []) if not (isinstance(c, dict) and c.get("missing")))
        title_before = str(o.get("title") or "")
        title_after = str(p.get("title") or "")
        item = {
            "slide": i,
            "title_before": title_before, "title_after": title_after,
            "claim": p.get("claim"),
            "evidence_count": len(p.get("evidence") or []),
            "notes_present": bool(p.get("notes_present")),
            "expected_figures": expected_figs, "actual_pictures": actual.get("actual_pictures", 0),
            "expected_tables": expected_tabs, "actual_tables": actual.get("actual_tables", 0),
            "expected_charts": expected_charts, "actual_charts": actual.get("actual_charts", 0),
            "verification_status": g.get("verification_status"),
            "changed": bool(C.norm_match(title_before) != C.norm_match(title_after)
                            or int(expected_figs or 0) != int(actual.get("actual_pictures", 0))
                            or int(expected_tabs or 0) != int(actual.get("actual_tables", 0))
                            or int(expected_charts or 0) != int(actual.get("actual_charts", 0))
                            or not (p.get("evidence") or [])
                            or not p.get("notes_present")),
        }
        if not o:
            item["added"] = True
            item["changed"] = True
        slides.append(item)
        if not o:
            added.append(i)
        elif item["changed"]:
            changed.append(i)
    for i in range(len(pages) + 1, len(outline_slides) + 1):
        removed.append(i)
    return {
        "schema_version": "page-diff/v1",
        "generated_at": C.now_iso(),
        "case_id": case_id,
        "source": "outline-vs-final",
        "before_slide_count": len(outline_slides),
        "after_slide_count": slide_count,
        "before_titles": [str(o.get("title") or "") for o in outline_slides],
        "after_titles": [str(p.get("title") or "") for p in pages],
        "slides": slides,
        "changed_slides": changed,
        "added_slides": added,
        "removed_slides": removed,
        "note": ("Plan-vs-final page reconciliation (title, evidence, notes, figure/table counts and verification). "
                 "For a source-deck-to-final-deck text diff on an edit route, see the edit page_diff.json."),
    }


def _map_contract_field(field: str, desc: str, ctx: dict[str, Any]) -> tuple[Any, str | None]:
    fn = re.sub(r"[\W_]+", "", field.casefold(), flags=re.UNICODE)
    dn = re.sub(r"[\W_]+", "", (desc or "").casefold(), flags=re.UNICODE)
    def ret(value: Any, empty_reason: str | None = None) -> tuple[Any, str | None]:
        if value is None:
            return None, empty_reason or "no value available"
        return value, None
    path_suffix = ("path" in fn or "file" in fn)
    # explicit identity/status
    if fn in ("caseid", "case", "id", "输入标识", "案例编号") or "caseid" in fn:
        return ret(ctx.get("case_id"), "case id not available")
    if fn in ("status", "结果状态", "运行状态"):
        return ret(ctx.get("status"), "status not set")
    if fn in ("route", "mode", "路径", "模式"):
        return ret(ctx.get("route"), "route not available")
    # evidence
    if "evidence" in fn or fn in ("证据映射", "证据", "页级证据映射", "页级金标准"):
        if path_suffix and ctx.get("evidence_map_path"):
            return ret(ctx["evidence_map_path"], "evidence map file not written")
        return ret(ctx.get("page_evidence_map"), "no per-slide evidence map")
    # speaker notes
    if "speakernote" in fn or fn in ("notes", "讲稿", "演讲备注", "备注", "备注讲稿"):
        if path_suffix and ctx.get("notes_path"):
            return ret(ctx["notes_path"], "speaker notes file not written")
        return ret(ctx.get("speaker_notes_summary"), "speaker notes not available")
    # render / preview
    if "render" in fn or "preview" in fn or fn in ("pdf", "export", "渲染预览", "导出件", "预览"):
        if "report" in fn or "status" in fn:
            return ret(ctx.get("render_summary"), "render report not available")
        return ret(ctx.get("rendered_preview"), "no rendered PDF preview found")
    # narrative / summary
    if "narrative" in fn or fn in ("summary", "摘要", "主线", "叙事摘要"):
        return ret(ctx.get("narrative_summary"), "narrative summary not available")
    # uncertainty / limitations
    if "uncertain" in fn or "limitation" in fn or "risk" in fn or fn in ("不确定", "不确定性", "局限"):
        return ret(ctx.get("uncertainty"), "no uncertainty list available")
    # version / changes
    if "version" in fn or fn in ("versions", "versionhistory", "版本记录", "版本"):
        return ret(ctx.get("version_records"), "no version records")
    if "change" in fn or "变动" in fn or "变更" in fn or fn in ("changelog", "改动"):
        if path_suffix and ctx.get("change_log_path"):
            return ret(ctx["change_log_path"], "change log file not written")
        return ret(ctx.get("changes"), "no change records")
    if "decision" in fn or "cutlog" in fn or "取舍" in fn:
        return ret(ctx.get("decisions"), "no decision log")
    if "runlog" in fn or fn in ("log", "run_log", "运行日志"):
        return ret(ctx.get("run_log_path"), "run log not written")
    if "diff" in fn or fn in ("版本差异", "差异", "逐页差异"):
        if "version" in fn and ctx.get("version_diff_path"):
            return ret(ctx["version_diff_path"], "version diff not written")
        if ctx.get("page_diff_path"):
            return ret(ctx["page_diff_path"], "page diff not written")
        return None, "page diff not written"
    # template / layout / formatting / page-deviation evidence
    if "inherit" in fn or "templateinherit" in fn:
        return ret(ctx.get("template_inheritance"), "template inheritance audit not available")
    if "manifest" in fn or "capabilit" in fn or "templateanaly" in fn:
        return ret(ctx.get("template_manifest"), "template manifest not available")
    if "layout" in fn:
        return ret(ctx.get("layout_mapping"), "layout mapping not available")
    if ("consistency" in fn or "formataudit" in fn or "formatcheck" in fn or
            "wholecheck" in fn or "deckcheck" in fn or "format" in fn):
        if path_suffix and ctx.get("consistency_scan_path"):
            return ret(ctx.get("consistency_scan_path"), "consistency scan file not written")
        return ret(ctx.get("consistency_scan"), "consistency scan not available")
    if "deviation" in fn or "pagebypage" in fn or "逐页" in fn:
        if path_suffix and ctx.get("page_deviations_path"):
            return ret(ctx.get("page_deviations_path"), "page deviation file not written")
        return ret(ctx.get("page_deviations"), "page deviations not available")
    if ("image" in fn or "picture" in fn) and ("audit" in fn or "check" in fn):
        return ret(ctx.get("image_audit"), "image audit not available")
    if fn in ("sourcedeck", "source_deck", "sourcefile", "inputdeck") or (
            "source" in fn and "deck" in fn):
        return ret(ctx.get("source_deck"), "source deck path not available")
    # sources / coverage
    if ("sourcecoverage" in fn or "fullsource" in fn or "coverage" in fn) and "source" in fn:
        return ret(ctx.get("source_coverage"), "source coverage summary not available")
    if "source" in fn or "provenance" in fn or "reference" in fn or "citation" in fn or fn in ("来源", "文献"):
        return ret(ctx.get("sources"), "no sources listed")
    # slide count
    if (("slide" in fn and any(k in fn for k in ("count", "total", "num", "number"))) or
            fn in ("slidecount", "numslides", "pages", "pagecount", "页数", "幻灯片页数", "张数")):
        return ret(ctx.get("slide_count"), "slide count not available")
    # title
    if fn in ("title", "papertitle", "decktitle", "presentationtitle", "标题", "题目"):
        return ret(ctx.get("title"), "title not available")
    # template / fonts
    if "template" in fn or fn in ("模板", "模板结果"):
        return ret(ctx.get("template_summary"), "template information not available")
    if "font" in fn or "字体" in fn:
        return ret(ctx.get("font_audit") or ctx.get("fonts_summary"), "font information not available")
    # verification
    if "verif" in fn or "selfcheck" in fn or "qualitycheck" in fn or fn in ("checks", "check", "验收", "自检", "质量检查"):
        return ret(ctx.get("verification_summary"), "verification report not available")
    # page gold standard
    if "gold" in fn or "金标准" in fn or "pagestandard" in fn:
        if path_suffix and ctx.get("gold_path"):
            return ret(ctx["gold_path"], "gold standard file not written")
        return ret(ctx.get("page_gold_standard"), "page gold standard not available")
    # constraints / time budget
    if "constraintaudit" in fn or "timebudget" in fn or "talktime" in fn or "durationaudit" in fn:
        return ret(ctx.get("constraint_audit"), "constraint/time audit not available")
    if "constraint" in fn or "约束" in fn:
        return ret(ctx.get("constraints"), "constraints not available")
    # artifacts
    if any(k in fn for k in ("artifact", "deliverable", "输出文件", "交付物")) or fn in ("outputs", "files"):
        return ret(ctx.get("artifacts"), "artifact list not available")
    # outline / plan
    if "outline" in fn or "deckplan" in fn or "大纲" in fn or "页面计划" in fn:
        if path_suffix and ctx.get("outline_path"):
            return ret(ctx["outline_path"], "outline file not found")
        return ret(ctx.get("outline_slides_summary"), "outline not available")
    if fn in ("slides", "slidelist", "slideplan"):
        if any(k in dn for k in ("pptx", "file", "path", "演示文件", "幻灯片文件")):
            return ret(ctx.get("deck_path"), "no editable PPTX produced")
        return ret(ctx.get("outline_slides_summary"), "slide list not available")
    # deck file / presentation
    if any(k in fn for k in ("pptx", "presentation", "deck", "slidefile", "slidesfile", "演示", "幻灯片")):
        if path_suffix or fn in ("presentation", "pptx", "deck", "deckfile", "presentationfile"):
            return ret(ctx.get("deck_path") if ctx.get("deck_path") else None, "no editable PPTX produced")
        return ret(ctx.get("deck_path"), "no editable PPTX produced")
    # description-based fallbacks
    if "slide count" in dn or "number of slides" in dn or "页数" in dn:
        return ret(ctx.get("slide_count"), "slide count not available")
    if "speaker notes" in dn or "讲稿" in dn or "备注" in dn:
        return ret(ctx.get("speaker_notes_summary"), "speaker notes not available")
    if "evidence" in dn and ("per-slide" in dn or "映射" in dn):
        return ret(ctx.get("page_evidence_map"), "no per-slide evidence map")
    if "rendered" in dn and "pdf" in dn:
        return ret(ctx.get("rendered_preview"), "no rendered PDF preview found")
    if "uncertainty" in dn:
        return ret(ctx.get("uncertainty"), "no uncertainty list available")
    if "change" in dn:
        return ret(ctx.get("changes"), "no change records")
    if "source" in dn:
        return ret(ctx.get("sources"), "no sources listed")
    if "inherit" in dn:
        return ret(ctx.get("template_inheritance"), "template inheritance audit not available")
    if "manifest" in dn or "capabilit" in dn:
        return ret(ctx.get("template_manifest"), "template manifest not available")
    if "layout" in dn:
        return ret(ctx.get("layout_mapping"), "layout mapping not available")
    if "consistency" in dn or "format audit" in dn or "format check" in dn:
        return ret(ctx.get("consistency_scan"), "consistency scan not available")
    if "deviation" in dn or "page-by-page" in dn or "逐页" in dn:
        return ret(ctx.get("page_deviations"), "page deviations not available")
    if "template" in dn:
        return ret(ctx.get("template_summary"), "template information not available")
    if "narrative" in dn or "problem" in dn or "method" in dn or "results" in dn:
        return ret(ctx.get("narrative_summary"), "narrative summary not available")
    if "title" in dn:
        return ret(ctx.get("title"), "title not available")
    if "verification" in dn or "self-check" in dn:
        return ret(ctx.get("verification_summary"), "verification report not available")
    if "artifact" in dn or "deliverable" in dn:
        return ret(ctx.get("artifacts"), "artifact list not available")
    return None, "no deterministic mapping for this contract field; see the full result and verification.json"


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--deck", default=None)
    ap.add_argument("--outline", default=None)
    ap.add_argument("--workdir", default="/app/work")
    ap.add_argument("--output-dir", default="/app/output")
    ap.add_argument("--render-report", default=None)
    ap.add_argument("--render-pdf", default=None)
    ap.add_argument("--verification", default=None)
    ap.add_argument("--no-auto-render", action="store_true")
    ap.add_argument("--no-auto-verify", action="store_true")
    ap.add_argument("--route", default=None)
    args = ap.parse_args()
    workdir = Path(args.workdir)
    outdir = Path(args.output_dir)
    workdir.mkdir(parents=True, exist_ok=True)
    outdir.mkdir(parents=True, exist_ok=True)
    prev_result = _load(outdir / "result.json")
    case_data = _load(args.case) if args.case else None
    case_parsed = _load(workdir / "case-parsed.json")
    assembly = _load(workdir / "assembly_report.json")
    edit_report = _load(workdir / "edit_report.json")
    materials_index = _load(workdir / "materials_index.json")
    source_deck = _source_deck_path(case_parsed, edit_report, assembly)
    source_slide_count = None
    if source_deck and Path(str(source_deck)).is_file():
        try:
            source_slide_count = P.analyze_pptx(str(source_deck), detailed=False).get("slide_count")
        except Exception:
            source_slide_count = None
    # ---- route/case id/contract spec -------------------------------------
    hint = None
    if isinstance(case_parsed, dict):
        hint = case_parsed.get("route_hint")
    if args.route:
        route = args.route
    elif edit_report and not assembly:
        route = "edit"
    elif isinstance(assembly, dict):
        if assembly.get("source_deck"):
            route = "adapt"
        elif (str(hint or "").casefold().startswith("adapt")
              and (case_parsed or {}).get("route_evidence", {}).get("starting_decks")):
            route = "adapt"
        else:
            route = "generate"
    elif hint:
        route = hint
    else:
        route = "edit" if edit_report else "generate"
    rl = str(route).casefold()
    if "adapt" in rl:
        route = "adapt"
    elif "edit" in rl and "generate" in rl:
        # Ambiguous hint: the report actually produced decides the route.
        route = "edit" if (edit_report and not assembly) else "generate"
    elif "edit" in rl:
        route = "edit"
    elif "generate" in rl:
        route = "generate"
    else:
        starts = (case_parsed or {}).get("route_evidence", {}).get("starting_decks") if isinstance(case_parsed, dict) else None
        tpls = (case_parsed or {}).get("route_evidence", {}).get("templates") if isinstance(case_parsed, dict) else None
        if starts and tpls:
            route = "adapt"
        elif (source_deck and isinstance(assembly, dict)
              and ((assembly.get("template") or {}).get("path"))):
            route = "adapt"
        else:
            route = "edit" if edit_report else "generate"
    contract_spec = C.contract_spec_from_case(case_data) if isinstance(case_data, dict) else None
    if contract_spec is None and isinstance(prev_result, dict):
        contract_spec = prev_result.get("output_contract_spec")
    fields = C.contract_fields(contract_spec) if contract_spec is not None else []
    if not fields:
        fields = DEFAULT_FIELDS[:]
    case_id = None
    if isinstance(case_data, dict):
        for k in ("case_id", "caseId", "case-id", "id"):
            if isinstance(case_data.get(k), (str, int)) and str(case_data.get(k)).strip():
                case_id = str(case_data[k]).strip()
                break
    if not case_id and isinstance(prev_result, dict):
        case_id = prev_result.get("case_id")
    if not case_id and isinstance(case_parsed, dict):
        case_id = case_parsed.get("case_id")
    deck_path = _find_deck(args, outdir, case_id)
    outline_path = _find_outline(args, workdir, route)
    outline_doc = _load(outline_path) if outline_path else None
    if not source_deck and isinstance(outline_doc, dict):
        source_deck = ((outline_doc.get("meta") or {}).get("source_deck")
                       if isinstance(outline_doc.get("meta"), dict) else None) or outline_doc.get("source_deck")
    if source_slide_count is None and source_deck and Path(str(source_deck)).is_file():
        try:
            source_slide_count = P.analyze_pptx(str(source_deck), detailed=False).get("slide_count")
        except Exception:
            source_slide_count = None
    if not case_id and isinstance(outline_doc, dict):
        case_id = outline_doc.get("case_id")
    if not case_id and deck_path:
        case_id = deck_path.stem
    if not case_id:
        case_id = "case"
    deck_str = str(deck_path.resolve()) if deck_path else None
    # ---- render report (auto-register/convert if possible) ---------------
    render_report_path = None
    render_report = None
    initialized_a_render = False
    def _load_render_report() -> None:
        nonlocal render_report_path, render_report
        rp = Path(args.render_report) if args.render_report else None
        cands = []
        if rp:
            cands.append(rp)
        cands += [outdir / "render" / "render-report.json", workdir / "render" / "render-report.json",
                  outdir / "render_report.json"]
        for c in cands:
            if c.is_file():
                render_report_path = c
                render_report = _load(c)
                return
    _load_render_report()
    render_script = Path(__file__).with_name("render_preview.py")
    if deck_path and not args.no_auto_render and render_script.is_file():
        need_render = True
        if isinstance(render_report, dict) and render_report.get("pdf") and Path(str(render_report.get("pdf"))).is_file() and render_report.get("render_status") in ("ok", "ok_with_issues"):
            need_render = False
            # An explicitly supplied PDF is newer/authoritative: re-register it
            # instead of letting a previous render report mask a fresh export.
            if args.render_pdf and Path(args.render_pdf).is_file():
                try:
                    given = Path(args.render_pdf).resolve()
                    existing = Path(str(render_report.get("pdf"))).resolve()
                    if given != existing or given.stat().st_mtime > existing.stat().st_mtime + 1:
                        need_render = True
                except Exception:
                    need_render = True
        if need_render:
            # find a PDF already produced by the container office tool
            pdf_candidates = []
            if args.render_pdf:
                pdf_candidates.append(Path(args.render_pdf))
            for cand in (outdir / "render" / (deck_path.stem + ".pdf"),
                         outdir / "render" / "deck.pdf",
                         outdir / (deck_path.stem + ".pdf"), outdir / "deck.pdf"):
                if cand.is_file():
                    pdf_candidates.append(cand)
            if not pdf_candidates:
                pdf_candidates = [p for p in outdir.rglob("*.pdf") if p.is_file()]
            pdf = pdf_candidates[0] if pdf_candidates else None
            cmd = [sys.executable, str(render_script), "--pptx", str(deck_path),
                   "--outdir", str(outdir / "render")]
            if pdf:
                cmd += ["--pdf", str(pdf)]
            try:
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                               timeout=300, check=False)
                initialized_a_render = True
            except Exception:
                pass
            _load_render_report()
    # ---- verification (auto-run to keep it consistent with the final deck) -
    verification_path = Path(args.verification) if args.verification else outdir / "verification.json"
    verify_script = Path(__file__).with_name("verify_deck.py")
    if deck_path and not args.no_auto_verify and verify_script.is_file():
        cmd = [sys.executable, str(verify_script), "--deck", str(deck_path),
               "--workdir", str(workdir), "--out", str(verification_path)]
        if outline_path:
            cmd += ["--outline", str(outline_path)]
        if render_report_path:
            cmd += ["--render-report", str(render_report_path)]
        mi_path = workdir / "materials_index.json"
        if mi_path.is_file():
            cmd += ["--materials-index", str(mi_path)]
        try:
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                           timeout=240, check=False)
        except Exception:
            pass
    verification = _load(verification_path) if verification_path.is_file() else None
    # ---- deck analysis / outline slides ----------------------------------
    analysis = None
    if deck_path:
        try:
            analysis = P.analyze_pptx(str(deck_path), detailed=True)
        except Exception:
            analysis = None
    if analysis is None:
        analysis = {"slides": [], "slide_count": 0, "layouts": [], "declared_fonts": []}
    slide_count = int(analysis.get("slide_count") or 0)
    outline_slides: list[dict[str, Any]] = []
    outline_derived = True
    if isinstance(outline_doc, dict):
        raw_slides = outline_doc.get("slides") or outline_doc.get("pages") or []
        if isinstance(raw_slides, list) and raw_slides:
            outline_slides = [_norm_slide(s if isinstance(s, dict) else {}) for s in raw_slides]
            outline_derived = False
    if not outline_slides:
        outline_slides = _fallback_from_deck(analysis)
        outline_derived = True
    pages = _build_page_map(analysis, outline_slides)
    narrative = _derive_narrative(outline_doc, pages)
    # ---- title/case/constraints ------------------------------------------
    title = ""
    if isinstance(outline_doc, dict):
        meta = outline_doc.get("meta") if isinstance(outline_doc.get("meta"), dict) else {}
        title = str(meta.get("title") or outline_doc.get("title") or "").strip()
    if not title and isinstance(case_data, dict):
        for k in ("paper_title", "title", "presentation_title"):
            if isinstance(case_data.get(k), str) and case_data.get(k).strip():
                title = case_data[k].strip()
                break
    if not title and analysis.get("slides"):
        title = str((analysis["slides"][0] or {}).get("title") or "").strip()
    constraints: dict[str, Any] = {}
    if isinstance(case_parsed, dict):
        constraints.update(case_parsed.get("constraints") or {})
    if isinstance(outline_doc, dict) and isinstance(outline_doc.get("meta"), dict):
        for k in ("audience", "duration_min", "duration_minutes", "target_slides", "max_slides", "min_slides", "language", "title"):
            if k in outline_doc["meta"] and k not in constraints:
                constraints[k] = outline_doc["meta"][k]
    if isinstance(case_data, dict):
        for k in ("audience", "duration_min", "duration_minutes", "target_slides", "max_slides", "min_slides", "language"):
            if k in case_data and k not in constraints:
                constraints[k] = case_data[k]
    # ---- sources/template/verification/render summaries -------------------
    sources = _collect_sources(case_parsed, materials_index, prev_result, deck_path, edit_report)
    narrative_keys_present = [k for k in ("problem", "method", "results", "limitations")
                              if isinstance(narrative, dict) and narrative.get(k)]
    source_coverage = {
        "slides_total": slide_count,
        "slides_with_evidence": sum(1 for p in pages if p.get("evidence")),
        "evidence_items": sum(len(p.get("evidence") or []) for p in pages),
        "narrative_keys_present": narrative_keys_present,
        "narrative_complete": len(narrative_keys_present) == 4,
        "source_files": [{"path": s.get("path"), "role": s.get("role")} for s in sources],
        "note": "Per-page evidence and figures/tables/charts are in the evidence map and page gold standard; this is the full-source coverage summary, not a claim that every source paragraph is quoted.",
    }
    constraint_audit = (verification.get("constraint_audit")
                        if isinstance(verification, dict) else {}) or {}
    verification_summary = _summary_verification(verification)
    render_summary = _render_summary(render_report, render_report_path)
    rendered_preview = None
    if isinstance(render_report, dict) and render_report.get("pdf") and Path(str(render_report.get("pdf"))).is_file():
        rendered_preview = str(render_report["pdf"])
    template_summary: dict[str, Any] = {}
    if isinstance(assembly, dict):
        t = assembly.get("template") or {}
        if isinstance(t, dict):
            template_summary.update({k: v for k, v in t.items() if k in ("path", "sha256", "source", "slide_size", "existing_slides", "existing_slides_removed")})
            template_summary["preservation"] = assembly.get("preservation")
    if isinstance(edit_report, dict):
        if edit_report.get("deck"):
            template_summary.setdefault("source_deck", edit_report.get("deck"))
        template_summary["preservation"] = edit_report.get("preservation") or template_summary.get("preservation")
    if isinstance(verification, dict) and verification.get("template"):
        template_summary["verification"] = verification.get("template")
    if not template_summary:
        template_summary = {"note": "no template/source-deck metadata available"}
    fonts_summary = {
        "declared_fonts": (render_report or {}).get("fonts_declared") if isinstance(render_report, dict) else analysis.get("declared_fonts"),
        "pdf_fonts": (render_report or {}).get("pdf_fonts") if isinstance(render_report, dict) else None,
        "declared_fonts_not_seen": (render_report or {}).get("declared_fonts_not_seen") if isinstance(render_report, dict) else None,
        "theme": analysis.get("theme"),
    }
    # ---- whole-deck look/format/template audit ----------------------------
    target_template_for_check = None
    if isinstance(template_summary, dict):
        target_template_for_check = template_summary.get("path")
    if not target_template_for_check and isinstance(case_parsed, dict):
        tpls = (case_parsed.get("route_evidence") or {}).get("templates") or []
        if not tpls:
            tpls = [f.get("path") for f in case_parsed.get("files") or []
                    if isinstance(f, dict) and f.get("role") == "template"]
        if tpls:
            target_template_for_check = tpls[0]
    manifest_for_check = workdir / "template_manifest.json"
    if not manifest_for_check.is_file() and isinstance(assembly, dict):
        mp = (assembly.get("manifest") or {}).get("path")
        if mp and Path(mp).is_file():
            manifest_for_check = Path(mp)
    check_report_path = outdir / "consistency_scan.json"
    check_report = None
    check_report_error = None
    if deck_path and CD is not None:
        try:
            check_report = CD.check_deck(
                str(deck_path),
                template=str(target_template_for_check) if target_template_for_check and Path(str(target_template_for_check)).is_file() else None,
                manifest=str(manifest_for_check) if manifest_for_check.is_file() else None,
                pdf=str(rendered_preview) if rendered_preview and Path(str(rendered_preview)).is_file() else None,
            )
            C.write_json(check_report_path, check_report)
        except Exception as exc:  # noqa: BLE001
            check_report_error = "whole-deck consistency audit failed: %s" % exc
            check_report = None
    # ---- notes / page map / gold standard ---------------------------------
    missing_notes = [p["slide"] for p in pages if not p.get("notes_present")]
    missing_evidence = [p["slide"] for p in pages if not p.get("evidence")]
    notes_by_slide = [{"slide": p["slide"], "title": p["title"], "notes": p.get("speaker_notes") or ""} for p in pages]
    notes_summary = "Speaker notes are embedded in the PPTX notes pages for %d/%d slides." % (
        len(pages) - len(missing_notes), len(pages))
    if missing_notes:
        notes_summary += " Missing on slides: %s." % missing_notes
    # verification slide checks lookup
    ver_slide_checks = {}
    ver_checks_by_slide: dict[int, list[dict[str, Any]]] = {}
    if isinstance(verification, dict):
        for sc in verification.get("slide_checks") or []:
            if isinstance(sc, dict) and sc.get("slide") is not None:
                ver_slide_checks[int(sc["slide"])] = sc
        for ch in verification.get("checks") or []:
            if isinstance(ch, dict) and ch.get("slide") is not None:
                ver_checks_by_slide.setdefault(int(ch["slide"]), []).append(ch)
    gold = []
    for p in pages:
        i = p["slide"]
        sc = ver_slide_checks.get(i) or {}
        ev_checks = sc.get("evidence_checks") or []
        ev_fail = any(x.get("level") == "fail" for x in ev_checks if isinstance(x, dict))
        ev_warn = any(x.get("level") == "warn" for x in ev_checks if isinstance(x, dict))
        nums = (sc.get("numeric_tokens") or {})
        unsupported = nums.get("unsupported") or []
        notes_ok = bool(sc.get("notes_ok", bool(p.get("notes_present"))))
        title_ok = bool(sc.get("title_ok", bool(p.get("title"))))
        fig_ok = (p.get("unplaced_or_unlisted", {}).get("outline_figures", 0) <=
                  p.get("unplaced_or_unlisted", {}).get("actual_pictures", 0))
        tab_ok = (p.get("unplaced_or_unlisted", {}).get("outline_tables", 0) <=
                  p.get("unplaced_or_unlisted", {}).get("actual_tables", 0))
        chart_ok = (p.get("unplaced_or_unlisted", {}).get("outline_charts", 0) <=
                    p.get("unplaced_or_unlisted", {}).get("actual_charts", 0))
        td = sc.get("table_data") or {}
        table_data_ok = (int(td.get("expected") or 0) <= int(td.get("verified") or 0))
        cd = sc.get("chart_data") or {}
        chart_data_ok = (int(cd.get("expected") or 0) <= int(cd.get("verified") or 0))
        slide_ver_checks = ver_checks_by_slide.get(i) or []
        provenance_issues = [c for c in slide_ver_checks
                             if c.get("id") in ("visual_data_source", "visual_data_citation")
                             and c.get("level") in ("warn", "fail")]
        caption_issues = [c for c in slide_ver_checks
                          if c.get("id") in ("visual_caption_missing", "caption_not_rendered", "visual_source_loc_missing")
                          and c.get("level") in ("warn", "fail")]
        checks = [
            {"id": "title_present", "status": "pass" if title_ok else "fail"},
            {"id": "speaker_notes_present", "status": "pass" if notes_ok else "fail"},
            {"id": "evidence_present", "status": "pass" if p.get("evidence") else "fail"},
            {"id": "evidence_quotes_verified", "status": "fail" if ev_fail else ("warn" if ev_warn else "pass")},
            {"id": "numeric_tokens_supported_by_citation", "status": "warn" if unsupported else "pass"},
            {"id": "figure_count", "status": "pass" if fig_ok else "fail"},
            {"id": "table_count", "status": "pass" if tab_ok else "fail"},
            {"id": "chart_count", "status": "pass" if chart_ok else "fail"},
            {"id": "table_data_matches_outline", "status": "pass" if table_data_ok else "fail"},
            {"id": "chart_data_matches_outline", "status": "pass" if chart_data_ok else "fail"},
            {"id": "visual_data_cited", "status": "warn" if provenance_issues else "pass"},
            {"id": "captions_and_source_loc", "status": "warn" if caption_issues else "pass"},
        ]
        statuses = [c["status"] for c in checks]
        gold.append({
            "slide": i, "role": p.get("role"), "claim": p.get("claim"),
            "title": p.get("title"), "required_evidence": p.get("evidence"),
            "required_visuals": {"figures": p.get("figures_used"), "tables": p.get("tables_used"),
                                  "charts": p.get("charts_used")},
            "acceptance_checks": checks,
            "verification_status": "fail" if "fail" in statuses else ("warn" if "warn" in statuses else "pass"),
            "speaker_notes": p.get("speaker_notes"),
        })
    # ---- builder/pipeline issues ------------------------------------------
    uncertainty: list[str] = []
    def add_unc(x: Any) -> None:
        if x is None:
            return
        s = str(x).strip()
        if s and s not in uncertainty:
            uncertainty.append(s)
    if isinstance(outline_doc, dict):
        for x in outline_doc.get("open_issues") or outline_doc.get("uncertainty") or []:
            add_unc(x)
    if isinstance(case_parsed, dict):
        for x in case_parsed.get("warnings") or []:
            add_unc(x)
    if isinstance(materials_index, dict):
        for item in materials_index.get("items") or []:
            if isinstance(item, dict):
                for x in item.get("warnings") or []:
                    add_unc("material: " + str(x))
    if isinstance(assembly, dict):
        for x in assembly.get("warnings") or []:
            add_unc(x)
        if assembly.get("notes_missing"):
            add_unc("builder used fallback notes on slides %s" % assembly.get("notes_missing"))
        if assembly.get("evidence_missing"):
            add_unc("slides without evidence at build time: %s" % assembly.get("evidence_missing"))
    if isinstance(edit_report, dict):
        for x in edit_report.get("warnings") or []:
            add_unc(x)
    if isinstance(render_report, dict):
        for x in render_report.get("issues") or []:
            add_unc("render: " + str(x))
        for x in render_report.get("warnings") or []:
            add_unc("render: " + str(x))
    if check_report_error:
        add_unc(check_report_error)
    if isinstance(check_report, dict):
        for f in check_report.get("findings") or []:
            if isinstance(f, dict) and f.get("severity") in ("error", "warn"):
                add_unc("look/format audit: %s slide %s: %s" % (
                    f.get("code"), f.get("slide"), f.get("message")))
        if check_report.get("template_inheritance", {}).get("template_preserved") is False:
            add_unc("target-template inheritance audit did not confirm preservation")
    if verification_summary.get("status") == "fail":
        for f in verification_summary.get("failures") or []:
            add_unc("verification: " + str(f.get("message") or f.get("id")))
    for w in verification_summary.get("warnings") or []:
        add_unc("verification: " + str(w.get("message") or w.get("id")))
    if missing_notes:
        add_unc("speaker notes missing on slides: %s" % missing_notes)
    if missing_evidence:
        add_unc("evidence mapping missing on slides: %s" % missing_evidence)
    if not outline_path:
        add_unc("no outline/evidence plan was supplied; evidence mapping is derived from the deck")
    if not rendered_preview:
        add_unc("no rendered PDF preview was found and registered")
    # ---- changes / version copy -------------------------------------------
    changes = _collect_changes(outline_doc, assembly, edit_report, render_report, pages)
    decisions = []
    if isinstance(outline_doc, dict):
        for d in outline_doc.get("decisions") or outline_doc.get("cut_log") or []:
            decisions.append(d)
    version_number = 2 if route in ("edit", "adapt") else 1
    version_copy = None
    version_records: list[dict[str, Any]] = []
    if deck_path:
        try:
            vdir = outdir / "versions"
            vdir.mkdir(parents=True, exist_ok=True)
            version_copy = vdir / ("deck_v%d.pptx" % version_number)
            shutil.copyfile(str(deck_path), str(version_copy))
        except Exception as exc:  # noqa: BLE001
            add_unc("could not write version copy: %s" % exc)
            version_copy = deck_path
        if route in ("edit", "adapt") and source_deck and Path(str(source_deck)).is_file():
            version_records.append({
                "version": 1, "kind": "source", "path": str(Path(str(source_deck)).resolve()),
                "sha256": C.sha256_file(str(source_deck)),
                "slide_count": source_slide_count,
                "note": "starting deck; content and media are rebuilt under the target template" if route == "adapt" else "starting deck",
            })
        version_records.append({
            "version": version_number,
            "kind": "adapted" if route == "adapt" else ("edited" if route == "edit" else "generated"),
            "path": str(Path(version_copy).resolve()) if version_copy else str(deck_path.resolve()),
            "sha256": C.sha256_file(str(deck_path)),
            "slide_count": slide_count,
            "created_at": C.now_iso(),
        })
    # ---- extra artifacts ---------------------------------------------------
    evidence_map_path = outdir / "evidence_map.json"
    notes_path = outdir / "speaker_notes.md"
    gold_path = outdir / "page_gold_standard.json"
    change_log_path = outdir / "change_log.json"
    run_log_path = outdir / "run.log"
    outline_copy_path = None
    C.write_json(evidence_map_path, {"schema_version": "page-evidence-map/v1",
                                     "case_id": case_id, "generated_at": C.now_iso(),
                                     "slides": pages})
    md = ["# Speaker notes (%s)" % case_id, ""]
    for p in pages:
        md.append("## Slide %s — %s" % (p.get("slide"), p.get("title") or ""))
        md.append("")
        md.append(p.get("speaker_notes") or "(no notes)")
        md.append("")
        if p.get("evidence"):
            md.append("### Evidence")
            for ev in p["evidence"]:
                if isinstance(ev, dict):
                    md.append("- %s — %s" % (ev.get("locator") or "", (ev.get("quote") or "")[:500]))
            md.append("")
    C.write_text(notes_path, "\n".join(md))
    C.write_json(gold_path, {"schema_version": "page-gold-standard/v1",
                             "case_id": case_id, "generated_at": C.now_iso(),
                             "slides": gold})
    C.write_json(change_log_path, {"schema_version": "change-log/v1",
                                   "case_id": case_id, "generated_at": C.now_iso(),
                                   "changes": changes, "version_records": version_records})
    if outline_path and outline_path.is_file():
        try:
            outline_copy_path = outdir / "outline.json"
            shutil.copyfile(str(outline_path), str(outline_copy_path))
        except Exception:
            outline_copy_path = None
    # ---- per-page diff (reviewer-facing) ----------------------------------
    page_diff_path = outdir / "page_diff.json"
    page_diff_doc = None
    try:
        if route in ("edit", "adapt") and source_deck and Path(str(source_deck)).is_file():
            page_diff_doc = PD.make_page_diff(source_deck, deck_path)
            page_diff_doc["case_id"] = case_id
            page_diff_doc["source"] = "source-deck-vs-final"
        else:
            page_diff_doc = _plan_page_diff(pages, gold, outline_slides, slide_count, case_id)
        C.write_json(page_diff_path, page_diff_doc)
    except Exception as exc:  # noqa: BLE001
        add_unc("per-page diff could not be generated: %s" % exc)
        page_diff_doc = None
    page_diff_summary = None
    if page_diff_doc:
        page_diff_summary = {
            "path": str(page_diff_path.resolve()),
            "source": page_diff_doc.get("source"),
            "before_slide_count": page_diff_doc.get("before_slide_count"),
            "after_slide_count": page_diff_doc.get("after_slide_count"),
            "changed_slides": page_diff_doc.get("changed_slides"),
            "added_slides": page_diff_doc.get("added_slides"),
            "removed_slides": page_diff_doc.get("removed_slides"),
            "changed_count": len(page_diff_doc.get("changed_slides") or []) + len(page_diff_doc.get("added_slides") or []) + len(page_diff_doc.get("removed_slides") or []),
        }
    # ---- template/layout/format evidence fields ---------------------------
    early_uncertainty: list[str] = []
    template_manifest = None
    template_manifest_copy = None
    if manifest_for_check.is_file():
        try:
            template_manifest = C.load_json(manifest_for_check)
            dst = outdir / "template_manifest.json"
            if dst.resolve() != Path(manifest_for_check).resolve():
                shutil.copyfile(str(manifest_for_check), str(dst))
            template_manifest_copy = dst
        except Exception as exc:  # noqa: BLE001
            early_uncertainty.append("could not copy template manifest: %s" % exc)
    template_inheritance = None
    consistency_scan = None
    font_audit = None
    image_audit = []
    if isinstance(check_report, dict):
        template_inheritance = check_report.get("template_inheritance")
        consistency_scan = {
            "status": check_report.get("status"),
            "summary": check_report.get("summary"),
            "findings": check_report.get("findings") or [],
            "floors_pt": check_report.get("floors_pt"),
            "template_preserved": (template_inheritance or {}).get("template_preserved"),
            "pdf_check": {
                k: check_report.get("pdf_check", {}).get(k)
                for k in ("provided", "pages", "page_count_match", "placeholder_prompts",
                          "theme_fonts_not_in_pdf", "image_missing_pages", "image_count_mismatches")
                if k in (check_report.get("pdf_check") or {})
            },
            "report": str(check_report_path.resolve()),
            "method_note": check_report.get("method_note"),
        }
        font_audit = check_report.get("font_audit")
        image_audit = check_report.get("image_audit") or []
    else:
        template_inheritance = {"checked": False, "note": check_report_error or "check_deck not available"}
        consistency_scan = {"status": "unavailable", "findings": [],
                            "report": None,
                            "note": check_report_error or "check_deck not available"}
        font_audit = fonts_summary
    layout_mapping = {
        "target_template": (template_summary or {}).get("path") if isinstance(template_summary, dict) else None,
        "template_manifest": str(template_manifest_copy.resolve()) if template_manifest_copy else None,
        "plan_layout_usage": (assembly or {}).get("layout_usage") if isinstance(assembly, dict) else None,
        "actual_layout_sequence": (check_report or {}).get("layout_sequence"),
        "layout_counts": (check_report or {}).get("layout_usage"),
        "title_geometry_by_layout": ((check_report or {}).get("batch_consistency") or {}).get("title_geometry_by_layout"),
        "template_inheritance": template_inheritance,
    }
    layout_mapping_path = outdir / "layout_mapping.json"
    try:
        C.write_json(layout_mapping_path, layout_mapping)
    except Exception as exc:  # noqa: BLE001
        early_uncertainty.append("could not write layout mapping: %s" % exc)
        layout_mapping_path = None
    source_content_src = None
    if isinstance(case_parsed, dict) and case_parsed.get("source_deck_content"):
        source_content_src = Path(str(case_parsed["source_deck_content"]))
    if not source_content_src or not source_content_src.is_file():
        cand = workdir / "source_deck_content.json"
        source_content_src = cand if cand.is_file() else None
    source_content_copy = None
    if source_content_src and source_content_src.is_file():
        try:
            source_content_copy = outdir / "source_deck_content.json"
            shutil.copyfile(str(source_content_src), str(source_content_copy))
        except Exception:
            source_content_copy = None
    page_deviations = None
    if page_diff_summary:
        page_deviations = dict(page_diff_summary)
        if isinstance(page_diff_doc, dict):
            page_deviations["slides"] = page_diff_doc.get("slides")
            page_deviations["before_titles"] = page_diff_doc.get("before_titles")
            page_deviations["after_titles"] = page_diff_doc.get("after_titles")
    if isinstance(template_summary, dict):
        template_summary["manifest"] = str(template_manifest_copy.resolve()) if template_manifest_copy else None
        template_summary["template_inheritance"] = template_inheritance
        template_summary["source_deck"] = source_deck
    for x in early_uncertainty:
        add_unc(x)
    # ---- optional detailed operation / assembly reports -------------------
    edit_report_copy = None
    if isinstance(edit_report, dict):
        edit_report_copy = outdir / "edit_report.json"
        try:
            C.write_json(edit_report_copy, edit_report)
        except Exception:
            edit_report_copy = None
    assembly_copy = None
    if isinstance(assembly, dict):
        assembly_copy = outdir / "assembly_report.json"
        try:
            C.write_json(assembly_copy, assembly)
        except Exception:
            assembly_copy = None
    version_diff_path = None
    vd = None
    try:
        if route == "edit":
            if (workdir / "version_diff.json").is_file():
                vd = _load(workdir / "version_diff.json")
                if vd is not None:
                    version_diff_path = outdir / "version_diff.json"
                    C.write_json(version_diff_path, vd)
            elif isinstance(edit_report, dict) and edit_report.get("version_diff"):
                vd = edit_report["version_diff"]
                version_diff_path = outdir / "version_diff.json"
                C.write_json(version_diff_path, vd)
    except Exception:
        version_diff_path = None
    # run.log from the workdir pipeline log
    log_lines = ["# Run log — %s" % case_id, "",
                 "Generated: %s" % C.now_iso(),
                 "Deck: %s" % (deck_str or "(none)"),
                 "Route: %s" % route,
                 "Verification: %s" % verification_summary.get("status"),
                 "Render: %s" % render_summary.get("status"),
                 "", "## Pipeline events"]
    for entry in C.read_log(workdir):
        log_lines.append("[%s] %s %s — %s" % (
            entry.get("time"), entry.get("script"), entry.get("status"), entry.get("message")))
    log_lines.append("[%s] finalize_result.py ok — compiled result.json and supporting artifacts" % C.now_iso())
    log_lines.append("")
    log_lines.append("## Key artifacts")
    for k, v in (("editable_pptx", deck_str), ("rendered_pdf", rendered_preview),
                 ("verification", str(verification_path)), ("evidence_map", str(evidence_map_path)),
                 ("speaker_notes", str(notes_path)), ("page_gold_standard", str(gold_path)),
                 ("change_log", str(change_log_path)), ("page_diff", str(page_diff_path)),
                 ("version_diff", str(version_diff_path) if version_diff_path else None),
                 ("edit_report", str(edit_report_copy) if edit_report_copy else None),
                 ("assembly_report", str(assembly_copy) if assembly_copy else None),
                 ("consistency_scan", str(check_report_path) if check_report else None),
                 ("template_manifest", str(template_manifest_copy) if template_manifest_copy else None),
                 ("layout_mapping", str(layout_mapping_path) if layout_mapping_path else None),
                 ("source_deck_content", str(source_content_copy) if source_content_copy else None)):
        if v:
            log_lines.append("- %s: %s" % (k, v))
    C.write_text(run_log_path, "\n".join(log_lines))
    # ---- base result / contract mapping -----------------------------------
    artifacts = {
        "editable_pptx": deck_str,
        "rendered_pdf": rendered_preview,
        "render_report": str(render_report_path.resolve()) if render_report_path else None,
        "verification": str(verification_path.resolve()) if verification_path.is_file() else None,
        "evidence_map": str(evidence_map_path.resolve()),
        "speaker_notes": str(notes_path.resolve()),
        "page_gold_standard": str(gold_path.resolve()),
        "change_log": str(change_log_path.resolve()),
        "run_log": str(run_log_path.resolve()),
        "page_diff": str(page_diff_path.resolve()) if page_diff_path.is_file() else None,
        "version_diff": str(version_diff_path.resolve()) if version_diff_path else None,
        "edit_report": str(edit_report_copy.resolve()) if edit_report_copy else None,
        "assembly_report": str(assembly_copy.resolve()) if assembly_copy else None,
        "outline": str(outline_copy_path.resolve()) if outline_copy_path else (str(outline_path.resolve()) if outline_path else None),
        "versioned_deck": str(version_copy.resolve()) if version_copy else None,
        "template": template_summary.get("path") if isinstance(template_summary, dict) else None,
        "consistency_scan": str(check_report_path.resolve()) if check_report else None,
        "template_manifest": str(template_manifest_copy.resolve()) if template_manifest_copy else None,
        "layout_mapping": str(layout_mapping_path.resolve()) if layout_mapping_path else None,
        "source_deck_content": str(source_content_copy.resolve()) if source_content_copy else None,
        "page_deviations": str(page_diff_path.resolve()) if page_diff_path.is_file() else None,
        "source_deck": str(Path(str(source_deck)).resolve()) if source_deck and Path(str(source_deck)).is_file() else None,
    }
    artifacts = {k: v for k, v in artifacts.items() if v}
    deliverables = {k: artifacts[k] for k in ("editable_pptx", "rendered_pdf", "verification", "evidence_map",
                                               "speaker_notes", "page_gold_standard", "page_diff",
                                               "change_log", "consistency_scan", "template_manifest",
                                               "layout_mapping", "page_deviations") if k in artifacts}
    # pre-status
    status_reasons: list[str] = []
    if not deck_path:
        status = "failed"
        status_reasons.append("no editable PPTX found")
    else:
        status = "complete"
        if verification_summary.get("status") == "fail":
            status = "partial"
            status_reasons.append("verification reported failures")
        elif not verification:
            status = "partial"
            status_reasons.append("verification report unavailable")
        if not rendered_preview or render_summary.get("status") not in ("ok", "ok_with_issues") or render_summary.get("page_count_match") is not True:
            status = "partial"
            status_reasons.append("rendered PDF preview missing or page-count check not confirmed")
        if missing_notes:
            status = "partial"
            status_reasons.append("speaker notes missing on some slides")
        if missing_evidence:
            status = "partial"
            status_reasons.append("evidence mapping missing on some slides")
        if outline_derived:
            status = "partial"
            status_reasons.append("no per-slide evidence outline supplied")
        if isinstance(assembly, dict) and (assembly.get("notes_missing") or assembly.get("evidence_missing")):
            status = "partial"
            status_reasons.append("builder reported missing notes/evidence")
        if isinstance(assembly, dict):
            bud = assembly.get("budget") or {}
            if bud.get("within_max") is False:
                status = "partial"
                status_reasons.append("slide count exceeds the case max_slides constraint")
            if bud.get("within_target") is False or bud.get("under_target") is True:
                status = "partial"
                status_reasons.append("slide count does not match the case target_slides constraint")
        if not artifacts.get("verification"):
            status = "partial"
        if not all(k in artifacts for k in ("editable_pptx", "evidence_map", "speaker_notes", "page_gold_standard")):
            status = "partial"
            status_reasons.append("one or more required artifacts missing")
        if isinstance(check_report, dict):
            if check_report.get("status") == "fail":
                status = "partial"
                status_reasons.append("whole-deck format/template audit reported errors")
            if (template_inheritance or {}).get("checked") and (template_inheritance or {}).get("template_preserved") is False:
                status = "partial"
                status_reasons.append("target template inheritance was not preserved")
        elif check_report_error:
            status = "partial"
            status_reasons.append("whole-deck format/template audit unavailable")
        if route in ("generate", "adapt") and not target_template_for_check:
            status = "partial"
            status_reasons.append("no readable target template was identified")
    if status == "partial":
        for reason in status_reasons:
            add_unc(reason)
    ctx: dict[str, Any] = {
        "case_id": case_id, "status": status, "route": route, "title": title,
        "deck_path": deck_str, "slide_count": slide_count,
        "page_evidence_map": pages, "evidence_map_path": str(evidence_map_path.resolve()),
        "speaker_notes_summary": notes_summary, "notes_path": str(notes_path.resolve()),
        "rendered_preview": rendered_preview, "render_summary": render_summary,
        "narrative_summary": narrative, "uncertainty": uncertainty,
        "changes": changes, "version_records": version_records, "sources": sources,
        "decisions": decisions,
        "change_log_path": str(change_log_path.resolve()),
        "run_log_path": str(run_log_path.resolve()),
        "page_diff_path": str(page_diff_path.resolve()) if page_diff_doc else None,
        "version_diff_path": str(version_diff_path.resolve()) if version_diff_path else None,
        "page_diff_summary": page_diff_summary,
        "page_deviations": page_deviations,
        "page_deviations_path": str(page_diff_path.resolve()) if page_diff_doc else None,
        "template_summary": template_summary, "fonts_summary": fonts_summary,
        "template_manifest": template_manifest,
        "template_manifest_path": str(template_manifest_copy.resolve()) if template_manifest_copy else None,
        "template_inheritance": template_inheritance,
        "layout_mapping": layout_mapping,
        "layout_mapping_path": str(layout_mapping_path.resolve()) if layout_mapping_path else None,
        "consistency_scan": consistency_scan,
        "consistency_scan_path": str(check_report_path.resolve()) if check_report else None,
        "format_audit": consistency_scan,
        "font_audit": font_audit,
        "image_audit": image_audit,
        "source_deck": str(Path(str(source_deck)).resolve()) if source_deck and Path(str(source_deck)).is_file() else None,
        "source_deck_content_path": str(source_content_copy.resolve()) if source_content_copy else None,
        "target_template": target_template_for_check,
        "verification_summary": verification_summary,
        "page_gold_standard": gold, "gold_path": str(gold_path.resolve()),
        "constraints": constraints, "artifacts": artifacts,
        "constraint_audit": constraint_audit, "source_coverage": source_coverage,
        "outline_path": str(outline_path.resolve()) if outline_path else None,
        "outline_slides_summary": [{"slide": p["slide"], "title": p.get("title"), "role": p.get("role"),
                                     "claim": p.get("claim")} for p in pages],
    }
    mapped: dict[str, tuple[Any, str | None]] = {}
    for f in fields:
        desc = C.contract_description(contract_spec, f) if contract_spec is not None else ""
        if f == "output_contract" or f == "output_contract_spec":
            continue
        mapped[f] = _map_contract_field(str(f), desc, ctx)
    # map nulls to partial
    null_fields = [f for f, (v, r) in mapped.items() if v is None]
    if null_fields and status != "failed":
        status = "partial"
        status_reasons.append("contract fields without values: %s" % ", ".join(null_fields))
        for f in null_fields:
            add_unc("contract field %s: %s" % (f, mapped[f][1]))
    ctx["status"] = status
    # status-dependent remap for a literal `status` field
    for f in fields:
        if re.sub(r"[\W_]+", "", str(f).casefold()) in ("status", "结果状态", "运行状态"):
            mapped[f] = (status, None)
    # build result
    result: dict[str, Any] = {
        "case_id": case_id,
        "status": status,
        "generated_at": C.now_iso(),
        "route": route,
        "title": title,
        "constraints": constraints,
        "constraint_audit": constraint_audit,
        "sources": sources,
        "source_coverage": source_coverage,
        "uncertainty": uncertainty,
        "changes": changes,
        "decisions": decisions,
        "version_records": version_records,
        "presentation": deck_str,
        "deck_path": deck_str,
        "deck_info": {
            "path": deck_str, "slide_count": slide_count,
            "sha256": C.sha256_file(str(deck_path)) if deck_path else None,
            "template": template_summary,
            "fonts": fonts_summary,
        },
        "slide_count": slide_count,
        "page_count": slide_count,
        "slide_evidence_map": pages,
        "page_evidence_map": pages,
        "speaker_notes": notes_summary,
        "speaker_notes_by_slide": notes_by_slide,
        "speaker_notes_path": str(notes_path.resolve()),
        "rendered_preview": rendered_preview,
        "render_preview": rendered_preview,
        "render": render_summary,
        "narrative_summary": narrative,
        "narrative": narrative,
        "verification": verification_summary,
        "quality_checks": verification_summary,
        "template": template_summary,
        "fonts": fonts_summary,
        "page_gold_standard": gold,
        "page_diff": str(page_diff_path.resolve()) if page_diff_doc else None,
        "page_diff_summary": page_diff_summary,
        "page_deviations": page_deviations,
        "template_manifest": template_manifest,
        "template_inheritance": template_inheritance,
        "layout_mapping": layout_mapping,
        "consistency_scan": consistency_scan,
        "format_audit": consistency_scan,
        "font_audit": font_audit,
        "image_audit": image_audit,
        "target_template": target_template_for_check,
        "source_deck": ctx.get("source_deck"),
        "source_deck_content": ctx.get("source_deck_content_path"),
        "version_diff": str(version_diff_path.resolve()) if version_diff_path else None,
        "artifacts": artifacts,
        "deliverables": deliverables,
        "outline": str(outline_path.resolve()) if outline_path else None,
        "outline_path": str(outline_path.resolve()) if outline_path else None,
        "run_log": str(run_log_path.resolve()),
        "output_contract_spec": contract_spec,
        "contract_fields": [str(f) for f in fields],
        "status_reasons": status_reasons,
        "toolchain": {
            "python": sys.version.split()[0],
            "python_pptx": getattr(__import__("pptx"), "__version__", None) if Presentation is not None else None,
            "skill": "academic-slide-template-adapter",
        },
        "case_brief": str((workdir / "case_brief.md").resolve()) if (workdir / "case_brief.md").is_file() else None,
        "warnings": [],
        "null_reasons": {},
        "unanswered": [],
    }
    # top-level contract fields
    for f, (v, r) in mapped.items():
        if f not in result or v is not None:
            result[f] = v
        elif result.get(f) is None:
            result[f] = v
        if v is None:
            reason = r or "value not produced"
            result["null_reasons"][f] = reason
            result["unanswered"].append({"field": f, "reason": reason})
    # nested contract mirror
    nested = {}
    for f in fields:
        v = result.get(f)
        reason = result["null_reasons"].get(f)
        nested[f] = {"value": v, "null_reason": reason}
    result["output_contract"] = nested
    # self-check summary
    total = len([f for f in fields if f not in ("output_contract", "output_contract_spec")])
    filled = sum(1 for f in fields if f not in ("output_contract", "output_contract_spec") and result.get(f) is not None)
    null_count = len([f for f in fields if f not in ("output_contract", "output_contract_spec") and result.get(f) is None])
    missing_artifacts = [k for k, v in artifacts.items() if not v or not Path(str(v)).is_file()]
    result["contract_coverage"] = round((total - null_count) / total, 3) if total else 1.0
    result["self_check"] = {
        "contract_fields_total": total,
        "contract_fields_filled": filled,
        "contract_fields_null_with_reason": null_count,
        "contract_coverage": result["contract_coverage"],
        "artifact_count": len(artifacts),
        "missing_artifacts": missing_artifacts,
        "verification_status": verification_summary.get("status"),
        "render_status": render_summary.get("status"),
        "consistency_status": (check_report or {}).get("status") if isinstance(check_report, dict) else "unavailable",
        "template_preserved": (template_inheritance or {}).get("template_preserved") if isinstance(template_inheritance, dict) else None,
        "ready_for_delivery": status == "complete" and not missing_artifacts,
    }
    result["warnings"] = [str(x) for x in status_reasons] + [str(x) for x in (verification_summary.get("warnings") or [])[:20]]
    # v4: add review-facing fields without removing/changing the proven v2/v2.1 schema.
    try:
        from augment_result import augment_result as _augment_result
        result = _augment_result(
            result, outline_doc=outline_doc, gold=gold, slide_map=pages,
            manifest=template_manifest, layout_mapping=layout_mapping,
            font_audit=font_audit, consistency_scan=consistency_scan,
            template_inheritance=template_inheritance, edit_report=edit_report, route=route,
        )
    except Exception as exc:  # never fail the contract writer because of additive fields
        result.setdefault("warnings", []).append("result augmentation skipped: %s" % exc)
    C.write_json(outdir / "result.json", result)
    C.append_log(workdir, "finalize_result.py", sys.argv, "ok", "result written",
                 {"result": str((outdir / "result.json").resolve()), "status": status})
    summary = {
        "status": status, "case_id": case_id, "route": route,
        "deck": deck_str, "rendered_preview": rendered_preview,
        "verification_status": verification_summary.get("status"),
        "render_status": render_summary.get("status"),
        "consistency_status": (check_report or {}).get("status") if isinstance(check_report, dict) else "unavailable",
        "template_preserved": (template_inheritance or {}).get("template_preserved") if isinstance(template_inheritance, dict) else None,
        "contract_coverage": result["contract_coverage"],
        "contract_fields": filled, "contract_fields_null": null_count,
        "result": str((outdir / "result.json").resolve()),
        "evidence_map": str(evidence_map_path.resolve()),
        "speaker_notes": str(notes_path.resolve()),
        "verification": str(verification_path.resolve()) if verification_path.is_file() else None,
        "artifacts": artifacts,
        "status_reasons": status_reasons,
        "warnings": result["warnings"][:20],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if status in ("complete", "partial") else 2


if __name__ == "__main__":
    raise SystemExit(main())
