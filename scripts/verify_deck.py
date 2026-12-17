#!/usr/bin/env python3
"""Verify a finished academic deck against the case, outline, sources and
template.  The report is advisory evidence for the agent: it checks text,
notes, evidence quotes, numeric tokens, figures/tables, template preservation
and the render report.  It never silently fixes the deck.

Usage:
  python verify_deck.py --deck /app/output/deck.pptx \
      [--outline /app/work/final_outline.json] [--case /input/case.json] \
      [--workdir /app/work] [--out /app/output/verification.json] \
      [--render-report /app/output/render/render-report.json] \
      [--template template.pptx] [--source-deck starting.pptx]
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import zipfile
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402
import pptx_common as P  # noqa: E402

try:
    from pptx import Presentation  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
except Exception:
    Presentation = None  # type: ignore
    qn = None  # type: ignore


GENERIC_TITLES = {
    "introduction", "background", "methods", "method", "methodology", "results",
    "result", "discussion", "conclusion", "conclusions", "summary", "overview",
    "agenda", "outline", "references", "thank you", "thanks", "q&a",
    "引言", "背景", "方法", "结果", "讨论", "结论", "总结", "目录", "参考文献", "谢谢",
}


def _load(path: str | Path | None) -> Any:
    if not path:
        return None
    try:
        return C.load_json(path)
    except Exception:
        return None


def _outline_path(args: argparse.Namespace, workdir: Path, route: str) -> Path | None:
    if getattr(args, "outline", None):
        p = Path(args.outline)
        return p if p.is_file() else None
    names = ["final_outline.json", "outline.json", "built_outline.json"] if route.startswith("edit") else \
            ["built_outline.json", "final_outline.json", "outline.json"]
    for n in names:
        p = workdir / n
        if p.is_file():
            return p
    return None


def _normalize_outline_slide(s: dict[str, Any]) -> dict[str, Any]:
    title = str(s.get("title") or "").strip()
    claim = str(s.get("claim") or s.get("message") or title).strip()
    bullets = []
    for b in s.get("bullets") or []:
        if isinstance(b, str):
            bullets.append({"text": b, "level": 0})
        elif isinstance(b, dict):
            bullets.append({"text": str(b.get("text") or b.get("content") or b.get("bullet") or ""),
                            "level": int(b.get("level", 0) or 0)})
    figures = s.get("figures") or []
    if isinstance(figures, dict):
        figures = [figures]
    tables = s.get("tables") or []
    if isinstance(tables, dict):
        tables = [tables]
    charts = s.get("charts") or []
    if isinstance(charts, dict):
        charts = [charts]
    evidence = s.get("evidence") or []
    if isinstance(evidence, (str, dict)):
        evidence = [evidence]
    if isinstance(evidence, dict):
        evidence = [evidence]
    ev_norm = []
    for e in evidence:
        if isinstance(e, str):
            ev_norm.append({"type": "quote", "locator": e, "quote": "", "supports": ""})
        elif isinstance(e, dict):
            x = dict(e)
            x.setdefault("type", x.get("kind") or "quote")
            x["locator"] = x.get("locator") or x.get("loc") or x.get("location") or x.get("source") or ""
            x["quote"] = x.get("quote") or x.get("verbatim") or x.get("text") or ""
            ev_norm.append(x)
    expected_figs = sum(1 for f in figures if not (isinstance(f, dict) and f.get("missing")))
    expected_tables = sum(1 for t in tables if not (isinstance(t, dict) and t.get("missing")))
    expected_charts = sum(1 for c in charts if not (isinstance(c, dict) and c.get("missing")))
    return {
        "title": title, "claim": claim, "bullets": bullets,
        "evidence": ev_norm, "figures": figures, "tables": tables, "charts": charts,
        "expected_figures": expected_figs, "expected_tables": expected_tables,
        "expected_charts": expected_charts,
        "notes": str(s.get("notes") or ""), "role": str(s.get("role") or s.get("type") or ""),
    }


def _deck_outline(deck_analysis: dict[str, Any]) -> dict[str, Any]:
    slides = []
    for s in deck_analysis.get("slides") or []:
        bullets = []
        for sh in s.get("shapes") or []:
            kind = str(sh.get("kind") or "")
            if "body" in kind and sh.get("text"):
                for line in str(sh.get("text")).splitlines():
                    if line.strip():
                        bullets.append({"text": line.strip(), "level": 0})
        slides.append({
            "index": s.get("index"), "title": s.get("title") or "",
            "claim": s.get("title") or "", "bullets": bullets, "evidence": [],
            "figures": [], "tables": [], "charts": [],
            "expected_figures": 0, "expected_tables": 0, "expected_charts": 0,
            "notes": s.get("notes") or "", "role": "title" if s.get("index") == 1 else "content",
            "derived_from_deck": True,
        })
    return {"slides": slides, "derived_from_deck": True}


def _load_sources(materials_index_path: Path | None) -> list[dict[str, Any]]:
    if not materials_index_path or not materials_index_path.is_file():
        return []
    data = _load(materials_index_path)
    items = data.get("items") if isinstance(data, dict) else data
    if not isinstance(items, list):
        return []
    sources: list[dict[str, Any]] = []
    for item in items:
        if not isinstance(item, dict) or item.get("status") != "ok":
            continue
        pages = item.get("pages") or []
        page_texts: dict[Any, str] = {}
        texts = []
        for p in pages:
            t = str(p.get("text") or "")
            pno = p.get("page")
            if pno is not None:
                page_texts[pno] = (page_texts.get(pno, "") + "\n" + t).strip()
            texts.append(t)
        full_text = "\n".join(texts)
        table_texts = []
        for tab in item.get("tables") or []:
            if not isinstance(tab, dict):
                continue
            csvp = tab.get("csv")
            if csvp and Path(csvp).is_file():
                try:
                    rows = list(csv.reader(Path(csvp).open(encoding="utf-8-sig", newline="")))
                    t = "\n".join(" | ".join(str(c) for c in row) for row in rows)
                    table_texts.append(t)
                except Exception:
                    pass
            # include the quick preview even when the CSV is unavailable
            if tab.get("preview"):
                table_texts.append("\n".join(" | ".join(str(c) for c in row) for row in tab["preview"]))
        if table_texts:
            full_text += "\n" + "\n".join(table_texts)
        if not full_text.strip():
            continue
        sources.append({
            "path": item.get("path"), "name": Path(str(item.get("path") or "")).name,
            "full_text": full_text, "page_texts": page_texts,
            "tables": table_texts, "kind": item.get("kind"),
        })
    return sources


def _evidence_pages(page: Any) -> list[int]:
    if page is None:
        return []
    if isinstance(page, (int, float)):
        return [int(page)]
    return [int(x) for x in re.findall(r"\d+", str(page))]


def _quote_variants(q: str) -> list[str]:
    out = [q]
    cleaned = re.sub(r"\[[^\]]*\]", " ", q)
    if cleaned != q:
        out.append(cleaned)
    return out


def _check_quote(sources: list[dict[str, Any]], ev: dict[str, Any]) -> dict[str, Any]:
    quote = str(ev.get("quote") or "").strip()
    locator = str(ev.get("locator") or "").strip()
    page = ev.get("page")
    pages = _evidence_pages(page)
    file_hint = str(ev.get("file") or ev.get("source_file") or "").strip()
    hint_name = Path(file_hint).name.casefold() if file_hint else ""
    scoped = [s for s in sources if not hint_name or s["name"].casefold() == hint_name] or sources
    if not quote:
        # A locator-only figure/table evidence can still be checked by label.
        label = locator.split(",")[0].strip()
        if label:
            found_label = any(C.norm_match(label) in C.norm_match(s["full_text"]) for s in scoped)
            if found_label:
                return {"status": "locator_only", "level": "pass", "detail": "label/locator found; no verbatim quote supplied"}
        return {"status": "no_quote", "level": "warn", "detail": "evidence has no verbatim quote"}
    variants = _quote_variants(quote)
    found_pages = []
    found_full_elsewhere = None
    for s in scoped:
        for pno in pages:
            pt = s["page_texts"].get(pno)
            if pt is None:
                # Accept string page keys as well.
                for k, v in s["page_texts"].items():
                    if str(k) == str(pno):
                        pt = v
                        break
            if pt and any(C.quote_in_text(v, pt) for v in variants):
                found_pages.append((s["name"], pno))
        if any(C.quote_in_text(v, s["full_text"]) for v in variants):
            found_full_elsewhere = s["name"]
    if found_pages:
        return {"status": "found", "level": "pass", "detail": "found on cited page", "pages": found_pages}
    if found_full_elsewhere:
        if not pages:
            return {"status": "found_no_page", "level": "pass",
                    "detail": "found in source; no page number was cited",
                    "source": found_full_elsewhere}
        return {"status": "found_elsewhere", "level": "warn",
                "detail": "found in source but not on the cited page(s) %s" % pages,
                "source": found_full_elsewhere}
    return {"status": "not_found", "level": "fail",
            "detail": "quote not found in the source material(s)"}


def _norm_token(tok: str) -> str:
    s = C.nfkc(tok).strip()
    if s.startswith("−"):
        s = "-" + s[1:]
    pct = s.endswith("%")
    if pct:
        s = s[:-1]
    s = s.replace(",", "")
    try:
        d = Decimal(s)
        return str(d.normalize()) + ("%" if pct else "")
    except (InvalidOperation, ValueError):
        return s + ("%" if pct else "")


def _tokens(text: str) -> set[str]:
    return {_norm_token(t) for t in C.extract_numbers(text)}


def _tokens_extended(text: str) -> set[str]:
    """Tokens plus a 10^-n scientific-notation convenience variant."""
    out = _tokens(text)
    try:
        for m in re.finditer(r"10\s*[\^−–-]\s*(\d+)", str(text or "")):
            out.add(_norm_token("1e-%s" % m.group(1)))
    except Exception:
        pass
    return out


def _clean_visible_text(text: str) -> str:
    t = str(text or "")
    # Remove citation/locator tokens before checking content numbers.
    t = re.sub(r"\[\d+(?:\s*[,;\-]\s*\d+)*\]", " ", t)
    t = re.sub(r"(?i)\b(?:figure|fig\.?|table|tab\.?|section|sec\.?|page|p\.?|appendix|eq\.?|equation)\s*[A-Za-z]?\d+(?:[.\-]\d+)*", " ", t)
    t = re.sub(r"(?:图|表|第|页)\s*\d+(?:[.\-]\d+)*", " ", t)
    t = re.sub(r"(?i)\bpp?\.\s*\d+(?:\s*[-–]\s*\d+)?", " ", t)
    return t


def _visible_text(slide_analysis: dict[str, Any]) -> str:
    parts = []
    chrome = {"placeholder:slide_number", "placeholder:date", "placeholder:footer", "placeholder:header"}
    for sh in slide_analysis.get("shapes") or []:
        if str(sh.get("kind") or "") in chrome:
            continue
        if sh.get("text"):
            parts.append(str(sh["text"]))
    return "\n".join(parts)


def _norm_visual_text(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def _actual_tables(slide: Any) -> list[list[list[str]]]:
    """Table cell values exactly as stored in the final deck."""
    out: list[list[list[str]]] = []
    if slide is None:
        return out
    try:
        shapes = list(slide.shapes)
    except Exception:
        return out
    for sh in shapes:
        try:
            if getattr(sh, "has_table", False) and sh.has_table:
                rows = []
                for row in sh.table.rows:
                    rows.append([_norm_visual_text(cell.text) for cell in row.cells])
                out.append(rows)
        except Exception:
            continue
    return out


def _actual_charts(slide: Any) -> list[dict[str, Any]]:
    """Native chart data (categories + series values) as stored in the deck."""
    out: list[dict[str, Any]] = []
    if slide is None:
        return out
    try:
        shapes = list(slide.shapes)
    except Exception:
        return out
    for sh in shapes:
        try:
            if not (getattr(sh, "has_chart", False) and sh.has_chart):
                continue
            chart = sh.chart
            cats: list[str] = []
            series: list[dict[str, Any]] = []
            for plot in chart.plots:
                try:
                    pc = [_norm_visual_text(c) for c in plot.categories]
                    if pc and not cats:
                        cats = pc
                except Exception:
                    pass
                for ser in plot.series:
                    vals: list[Any] = []
                    for v in ser.values:
                        try:
                            vals.append(float(v))
                        except Exception:
                            vals.append(_norm_visual_text(v))
                    series.append({"name": _norm_visual_text(getattr(ser, "name", "")),
                                   "values": vals})
            out.append({"categories": cats, "series": series})
        except Exception:
            continue
    return out


def _chart_value_text(slide: Any) -> str:
    """Numeric chart values are visible data and must be covered by citations."""
    vals: list[str] = []
    for chart in _actual_charts(slide):
        for ser in chart.get("series") or []:
            for v in ser.get("values") or []:
                if isinstance(v, float):
                    vals.append("%g" % v)
                else:
                    vals.append(str(v))
    return " ".join(vals)


def _expected_table_rows(tab: Any) -> list[list[str]] | None:
    if not isinstance(tab, dict):
        return None
    rows = tab.get("rows") or tab.get("data") or tab.get("values")
    if not isinstance(rows, list) or not rows:
        return None
    out: list[list[str]] = []
    for row in rows:
        if isinstance(row, dict):
            row = [row.get(k) for k in sorted(row.keys())]
        if not isinstance(row, (list, tuple)):
            return None
        out.append([_norm_visual_text(c) for c in row])
    return out


def _expected_chart(ch: Any) -> dict[str, Any] | None:
    if not isinstance(ch, dict):
        return None
    cats = [_norm_visual_text(x) for x in (ch.get("categories") or [])]
    series = []
    for s in ch.get("series") or []:
        if not isinstance(s, dict):
            continue
        vals = []
        for v in s.get("values") or []:
            try:
                vals.append(float(v))
            except Exception:
                vals.append(_norm_visual_text(v))
        series.append({"name": _norm_visual_text(s.get("name")), "values": vals})
    if not cats or not series:
        return None
    return {"categories": cats, "series": series}


def _table_data_matches(expected: list[list[str]], actual: list[list[str]]) -> bool:
    if len(expected) != len(actual):
        return False
    for er, ar in zip(expected, actual):
        if len(er) != len(ar):
            return False
        if any(_norm_visual_text(a) != _norm_visual_text(b) for a, b in zip(er, ar)):
            return False
    return True


def _values_match(a: Any, b: Any) -> bool:
    try:
        fa, fb = float(a), float(b)
        return abs(fa - fb) <= max(1e-9, abs(fb) * 1e-7)
    except Exception:
        return _norm_visual_text(a) == _norm_visual_text(b)


def _chart_data_matches(expected: dict[str, Any], actual: dict[str, Any]) -> bool:
    ec, ac = expected.get("categories") or [], actual.get("categories") or []
    if [ _norm_visual_text(x) for x in ec ] != [ _norm_visual_text(x) for x in ac ]:
        return False
    es, as_ = expected.get("series") or [], actual.get("series") or []
    if len(es) != len(as_):
        return False
    for e, a in zip(es, as_):
        if e.get("name") and _norm_visual_text(e.get("name")) != _norm_visual_text(a.get("name")):
            return False
        ev, av = e.get("values") or [], a.get("values") or []
        if len(ev) != len(av):
            return False
        if any(not _values_match(x, y) for x, y in zip(ev, av)):
            return False
    return True


def _jaccard(a: str, b: str) -> float:
    def toks(s: str) -> set[str]:
        s = s.casefold()
        return set(re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", s))
    A, B = toks(a), toks(b)
    if not A or not B:
        return 0.0
    return len(A & B) / float(len(A | B))


def _slide_notes_core(notes: str) -> str:
    n = str(notes or "")
    n = re.split(r"\n\s*(?:Evidence:|\[evidence\])", n, flags=re.I)[0]
    n = re.split(r"\n\s*\[Q&A backup\]", n, flags=re.I)[0]
    return n


def _talk_time_minutes(notes_list: list[str]) -> float:
    """Rough spoken length: 130 English words/min, 220 CJK chars/min."""
    words = 0
    cjk = 0
    for notes in notes_list:
        core = _slide_notes_core(notes)
        words += len(re.findall(r"[A-Za-z][A-Za-z0-9'\-]*", core))
        cjk += len(re.findall(r"[\u4e00-\u9fff]", core))
    return round(words / 130.0 + cjk / 220.0, 2)


def _template_digests(path: str | Path) -> tuple[dict[str, Any], dict[str, Any]]:
    return P.package_digests(str(path)), P.package_canonical_digests(str(path))


def _compare_digests(a: dict[str, Any], b: dict[str, Any]) -> dict[str, Any]:
    res = {}
    for kind in ("masters", "layouts", "themes"):
        aa = a.get(kind, {})
        bb = b.get(kind, {})
        raw = all(bb.get(k) == v for k, v in aa.items())
        res[kind + "_raw"] = raw
        res[kind + "_added"] = sorted(set(bb) - set(aa))
        res[kind + "_missing"] = sorted(set(aa) - set(bb))
    return res


def _find_style_source(args: argparse.Namespace, workdir: Path, case_data: Any,
                       edit_report: Any) -> tuple[str | None, str]:
    if getattr(args, "template", None):
        return str(args.template), "explicit-template"
    if getattr(args, "source_deck", None):
        return str(args.source_deck), "explicit-source-deck"
    if isinstance(edit_report, dict) and edit_report.get("deck"):
        return str(edit_report["deck"]), "edit-report-source"
    if isinstance(case_data, dict):
        re_ = case_data.get("route_evidence") or {}
        rh = str(case_data.get("route_hint") or "")
        if rh.startswith("edit") and re_.get("starting_decks"):
            return str(re_["starting_decks"][0]), "case-starting-deck"
        if re_.get("templates"):
            return str(re_["templates"][0]), "case-template"
    tm = _load(workdir / "template_map.json")
    if isinstance(tm, dict) and tm.get("primary_template"):
        return str(tm["primary_template"]), "template-map"
    br = _load(workdir / "assembly_report.json")
    if isinstance(br, dict):
        t = (br.get("template") or {}).get("path")
        if t:
            return str(t), "assembly-report"
    return None, "none"


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--deck", default="/app/output/deck.pptx")
    ap.add_argument("--outline", default=None)
    ap.add_argument("--case", default=None)
    ap.add_argument("--workdir", default="/app/work")
    ap.add_argument("--out", default="/app/output/verification.json")
    ap.add_argument("--materials-index", default=None)
    ap.add_argument("--render-report", default=None)
    ap.add_argument("--template", default=None)
    ap.add_argument("--source-deck", default=None)
    ap.add_argument("--min-slides", type=int, default=None)
    ap.add_argument("--max-slides", type=int, default=None)
    ap.add_argument("--target-slides", type=int, default=None)
    args = ap.parse_args()
    workdir = Path(args.workdir)
    deck_path = Path(args.deck)
    if not deck_path.is_file():
        print(json.dumps({"status": "error", "reason": "deck not found: %s" % deck_path}, ensure_ascii=False))
        return 2
    report: dict[str, Any] = {
        "schema_version": "deck-verification/v1",
        "generated_at": C.now_iso(),
        "deck": str(deck_path.resolve()),
        "checks": [],
        "slide_checks": [],
        "warnings": [],
    }
    checks = report["checks"]
    def add_check(cid: str, level: str, message: str, **extra: Any) -> None:
        item = {"id": cid, "level": level, "message": message}
        item.update(extra)
        checks.append(item)
    # ---- load deck --------------------------------------------------------
    try:
        deck_analysis = P.analyze_pptx(str(deck_path), detailed=True)
        prs = Presentation(str(deck_path)) if Presentation is not None else None
    except Exception as exc:  # noqa: BLE001
        add_check("deck_open", "fail", "deck could not be opened: %s" % exc)
        report["status"] = "fail"
        report["summary"] = {"pass": 0, "warn": 0, "fail": 1}
        C.write_json(args.out, report)
        print(json.dumps({"status": "fail", "reason": "deck open failed: %s" % exc}, ensure_ascii=False))
        return 1
    add_check("deck_open", "pass", "deck opens and is readable")
    slide_count = int(deck_analysis.get("slide_count") or 0)
    add_check("slide_count_nonzero", "pass" if slide_count > 0 else "fail",
              "%d slide(s) found" % slide_count)
    # ---- case / constraints ----------------------------------------------
    case_data = _load(workdir / "case-parsed.json")
    if args.case and Path(args.case).is_file():
        raw_case = _load(args.case)
        if isinstance(raw_case, dict) and isinstance(case_data, dict):
            # Preserve intake's parsed constraints; only use raw case if needed.
            pass
    route_hint = str((case_data or {}).get("route_hint") or "") if isinstance(case_data, dict) else ""
    constraints = ((case_data or {}).get("constraints") or {}) if isinstance(case_data, dict) else {}
    target = args.target_slides if args.target_slides is not None else constraints.get("target_slides")
    max_s = args.max_slides if args.max_slides is not None else constraints.get("max_slides")
    min_s = args.min_slides if args.min_slides is not None else constraints.get("min_slides")
    try:
        target = int(target) if target is not None else None
        max_s = int(max_s) if max_s is not None else None
        min_s = int(min_s) if min_s is not None else None
    except Exception:
        target = max_s = min_s = None
    if target is not None or max_s is not None or min_s is not None:
        ok = True
        if target is not None:
            ok = ok and slide_count == target
            add_check("slide_count_target", "pass" if slide_count == target else "fail",
                      "deck has %d slides; target is %s" % (slide_count, target))
        if max_s is not None:
            ok = ok and slide_count <= max_s
            add_check("slide_count_max", "pass" if slide_count <= max_s else "fail",
                      "deck has %d slides; maximum is %s" % (slide_count, max_s))
        if min_s is not None:
            ok = ok and slide_count >= min_s
            add_check("slide_count_min", "pass" if slide_count >= min_s else "fail",
                      "deck has %d slides; minimum is %s" % (slide_count, min_s))
    report["constraints"] = {"target_slides": target, "max_slides": max_s, "min_slides": min_s}
    # ---- outline / evidence map ------------------------------------------
    outline_path = _outline_path(args, workdir, route_hint)
    outline_doc = _load(outline_path) if outline_path else None
    outline_slides: list[dict[str, Any]] = []
    outline_derived = False
    if isinstance(outline_doc, dict):
        raw_slides = outline_doc.get("slides") or outline_doc.get("pages") or []
        if isinstance(raw_slides, list) and raw_slides:
            outline_slides = [_normalize_outline_slide(s if isinstance(s, dict) else {}) for s in raw_slides]
            report["outline"] = {"path": str(outline_path.resolve()), "slide_count": len(outline_slides)}
        else:
            outline_doc = None
    if not outline_slides:
        outline_slides = _deck_outline(deck_analysis)["slides"]
        outline_derived = True
        add_check("evidence_map_present", "fail",
                  "no outline/evidence-map file found (or it has no slides); per-slide evidence cannot be verified",
                  hint="write /app/work/final_outline.json or pass --outline")
    else:
        add_check("evidence_map_present", "pass", "outline/evidence map: %s" % outline_path)
    if not outline_derived and len(outline_slides) != slide_count:
        add_check("outline_slide_count_match", "fail",
                  "outline has %d slide(s), deck has %d" % (len(outline_slides), slide_count))
    elif outline_slides:
        add_check("outline_slide_count_match", "pass",
                  "outline and deck both have %d slides" % slide_count)
    # ---- sources ----------------------------------------------------------
    mat_path = Path(args.materials_index) if args.materials_index else workdir / "materials_index.json"
    sources = _load_sources(mat_path)
    if sources:
        add_check("sources_available", "pass", "%d source item(s) parsed for quote/number checks" % len(sources))
    else:
        add_check("sources_available", "warn", "no materials_index.json found; quote/number checks are limited")
    source_all_tokens: set[str] = set()
    for s in sources:
        source_all_tokens |= _tokens_extended(s["full_text"])
    # Case constraints such as "10 minutes" legitimately appear in slide
    # subtitles/footers even though they are not in the paper.
    case_tokens: set[str] = set()
    for _pref, _key, _val in C.walk_scalars(constraints):
        if isinstance(_val, (int, float)) and not isinstance(_val, bool):
            case_tokens |= _tokens(str(_val))
    # ---- per-slide checks -------------------------------------------------
    evidence_results: list[dict[str, Any]] = []
    number_issues_total = 0
    for i, (s_info, o_info) in enumerate(zip(deck_analysis.get("slides") or [], outline_slides), 1):
        slide_check: dict[str, Any] = {
            "slide": i, "deck_title": s_info.get("title") or "",
            "outline_title": o_info.get("title") or "",
            "layout": s_info.get("layout") or "",
        }
        title = str(s_info.get("title") or "").strip()
        notes = str(s_info.get("notes") or "").strip()
        prs_slide = None
        try:
            prs_slide = prs.slides[i - 1] if prs is not None else None
        except Exception:
            prs_slide = None
        actual_table_data = _actual_tables(prs_slide)
        actual_chart_data = _actual_charts(prs_slide)
        if not title:
            add_check("slide_title", "fail", "slide %d has no title" % i, slide=i)
            slide_check["title_ok"] = False
        else:
            slide_check["title_ok"] = True
            if title.casefold() in GENERIC_TITLES:
                add_check("action_title", "warn",
                          "slide %d title is a generic label: %r" % (i, title), slide=i)
        if outline_derived:
            pass
        elif title and o_info.get("title") and C.norm_match(title) != C.norm_match(o_info["title"]):
            add_check("title_matches_outline", "fail",
                      "slide %d title differs from the outline" % i,
                      slide=i, deck_title=title, outline_title=o_info["title"])
        if not notes:
            add_check("speaker_notes", "fail", "slide %d has no speaker notes" % i, slide=i)
            slide_check["notes_ok"] = False
        else:
            slide_check["notes_ok"] = True
        evidence = o_info.get("evidence") or []
        slide_check["evidence_count"] = len(evidence)
        if not evidence:
            add_check("slide_evidence", "fail", "slide %d has no evidence mapping" % i, slide=i)
        else:
            add_check("slide_evidence", "pass",
                      "slide %d has %d evidence item(s)" % (i, len(evidence)), slide=i)
        # evidence quote checks
        slide_ev_results = []
        ev_tokens: set[str] = set()
        cited_page_tokens: set[str] = set()
        for ei, ev in enumerate(evidence, 1):
            res = _check_quote(sources, ev) if sources else {"status": "unchecked", "level": "warn",
                                                             "detail": "no source text available"}
            q = str(ev.get("quote") or "")
            ev_tokens |= _tokens_extended(q)
            pages = _evidence_pages(ev.get("page"))
            for src in sources:
                for pno in pages:
                    pt = src["page_texts"].get(pno)
                    if pt is None:
                        for k, v in src["page_texts"].items():
                            if str(k) == str(pno):
                                pt = v
                                break
                    if pt:
                        cited_page_tokens |= _tokens_extended(pt)
            item = {"slide": i, "index": ei, "type": ev.get("type") or "",
                    "locator": ev.get("locator") or "", "page": ev.get("page"), **res}
            slide_ev_results.append(item)
            evidence_results.append(item)
            if res.get("level") == "fail":
                add_check("evidence_quote", "fail",
                          "slide %d evidence %d: %s" % (i, ei, res.get("detail")), slide=i,
                          locator=ev.get("locator") or "")
            elif res.get("level") == "warn":
                add_check("evidence_quote", "warn",
                          "slide %d evidence %d: %s" % (i, ei, res.get("detail")), slide=i,
                          locator=ev.get("locator") or "")
        slide_check["evidence_checks"] = slide_ev_results
        # numeric token checks on visible slide text
        vis = _visible_text(s_info)
        chart_num_text = _chart_value_text(prs_slide)
        if chart_num_text:
            vis = (vis + "\n" + chart_num_text).strip()
        clean = _clean_visible_text(vis)
        slide_tokens = _tokens(clean)
        supported = sorted(t for t in slide_tokens if (t in ev_tokens or t in cited_page_tokens or t in case_tokens))
        elsewhere = sorted(t for t in slide_tokens if t not in ev_tokens and t not in cited_page_tokens
                           and t not in case_tokens and t in source_all_tokens)
        unsupported = sorted(t for t in slide_tokens if t not in ev_tokens and t not in cited_page_tokens
                             and t not in case_tokens and t not in source_all_tokens)
        # only report when source text is actually available
        if sources:
            if unsupported:
                number_issues_total += len(unsupported)
                add_check("numeric_support", "warn",
                          "slide %d has numeric token(s) not found in any source: %s" % (i, ", ".join(unsupported[:12])),
                          slide=i, tokens=unsupported[:30])
            elif elsewhere:
                add_check("numeric_support", "warn",
                          "slide %d numeric token(s) occur in the source but not in the cited evidence/page: %s"
                          % (i, ", ".join(elsewhere[:12])), slide=i, tokens=elsewhere[:30])
        slide_check["numeric_tokens"] = {
            "supported": supported[:40], "in_source_elsewhere": elsewhere[:40],
            "unsupported": unsupported[:40],
        }
        # notes overlap check
        overlap = _jaccard(_slide_notes_core(notes), vis)
        slide_check["notes_overlap_jaccard"] = round(overlap, 3)
        if notes and vis and overlap > 0.6:
            add_check("notes_not_slides", "warn",
                      "slide %d speaker notes overlap heavily with visible slide text (Jaccard %.2f)" % (i, overlap),
                      slide=i)
        # bullet count
        bullet_count = len(o_info.get("bullets") or [])
        slide_check["bullet_count"] = bullet_count
        if bullet_count > 5:
            add_check("bullet_density", "warn",
                      "slide %d has %d bullets (recommended <= 5)" % (i, bullet_count), slide=i)
        # figure/table completeness
        actual_pics = sum(1 for sh in s_info.get("shapes") or []
                          if sh.get("kind") in ("picture", "picture-in-placeholder"))
        actual_tables = sum(1 for sh in s_info.get("shapes") or [] if sh.get("kind") == "table")
        actual_charts = sum(1 for sh in s_info.get("shapes") or [] if sh.get("kind") == "chart")
        slide_check["actual_pictures"] = actual_pics
        slide_check["actual_tables"] = actual_tables
        slide_check["actual_charts"] = actual_charts
        slide_check["expected_figures"] = o_info.get("expected_figures", 0)
        slide_check["expected_tables"] = o_info.get("expected_tables", 0)
        slide_check["expected_charts"] = o_info.get("expected_charts", 0)
        if o_info.get("expected_figures", 0) > actual_pics:
            add_check("figure_placement", "fail" if not outline_derived else "warn",
                      "slide %d expects %d figure(s), found %d picture(s)" % (
                          i, o_info.get("expected_figures", 0), actual_pics), slide=i)
        if o_info.get("expected_tables", 0) > actual_tables:
            add_check("table_placement", "fail" if not outline_derived else "warn",
                      "slide %d expects %d table(s), found %d table(s)" % (
                          i, o_info.get("expected_tables", 0), actual_tables), slide=i)
        if o_info.get("expected_charts", 0) > actual_charts:
            add_check("chart_placement", "fail" if not outline_derived else "warn",
                      "slide %d expects %d chart(s), found %d chart(s)" % (
                          i, o_info.get("expected_charts", 0), actual_charts), slide=i)
        # ---- table/chart data binding: compare actual stored data to outline --
        expected_table_specs = [t for t in (o_info.get("tables") or [])
                                if isinstance(t, dict) and not t.get("missing")]
        expected_table_rows = [r for r in (_expected_table_rows(t) for t in expected_table_specs) if r]
        remaining_tables = list(actual_table_data)
        table_verified = 0
        table_mismatch = None
        for ti, exp_rows in enumerate(expected_table_rows, 1):
            match_at = None
            for ai, act_rows in enumerate(remaining_tables):
                if _table_data_matches(exp_rows, act_rows):
                    match_at = ai
                    break
            if match_at is None:
                table_mismatch = ("expected table %d (%d row(s)) did not match any stored table; "
                                  "stored tables: %s" % (
                                      ti, len(exp_rows),
                                      [len(t) for t in remaining_tables]))
                break
            remaining_tables.pop(match_at)
            table_verified += 1
        slide_check["table_data"] = {"expected": len(expected_table_rows),
                                     "verified": table_verified}
        if table_mismatch:
            add_check("table_data_mismatch", "fail",
                      "slide %d table data differs from the outline: %s" % (i, table_mismatch), slide=i)
        elif table_verified:
            add_check("table_data", "pass",
                      "slide %d stored table rows match the outline (%d table(s))" % (i, table_verified), slide=i)
        expected_chart_specs = [c for c in (o_info.get("charts") or [])
                                if isinstance(c, dict) and not c.get("missing")]
        expected_charts = [c for c in (_expected_chart(c) for c in expected_chart_specs) if c]
        remaining_charts = list(actual_chart_data)
        chart_verified = 0
        chart_mismatch = None
        for ci, exp_chart in enumerate(expected_charts, 1):
            match_at = None
            for ai, act_chart in enumerate(remaining_charts):
                if _chart_data_matches(exp_chart, act_chart):
                    match_at = ai
                    break
            if match_at is None:
                chart_mismatch = ("expected chart %d (%s series, %d categories) did not match any stored chart" % (
                    ci, len(exp_chart.get("series") or []), len(exp_chart.get("categories") or [])))
                break
            remaining_charts.pop(match_at)
            chart_verified += 1
        slide_check["chart_data"] = {"expected": len(expected_charts),
                                     "verified": chart_verified}
        if chart_mismatch:
            add_check("chart_data_mismatch", "fail",
                      "slide %d native chart data differs from the outline: %s" % (i, chart_mismatch), slide=i)
        elif chart_verified:
            add_check("chart_data", "pass",
                      "slide %d stored chart categories/series match the outline (%d chart(s))" % (
                          i, chart_verified), slide=i)
        # ---- source-level provenance for visual data --------------------------
        visual_tokens: set[str] = set()
        for rows in expected_table_rows:
            visual_tokens |= _tokens(_clean_visible_text(" ".join(" ".join(r) for r in rows)))
        for ch in expected_charts:
            visual_tokens |= _tokens(_clean_visible_text(" ".join(ch.get("categories") or [])))
            for ser in ch.get("series") or []:
                visual_tokens |= _tokens(_clean_visible_text(" ".join(
                    "%g" % v if isinstance(v, float) else str(v) for v in (ser.get("values") or []))))
        if sources and visual_tokens:
            cited_visual = ev_tokens | cited_page_tokens | case_tokens
            uncited = sorted(t for t in visual_tokens if t not in cited_visual)
            unsupported_visual = sorted(t for t in uncited if t not in source_all_tokens)
            slide_check["visual_data_provenance"] = {
                "tokens": len(visual_tokens), "uncited": uncited[:30],
                "unsupported": unsupported_visual[:30],
            }
            if unsupported_visual:
                add_check("visual_data_source", "warn",
                          "slide %d table/chart value(s) not found in any source material: %s" % (
                              i, ", ".join(unsupported_visual[:12])), slide=i,
                          tokens=unsupported_visual[:30])
            elif uncited:
                add_check("visual_data_citation", "warn",
                          "slide %d table/chart value(s) occur in source but not in the cited evidence/page: %s" % (
                              i, ", ".join(uncited[:12])), slide=i, tokens=uncited[:30])
        # ---- caption/source metadata and rendered caption checks -------------
        vis_norm = _norm_visual_text(vis).casefold()
        for label, key in (("figure", "figures"), ("table", "tables"), ("chart", "charts")):
            for vi, item in enumerate(o_info.get(key) or [], 1):
                if not isinstance(item, dict) or item.get("missing"):
                    continue
                cap = str(item.get("caption") or "").strip()
                source_loc = str(item.get("source_loc") or item.get("source") or item.get("locator") or "").strip()
                if not cap:
                    add_check("visual_caption_missing", "warn",
                              "slide %d %s %d has no caption" % (i, label, vi), slide=i)
                elif _norm_visual_text(cap).casefold() not in vis_norm:
                    add_check("caption_not_rendered", "warn",
                              "slide %d %s %d caption was not found in rendered slide text" % (i, label, vi),
                              slide=i)
                if not source_loc:
                    add_check("visual_source_loc_missing", "warn",
                              "slide %d %s %d has no source_loc" % (i, label, vi), slide=i)
        # layout picture-placeholder risk
        lay = None
        try:
            lay = prs.slides[i - 1].slide_layout if prs is not None else None
        except Exception:
            lay = None
        if lay is not None:
            ph_types = [P.ph_type_name(ph) for ph in lay.placeholders]
            if any(t in P.PICTURE_TYPES for t in ph_types):
                add_check("picture_placeholder_layout", "warn",
                          "slide %d uses a layout with a PICTURE placeholder; some office renderers draw placeholder prompts"
                          % i, slide=i)
        report["slide_checks"].append(slide_check)
    report["evidence_checks"] = evidence_results
    if sources:
        if number_issues_total:
            add_check("numeric_tokens_overall", "warn",
                      "%d numeric token(s) could not be tied to the source materials" % number_issues_total)
        else:
            add_check("numeric_tokens_overall", "pass",
                      "all numeric tokens on visible slides were found in the cited evidence or source")
    # ---- notes count summary ---------------------------------------------
    notes_missing = [s["slide"] for s in report["slide_checks"] if not s.get("notes_ok")]
    if notes_missing:
        add_check("notes_all_slides", "fail", "slides without notes: %s" % notes_missing)
    else:
        add_check("notes_all_slides", "pass", "every slide has non-empty speaker notes")
    # ---- image aspect/crop checks ----------------------------------------
    if prs is not None:
        image_issues = 0
        for si, slide in enumerate(prs.slides, 1):
            for sh in slide.shapes:
                if not P.shape_is_picture(sh):
                    continue
                try:
                    img = sh.image
                    iw, ih = img.size
                    w, h = int(sh.width), int(sh.height)
                    if iw and ih and w and h:
                        diff = abs((w / float(h)) - (iw / float(ih))) / max(1e-9, iw / float(ih))
                        crop = None
                        try:
                            sr = sh._element.find(".//a:srcRect", P.NS)
                            if sr is not None and any(v not in ("0", None) for v in sr.attrib.values()):
                                crop = dict(sr.attrib)
                        except Exception:
                            pass
                        if crop:
                            image_issues += 1
                            add_check("image_crop", "warn",
                                      "slide %d picture %r has a crop rectangle %s; check that source content is not clipped"
                                      % (si, sh.name, crop), slide=si)
                        elif diff > 0.02:
                            image_issues += 1
                            add_check("image_aspect", "warn",
                                      "slide %d picture %r aspect differs from its native aspect by %.1f%%"
                                      % (si, sh.name, diff * 100), slide=si)
                except Exception:
                    continue
        if image_issues == 0:
            add_check("image_geometry", "pass", "no picture crop/distortion detected")
    # ---- template preservation -------------------------------------------
    edit_report = _load(workdir / "edit_report.json")
    style_path, style_how = _find_style_source(args, workdir, case_data, edit_report)
    if style_path and Path(style_path).is_file():
        try:
            before_raw, before_can = _template_digests(style_path)
            after_raw, after_can = _template_digests(str(deck_path))
            raw_cmp = _compare_digests(before_raw, after_raw)
            can_cmp = _compare_digests(before_can, after_can)
            report["template"] = {"source": style_path, "how": style_how,
                                  "raw": raw_cmp, "canonical": can_cmp}
            layout_keys = ("masters", "layouts", "themes")
            canonical_ok = all(can_cmp[k + "_raw"] for k in layout_keys)
            raw_ok = all(raw_cmp[k + "_raw"] for k in layout_keys)
            level = "pass" if canonical_ok else "fail"
            add_check("template_preservation", level,
                      "master/layout/theme preservation: raw=%s canonical=%s (source %s)"
                      % (raw_ok, canonical_ok, style_path),
                      raw_ok=raw_ok, canonical_ok=canonical_ok)
        except Exception as exc:  # noqa: BLE001
            add_check("template_preservation", "warn", "template preservation check failed: %s" % exc)
    else:
        add_check("template_preservation", "warn", "no style source/template found to compare")
    if isinstance(edit_report, dict) and edit_report.get("preservation"):
        ep = edit_report["preservation"]
        report["edit_preservation"] = ep
        expected = ep.get("untouched_slides_expected")
        raw_untouched = ep.get("untouched_slides_raw_identical")
        ok = (expected is not None and raw_untouched == expected and
              ep.get("masters_untouched_raw", True) and ep.get("layouts_untouched_raw", True) and
              ep.get("themes_untouched_raw", True))
        add_check("edit_preservation", "pass" if ok else "fail",
                  "untouched slides raw-identical %s/%s; masters/layouts/themes raw preserved=%s"
                  % (raw_untouched, expected,
                     all(ep.get(k, True) for k in ("masters_untouched_raw", "layouts_untouched_raw", "themes_untouched_raw"))))
    # ---- render report ----------------------------------------------------
    render_path = Path(args.render_report) if args.render_report else None
    if render_path is None:
        for cand in (workdir / "render" / "render-report.json",
                     Path("/app/output/render/render-report.json"),
                     Path("/app/output/render_report.json")):
            if cand.is_file():
                render_path = cand
                break
    render_report = _load(render_path) if render_path else None
    if isinstance(render_report, dict):
        report["render"] = render_report
        ok = render_report.get("render_status") == "ok"
        page_ok = render_report.get("page_count_match")
        if ok and page_ok is not False:
            add_check("render_preview", "pass",
                      "rendered PDF found (%s pages)" % render_report.get("pdf_page_count"))
        else:
            add_check("render_preview", "warn",
                      "render preview is unavailable or page count is uncertain: %s" % render_report.get("render_status"))
    else:
        add_check("render_preview", "warn",
                  "no render-report.json found; produce a PDF/PNG preview with the office/pdf renderer")
    # ---- fixed audience/time constraint audit -----------------------------
    try:
        talk = _talk_time_minutes([str(s.get("notes") or "") for s in (deck_analysis.get("slides") or [])])
        duration = constraints.get("duration_min") if isinstance(constraints, dict) else None
        if duration is None and isinstance(constraints, dict):
            duration = constraints.get("duration_minutes")
        try:
            duration = float(duration) if duration is not None else None
        except Exception:
            duration = None
        ratio = (talk / duration) if (duration and duration > 0) else None
        within = None
        if ratio is not None:
            within = 0.4 <= ratio <= 2.0
            # Notes are often speaker cues, not a verbatim script, so this is
            # an informative audit (also stored in result.constraint_audit)
            # rather than a hard warning.
            add_check("time_budget", "pass" if within else "info",
                      "estimated talk time %.1f min for a %g-min target (ratio %.2f)" % (
                          talk, duration, ratio),
                      duration_min=duration, talk_time_est_min=talk)
        report["constraint_audit"] = {
            "audience": (constraints.get("audience") if isinstance(constraints, dict) else None),
            "target_slides": target,
            "max_slides": max_s,
            "min_slides": min_s,
            "slide_count": slide_count,
            "duration_min": duration,
            "talk_time_est_min": talk,
            "talk_time_ratio": round(ratio, 2) if ratio is not None else None,
            "within_time_budget": within,
            "method": "notes word/CJK estimate: 130 English words/min + 220 CJK chars/min; evidence blocks excluded",
        }
    except Exception as exc:  # noqa: BLE001
        report["constraint_audit"] = {"error": str(exc)}
    # ---- report assembly --------------------------------------------------
    counts = {"pass": 0, "warn": 0, "fail": 0}
    for ch in checks:
        lv = ch.get("level")
        if lv in counts:
            counts[lv] += 1
    report["summary"] = counts
    report["status"] = "fail" if counts["fail"] else ("warn" if counts["warn"] else "pass")
    report["ready_for_delivery"] = counts["fail"] == 0
    report["route_hint"] = route_hint
    report["slide_count"] = slide_count
    report["outline"] = report.get("outline") or {"derived_from_deck": True}
    out_path = Path(args.out)
    C.write_json(out_path, report)
    C.append_log(workdir, "verify_deck.py", sys.argv, "ok",
                 "verification %s" % report["status"], {"out": str(out_path.resolve())})
    failures = [c for c in checks if c.get("level") == "fail"]
    warnings = [c for c in checks if c.get("level") == "warn"]
    summary = {
        "status": report["status"], "ready_for_delivery": report["ready_for_delivery"],
        "deck": str(deck_path.resolve()), "slide_count": slide_count,
        "summary": counts, "failures": failures[:20], "warnings": warnings[:20],
        "verification": str(out_path.resolve()),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if counts["fail"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
