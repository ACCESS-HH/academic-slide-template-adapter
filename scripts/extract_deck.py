#!/usr/bin/env python3
"""extract_deck.py - turn an existing deck into an adaptation outline skeleton.

This is the bridge for template/layout adaptation when the case supplies a
starting deck and a target template.  It reads real slide content, exports
pictures to source_assets/, extracts native tables and chart data, parses
notes and [evidence] blocks, and writes an outline.json that build_deck.py can
rebuild with the target template.  It never copies the source deck's masters,
layouts or theme, and it never invents evidence.

Usage:
    python extract_deck.py --deck /input/starting_deck.pptx \
        --outline /app/work/outline_from_deck.json \
        --report /app/work/source_deck_content.json \
        [--assets /app/work/source_assets] [--case /input/case.json] \
        [--template /input/template.pptx] [--workdir /app/work]
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402
import pptx_common as P  # noqa: E402

try:
    from pptx import Presentation  # type: ignore
except Exception:  # pragma: no cover
    Presentation = None  # type: ignore

CAPTION_RE = re.compile(r"^\s*(?:Figure|Fig\.?|Table|Tab\.?|图|表)\s*[A-Za-z]?\d+(?:[.\-]\d+)*[A-Za-z]?\s*[:：.、\-–—]?\s*", re.I)
EVIDENCE_BLOCK_RE = re.compile(r"\[evidence\](.*?)(?=\n\s*\[|\Z)", re.I | re.S)
DECORATIVE_RE = re.compile(r"(logo|icon|decorative|watermark|装饰|标志|图标|水印)", re.I)
CLOSING_RE = re.compile(r"(thanks|thank you|summary|takeaway|conclusion|结论|小结|总结|致谢|谢谢)", re.I)
SECTION_RE = re.compile(r"(section|part\s+\d|章节|部分|过渡)", re.I)


def _in_emu(v: Any) -> float:
    try:
        return round(float(v) / 914400.0, 3)
    except Exception:
        return 0.0


def _shape_rect(sh: Any) -> list[float]:
    return [_in_emu(getattr(sh, "left", 0)), _in_emu(getattr(sh, "top", 0)),
            _in_emu(getattr(sh, "width", 0)), _in_emu(getattr(sh, "height", 0))]


def _iter_shapes(shapes: Any):
    for sh in shapes:
        yield sh
        try:
            if str(getattr(sh, "shape_type", "")).startswith("GROUP"):
                yield from _iter_shapes(sh.shapes)
        except Exception:
            continue


def _alt_text(sh: Any) -> str:
    try:
        el = sh._element
        for path in ("nvPicPr", "nvGraphicFramePr", "nvSpPr"):
            node = getattr(el, path, None)
            if node is not None:
                c = node.cNvPr
                return (c.get("descr") or c.get("title") or "").strip()
    except Exception:
        pass
    return ""


def _is_chrome(sh: Any) -> bool:
    if not getattr(sh, "is_placeholder", False):
        return False
    try:
        return P.ph_type_name(sh) in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")
    except Exception:
        return False


def _text_runs(sh: Any) -> list[dict[str, Any]]:
    out = []
    if not (getattr(sh, "has_text_frame", False) and sh.has_text_frame):
        return out
    for p in sh.text_frame.paragraphs:
        txt = p.text or ""
        if not txt.strip():
            continue
        sizes = []
        bold = False
        for r in p.runs:
            try:
                if r.font.size is not None:
                    sizes.append(float(r.font.size.pt))
            except Exception:
                pass
            bold = bold or bool(getattr(r.font, "bold", False))
        out.append({"text": txt.strip(), "level": int(getattr(p, "level", 0) or 0),
                    "size_pt": (max(sizes) if sizes else None), "bold": bold})
    return out


def _shape_text(sh: Any) -> str:
    try:
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            return (sh.text_frame.text or "").strip()
    except Exception:
        pass
    return ""


def _caption_near(media_rect: list[float], text_shapes: list[dict[str, Any]],
                  consumed: set[int]) -> dict[str, Any] | None:
    mx, my, mw, mh = media_rect
    best = None
    best_score = None
    for t in text_shapes:
        if t["id"] in consumed:
            continue
        tx, ty, tw, th = t["rect"]
        # overlap horizontally
        overlap = max(0.0, min(mx + mw, tx + tw) - max(mx, tx))
        if overlap < max(0.5, min(mw, tw) * 0.25):
            continue
        # caption is normally immediately below or immediately above the media
        if not (my - 0.25 <= ty <= my + mh + 1.25):
            continue
        cap = t["text"]
        match = bool(CAPTION_RE.match(cap))
        distance = min(abs(ty - (my + mh)), abs((ty + th) - my))
        if not match and distance > 0.5:
            continue
        score = (0 if match else 1, distance)
        if best_score is None or score < best_score:
            best_score = score
            best = t
    return best


def _parse_evidence(notes: str) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for m in EVIDENCE_BLOCK_RE.finditer(notes or ""):
        block = m.group(1)
        fields: dict[str, str] = {}
        for line in block.splitlines():
            if "=" in line:
                k, v = line.split("=", 1)
                fields[k.strip().casefold()] = v.strip()
            elif ":" in line:
                k, v = line.split(":", 1)
                if k.strip().casefold() in ("source", "location", "locator", "page", "quote", "figure", "table"):
                    fields[k.strip().casefold()] = v.strip()
        quote = fields.get("quote") or fields.get("text") or ""
        locator = fields.get("location") or fields.get("locator") or fields.get("source") or ""
        if quote and locator:
            ev = {"type": "quote", "locator": locator, "quote": quote,
                  "source": fields.get("source", "")}
            if fields.get("page"):
                try:
                    ev["page"] = int(re.match(r"\d+", fields["page"]).group(0))
                except Exception:
                    ev["page"] = fields["page"]
            out.append(ev)
    return out


def _chart_kind(chart: Any) -> tuple[str, str]:
    raw = str(getattr(chart, "chart_type", ""))
    name = raw.split()[0].split(".")[-1].upper()
    mapping = [
        ("COLUMN", "column"), ("BAR", "bar"), ("LINE", "line"), ("AREA", "area"),
        ("PIE", "pie"), ("DOUGHNUT", "doughnut"), ("SCATTER", "scatter"),
        ("BUBBLE", "bubble"), ("RADAR", "radar"), ("STOCK", "stock"),
    ]
    for prefix, kind in mapping:
        if name.startswith(prefix):
            return kind, name
    return "column", name


def _axis_title(axis: Any) -> str:
    try:
        if axis is not None and axis.has_title:
            return axis.axis_title.text_frame.text.strip()
    except Exception:
        pass
    return ""


def _extract_chart(shape: Any) -> dict[str, Any]:
    chart = shape.chart
    kind, enum_name = _chart_kind(chart)
    out: dict[str, Any] = {
        "kind": kind, "chart_type_enum": enum_name,
        "title": "", "categories": [], "series": [],
        "x_title": "", "y_title": "", "legend": False, "data_labels": False,
        "shape_rect_in": _shape_rect(shape),
    }
    try:
        if chart.has_title and chart.chart_title.has_text_frame:
            out["title"] = chart.chart_title.text_frame.text.strip()
    except Exception:
        pass
    try:
        out["legend"] = bool(chart.has_legend)
    except Exception:
        pass
    try:
        plot = chart.plots[0]
        out["data_labels"] = bool(getattr(plot, "has_data_labels", False))
        cats = []
        try:
            cats = [str(c) for c in plot.categories]
        except Exception:
            cats = []
        out["categories"] = cats
        series = []
        for s in plot.series:
            try:
                name = str(s.name or "")
            except Exception:
                name = ""
            vals = []
            try:
                for v in s.values:
                    try:
                        vals.append(float(v))
                    except Exception:
                        vals.append(v)
            except Exception:
                vals = []
            series.append({"name": name, "values": vals})
        out["series"] = series
    except Exception as exc:  # noqa: BLE001
        out["unsupported"] = "series/categories could not be extracted: %s" % exc
    try:
        out["x_title"] = _axis_title(getattr(chart, "category_axis", None))
    except Exception:
        pass
    try:
        out["y_title"] = _axis_title(getattr(chart, "value_axis", None))
    except Exception:
        pass
    return out


def _image_meta(shape: Any, slide_no: int, image_no: int, assets_dir: Path,
                slide_area: float) -> dict[str, Any]:
    img = shape.image
    ext = (getattr(img, "ext", "") or ".png").lower()
    if not ext.startswith("."):
        ext = "." + ext
    path = assets_dir / ("slide%02d_img%02d%s" % (slide_no, image_no, ext))
    path.write_bytes(img.blob)
    try:
        nw, nh = img.size
    except Exception:
        nw, nh = 0, 0
    rect = _shape_rect(shape)
    area_ratio = (rect[2] * rect[3] / slide_area) if slide_area else 0.0
    alt = _alt_text(shape)
    decorative = bool(DECORATIVE_RE.search(alt)) or (area_ratio < 0.025 and (nw < 160 or nh < 160))
    if not alt and area_ratio < 0.02:
        decorative = True
    return {
        "image": str(path),
        "image_px": [nw, nh],
        "geometry_in": rect,
        "area_ratio": round(area_ratio, 4),
        "alt": alt,
        "decorative_candidate": decorative,
    }


def extract(deck: str, *, outline_path: str, report_path: str, assets_dir: str,
            case_path: str | None = None, template: str | None = None,
            workdir: str | None = None) -> dict[str, Any]:
    if Presentation is None:
        raise RuntimeError("python-pptx is required")
    dp = Path(deck)
    prs = Presentation(str(dp))
    assets = Path(assets_dir)
    assets.mkdir(parents=True, exist_ok=True)
    slide_area = max(0.001, (float(prs.slide_width) / 914400.0) * (float(prs.slide_height) / 914400.0))
    outline_slides: list[dict[str, Any]] = []
    inventory_slides: list[dict[str, Any]] = []
    case_id = None
    if workdir:
        cp = Path(workdir) / "case-parsed.json"
        if cp.is_file():
            try:
                case_id = C.load_json(cp).get("case_id")
            except Exception:
                pass
    case_data = None
    if not case_id:
        try:
            case_deck = C.load_json(case_path) if case_path else None
            if isinstance(case_deck, dict):
                case_data = case_deck
                case_id = case_deck.get("case_id") or case_deck.get("id")
        except Exception:
            pass
    if case_data is None and case_path:
        try:
            case_data = C.load_json(case_path)
        except Exception:
            case_data = None
    if not case_id:
        case_id = dp.stem
    target_slides = None
    if isinstance(case_data, dict):
        cons = case_data.get("constraints") if isinstance(case_data.get("constraints"), dict) else {}
        raw_target = cons.get("target_slides") or cons.get("slide_count") or case_data.get("target_slides") or case_data.get("slide_count")
        try:
            target_slides = int(raw_target) if raw_target is not None else None
        except Exception:
            target_slides = None
    auto_actions: list[str] = []
    open_issues: list[str] = []
    asset_count = 0

    for si, slide in enumerate(prs.slides, 1):
        shapes = list(_iter_shapes(slide.shapes))
        text_shapes: list[dict[str, Any]] = []
        media_shapes: list[dict[str, Any]] = []
        table_shapes: list[dict[str, Any]] = []
        chart_shapes: list[dict[str, Any]] = []
        image_shapes: list[dict[str, Any]] = []
        latent_skipped = 0
        for sh in shapes:
            if _is_chrome(sh):
                latent_skipped += 1
                continue
            txt = _shape_text(sh)
            if txt:
                text_shapes.append({
                    "id": id(sh), "shape": sh, "text": txt,
                    "rect": _shape_rect(sh),
                    "is_placeholder": bool(getattr(sh, "is_placeholder", False)),
                    "placeholder_type": P.ph_type_name(sh) if getattr(sh, "is_placeholder", False) else "",
                    "runs": _text_runs(sh),
                })
            if hasattr(sh, "image"):
                image_shapes.append(sh)
            if getattr(sh, "has_table", False) and sh.has_table:
                table_shapes.append({"shape": sh, "id": id(sh), "media": True})
            if getattr(sh, "has_chart", False) and sh.has_chart:
                chart_shapes.append({"shape": sh, "id": id(sh), "media": True})
        # Title/subtitle/body extraction.
        title = ""
        subtitle = ""
        try:
            tph = slide.shapes.title
            if tph is not None:
                title = _shape_text(tph)
        except Exception:
            pass
        for t in text_shapes:
            if t["placeholder_type"] == "SUBTITLE" and not subtitle:
                subtitle = t["text"]
        # If no title placeholder, try a large top text box.
        if not title:
            for t in sorted(text_shapes, key=lambda x: (x["rect"][1], -max([r.get("size_pt") or 0 for r in x["runs"]] or [0]))):
                if t["rect"][1] <= 1.8 and (max([r.get("size_pt") or 0 for r in t["runs"]] or [0]) >= 22):
                    title = t["text"]
                    t["title_used"] = True
                    auto_actions.append("slide %d: promoted a large top text box to title" % si)
                    break
        # Captions near media (pictures, tables, charts).
        caption_ids: set[int] = set()
        captions: dict[int, str] = {}
        all_media = image_shapes + [x["shape"] for x in table_shapes] + [x["shape"] for x in chart_shapes]
        for m in all_media:
            cap = _caption_near(_shape_rect(m), text_shapes, caption_ids)
            if cap is not None:
                caption_ids.add(cap["id"])
                captions[id(m)] = cap["text"]
        # Images.
        figures: list[dict[str, Any]] = []
        skipped_images: list[dict[str, Any]] = []
        image_no = 0
        for sh in image_shapes:
            image_no += 1
            asset_count += 1
            meta = _image_meta(sh, si, image_no, assets, slide_area)
            if meta["decorative_candidate"]:
                skipped_images.append(meta)
                auto_actions.append("slide %d: skipped small/logo-like image %s from the content figures" % (
                    si, Path(meta["image"]).name))
                continue
            caption = captions.get(id(sh), "") or meta.get("alt", "")
            fig = {
                "image": meta["image"],
                "caption": caption,
                "alt": meta.get("alt", ""),
                "source_loc": "",
                "image_px": meta["image_px"],
                "source_geometry_in": meta["geometry_in"],
            }
            if caption:
                cap = CAPTION_RE.match(caption)
                if cap:
                    # Keep the original caption label; the builder will show it as given.
                    pass
            figures.append(fig)
        # Tables.
        tables: list[dict[str, Any]] = []
        for item in table_shapes:
            sh = item["shape"]
            rows = []
            for row in sh.table.rows:
                rows.append(["" if cell.text is None else str(cell.text) for cell in row.cells])
            tables.append({
                "rows": rows,
                "header": True,
                "caption": captions.get(id(sh), ""),
                "source_loc": "",
                "source_rows": len(rows),
                "source_cols": max((len(r) for r in rows), default=0),
            })
        # Charts.
        charts: list[dict[str, Any]] = []
        for item in chart_shapes:
            sh = item["shape"]
            try:
                ch = _extract_chart(sh)
                ch["caption"] = captions.get(id(sh), "")
                charts.append(ch)
            except Exception as exc:  # noqa: BLE001
                open_issues.append("slide %d: chart extraction failed: %s" % (si, exc))
                charts.append({"kind": "unsupported", "unsupported": str(exc),
                               "caption": captions.get(id(sh), "")})
        # Body placeholders.
        body_parts: list[list[dict[str, Any]]] = []
        body_text_ids: set[int] = set()
        placeholder_bodies = []
        for t in text_shapes:
            if t["placeholder_type"] in ("BODY", "OBJECT"):
                # A body used as a caption is not a bullet list.
                if t["id"] in caption_ids:
                    continue
                placeholder_bodies.append(t)
        placeholder_bodies.sort(key=lambda x: (x["rect"][1], x["rect"][0]))
        for t in placeholder_bodies:
            if t.get("title_used"):
                continue
            runs = [r for r in t["runs"] if r.get("text")]
            if not runs:
                continue
            # A short bold first line can be a side heading; keep it as a
            # separate title if there are multiple bodies.
            body = [{"text": r["text"], "level": r["level"]} for r in runs]
            body_parts.append(body)
            body_text_ids.add(t["id"])
        sides = None
        bullets: list[dict[str, Any]] = []
        if len(body_parts) >= 2:
            # Drop caption-like bodies and empty parts.
            parts = [p for p in body_parts if any(x["text"].strip() for x in p)]
            if len(parts) >= 2:
                sides = {"left": {"title": "", "bullets": parts[0]},
                         "right": {"title": "", "bullets": parts[1]}}
                # If a body has a short bold first paragraph, use it as the
                # side heading.  This is a conservative heuristic.
                for side_name, part in (("left", parts[0]), ("right", parts[1])):
                    if len(part) >= 2 and len(part[0]["text"]) <= 80:
                        # We only promote it when it is visibly bold in source.
                        src = next((t for t in placeholder_bodies if t["runs"] and t["runs"][0]["text"] == part[0]["text"]), None)
                        if src and src["runs"] and src["runs"][0].get("bold"):
                            sides[side_name]["title"] = part[0]["text"]
                            sides[side_name]["bullets"] = part[1:]
        else:
            for part in body_parts:
                bullets.extend(part)
        # Free text boxes: caption-like ones were consumed; footers are ignored;
        # remaining substantive text is preserved as bullets.
        free_bullets: list[dict[str, Any]] = []
        footer_like = []
        for t in text_shapes:
            if t["id"] in caption_ids or t.get("title_used"):
                continue
            if t["placeholder_type"] in ("BODY", "OBJECT", "TITLE", "CENTER_TITLE", "SUBTITLE"):
                continue
            # skip the latent date/footer/number (already filtered)
            rect = t["rect"]
            if rect[1] >= (float(prs.slide_height) / 914400.0) * 0.90 and len(t["text"]) <= 120:
                footer_like.append(t["text"])
                continue
            if t["id"] in body_text_ids:
                continue
            if not t["text"].strip():
                continue
            # Break free text boxes into paragraphs/bullets.
            for r in t["runs"]:
                if r["text"].strip():
                    free_bullets.append({"text": r["text"], "level": r["level"]})
        if free_bullets:
            if sides:
                # preserve free text in notes rather than overcrowding the sides
                open_issues.append("slide %d: free text boxes were not placed; see source_content.json" % si)
            else:
                bullets.extend(free_bullets)
                auto_actions.append("slide %d: converted %d free text paragraph(s) to bullets" % (si, len(free_bullets)))
        # Notes and evidence.
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        except Exception:
            notes = ""
        evidence = _parse_evidence(notes)
        # Role inference.
        layout_name = getattr(slide.slide_layout, "name", "") or ""
        role = "content"
        if CLOSING_RE.search(layout_name or "") or (
                CLOSING_RE.search(title or "") and not figures and not charts and not tables):
            role = "closing"
        elif si == 1 and (title or subtitle) and not (bullets or figures or tables or charts):
            role = "title"
        elif SECTION_RE.search(layout_name or "") or SECTION_RE.search(title or ""):
            role = "section"
        elif (not bullets and not figures and not tables and not charts and title
              and si < len(prs.slides)):
            role = "section"
        elif len(body_parts) >= 2 and sides:
            role = "two_column"
        elif tables:
            role = "table"
        elif figures or charts:
            role = "figure"
        elif si == 1 and (title or subtitle):
            role = "title"
        # Header/footer disclosure.
        inventory_slides.append({
            "slide": si, "layout": layout_name, "title": title, "subtitle": subtitle,
            "bullets": bullets, "sides": sides, "figures": figures, "tables": tables,
            "charts": charts, "notes": notes, "evidence": evidence,
            "skipped_images": skipped_images, "caption_ids": sorted(caption_ids),
            "footer_like_text": footer_like, "latent_chrome_skipped": latent_skipped,
            "role_guess": role,
        })
        slide_out: dict[str, Any] = {
            "index": si,
            "role": role,
            "layout_hint": role,
            "title": title or ("Untitled slide" if si == 1 else ""),
            "claim": title or (bullets[0]["text"] if bullets else ""),
            "subtitle": subtitle,
            "bullets": bullets,
            "figures": figures,
            "tables": tables,
            "charts": charts,
            "notes": notes,
            "evidence": evidence,
            "evidence_pending": not bool(evidence),
            "source_slide": si,
            "source_layout": layout_name,
        }
        if sides:
            slide_out["left"] = sides["left"]
            slide_out["right"] = sides["right"]
        # If no title, use an empty title; build_deck will fill "Untitled slide".
        outline_slides.append(slide_out)

    title = outline_slides[0].get("title", "") if outline_slides else ""
    outline = {
        "schema_version": "outline-from-deck/v2",
        "generated_at": C.now_iso(),
        "case_id": case_id,
        "meta": {
            "title": title,
            "source_deck": str(dp.resolve()),
            "source_deck_sha256": C.sha256_file(dp),
            "source_slide_count": len(outline_slides),
            "target_slides": target_slides if target_slides is not None else len(outline_slides),
            "route": "adapt",
            "template": str(Path(template).resolve()) if template else None,
            "extraction": "starting deck -> target-template adaptation outline",
        },
        "slides": outline_slides,
        "decisions": [{"action": "extract_from_source_deck", "item": "starting deck content", "reason": "template adaptation"}],
        "open_issues": [
            "This is an extraction skeleton from an existing deck. It is not a finished answer.",
            "Evidence entries are preserved only when the source notes contain [evidence] blocks; fill/verify every slide's source locators and quotes against the paper/material before finalizing.",
            "Review role/layout choices against the target template manifest; the builder maps them to real target layouts.",
        ] + sorted(set(open_issues)),
    }
    if target_slides is not None and target_slides != len(outline_slides):
        msg = ("Case target_slides=%s but the source extraction produced %s slides; add/remove slides "
               "using real material content (never filler) before finalizing." % (target_slides, len(outline_slides)))
        outline["open_issues"].append(msg)
    report = {
        "schema": "source-deck-content/v1",
        "generated_at": C.now_iso(),
        "case_id": case_id,
        "source_deck": str(dp.resolve()),
        "source_deck_sha256": C.sha256_file(dp),
        "slide_count": len(inventory_slides),
        "layouts": [getattr(l, "name", "") for l in prs.slide_layouts],
        "slide_size": {"width_in": round(float(prs.slide_width) / 914400.0, 3),
                       "height_in": round(float(prs.slide_height) / 914400.0, 3)},
        "slides": inventory_slides,
        "assets_dir": str(assets.resolve()),
        "asset_count": asset_count,
        "evidence_slides": [x["slide"] for x in inventory_slides if x.get("evidence")],
        "slides_with_notes": [x["slide"] for x in inventory_slides if x.get("notes")],
        "auto_actions": auto_actions,
        "open_issues": outline["open_issues"],
    }
    C.write_json(outline_path, outline)
    C.write_json(report_path, report)
    return {"outline": outline, "report": report, "outline_path": outline_path, "report_path": report_path}


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--deck", required=True)
    ap.add_argument("--outline", required=True)
    ap.add_argument("--report", required=True)
    ap.add_argument("--assets", default=None)
    ap.add_argument("--case", default=None)
    ap.add_argument("--template", default=None)
    ap.add_argument("--workdir", default="/app/work")
    args = ap.parse_args()
    assets = args.assets or str(Path(args.workdir) / "source_assets")
    try:
        out = extract(args.deck, outline_path=args.outline, report_path=args.report,
                      assets_dir=assets, case_path=args.case, template=args.template,
                      workdir=args.workdir)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "error", "error": str(exc)}, ensure_ascii=False, indent=2))
        return 2
    rep = out["report"]
    summary = {
        "status": "ok", "source_deck": rep["source_deck"],
        "slide_count": rep["slide_count"], "asset_count": rep["asset_count"],
        "figures": sum(len(s.get("figures") or []) for s in rep["slides"]),
        "tables": sum(len(s.get("tables") or []) for s in rep["slides"]),
        "charts": sum(len(s.get("charts") or []) for s in rep["slides"]),
        "evidence_slides": rep["evidence_slides"],
        "notes_slides": rep["slides_with_notes"],
        "outline": str(Path(args.outline).resolve()),
        "report": str(Path(args.report).resolve()),
        "open_issues": rep["open_issues"],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
