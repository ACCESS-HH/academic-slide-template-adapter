#!/usr/bin/env python3
"""check_deck.py - whole-deck format, readability and template-inheritance audit.

The audit is deliberately independent of build_deck.py: it reads the saved
.pptx and optionally the target template, manifest and rendered PDF, and emits
machine-readable findings with fix hints for an Agent's fix loop.

Checks include:
  * readable font-size floors (title/body/caption; tables use caption floor);
  * CJK-aware overflow estimates for placeholders and auxiliary text boxes;
  * title presence/length and notes presence;
  * explicit font-name and RGB-colour overrides outside theme inheritance;
  * image aspect / crop checks and table font/geometry checks;
  * target-template inheritance (masters, layouts, theme, slide size, parts);
  * whole-deck layout/title/footer/slide-number consistency;
  * PDF page count, fonts, title text, image presence and placeholder prompts.

Usage:
    python check_deck.py deck.pptx --out check_report.json
        [--template template.pptx] [--manifest template_manifest.json]
        [--pdf deck.pdf] [--floor-title 20] [--floor-body 14]
        [--floor-caption 10]

Exit codes: 0 = usable (pass/warn), 1 = fail (error findings), 2 = unreadable.
"""
from __future__ import annotations

import argparse
import io
import json
import re
import sys
from pathlib import Path
from typing import Any

try:
    from pptx import Presentation  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
    PPTX_OK = True
except Exception:  # pragma: no cover
    Presentation = None  # type: ignore
    qn = None  # type: ignore
    PPTX_OK = False

try:
    from PIL import Image  # type: ignore
except Exception:  # pragma: no cover
    Image = None  # type: ignore

try:
    from pypdf import PdfReader  # type: ignore
except Exception:  # pragma: no cover
    PdfReader = None  # type: ignore

import core as C
import pptx_common as P

DEFAULT_FLOORS = {"title": 20.0, "body": 14.0, "caption": 10.0}
DISTORTION_TOL = 0.03
SEVERITY = {
    "OVERFLOW_EST": "error",
    "OVERFLOW_AUX": "warn",
    "FONT_SIZE_FLOOR": "error",
    "FONT_OVERRIDE": "warn",
    "COLOR_OVERRIDE": "warn",
    "BULLET_FONT_OVERRIDE": "warn",
    "IMAGE_DISTORTION": "error",
    "IMAGE_READ_ERROR": "warn",
    "TABLE_FONT_FLOOR": "error",
    "TABLE_OFF_SLIDE": "error",
    "SHAPE_OFF_SLIDE": "warn",
    "MISSING_TITLE": "warn",
    "TITLE_TOO_LONG": "warn",
    "MISSING_NOTES": "info",
    "NO_SLIDES": "error",
    "TITLE_POSITION_DRIFT": "warn",
    "FOOTER_NOT_INHERITED": "warn",
    "SLIDENUM_NOT_INHERITED": "warn",
    "LAYOUT_NOT_IN_TEMPLATE": "error",
    "MISSING_TARGET_LAYOUT": "error",
    "EXTRA_LAYOUT": "error",
    "EXTRA_MASTER": "error",
    "LAYOUT_MASTER_MISMATCH": "error",
    "THEME_MISMATCH": "error",
    "SLIDE_SIZE_MISMATCH": "error",
    "TEMPLATE_PART_MISSING": "error",
    "TEMPLATE_PART_MODIFIED": "warn",
    "TEMPLATE_LAYOUT_USAGE": "info",
    "PDF_PAGE_MISMATCH": "error",
    "PDF_PLACEHOLDER_PROMPT": "error",
    "PDF_IMAGES_MISSING": "warn",
    "PDF_IMAGE_COUNT_DIFF": "warn",
    "PDF_TITLE_MISSING": "warn",
    "PDF_EMPTY_PAGE": "warn",
    "THEME_FONT_NOT_IN_PDF": "warn",
}
FIX_HINTS = {
    "OVERFLOW_EST": "shorten the slide or split it; rebuild with the capacity ladder and do not go below the floor",
    "OVERFLOW_AUX": "reduce auxiliary text or give it a taller box; keep the caption/annotation readable",
    "FONT_SIZE_FLOOR": "raise the size to the floor (or remove the override so template size inherits)",
    "FONT_OVERRIDE": "remove run-level font names so theme fonts inherit",
    "COLOR_OVERRIDE": "replace explicit RGB colours with theme colours (or remove the override)",
    "BULLET_FONT_OVERRIDE": "let the template/theme bullet font apply; remove the explicit buFont",
    "IMAGE_DISTORTION": "re-place the image aspect-true (contain) or adjust the crop; do not stretch",
    "IMAGE_READ_ERROR": "check the image file/relationship and rebuild",
    "TABLE_FONT_FLOOR": "raise table text to the caption floor, reduce rows/columns, or split the table",
    "TABLE_OFF_SLIDE": "shrink/trim the table or move it inside the content area",
    "SHAPE_OFF_SLIDE": "adjust geometry so the shape stays on the slide",
    "MISSING_TITLE": "put a claim title in the layout title placeholder",
    "TITLE_TOO_LONG": "shorten the title to at most two lines or move detail to the subtitle/body",
    "MISSING_NOTES": "add speaker notes and the page's evidence/source block",
    "NO_SLIDES": "build at least the planned pages",
    "TITLE_POSITION_DRIFT": "use the same target layout/placeholder geometry for similar pages",
    "FOOTER_NOT_INHERITED": "replicate the target template's footer on the same layouts",
    "SLIDENUM_NOT_INHERITED": "replicate the target template's slide-number field on the same layouts",
    "LAYOUT_NOT_IN_TEMPLATE": "use a layout that exists in the target template",
    "MISSING_TARGET_LAYOUT": "preserve all target-template layouts in the output package",
    "EXTRA_LAYOUT": "remove layouts that do not belong to the target template",
    "EXTRA_MASTER": "remove slide masters that do not belong to the target template",
    "LAYOUT_MASTER_MISMATCH": "use the target template's layout/master pairing",
    "THEME_MISMATCH": "keep the target template's theme colours/fonts; remove overrides",
    "SLIDE_SIZE_MISMATCH": "keep the target template's slide size",
    "TEMPLATE_PART_MISSING": "preserve the target template's master/layout/theme parts",
    "TEMPLATE_PART_MODIFIED": "verify whether the target master/layout/theme was altered",
    "TEMPLATE_LAYOUT_USAGE": "informational: use target layouts consistently",
    "PDF_PAGE_MISMATCH": "re-render/export the PDF; page count must equal the deck",
    "PDF_PLACEHOLDER_PROMPT": "an unfilled placeholder prompt is visible in the PDF; remove/replace picture placeholders or use free pictures",
    "PDF_IMAGES_MISSING": "an image-bearing deck rendered with no PDF images; check the exporter and image relationships",
    "PDF_IMAGE_COUNT_DIFF": "check the PDF page images against the deck; vector charts/tables may explain small differences",
    "PDF_TITLE_MISSING": "a slide title was not found in the rendered page text; check font/glyph rendering",
    "PDF_EMPTY_PAGE": "a rendered page has no extractable text; inspect the page",
    "THEME_FONT_NOT_IN_PDF": "a theme font was not seen in the PDF; check font availability/substitution with font-discovery",
}


def _add(findings: list[dict[str, Any]], slide: int | None, shape: str | None,
         code: str, message: str, *, severity: str | None = None) -> None:
    findings.append({
        "slide": slide,
        "shape": shape,
        "code": code,
        "severity": severity or SEVERITY.get(code, "warn"),
        "message": message,
        "fix": FIX_HINTS.get(code, ""),
    })


def _norm_color(value: Any) -> str | None:
    if not value:
        return None
    s = str(value).strip().upper()
    if not s:
        return None
    if not s.startswith("#"):
        s = "#" + s
    if re.fullmatch(r"#[0-9A-F]{6}", s):
        return s
    return None


def _palette_from_analysis(analysis: dict[str, Any]) -> set[str]:
    out: set[str] = set()
    for th in (analysis.get("theme") or {}).get("themes", []) or []:
        for v in (th.get("colors") or {}).values():
            c = _norm_color(v)
            if c:
                out.add(c)
    return out


def _theme_fonts_from_analysis(analysis: dict[str, Any]) -> set[str]:
    out: set[str] = set()
    for th in (analysis.get("theme") or {}).get("themes", []) or []:
        for v in (th.get("fonts") or {}).values():
            if v:
                out.add(str(v))
    return out


def _iter_shapes(shapes: Any):
    for sh in shapes:
        yield sh
        try:
            st = str(getattr(sh, "shape_type", ""))
            is_group = st.startswith("GROUP") or st.endswith("GROUP (6)")
        except Exception:
            is_group = False
        if is_group:
            try:
                yield from _iter_shapes(sh.shapes)
            except Exception:
                continue


def _run_font_override(run: Any) -> str | None:
    if qn is None:
        return None
    try:
        rpr = run._r.find(qn("a:rPr"))
    except Exception:
        return None
    if rpr is None:
        return None
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is not None:
            tf = el.get("typeface")
            if tf and not str(tf).startswith("+"):
                return str(tf)
    return None


def _run_color_override(run: Any) -> str | None:
    if qn is None:
        return None
    try:
        rpr = run._r.find(qn("a:rPr"))
    except Exception:
        return None
    if rpr is None:
        return None
    fill = rpr.find(qn("a:solidFill"))
    if fill is None:
        return None
    srgb = fill.find(qn("a:srgbClr"))
    if srgb is not None:
        return _norm_color(srgb.get("val"))
    return None


def _bullet_font_override(paragraph: Any) -> str | None:
    if qn is None:
        return None
    try:
        ppr = paragraph._p.find(qn("a:pPr"))
    except Exception:
        return None
    if ppr is None:
        return None
    bu = ppr.find(qn("a:buFont"))
    if bu is not None:
        tf = bu.get("typeface")
        if tf and not str(tf).startswith("+"):
            return str(tf)
    return None


def _run_size_pt(run: Any) -> float | None:
    try:
        sz = run.font.size
        return float(sz.pt) if sz is not None else None
    except Exception:
        return None


def _shape_base_info(slide: Any, sh: Any, primary: dict[str, Any],
                     cache: dict[tuple[int, Any], dict[str, Any]]) -> dict[str, Any]:
    is_ph = bool(getattr(sh, "is_placeholder", False))
    typ = P.ph_type_name(sh) if is_ph else ""
    category = "other"
    levels: dict[str, float] = {}
    if is_ph:
        category = "title" if typ in P.TITLE_TYPES else (
            "body" if (typ in P.BODY_TYPES or typ in P.SUBTITLE_TYPES) else "other")
        try:
            idx = getattr(sh.placeholder_format, "idx", None)
            key = (id(slide.slide_layout), idx)
        except Exception:
            key = (id(slide.slide_layout), None)
        if key not in cache:
            sty = None
            try:
                for ph in slide.slide_layout.placeholders:
                    if getattr(ph.placeholder_format, "idx", None) == idx:
                        sty = P.layout_placeholder_style(ph, primary)
                        break
            except Exception:
                sty = None
            if sty is None:
                sty = {"style_category": category, "effective_levels_pt": primary.get(category, {})}
            cache[key] = sty
        sty = cache[key]
        category = sty.get("style_category", category)
        levels = sty.get("effective_levels_pt") or {}
    else:
        levels = primary.get("other", {}) or {}
    base = levels.get("1")
    if base is None:
        base = (primary.get(category) or {}).get("1") or 18.0
    return {"category": category, "base_pt": float(base), "levels": levels,
            "placeholder_type": typ, "is_placeholder": is_ph}


def _shape_floor(cat: str, is_ph: bool, typ: str, floors: dict[str, float]) -> tuple[str, float]:
    if cat == "title":
        return "title", floors["title"]
    if is_ph and cat == "body":
        return "body", floors["body"]
    return "caption", floors["caption"]


def _check_run_overrides(paragraphs: Any, shape_name: str, slide_no: int,
                         findings: list[dict[str, Any]], palette: set[str]) -> dict[str, Any]:
    count_fonts = 0
    count_colors = 0
    fonts: set[str] = set()
    colors: set[str] = set()
    for p in paragraphs:
        bu = _bullet_font_override(p)
        if bu:
            count_fonts += 1
            fonts.add(bu)
            _add(findings, slide_no, shape_name, "BULLET_FONT_OVERRIDE",
                 "bullet font '%s' is an explicit override" % bu)
        for r in p.runs:
            fo = _run_font_override(r)
            if fo:
                count_fonts += 1
                fonts.add(fo)
                _add(findings, slide_no, shape_name, "FONT_OVERRIDE",
                     "run font '%s' is explicit (theme inheritance bypassed): %r" % (fo, (r.text or "")[:40]))
            co = _run_color_override(r)
            if co:
                colors.add(co)
                if palette and co not in palette:
                    count_colors += 1
                    _add(findings, slide_no, shape_name, "COLOR_OVERRIDE",
                         "explicit RGB %s is outside the theme palette: %r" % (co, (r.text or "")[:40]))
    return {"font_overrides": count_fonts, "color_overrides": count_colors,
            "fonts": sorted(fonts), "colors": sorted(colors)}


def _check_text_shape(slide: Any, slide_no: int, sh: Any, findings: list[dict[str, Any]],
                      floors: dict[str, float], primary: dict[str, Any],
                      cache: dict[tuple[int, Any], dict[str, Any]], palette: set[str],
                      font_stats: dict[str, Any]) -> dict[str, Any] | None:
    if not getattr(sh, "has_text_frame", False) or not sh.has_text_frame:
        return None
    tf = sh.text_frame
    if not (tf.text or "").strip():
        return None
    name = getattr(sh, "name", "") or "text"
    info = _shape_base_info(slide, sh, primary, cache)
    if info.get("placeholder_type") in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"):
        return None
    cat = info["category"]
    float_floor, floor = _shape_floor(cat, info["is_placeholder"],
                                      info["placeholder_type"], floors)
    # explicit run-size floor and override audit
    for p in tf.paragraphs:
        for r in p.runs:
            sz = _run_size_pt(r)
            if sz is not None:
                font_stats.setdefault("explicit_sizes", []).append(round(sz, 2))
                if sz < floor:
                    _add(findings, slide_no, name, "FONT_SIZE_FLOOR",
                         "explicit size %.1fpt < %s floor %.1fpt: %r" % (sz, float_floor, floor,
                                                                          (r.text or "")[:40]))
    _check_run_overrides(tf.paragraphs, name, slide_no, findings, palette)
    if cat == "title":
        # _check_title() owns the title-specific line/overflow audit.  Do not
        # count the title twice as a body overflow; a long title is reported as
        # TITLE_TOO_LONG rather than as an apparent body-box error.
        return {"shape": name, "category": cat, "base_pt": info["base_pt"],
                "est": None, "floor": floor, "floor_category": float_floor}
    # overflow estimate
    bullet_indent = 18.0 if (info.get("is_placeholder") and cat == "body"
                             and info.get("placeholder_type") not in ("SUBTITLE",)) else 0.0
    est = P.estimate_shape_text_overflow(sh, base_size_pt=info["base_pt"], level_sizes=info["levels"],
                                         bullet_indent_pt=bullet_indent)
    ratio = float(est.get("ratio") or 0.0)
    if ratio > 1.10 and info["is_placeholder"]:
        _add(findings, slide_no, name, "OVERFLOW_EST",
             "estimated %.0fpt of text in a %.0fpt box (ratio %.2f)" % (
                 est.get("required_pt", 0), (est.get("available_emu") or 0) / 12700.0, ratio))
    elif ratio > 1.25 and not info["is_placeholder"]:
        _add(findings, slide_no, name, "OVERFLOW_AUX",
             "auxiliary text may overflow its box (ratio %.2f)" % ratio)
    return {"shape": name, "category": cat, "base_pt": info["base_pt"],
            "est": est, "floor": floor, "floor_category": float_floor}


def _check_title(slide: Any, slide_no: int, findings: list[dict[str, Any]],
                 primary: dict[str, Any], cache: dict[tuple[int, Any], dict[str, Any]],
                 floors: dict[str, float]) -> dict[str, Any] | None:
    layout_has_title = False
    try:
        layout_has_title = any(P.ph_type_name(ph) in P.TITLE_TYPES for ph in slide.slide_layout.placeholders)
    except Exception:
        layout_has_title = False
    title_ph = slide.shapes.title
    text = ""
    if title_ph is not None:
        try:
            text = (title_ph.text_frame.text or "").strip()
        except Exception:
            text = ""
    if layout_has_title and not text:
        _add(findings, slide_no, "(title)", "MISSING_TITLE",
             "layout provides a title placeholder but the slide has no title text")
    if title_ph is None or not text:
        return None
    name = getattr(title_ph, "name", "") or "title"
    info = _shape_base_info(slide, title_ph, primary, cache)
    est = P.estimate_shape_text_overflow(title_ph, base_size_pt=info["base_pt"],
                                         level_sizes=info["levels"])
    if int(est.get("lines") or 0) > 2:
        _add(findings, slide_no, name, "TITLE_TOO_LONG",
             "estimated %d title lines: %r" % (int(est.get("lines") or 0), text[:80]))
    geom = None
    try:
        geom = [round(float(title_ph.left) / 914400, 4), round(float(title_ph.top) / 914400, 4),
                round(float(title_ph.width) / 914400, 4), round(float(title_ph.height) / 914400, 4)]
    except Exception:
        geom = None
    return {"slide": slide_no, "shape": name, "text": text, "geometry_in": geom,
            "lines": int(est.get("lines") or 0), "base_pt": info["base_pt"],
            "layout": getattr(slide.slide_layout, "name", "")}


def _check_image(sh: Any, slide_no: int, findings: list[dict[str, Any]],
                 slide_w: int, slide_h: int) -> dict[str, Any] | None:
    if not hasattr(sh, "image"):
        return None
    name = getattr(sh, "name", "") or "picture"
    try:
        img = sh.image
        nw, nh = img.size
    except Exception as exc:
        _add(findings, slide_no, name, "IMAGE_READ_ERROR", "cannot read image: %s" % type(exc).__name__)
        return {"slide": slide_no, "shape": name, "error": str(exc)}
    try:
        cl, cr = float(sh.crop_left or 0), float(sh.crop_right or 0)
        ct, cb = float(sh.crop_top or 0), float(sh.crop_bottom or 0)
        src_w = float(nw) * (1 - cl - cr)
        src_h = float(nh) * (1 - ct - cb)
        disp_aspect = float(sh.width) / float(sh.height) if sh.height else 0.0
        src_aspect = src_w / src_h if src_h else 0.0
        dev = abs(disp_aspect - src_aspect) / src_aspect if src_aspect else 0.0
        if dev > DISTORTION_TOL:
            _add(findings, slide_no, name, "IMAGE_DISTORTION",
                 "displayed aspect %.3f vs source/cropped aspect %.3f (%.0f%% deviation)" % (
                     disp_aspect, src_aspect, dev * 100))
        geom = None
        if sh.left is not None and sh.top is not None and sh.width is not None and sh.height is not None:
            geom = [round(sh.left / 914400, 3), round(sh.top / 914400, 3),
                    round(sh.width / 914400, 3), round(sh.height / 914400, 3)]
            if sh.left < 0 or sh.top < 0 or sh.left + sh.width > slide_w + 12700 or sh.top + sh.height > slide_h + 12700:
                _add(findings, slide_no, name, "SHAPE_OFF_SLIDE", "picture extends outside slide")
        return {"slide": slide_no, "shape": name, "image_px": [nw, nh], "crop": [round(cl, 4), round(cr, 4), round(ct, 4), round(cb, 4)],
                "display_aspect": round(disp_aspect, 4), "source_aspect": round(src_aspect, 4),
                "distortion": round(dev, 4), "geometry_in": geom}
    except Exception as exc:
        _add(findings, slide_no, name, "IMAGE_READ_ERROR", "cannot check image geometry: %s" % type(exc).__name__)
        return {"slide": slide_no, "shape": name, "error": str(exc)}


def _check_table(sh: Any, slide_no: int, findings: list[dict[str, Any]],
                 floors: dict[str, float], primary: dict[str, Any],
                 slide_w: int, slide_h: int, palette: set[str]) -> dict[str, Any] | None:
    if not (getattr(sh, "has_table", False) and sh.has_table):
        return None
    name = getattr(sh, "name", "") or "table"
    table = sh.table
    rows = len(table.rows)
    cols = len(table.columns)
    table_floor = max(floors.get("caption", 10.0), 10.0)
    below = 0
    for ri, row in enumerate(table.rows):
        for ci, cell in enumerate(row.cells):
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    sz = _run_size_pt(r)
                    if sz is not None and sz < table_floor:
                        below += 1
                        if below <= 12:
                            _add(findings, slide_no, name, "TABLE_FONT_FLOOR",
                                 "cell r%dc%d size %.1fpt < table floor %.1fpt" % (ri + 1, ci + 1, sz, table_floor))
                _check_run_overrides(cell.text_frame.paragraphs, name, slide_no, findings, palette)
    try:
        if sh.top + sh.height > slide_h + 12700 or sh.left + sh.width > slide_w + 12700 or sh.left < 0 or sh.top < 0:
            _add(findings, slide_no, name, "TABLE_OFF_SLIDE", "table extends outside slide bounds")
    except Exception:
        pass
    return {"slide": slide_no, "shape": name, "rows": rows, "cols": cols,
            "table_floor_pt": table_floor, "below_floor_runs": below}


def _loose(s: str) -> str:
    s = C.nfkc(s).casefold()
    return re.sub(r"[\W_]+", "", s, flags=re.UNICODE)


def _pdf_fonts(reader: Any) -> list[str]:
    fonts: set[str] = set()
    for page in reader.pages:
        try:
            res = page.get("/Resources") or {}
            fdict = res.get("/Font") or {}
            for _k, font in fdict.items():
                try:
                    name = font.get("/BaseFont") or font.get("/FontDescriptor", {}).get("/FontName")
                    if name:
                        fonts.add(str(name).lstrip("/"))
                except Exception:
                    continue
        except Exception:
            continue
    return sorted(fonts)


def _pdf_text(reader: Any, page_no: int) -> str:
    try:
        return reader.pages[page_no - 1].extract_text() or ""
    except Exception:
        return ""


def _pdf_image_count(page: Any) -> int | None:
    try:
        return len(page.images)
    except Exception:
        return None


def _load_target(template: str | None, manifest_path: str | None) -> dict[str, Any]:
    target: dict[str, Any] = {
        "path": None, "sha256": None, "analysis": None, "manifest": None,
        "layout_names": [], "master_names": [], "theme": None, "slide_size": None,
        "chrome": None, "floors": None,
    }
    if manifest_path:
        try:
            target["manifest"] = C.load_json(manifest_path)
            m = target["manifest"]
            target["path"] = (m.get("template") or {}).get("path") or target["path"]
            target["sha256"] = (m.get("template") or {}).get("sha256")
            target["layout_names"] = [x.get("name") for x in m.get("layouts", []) if x.get("name")]
            target["master_names"] = [x.get("name") for x in m.get("masters", []) if x.get("name")]
            target["theme"] = m.get("theme", {}).get("primary")
            target["slide_size"] = (m.get("template") or {}).get("slide_size")
            target["chrome"] = m.get("chrome")
            target["floors"] = m.get("readability_floors_pt")
        except Exception:
            target["manifest"] = None
    if template:
        target["path"] = template
        try:
            target["analysis"] = P.analyze_pptx(template, detailed=False)
            target["sha256"] = target["analysis"].get("sha256") or target["sha256"]
            target["layout_names"] = [x.get("name") for x in target["analysis"].get("layouts", []) if x.get("name")]
            target["master_names"] = [x.get("name") for x in target["analysis"].get("masters", []) if x.get("name")]
            target["theme"] = (target["analysis"].get("theme") or {})
            target["slide_size"] = target["analysis"].get("slide_size")
        except Exception:
            pass
    if target["analysis"] is None and target["path"] and Path(target["path"]).is_file():
        try:
            target["analysis"] = P.analyze_pptx(target["path"], detailed=False)
            if not target["layout_names"]:
                target["layout_names"] = [x.get("name") for x in target["analysis"].get("layouts", []) if x.get("name")]
            if not target["master_names"]:
                target["master_names"] = [x.get("name") for x in target["analysis"].get("masters", []) if x.get("name")]
            if not target["theme"]:
                target["theme"] = target["analysis"].get("theme") or {}
            if not target["slide_size"]:
                target["slide_size"] = target["analysis"].get("slide_size")
        except Exception:
            pass
    return target


def check_deck(pptx: str, *, template: str | None = None, manifest: str | None = None,
               pdf: str | None = None, floors: dict[str, float] | None = None) -> dict[str, Any]:
    floors = dict(DEFAULT_FLOORS) if floors is None else {**DEFAULT_FLOORS, **floors}
    p = Path(pptx)
    if not p.is_file():
        raise FileNotFoundError("deck not found: %s" % pptx)
    if Presentation is None:
        raise RuntimeError("python-pptx is required for check_deck")
    target = _load_target(template, manifest)
    if target.get("floors"):
        for k in ("title", "body", "caption"):
            try:
                floors[k] = float(target["floors"][k])
            except Exception:
                pass
    prs = Presentation(str(p))
    analysis = P.analyze_pptx(str(p), detailed=False)
    primary = P.template_text_styles(prs).get("primary", {})
    palette = _palette_from_analysis(analysis)
    theme_fonts_all = _theme_fonts_from_analysis(analysis)
    theme_fonts = {v for v in ((analysis.get("theme") or {}).get("fonts") or {}).values() if v}
    findings: list[dict[str, Any]] = []
    slide_w, slide_h = prs.slide_width, prs.slide_height
    n_slides = len(prs.slides)
    if n_slides == 0:
        _add(findings, None, None, "NO_SLIDES", "deck has no slides")
    layout_usage: dict[str, list[int]] = {}
    layout_sequence: list[dict[str, Any]] = []
    title_geoms: dict[str, list[tuple[float, ...]]] = {}
    title_rows: list[dict[str, Any]] = []
    image_audit: list[dict[str, Any]] = []
    table_audit: list[dict[str, Any]] = []
    chart_count = 0
    font_stats: dict[str, Any] = {"explicit_sizes": []}
    checks_cache: dict[tuple[int, Any], dict[str, Any]] = {}
    image_counts: list[int] = []
    slide_layouts: list[str] = []
    for si, slide in enumerate(prs.slides, 1):
        layout_name = getattr(slide.slide_layout, "name", "")
        slide_layouts.append(layout_name)
        layout_usage.setdefault(layout_name, []).append(si)
        trow = _check_title(slide, si, findings, primary, checks_cache, floors)
        if trow:
            title_rows.append(trow)
            if trow.get("geometry_in") is not None:
                key = layout_name
                title_geoms.setdefault(key, [])
                tup = tuple(trow["geometry_in"])
                if tup not in title_geoms[key]:
                    title_geoms[key].append(tup)
        slide_image_count = 0
        for sh in _iter_shapes(slide.shapes):
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                _check_text_shape(slide, si, sh, findings, floors, primary, checks_cache, palette, font_stats)
            if hasattr(sh, "image"):
                row = _check_image(sh, si, findings, int(slide_w), int(slide_h))
                if row:
                    image_audit.append(row)
                    slide_image_count += 1
            if getattr(sh, "has_table", False) and sh.has_table:
                row = _check_table(sh, si, findings, floors, primary, int(slide_w), int(slide_h), palette)
                if row:
                    table_audit.append(row)
            if getattr(sh, "has_chart", False) and sh.has_chart:
                chart_count += 1
        image_counts.append(slide_image_count)
        # notes
        try:
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        except Exception:
            notes = ""
        if not (notes or "").strip():
            _add(findings, si, "(notes)", "MISSING_NOTES", "no speaker notes / evidence block")
        # title geometry drift within the same layout
        title_geom = None
        if trow:
            title_geom = trow.get("geometry_in")
        layout_sequence.append({
            "slide": si, "layout": layout_name, "layout_index": next(
                (x.get("index") for x in analysis.get("layouts", []) if x.get("name") == layout_name), None),
            "master": next((x.get("master_name") for x in analysis.get("layouts", [])
                            if x.get("name") == layout_name), None),
            "title": (trow or {}).get("text", ""), "title_geometry_in": title_geom,
            "images": slide_image_count, "notes_present": bool((notes or "").strip()),
        })
    for layout_name, geoms in title_geoms.items():
        if len(geoms) > 1:
            _add(findings, None, "(title)", "TITLE_POSITION_DRIFT",
                 "layout %r has %d distinct title geometries: %s" % (layout_name, len(geoms), geoms))

    # ------------------------------------------------------------------ template
    final_layouts = [x.get("name") for x in analysis.get("layouts", []) if x.get("name")]
    final_masters = [x.get("name") for x in analysis.get("masters", []) if x.get("name")]
    target_layout_names = [x for x in (target.get("layout_names") or []) if x]
    target_master_names = [x for x in (target.get("master_names") or []) if x]
    ti: dict[str, Any] = {
        "checked": bool(target_layout_names or target_master_names or target.get("theme")),
        "target_template": target.get("path"),
        "target_sha256": target.get("sha256"),
        "target_layout_names": target_layout_names,
        "target_master_names": target_master_names,
        "final_layout_names": final_layouts,
        "final_master_names": final_masters,
        "missing_target_layouts": sorted(set(target_layout_names) - set(final_layouts)),
        "extra_layouts": sorted(set(final_layouts) - set(target_layout_names)),
        "missing_target_masters": sorted(set(target_master_names) - set(final_masters)),
        "extra_masters": sorted(set(final_masters) - set(target_master_names)),
        "slide_size": analysis.get("slide_size"),
        "target_slide_size": target.get("slide_size"),
        "theme_match": None,
        "template_preserved": None,
        "layout_master_mapping": {},
        "part_comparison": {},
    }
    if target_layout_names:
        for lname in target_layout_names:
            if lname not in final_layouts:
                _add(findings, None, None, "MISSING_TARGET_LAYOUT", "target layout missing from output: %r" % lname)
        for lname in sorted(set(final_layouts) - set(target_layout_names)):
            _add(findings, None, None, "EXTRA_LAYOUT", "output layout not in target template: %r" % lname)
    if target_master_names:
        for m in target_master_names:
            if m not in final_masters:
                _add(findings, None, None, "TEMPLATE_PART_MISSING", "target master missing: %r" % m)
        for m in sorted(set(final_masters) - set(target_master_names)):
            _add(findings, None, None, "EXTRA_MASTER", "output master not in target template: %r" % m)
    if target_layout_names:
        for s in layout_sequence:
            if s["layout"] and s["layout"] not in target_layout_names:
                _add(findings, s["slide"], "(layout)", "LAYOUT_NOT_IN_TEMPLATE",
                     "slide uses layout %r not in target template" % s["layout"])
    # theme + slide size
    if target.get("theme"):
        tcolors = target["theme"].get("colors") or {}
        fcolors = (analysis.get("theme") or {}).get("colors") or {}
        tfonts = target["theme"].get("fonts") or {}
        ffonts = (analysis.get("theme") or {}).get("fonts") or {}
        ti["target_theme_colors"] = tcolors
        ti["target_theme_fonts"] = tfonts
        ti["final_theme_colors"] = fcolors
        ti["final_theme_fonts"] = ffonts
        match = _norm_color_map(tcolors) == _norm_color_map(fcolors) and \
            {k: str(v or "") for k, v in tfonts.items()} == {k: str(v or "") for k, v in ffonts.items()}
        ti["theme_match"] = match
        if not match:
            _add(findings, None, None, "THEME_MISMATCH",
                 "output theme fonts/colours differ from target template primary theme")
    if target.get("slide_size") and analysis.get("slide_size"):
        ts, fs = target["slide_size"], analysis["slide_size"]
        if ts.get("width_emu") != fs.get("width_emu") or ts.get("height_emu") != fs.get("height_emu"):
            _add(findings, None, None, "SLIDE_SIZE_MISMATCH",
                 "deck slide size %sx%s differs from target %sx%s" % (
                     fs.get("width_in"), fs.get("height_in"), ts.get("width_in"), ts.get("height_in")))
            ti["slide_size_match"] = False
        else:
            ti["slide_size_match"] = True
    # package part comparison (only when a real target package is available)
    tdig = (target.get("analysis") or {}).get("package_digests") or {}
    fdig = analysis.get("package_digests") or {}
    part_cmp: dict[str, Any] = {}
    if tdig:
        for kind in ("masters", "layouts", "themes"):
            tmap = tdig.get(kind) or {}
            fmap = fdig.get(kind) or {}
            if not tmap:
                continue
            missing = sorted(set(tmap) - set(fmap))
            extra = sorted(set(fmap) - set(tmap))
            modified = sorted(k for k in (set(tmap) & set(fmap)) if tmap.get(k) != fmap.get(k))
            part_cmp[kind] = {"missing": missing, "extra": extra, "modified": modified,
                              "target_count": len(tmap), "final_count": len(fmap)}
            if missing:
                _add(findings, None, None, "TEMPLATE_PART_MISSING",
                     "%s parts missing from output: %s" % (kind, missing[:5]))
            if modified:
                _add(findings, None, None, "TEMPLATE_PART_MODIFIED",
                     "%s parts differ from target (verify serialization): %s" % (kind, modified[:5]))
    ti["part_comparison"] = part_cmp
    # target chrome/sample slides
    target_chrome = target.get("chrome") or {}
    final_chrome = analysis.get("chrome") or P.chrome_summary(prs)
    ti["target_chrome"] = {
        "sample_slides_with_footer": target_chrome.get("sample_slides_with_footer"),
        "sample_slides_with_slide_number": target_chrome.get("sample_slides_with_slide_number"),
        "layouts_with_footer": target_chrome.get("layouts_with_footer", []),
        "layouts_with_slide_number": target_chrome.get("layouts_with_slide_number", []),
    }
    ti["final_chrome"] = {
        "slides_with_footer": final_chrome.get("sample_slides_with_footer", 0),
        "slides_with_slide_number": final_chrome.get("sample_slides_with_slide_number", 0),
    }
    if (target_chrome.get("sample_slides_with_footer") or 0) > 0 and (final_chrome.get("sample_slides_with_footer") or 0) == 0:
        _add(findings, None, None, "FOOTER_NOT_INHERITED",
             "target sample slides use a footer, but the output has no slide footer placeholders")
    if (target_chrome.get("sample_slides_with_slide_number") or 0) > 0 and (final_chrome.get("sample_slides_with_slide_number") or 0) == 0:
        _add(findings, None, None, "SLIDENUM_NOT_INHERITED",
             "target sample slides use a slide number, but the output has no slide-number placeholders")
    ti["template_preserved"] = bool(
        not ti.get("missing_target_layouts") and not ti.get("missing_target_masters")
        and (ti.get("theme_match") is not False)
        and (ti.get("slide_size_match") is not False)
        and not any(f.get("code") in ("LAYOUT_NOT_IN_TEMPLATE", "MISSING_TARGET_LAYOUT", "EXTRA_LAYOUT",
                                       "EXTRA_MASTER", "THEME_MISMATCH", "SLIDE_SIZE_MISMATCH",
                                       "TEMPLATE_PART_MISSING") for f in findings)
    ) if ti["checked"] else None

    # ------------------------------------------------------------------ batch
    content_layouts = [x for x in layout_usage if x]
    batch = {
        "slide_count": n_slides,
        "layout_usage": layout_usage,
        "layout_sequence": slide_layouts,
        "title_geometry_by_layout": {k: v for k, v in title_geoms.items()},
        "title_present_count": sum(1 for x in title_rows if x.get("text")),
        "notes_present_count": sum(1 for s in layout_sequence if s.get("notes_present")),
        "image_count": sum(image_counts),
        "image_distortion_count": sum(1 for x in image_audit if x.get("distortion", 0) > DISTORTION_TOL),
        "table_count": len(table_audit),
        "chart_count": chart_count,
        "layout_count": len(layout_usage),
        "final_chrome": ti["final_chrome"],
        "target_chrome": ti["target_chrome"],
        "theme_fonts": sorted(theme_fonts),
        "theme_palette": sorted(palette),
    }
    if final_chrome.get("sample_slides_with_footer", 0) not in (0, n_slides):
        _add(findings, None, None, "FOOTER_NOT_INHERITED", "footer present on only some output slides")
    if final_chrome.get("sample_slides_with_slide_number", 0) not in (0, n_slides):
        _add(findings, None, None, "SLIDENUM_NOT_INHERITED", "slide numbers present on only some output slides")

    # ------------------------------------------------------------------ fonts
    font_audit = {
        "floors_pt": floors,
        "theme_fonts": sorted(theme_fonts),
        "all_theme_fonts": sorted(theme_fonts_all),
        "declared_fonts": analysis.get("declared_fonts", []),
        "explicit_font_overrides": [f for f in findings if f["code"] == "FONT_OVERRIDE"],
        "bullet_font_overrides": [f for f in findings if f["code"] == "BULLET_FONT_OVERRIDE"],
        "color_overrides": [f for f in findings if f["code"] == "COLOR_OVERRIDE"],
        "explicit_sizes_pt": sorted(set(font_stats.get("explicit_sizes", []))),
        "font_floor_failures": [f for f in findings if f["code"] in ("FONT_SIZE_FLOOR", "TABLE_FONT_FLOOR")],
    }

    # ------------------------------------------------------------------ PDF
    title_by_slide = {x.get("slide"): x.get("text", "") for x in title_rows}
    pdf_check: dict[str, Any] = {"provided": bool(pdf), "path": pdf, "note": None}
    if pdf:
        pp = Path(pdf)
        if not pp.is_file():
            pdf_check["note"] = "PDF not found: %s" % pdf
        elif PdfReader is None:
            pdf_check["note"] = "pypdf unavailable; PDF checks skipped"
        else:
            try:
                reader = PdfReader(str(pp))
                pages = len(reader.pages)
                pdf_check["pages"] = pages
                pdf_check["page_count_match"] = pages == n_slides
                if pages != n_slides:
                    _add(findings, None, None, "PDF_PAGE_MISMATCH",
                         "PDF has %d pages but deck has %d slides" % (pages, n_slides))
                fonts = _pdf_fonts(reader)
                pdf_check["fonts"] = fonts
                fonts_l = " ".join(f.casefold() for f in fonts)
                pdf_check["theme_fonts_not_in_pdf"] = [
                    f for f in sorted(theme_fonts)
                    if f and f.casefold() not in fonts_l
                ]
                if pdf_check["theme_fonts_not_in_pdf"]:
                    _add(findings, None, None, "THEME_FONT_NOT_IN_PDF",
                         "theme font(s) not seen in PDF: %s" % pdf_check["theme_fonts_not_in_pdf"][:8])
                title_checks = []
                prompts = []
                pdf_images = []
                for i in range(1, pages + 1):
                    text = _pdf_text(reader, i)
                    low = text.casefold()
                    for pat in ("double-click to add", "double click to add", "click to add",
                                "click icon to add", "double-click here", "click to edit",
                                "双击此处", "单击此处", "单击图标", "双击添加", "点击添加"):
                        if pat in low:
                            prompts.append({"page": i, "pattern": pat})
                            break
                    if i in title_by_slide:
                        title = title_by_slide.get(i, "")
                        if title and len(_loose(title)) >= 4:
                            ok = _loose(title) in _loose(text)
                            title_checks.append({"page": i, "title": title, "present": ok})
                            if not ok:
                                _add(findings, i, "(title)", "PDF_TITLE_MISSING",
                                     "title text not found in rendered page: %r" % title[:80])
                    if not text.strip():
                        _add(findings, i, None, "PDF_EMPTY_PAGE", "rendered page has no extractable text")
                    page_obj = reader.pages[i - 1]
                    ic = _pdf_image_count(page_obj)
                    pdf_images.append({"page": i, "images": ic})
                pdf_check["title_text_match"] = title_checks
                pdf_check["placeholder_prompts"] = prompts
                pdf_check["images"] = pdf_images
                if prompts:
                    _add(findings, prompts[0]["page"], None, "PDF_PLACEHOLDER_PROMPT",
                         "unfilled placeholder prompt text visible in PDF (page %d)" % prompts[0]["page"])
                missing_img_pages = []
                diff_img_pages = []
                for i in range(1, min(n_slides, pages) + 1):
                    deck_n = image_counts[i - 1] if i - 1 < len(image_counts) else 0
                    pdf_n = pdf_images[i - 1]["images"] if i - 1 < len(pdf_images) else None
                    if deck_n > 0 and pdf_n == 0:
                        missing_img_pages.append(i)
                    elif deck_n > 0 and pdf_n is not None and pdf_n < deck_n:
                        # Extra PDF images usually come from the target master/layout
                        # or a vector chart/tile; only fewer images than the editable
                        # deck suggests a genuinely missing picture.
                        diff_img_pages.append({"page": i, "deck": deck_n, "pdf": pdf_n})
                if missing_img_pages:
                    _add(findings, missing_img_pages[0], None, "PDF_IMAGES_MISSING",
                         "image-bearing deck pages rendered with no images: %s" % missing_img_pages[:10])
                if diff_img_pages:
                    _add(findings, diff_img_pages[0]["page"], None, "PDF_IMAGE_COUNT_DIFF",
                         "PDF image count differs from deck on %d page(s); check images/charts" % len(diff_img_pages))
                pdf_check["image_count_mismatches"] = diff_img_pages
                pdf_check["image_missing_pages"] = missing_img_pages
                pdf_check["title_checks"] = title_checks
                pdf_check["prompt_pages"] = sorted({p["page"] for p in prompts})
            except Exception as exc:  # noqa: BLE001
                pdf_check["note"] = "PDF check failed: %s" % exc

    # ------------------------------------------------------------------ summary
    by_code: dict[str, int] = {}
    for f in findings:
        by_code[f["code"]] = by_code.get(f["code"], 0) + 1
    errors = sum(1 for f in findings if f["severity"] == "error")
    warns = sum(1 for f in findings if f["severity"] == "warn")
    infos = sum(1 for f in findings if f["severity"] == "info")
    status = "fail" if errors else ("warn" if (warns or infos) else "pass")
    return {
        "schema": "academic-slide-deck-check/v1",
        "status": status,
        "file": str(p),
        "slide_count": n_slides,
        "floors_pt": floors,
        "findings": findings,
        "summary": {"errors": errors, "warnings": warns, "infos": infos, "by_code": by_code},
        "layout_usage": layout_usage,
        "layout_sequence": layout_sequence,
        "template_inheritance": ti,
        "batch_consistency": batch,
        "font_audit": font_audit,
        "image_audit": image_audit,
        "table_audit": table_audit,
        "pdf_check": pdf_check,
        "theme_palette": sorted(palette),
        "method_note": "CJK-aware estimated heights are proxies; inspect the rendered PDF, especially tables/charts and placeholder prompts.",
    }


def _norm_color_map(m: dict[str, Any]) -> dict[str, str]:
    return {str(k): (_norm_color(v) or str(v or "")) for k, v in (m or {}).items()}


def main() -> int:
    ap = argparse.ArgumentParser(description="Whole-deck format and template-inheritance audit.")
    ap.add_argument("deck", help="final .pptx")
    ap.add_argument("--out", default=None, help="output JSON report")
    ap.add_argument("--template", default=None, help="target template .pptx")
    ap.add_argument("--manifest", default=None, help="template_manifest.json")
    ap.add_argument("--pdf", default=None, help="rendered PDF")
    ap.add_argument("--floor-title", type=float, default=DEFAULT_FLOORS["title"])
    ap.add_argument("--floor-body", type=float, default=DEFAULT_FLOORS["body"])
    ap.add_argument("--floor-caption", type=float, default=DEFAULT_FLOORS["caption"])
    args = ap.parse_args()
    floors = {"title": args.floor_title, "body": args.floor_body, "caption": args.floor_caption}
    try:
        report = check_deck(args.deck, template=args.template, manifest=args.manifest,
                            pdf=args.pdf, floors=floors)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "error", "error": str(exc)}, ensure_ascii=False, indent=2))
        return 2
    if args.out:
        C.write_json(args.out, report)
    summary = {
        "status": report["status"], "slide_count": report["slide_count"],
        "summary": report["summary"],
        "template_preserved": report["template_inheritance"].get("template_preserved"),
        "pdf_check": {k: report["pdf_check"].get(k) for k in
                      ("provided", "pages", "page_count_match", "placeholder_prompts",
                       "image_missing_pages") if k in report["pdf_check"]},
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 1 if report["status"] == "fail" else 0


if __name__ == "__main__":
    sys.exit(main())
