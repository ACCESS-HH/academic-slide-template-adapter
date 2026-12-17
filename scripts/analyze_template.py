#!/usr/bin/env python3
"""analyze_template.py - template capability manifest for academic slide adaptation.

Reads a target .pptx template and emits a machine-readable manifest describing
what the template can actually do:

  * slide size, masters, layouts and real placeholder geometry/types;
  * role -> layout candidates (title/section/content/two_column/figure/table/...);
  * theme palette + theme major/minor fonts (primary theme and all theme parts);
  * master text-style ladders and per-layout effective placeholder sizes;
  * readability floors and anomalies (no title, no body, no picture layout, ...);
  * footer / slide-number / date placeholder availability and sample-slide use.

The manifest is an input for the authoring agent and for the assembly/audit
scripts.  It never writes to the template.

Usage:
    python analyze_template.py TEMPLATE.pptx --out template_manifest.json
        [--floor-title 20] [--floor-body 14] [--floor-caption 10]
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

try:
    from pptx import Presentation  # type: ignore
except Exception:  # pragma: no cover
    Presentation = None  # type: ignore

import core as C
import pptx_common as P

DEFAULT_FLOORS = {"title": 20.0, "body": 14.0, "caption": 10.0}
ROLE_ORDER = ["title", "section", "content", "two_column", "figure", "picture",
              "table", "closing", "title_only", "blank", "backup"]


def _counts(layout: dict[str, Any]) -> dict[str, int]:
    kinds = [str(p.get("kind") or "") for p in layout.get("placeholders", [])]
    types = [str(p.get("type") or "") for p in layout.get("placeholders", [])]
    return {
        "title": sum(1 for k in kinds if k == "title"),
        "subtitle": sum(1 for k in kinds if k == "subtitle"),
        "body": sum(1 for k in kinds if k == "body"),
        "picture": sum(1 for k in kinds if k == "picture"),
        "footer": sum(1 for k in types if k == "FOOTER"),
        "slide_number": sum(1 for k in types if k == "SLIDE_NUMBER"),
        "date": sum(1 for k in types if k == "DATE"),
    }


def _score_layout(layout: dict[str, Any], role: str) -> tuple[float, list[str]]:
    c = _counts(layout)
    title, sub, body, pic = c["title"], c["subtitle"], c["body"], c["picture"]
    name = str(layout.get("name") or "").lower()
    why: list[str] = []
    score = 0.0
    if role == "title":
        if title and sub:
            score, why = 8.0, ["title placeholder", "subtitle placeholder"]
        elif title and not body and not pic:
            score, why = 4.0, ["title-only layout"]
        elif title:
            score, why = 1.5, ["content layout, not a title slide"]
    elif role == "section":
        if title and not body and not pic:
            score, why = 7.0, ["title only / section-like"]
            if "section" in name:
                score += 1.0
                why.append("section name")
        elif title and sub:
            score, why = 5.0, ["title + subtitle"]
    elif role == "closing":
        if title and (sub or body):
            score, why = 6.0, ["title + subtitle/body"]
            if any(k in name for k in ("closing", "ending", "thank", "致谢", "结尾")):
                score += 1.0
                why.append("closing name")
        elif title:
            score, why = 3.0, ["title only"]
    elif role == "content":
        if title and body == 1 and pic == 0:
            score, why = 9.0, ["title", "one body", "no picture"]
        elif title and body >= 1:
            score, why = 6.0, ["title", "%d body placeholders" % body]
        if "section" in name:
            score -= 4.0
            why.append("section-header name penalized for content")
        if "vertical" in name:
            score -= 2.5
            why.append("vertical-text layout penalized for normal content")
    elif role == "two_column":
        if title and body >= 2:
            score, why = 9.0, ["title", "%d body placeholders" % body]
        elif title and body == 1:
            score, why = 3.0, ["only one body placeholder"]
    elif role in ("figure", "picture"):
        if title and pic >= 1:
            score, why = 9.0, ["title", "picture placeholder"]
            if body >= 1:
                score += 1.0
                why.append("body beside picture")
        elif title and body >= 1 and pic == 0:
            score, why = 2.0, ["picture layout unavailable; free-picture fallback"]
    elif role == "table":
        if title and body >= 1:
            score, why = 7.0, ["title", "body/object region for a table"]
        elif title and pic >= 1:
            score, why = 3.0, ["picture region (table would need a free shape)"]
    elif role == "title_only":
        if title and not body and not pic:
            score, why = 7.0, ["title placeholder, no body"]
    elif role == "blank":
        if not title and not body and not pic:
            score, why = 6.0, ["no content placeholders"]
    elif role == "backup":
        if title and body >= 1:
            score, why = 4.0, ["title + body"]
    if "two content" in name or "comparison" in name or "two column" in name or "两栏" in name:
        if role in ("two_column", "content"):
            score += 0.5
            why.append("two-column layout name")
    if "picture" in name or "image" in name or "图片" in name or "图像" in name:
        if role in ("figure", "picture"):
            score += 0.5
            why.append("picture layout name")
    if "title slide" in name or "cover" in name or "封面" in name:
        if role == "title":
            score += 0.5
            why.append("title-slide name")
    return round(score, 2), why


def _role_mapping(layouts: list[dict[str, Any]]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for role in ROLE_ORDER:
        rows = []
        for lf in layouts:
            s, why = _score_layout(lf, role)
            if s <= 0:
                continue
            rows.append({
                "index": lf.get("index"),
                "name": lf.get("name"),
                "score": s,
                "why": why,
                "suggested_roles": lf.get("suggested_roles", []),
            })
        rows.sort(key=lambda x: (-x["score"], x["index"] if x["index"] is not None else 9999))
        out[role] = rows[:6]
    return out


def _role_preferred(mapping: dict[str, Any]) -> dict[str, Any]:
    pref = {}
    for role, rows in mapping.items():
        if rows:
            pref[role] = {"index": rows[0]["index"], "name": rows[0]["name"],
                          "score": rows[0]["score"]}
    return pref


def _role_preferred_safe(mapping: dict[str, Any], layouts: list[dict[str, Any]]) -> dict[str, Any]:
    """Preferred candidates that do not use a PICTURE placeholder.

    Some office renderers draw the picture-placeholder prompt even after
    insertion.  The safe default avoids those layouts; agents may opt in only
    after verifying the rendered PDF.
    """
    by_name = {lf.get("name"): lf for lf in layouts}
    pref = {}
    for role, rows in mapping.items():
        pick = None
        for row in rows:
            lf = by_name.get(row.get("name")) or {}
            if not (lf.get("counts") or {}).get("picture"):
                pick = row
                break
        if pick is None and rows:
            pick = rows[0]
        if pick:
            lf = by_name.get(pick["name"]) or {}
            pref[role] = {
                "index": pick["index"], "name": pick["name"], "score": pick["score"],
                "safe_no_picture_placeholder": not bool((lf.get("counts") or {}).get("picture")),
                "fallback_because_no_safe_layout": bool((lf.get("counts") or {}).get("picture")),
            }
    return pref


def _anomalies(layouts: list[dict[str, Any]], meta: dict[str, Any],
               floors: dict[str, float], sample_count: int) -> list[str]:
    out: list[str] = []
    for lf in layouts:
        c = _counts(lf)
        name = str(lf.get("name") or "")
        if c["title"] == 0 and (c["body"] or c["picture"]):
            out.append("LAYOUT_WITHOUT_TITLE:%s" % name)
        if c["title"] and not c["body"] and not c["picture"] and not c["subtitle"]:
            out.append("TITLE_ONLY_LAYOUT:%s" % name)
    if not any(_counts(lf)["picture"] for lf in layouts):
        out.append("NO_PICTURE_LAYOUT")
    if not any(_counts(lf)["body"] for lf in layouts):
        out.append("NO_BODY_LAYOUT")
    for m in meta.get("masters", []):
        if not m.get("title"):
            out.append("MASTER_WITHOUT_TITLE_STYLE:%s" % m.get("name"))
        body1 = (m.get("body") or {}).get("1")
        title1 = (m.get("title") or {}).get("1")
        if body1 is not None and body1 < floors["body"]:
            out.append("BODY_STYLE_BELOW_FLOOR:%s:%s" % (m.get("name"), body1))
        if title1 is not None and title1 < floors["title"]:
            out.append("TITLE_STYLE_BELOW_FLOOR:%s:%s" % (m.get("name"), title1))
    if sample_count:
        out.append("TEMPLATE_HAS_SAMPLE_SLIDES:%d" % sample_count)
    if len(meta.get("masters", [])) > 1:
        out.append("MULTIPLE_MASTERS:%d" % len(meta.get("masters", [])))
    return out


def analyze_template(path: str, floors: dict[str, float] | None = None) -> dict[str, Any]:
    floors = dict(DEFAULT_FLOORS) if floors is None else {**DEFAULT_FLOORS, **floors}
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError("template not found: %s" % path)
    if Presentation is None:
        raise RuntimeError("python-pptx is required for template analysis")
    prs = Presentation(str(p))
    analysis = P.analyze_pptx(str(p), detailed=True)
    layouts = analysis.get("layouts", [])
    styles = P.template_text_styles(prs)
    meta = {"masters": styles.get("masters", []), "primary": styles.get("primary", {})}
    chrome = P.chrome_summary(prs)
    theme = analysis.get("theme") or {}
    primary_theme = {
        "part": theme.get("part"),
        "name": theme.get("name"),
        "colors": theme.get("colors") or {},
        "fonts": theme.get("fonts") or {},
    }
    role_mapping = _role_mapping(layouts)
    anomalies = _anomalies(layouts, meta, floors, analysis.get("slide_count", 0))
    # Never force a template's own type ladder *up*.  A dense academic template
    # may legitimately use a 12pt body; our readability defaults are ceilings for
    # the shrink ladder, not a license to overwrite the template design.
    primary_ladder = styles.get("primary", {}) if isinstance(styles, dict) else {}
    template_bases = {}
    for cat in ("title", "body", "other"):
        try:
            template_bases[cat] = float(((primary_ladder.get(cat) or {}).get("1")))
        except Exception:
            template_bases[cat] = None
    requested_floors = dict(floors)
    effective_floors = dict(floors)
    for floor_key, base_key in (("title", "title"), ("body", "body"), ("caption", "other")):
        base = template_bases.get(base_key)
        if base is not None and base > 0:
            effective_floors[floor_key] = min(float(effective_floors[floor_key]), base)
    floors = effective_floors
    # Every layout's real capabilities, plus its inherited master.
    layout_view = []
    for lf in layouts:
        layout_view.append({
            "index": lf.get("index"),
            "master_index": lf.get("master_index"),
            "master_name": lf.get("master_name"),
            "name": lf.get("name"),
            "suggested_roles": lf.get("suggested_roles", []),
            "counts": _counts(lf),
            "placeholders": lf.get("placeholders", []),
        })
    sample_layouts = []
    for s in analysis.get("slides", []):
        sample_layouts.append({
            "slide": s.get("index"),
            "layout": s.get("layout"),
            "title_present": bool((s.get("title") or "").strip()),
            "notes_present": bool(s.get("notes")),
        })
    manifest = {
        "schema": "academic-slide-template-manifest/v1",
        "generated_at": C.now_iso(),
        "template": {
            "path": str(p),
            "sha256": C.sha256_file(p),
            "name": p.name,
            "slide_count": analysis.get("slide_count", 0),
            "slide_size": analysis.get("slide_size"),
            "slide_count_is_sample": analysis.get("slide_count", 0) > 0,
        },
        "masters": meta.get("masters", []),
        "layouts": layout_view,
        "role_mapping": role_mapping,
        "role_preferred": _role_preferred(role_mapping),
        "role_preferred_safe": _role_preferred_safe(role_mapping, layout_view),
        "text_style_ladders_pt": {
            "master": styles.get("primary", {}),
            "by_layout": styles.get("layouts", []),
            "observed_sample_font_sizes_pt": styles.get("observed_sample_font_sizes_pt", {}),
        },
        "readability_floors_pt": floors,
        "readability_floors_requested_pt": requested_floors,
        "template_base_font_pt": template_bases,
        "readability_floors_note": "effective floors are min(requested, template base); the builder never raises a template's own type ladder above its base to satisfy an external floor",
        "theme": {
            "primary": primary_theme,
            "all_theme_parts": theme.get("themes", []),
            "theme_fonts_declared": theme.get("fonts") or {},
        },
        "declared_fonts": analysis.get("declared_fonts", []),
        "chrome": chrome,
        "anomalies": anomalies,
        "sample_slide_layouts": sample_layouts,
        "package_digests": analysis.get("package_digests", {}),
        "warnings": analysis.get("warnings", []),
        "notes": [
            "Role mapping scores are heuristics for layout selection, not a substitute for reading the template.",
            "Templates with sample slides keep their masters/layouts/themes; sample slides are removed when building.",
            "Theme fonts/colors are inherited by keeping real layouts/placeholders and by not writing RGB colors.",
            "If picture placeholders render placeholder prompts in a given office renderer, use the free-picture fallback and record it.",
            "role_preferred_safe excludes layouts with PICTURE placeholders; role_mapping lists them for reference. Verify the render before opting in.",
        ],
    }
    return manifest


def main() -> int:
    ap = argparse.ArgumentParser(description="Build a template capability manifest for academic slide adaptation.")
    ap.add_argument("template", help="target .pptx template (may contain sample slides)")
    ap.add_argument("--out", required=False, default=None, help="output manifest JSON")
    ap.add_argument("--floor-title", type=float, default=DEFAULT_FLOORS["title"])
    ap.add_argument("--floor-body", type=float, default=DEFAULT_FLOORS["body"])
    ap.add_argument("--floor-caption", type=float, default=DEFAULT_FLOORS["caption"])
    args = ap.parse_args()
    floors = {"title": args.floor_title, "body": args.floor_body, "caption": args.floor_caption}
    C.force_utf8_stdout() if hasattr(C, "force_utf8_stdout") else None
    try:
        manifest = analyze_template(args.template, floors)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "error", "error": str(exc)}, ensure_ascii=False, indent=2))
        return 2
    if args.out:
        C.write_json(args.out, manifest)
    summary = {
        "status": "ok",
        "template": manifest["template"],
        "master_count": len(manifest.get("masters", [])),
        "layout_count": len(manifest.get("layouts", [])),
        "role_candidates": {k: [(x["index"], x["name"], x["score"]) for x in v[:3]]
                            for k, v in manifest.get("role_mapping", {}).items()},
        "role_preferred_safe": manifest.get("role_preferred_safe"),
        "theme_primary": manifest.get("theme", {}).get("primary"),
        "chrome": {
            "layouts_with_footer": manifest.get("chrome", {}).get("layouts_with_footer", []),
            "layouts_with_slide_number": manifest.get("chrome", {}).get("layouts_with_slide_number", []),
            "sample_slides_with_footer": manifest.get("chrome", {}).get("sample_slides_with_footer", 0),
            "sample_slides_with_slide_number": manifest.get("chrome", {}).get("sample_slides_with_slide_number", 0),
        },
        "floors_pt": manifest.get("readability_floors_pt"),
        "anomalies": manifest.get("anomalies", []),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
