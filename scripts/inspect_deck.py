#!/usr/bin/env python3
"""Inventory an existing PPTX (layout names, slide targets, text, notes, shapes).

Use this before authoring edit ops.  Target spec accepted by edit_deck.py:
  title | body | subtitle | idx:<placeholder idx> | name:<shape name> | shape_id:<id>

Usage:
  python inspect_deck.py --deck /input/start.pptx \
      [--out /app/work/deck_inventory.json] [--brief /app/work/deck_brief.md] \
      [--outline /app/work/final_outline.json] [--workdir /app/work]
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402
import pptx_common as P  # noqa: E402


def _brief(data: dict[str, Any]) -> str:
    L = []
    L.append("# Deck inventory")
    L.append("")
    L.append("- path: %s" % data.get("path"))
    L.append("- sha256: %s" % data.get("sha256"))
    L.append("- slides: %s" % data.get("slide_count"))
    ss = data.get("slide_size") or {}
    if ss:
        L.append("- slide size: %.3f x %.3f in" % (ss.get("width_in") or 0, ss.get("height_in") or 0))
    L.append("- theme fonts: %s" % json.dumps((data.get("theme") or {}).get("fonts"), ensure_ascii=False))
    L.append("- declared fonts: %s" % ", ".join(data.get("declared_fonts") or []))
    L.append("")
    L.append("Target spec: `title` | `body` | `subtitle` | `idx:<placeholder idx>` | `name:<shape name>` | `shape_id:<id>`")
    L.append("")
    for s in data.get("slides") or []:
        L.append("## Slide %s — %s" % (s.get("index"), s.get("title")))
        L.append("- layout: %s" % s.get("layout"))
        L.append("- notes present: %s" % ("yes" if s.get("has_notes") else "no"))
        if s.get("notes"):
            L.append("- notes preview: %s" % str(s.get("notes")).replace("\n", " ")[:500])
        for sh in s.get("shapes") or []:
            bits = []
            if sh.get("placeholder_idx") is not None:
                bits.append("idx=%s" % sh.get("placeholder_idx"))
            if sh.get("placeholder_type"):
                bits.append("ph=%s" % sh.get("placeholder_type"))
            if sh.get("shape_id") is not None:
                bits.append("shape_id=%s" % sh.get("shape_id"))
            t = (sh.get("text") or "").replace("\n", " / ")
            L.append("  - `%s` (%s; %s): %s" % (
                sh.get("name"), ", ".join(bits) or sh.get("kind"), sh.get("kind"), t[:400]))
        L.append("")
    return "\n".join(L)


def _outline_from_inventory(data: dict[str, Any], case_id: str) -> dict[str, Any]:
    slides = []
    for i, s in enumerate(data.get("slides") or [], 1):
        title = s.get("title") or ""
        bullets = []
        for sh in s.get("shapes") or []:
            if sh.get("placeholder_type") in ("BODY", "OBJECT", "SUBTITLE") or sh.get("kind") == "placeholder:body":
                t = (sh.get("text") or "").strip()
                if t:
                    for line in t.splitlines():
                        if line.strip():
                            bullets.append({"text": line.strip(), "level": 0})
            elif sh.get("kind") == "text_box" and sh.get("text"):
                # Only take a text box as a heading/caption candidate, not as
                # a bullet list, to avoid duplicating free-form decoration.
                pass
        slides.append({
            "index": i,
            "role": "title" if i == 1 else "content",
            "title": title,
            "claim": title,
            "bullets": bullets,
            "notes": s.get("notes") or "",
            "evidence": [],
            "evidence_pending": True,
            "source_slide": i,
        })
    return {
        "schema_version": "outline-from-deck/v1",
        "generated_at": C.now_iso(),
        "case_id": case_id,
        "meta": {"title": slides[0]["title"] if slides else "", "target_slides": len(slides)},
        "slides": slides,
        "decisions": [],
        "open_issues": ["This outline was generated from an existing deck; evidence entries are pending and must be filled by the agent before finalizing."],
    }


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", default=None)
    ap.add_argument("--brief", default=None)
    ap.add_argument("--outline", default=None)
    ap.add_argument("--workdir", default="/app/work")
    args = ap.parse_args()
    workdir = Path(args.workdir)
    workdir.mkdir(parents=True, exist_ok=True)
    deck = str(Path(args.deck).resolve())
    if not Path(deck).is_file():
        print(json.dumps({"status": "error", "reason": "deck not found: %s" % deck}, ensure_ascii=False))
        return 2
    try:
        data = P.analyze_pptx(deck, detailed=True)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "error", "reason": "inventory failed: %s" % exc}, ensure_ascii=False))
        return 2
    out_path = Path(args.out) if args.out else workdir / "deck_inventory.json"
    brief_path = Path(args.brief) if args.brief else workdir / "deck_brief.md"
    C.write_json(out_path, data)
    C.write_text(brief_path, _brief(data))
    case_id = Path(deck).stem
    cp = workdir / "case-parsed.json"
    if cp.is_file():
        try:
            case_id = C.load_json(cp).get("case_id") or case_id
        except Exception:
            pass
    if args.outline:
        C.write_json(args.outline, _outline_from_inventory(data, case_id))
    C.append_log(workdir, "inspect_deck.py", sys.argv, "ok", "deck inventory",
                 {"deck": deck, "out": str(out_path.resolve())})
    summary = {
        "status": "ok", "deck": deck, "slide_count": data.get("slide_count"),
        "inventory": str(out_path.resolve()), "brief": str(brief_path.resolve()),
        "outline_skeleton": str(Path(args.outline).resolve()) if args.outline else None,
        "layouts": [l.get("name") for l in data.get("layouts") or []],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
