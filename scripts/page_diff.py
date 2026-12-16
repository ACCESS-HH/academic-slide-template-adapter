#!/usr/bin/env python3
"""Per-slide diff between two PPTX decks (typically source deck -> edited deck).

Usage:
  python page_diff.py --before /input/starting.pptx --after /app/output/deck.pptx \
      --out /app/output/page_diff.json

The diff is positional (slide i before vs slide i after).  Use edit_report.json
for semantic operation logs; page_diff.json is the reviewer-facing per-page
record of titles, text, and speaker notes.
"""
from __future__ import annotations

import argparse
import difflib
import json
import os
import sys
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402
import pptx_common as P  # noqa: E402


def _slide_text(slide: dict[str, Any]) -> tuple[str, str, str]:
    title = str(slide.get("title") or "")
    body_parts = []
    for sh in slide.get("shapes") or []:
        kind = str(sh.get("kind") or "")
        if kind in ("placeholder:title", "placeholder:center_title", "title", "center_title"):
            continue
        if sh.get("text"):
            body_parts.append(str(sh["text"]))
    return title, "\n".join(body_parts).strip(), str(slide.get("notes") or "").strip()


def _diff_text(before: str, after: str, label: str) -> str:
    if before == after:
        return ""
    lines = list(difflib.unified_diff(
        before.splitlines(), after.splitlines(),
        fromfile="before/%s" % label, tofile="after/%s" % label, lineterm=""))
    if not lines and before != after:
        lines = ["--- before/%s" % label, "+++ after/%s" % label,
                 "-%s" % before, "+%s" % after]
    return "\n".join(lines)


def make_page_diff(before: Path | str, after: Path | str) -> dict[str, Any]:
    ba = P.analyze_pptx(str(before), detailed=True)
    aa = P.analyze_pptx(str(after), detailed=True)
    bsl = ba.get("slides") or []
    asl = aa.get("slides") or []
    before_titles = [str(s.get("title") or "") for s in bsl]
    after_titles = [str(s.get("title") or "") for s in asl]
    slides = []
    changed, added, removed = [], [], []
    for i in range(1, max(len(bsl), len(asl)) + 1):
        b = bsl[i - 1] if i - 1 < len(bsl) else None
        a = asl[i - 1] if i - 1 < len(asl) else None
        bt, bb, bn = _slide_text(b) if b else ("", "", "")
        at, ab, an = _slide_text(a) if a else ("", "", "")
        title_changed = C.norm_match(bt) != C.norm_match(at)
        body_changed = C.norm_match(bb) != C.norm_match(ab)
        notes_changed = C.norm_match(bn) != C.norm_match(an)
        item = {
            "slide": i,
            "before_slide": i if b is not None else None,
            "after_slide": i if a is not None else None,
            "title_before": bt, "title_after": at,
            "body_before": bb, "body_after": ab,
            "notes_before": bn, "notes_after": an,
            "title_changed": title_changed, "body_changed": body_changed,
            "notes_changed": notes_changed,
            "added": b is None, "removed": a is None,
            "changed": bool(b is not None and a is not None and (title_changed or body_changed or notes_changed)),
            "unified_diff": "\n".join(x for x in (
                _diff_text(bt, at, "title"),
                _diff_text(bb, ab, "body"),
                _diff_text(bn, an, "notes"),
            ) if x) if (b is not None and a is not None) else "",
        }
        slides.append(item)
        if item["added"]:
            added.append(i)
        elif item["removed"]:
            removed.append(i)
        elif item["changed"]:
            changed.append(i)
    return {
        "schema_version": "page-diff/v1",
        "generated_at": C.now_iso(),
        "before": str(Path(before).resolve()),
        "after": str(Path(after).resolve()),
        "before_slide_count": len(bsl),
        "after_slide_count": len(asl),
        "before_titles": before_titles,
        "after_titles": after_titles,
        "slides": slides,
        "changed_slides": changed,
        "added_slides": added,
        "removed_slides": removed,
        "note": ("Positional per-slide diff; slide-order moves can appear as several page edits. "
                 "Use edit_report.json for the semantic operation log."),
    }


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--before", required=True)
    ap.add_argument("--after", required=True)
    ap.add_argument("--out", default="/app/output/page_diff.json")
    args = ap.parse_args()
    before, after = Path(args.before), Path(args.after)
    if not before.is_file():
        print(json.dumps({"status": "error", "reason": "before deck not found: %s" % before}, ensure_ascii=False))
        return 2
    if not after.is_file():
        print(json.dumps({"status": "error", "reason": "after deck not found: %s" % after}, ensure_ascii=False))
        return 2
    diff = make_page_diff(before, after)
    C.write_json(args.out, diff)
    print(json.dumps({
        "status": "ok", "before": str(before.resolve()), "after": str(after.resolve()),
        "before_slide_count": diff["before_slide_count"], "after_slide_count": diff["after_slide_count"],
        "changed_slides": diff["changed_slides"], "added_slides": diff["added_slides"],
        "removed_slides": diff["removed_slides"], "out": str(Path(args.out).resolve()),
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
