#!/usr/bin/env python3
"""Validate the compact v3 result surface (result.json) and its contract."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any


def load(path: str | Path | None, default: Any = None) -> Any:
    if not path:
        return default
    p = Path(path)
    if not p.is_file():
        return default
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return default


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--result", default="/app/output/result.json")
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--out", default=None)
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args()
    r = load(args.result, {}) or {}
    case = load(args.case, {}) or {}
    errors: list[str] = []
    warnings: list[str] = []
    if not r:
        errors.append("result.json is missing or unreadable")
    schema = r.get("schema")
    if schema != "academic-result/v3":
        warnings.append("schema is %r (expected academic-result/v3)" % schema)
    # core fields
    for key in ("case_id", "status", "route", "slides", "template_rule_map",
                "page_audit", "requirements", "verification", "contract_fields"):
        if key not in r:
            errors.append("missing core field: %s" % key)
    slides = r.get("slides") or []
    if not isinstance(slides, list):
        errors.append("slides is not a list")
        slides = []
    if r.get("skeleton") is True or r.get("status") == "in_progress":
        errors.append("result is still an in_progress skeleton")
    count = len(slides)
    deck = r.get("deck") or {}
    if deck.get("slide_count") is not None and deck.get("slide_count") != count:
        errors.append("deck.slide_count %s != slides length %s" % (deck.get("slide_count"), count))
    # per-slide basics
    for i, s in enumerate(slides, 1):
        if not isinstance(s, dict):
            errors.append("slides[%s] is not an object" % i)
            continue
        if s.get("no") != i:
            warnings.append("slides[%s].no is %r" % (i, s.get("no")))
        if not str(s.get("title") or "").strip():
            errors.append("slide %s has no title" % i)
        if not str(s.get("claim") or "").strip():
            warnings.append("slide %s has no claim" % i)
        if not s.get("evidence"):
            warnings.append("slide %s has no evidence" % i)
        if not str(s.get("notes") or "").strip():
            warnings.append("slide %s has no speaker notes" % i)
    # contract fields
    fields = r.get("contract_fields") or []
    if not fields:
        # fall back to case contract spec or output fields
        spec = case.get("output_contract") or {}
        if isinstance(spec, dict):
            fields = list(spec.keys())
    fields = [str(f) for f in fields]
    nulls = []
    for f in fields:
        if f not in r:
            errors.append("contract field missing from top level: %s" % f)
        elif r.get(f) is None:
            nulls.append(f)
    documented = set((r.get("null_reasons") or {}).keys())
    hard_nulls = [f for f in nulls if f not in documented]
    if hard_nulls:
        errors.append("contract fields are null without a documented reason: %s" % ", ".join(hard_nulls))
    if nulls and len(nulls) == len(fields):
        errors.append("all contract fields are null")
    cov = r.get("contract_coverage") or {}
    if cov and cov.get("total") != len(fields):
        warnings.append("contract_coverage.total %s != contract_fields %s" % (cov.get("total"), len(fields)))
    # status consistency
    status = r.get("status")
    reasons = r.get("status_reasons") or []
    if status == "complete":
        if reasons:
            errors.append("status=complete but status_reasons is non-empty: %s" % reasons[:3])
        if deck.get("path") and not Path(str(deck.get("path"))).is_file():
            errors.append("status=complete but editable deck path does not exist: %s" % deck.get("path"))
        if not r.get("rendered_preview"):
            warnings.append("status=complete but rendered_preview is empty")
        elif not Path(str(r.get("rendered_preview"))).is_file():
            warnings.append("rendered_preview path does not exist: %s" % r.get("rendered_preview"))
        if not (r.get("verification") or {}).get("blocking") == []:
            warnings.append("status=complete but verification.blocking is not empty")
        req = r.get("requirements") or {}
        if req.get("status") == "fail":
            warnings.append("status=complete but requirements.status=fail")
        ver = r.get("verification") or {}
        if ver.get("overall") == "fail":
            warnings.append("status=complete but verification.overall=fail")
    elif status in ("partial", "failed"):
        if not reasons:
            warnings.append("status=%s but status_reasons is empty" % status)
    elif status == "blocked":
        pass
    else:
        errors.append("unknown status %r" % status)
    # audits
    if len(r.get("page_audit") or []) != count:
        warnings.append("page_audit length %s != slides %s" % (len(r.get("page_audit") or []), count))
    if len(r.get("template_rule_map") or []) != count:
        errors.append("template_rule_map length %s != slides %s" % (len(r.get("template_rule_map") or []), count))
    rule_no = {x.get("no") for x in (r.get("template_rule_map") or []) if isinstance(x, dict)}
    if rule_no != set(range(1, count + 1)):
        warnings.append("template_rule_map slide numbers not 1..%s" % count)
    # evidence map
    sem = r.get("slide_evidence_map")
    if isinstance(sem, list) and len(sem) != count:
        warnings.append("slide_evidence_map length %s != slides %s" % (len(sem), count))
    # artifacts
    for key in ("editable_pptx", "rendered_preview"):
        v = r.get(key)
        if isinstance(v, str) and v and not Path(v).is_file():
            warnings.append("%s path does not exist: %s" % (key, v))
    report = {
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "status": status,
        "slides": count,
        "contract_fields": len(fields),
        "contract_nulls": nulls,
        "result": args.result,
    }
    if args.out:
        Path(args.out).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if errors:
        return 1
    return 1 if (args.strict and warnings) else 0


if __name__ == "__main__":
    raise SystemExit(main())
