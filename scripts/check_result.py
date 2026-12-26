#!/usr/bin/env python3
"""Validate result.json against the case output_contract and artifact paths.

Usage:
  python check_result.py --result /app/output/result.json [--case /input/case.json]
Exit codes: 0 = pass, 1 = hard failure, 2 = bad invocation.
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


def _load(path: str) -> Any:
    return C.load_json(path)


def _contract_fields(case: Any, result: Any) -> list[str]:
    spec = C.contract_spec_from_case(case) if isinstance(case, dict) else None
    if spec is None and isinstance(result, dict):
        spec = result.get("output_contract_spec")
    fields = C.contract_fields(spec) if spec is not None else []
    return [str(x) for x in fields]


def _reason(result: dict[str, Any], field: str) -> str | None:
    nr = result.get("null_reasons")
    if isinstance(nr, dict) and nr.get(field):
        return str(nr[field])
    oc = result.get("output_contract")
    if isinstance(oc, dict) and isinstance(oc.get(field), dict):
        r = oc[field].get("null_reason") or oc[field].get("reason")
        if r:
            return str(r)
    return None


def _exists(p: str | None, bases: list[Path]) -> bool:
    if not p:
        return True
    try:
        pp = Path(str(p))
        if pp.is_absolute():
            return pp.is_file()
        for b in bases:
            if (b / pp).is_file():
                return True
        return False
    except Exception:
        return False


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--result", required=True)
    ap.add_argument("--case", default=None)
    ap.add_argument("--out", default=None)
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args()
    result_path = Path(args.result)
    if not result_path.is_file():
        print(json.dumps({"status": "fail", "errors": ["result.json not found: %s" % result_path]}, ensure_ascii=False))
        return 2
    try:
        result = _load(str(result_path))
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "fail", "errors": ["result.json is not valid JSON: %s" % exc]}, ensure_ascii=False))
        return 1
    if not isinstance(result, dict):
        print(json.dumps({"status": "fail", "errors": ["result.json root is not an object"]}, ensure_ascii=False))
        return 1
    case = None
    if args.case:
        try:
            case = _load(args.case)
        except Exception:
            case = None
    errors: list[str] = []
    warnings: list[str] = []
    # Baseline fields
    for f in ("case_id", "status", "sources", "uncertainty"):
        if f not in result:
            errors.append("missing baseline field: %s" % f)
        elif result.get(f) is None:
            errors.append("baseline field %s is null" % f)
    if result.get("status") not in ("complete", "partial", "failed", "failed_input", "failed_render", "running"):
        errors.append("unexpected status: %r" % result.get("status"))
    if isinstance(case, dict):
        cid = case.get("case_id") or case.get("id")
        if cid and result.get("case_id") and str(cid) != str(result.get("case_id")):
            errors.append("case_id mismatch: case has %r, result has %r" % (cid, result.get("case_id")))
    fields = _contract_fields(case, result)
    filled = 0
    nulled_ok = 0
    for f in fields:
        if f not in result:
            errors.append("contract field absent from result.json: %s" % f)
            continue
        if result.get(f) is None:
            r = _reason(result, f)
            if r:
                nulled_ok += 1
            else:
                errors.append("contract field %s is null without a reason" % f)
        else:
            filled += 1
    # Nested mirror
    oc = result.get("output_contract")
    if isinstance(oc, dict):
        for f in fields:
            if f not in oc:
                warnings.append("nested output_contract lacks field %s" % f)
            elif isinstance(oc[f], dict) and result.get(f) is not None and oc[f].get("value") is None:
                warnings.append("nested output_contract.%s.value is null while top-level is filled" % f)
    # Evidence map / slide coverage
    pages = result.get("page_evidence_map") or result.get("slide_evidence_map") or []
    slide_count = result.get("slide_count")
    if isinstance(pages, list):
        if slide_count is not None and int(slide_count) != len(pages):
            errors.append("page_evidence_map has %d entries but slide_count is %s" % (len(pages), slide_count))
        missing_ev = [p.get("slide") for p in pages if isinstance(p, dict) and not (p.get("evidence") or [])]
        if missing_ev:
            errors.append("slides without evidence mapping: %s" % missing_ev)
    else:
        errors.append("page_evidence_map is not a list")
    # Artifact paths
    bases = [result_path.parent, Path.cwd()]
    for key, val in result.items():
        if key in ("sources", "verification", "template", "fonts", "constraints", "output_contract",
                   "output_contract_spec", "deck_info", "render", "narrative_summary", "quality_checks",
                   "page_gold_standard", "decisions", "version_records", "changes"):
            continue
        if isinstance(val, str) and (val.endswith((".pptx", ".pdf", ".json", ".md", ".log", ".txt", ".jsonl")) or "/" in val or "\\" in val):
            # Only validate likely artifact path fields.
            if key in ("deck_path", "presentation", "speaker_notes_path",
                       "rendered_preview", "render_preview", "outline", "outline_path", "run_log",
                       "case_brief") or key.endswith(("_path", "_file", "_report", "_pdf")):
                if not _exists(val, bases):
                    errors.append("artifact path does not exist: %s (%s)" % (val, key))
    artifacts = result.get("artifacts")
    if isinstance(artifacts, dict):
        for k, v in artifacts.items():
            if v and not _exists(str(v), bases):
                errors.append("artifact %s does not exist: %s" % (k, v))
    # Status consistency
    ver = result.get("verification")
    vstatus = ver.get("status") if isinstance(ver, dict) else None
    if result.get("status") == "complete":
        if not result.get("rendered_preview"):
            errors.append("status is complete but rendered_preview is missing")
        if vstatus == "fail":
            errors.append("status is complete but verification reports failures")
        if any(result.get(f) is None for f in fields):
            errors.append("status is complete but a contract field is null")
    if args.strict:
        if result.get("status") != "complete":
            warnings.append("strict mode: status is %s" % result.get("status"))
    # Secret leak check
    text = json.dumps(result, ensure_ascii=False)
    if "asp_" in text or "Bearer " in text:
        warnings.append("result text contains a Bearer/asp_ credential-like string; remove credentials")
    total = len(fields)
    coverage = round((filled + nulled_ok) / total, 3) if total else 1.0
    out = {
        "status": "pass" if not errors else "fail",
        "contract_fields": total,
        "filled": filled,
        "nulled_with_reason": nulled_ok,
        "contract_coverage": coverage,
        "errors": errors,
        "warnings": warnings,
    }
    if args.out:
        C.write_json(args.out, out)
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0 if not errors else 1


if __name__ == "__main__":
    raise SystemExit(main())
