#!/usr/bin/env python3
"""Step 1 of the academic-slide-template-adapter skill.

Read /input/case.json and the case directory, inventory files, analyse the
template/starting deck, parse research material, infer route/constraints, and
write a contract-complete skeleton result.json plus a concise case brief.

Usage:
  python intake.py [--input /input/case.json] [--workdir /app/work]
                   [--output-dir /app/output] [--max-pages 200]
                   [--no-page-renders]

All facts in the brief are read from actual files; keyword scans are marked as
hints and never presented as binding when a case field exists.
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
import parse_sources as PS  # noqa: E402
import pptx_common as P  # noqa: E402
try:
    import inspect_deck as ID  # noqa: E402
except Exception:
    ID = None  # type: ignore
try:
    import analyze_template as AT  # noqa: E402
except Exception:
    AT = None  # type: ignore
try:
    import extract_deck as ED  # noqa: E402
except Exception:
    ED = None  # type: ignore

DEFAULT_FIELDS = [
    "presentation", "slide_evidence_map", "speaker_notes", "rendered_preview",
    "narrative_summary", "sources", "uncertainty", "changes", "decisions",
    "version_records", "template_manifest", "layout_mapping",
    "template_inheritance", "consistency_scan", "font_audit",
    "image_audit", "page_deviations",
]
GENERAL_MARKERS = (
    "harbor技术提交约定", "this is a skill authoring task",
    "create /app/submission/skill.md", "skill authoring task.",
    "runtime contract", "the evaluator installs the actual skill",
)


def is_general_task_text(text: str) -> bool:
    t = (text or "").casefold()
    return any(m in t for m in GENERAL_MARKERS)


def collect_case_instruction_texts(case: Any) -> list[dict[str, str]]:
    """Strings that look like a case instruction / task / request."""
    out: list[dict[str, str]] = []
    if not isinstance(case, dict):
        return out
    skip_path_parts = ("output_contract", "outputcontract", "rubric", "scoring", "score")
    instruction_key_hints = (
        "instruction", "task", "prompt", "request", "edit", "directive",
        "objective", "goal", "require", "scenario", "note", "change_log",
        "adaptation", "rewrite", "slide_plan",
    )
    metadata_keys = {"id", "case_id", "caseid", "title", "title_zh", "doi",
                     "url", "authors", "year", "date", "template", "template_path",
                     "paper", "paper_path", "materials", "files", "output_contract"}
    for prefix, key, val in C.walk_scalars(case):
        if not isinstance(val, str):
            continue
        joined = ".".join(prefix).casefold()
        if any(s in joined for s in skip_path_parts):
            continue
        key_l = key.casefold()
        if key_l in metadata_keys and len(prefix) <= 2:
            continue
        v = val.strip()
        if not v:
            continue
        # Paths are handled by the inventory, not instruction text.
        if any(v.lower().endswith(ext) for ext in C.DOC_EXTS) and len(v) < 500:
            continue
        if is_general_task_text(v):
            out.append({"source": "case.json:" + ".".join(prefix), "text": v, "general": "true"})
            continue
        if any(h in key_l for h in instruction_key_hints) or len(prefix) == 1:
            out.append({"source": "case.json:" + ".".join(prefix), "text": v, "general": "false"})
    # De-duplicate identical strings, keeping the first source.
    seen = set()
    dedup = []
    for x in out:
        if x["text"] in seen:
            continue
        seen.add(x["text"])
        dedup.append(x)
    return dedup


def scan_text_constraints(text: str) -> dict[str, Any]:
    """Keyword scan over instruction text; explicitly a hint, not a verdict."""
    found: dict[str, Any] = {}
    t = text or ""
    m = re.search(r"(\d+)\s*[-~到至—–]\s*(\d+)\s*(?:页|張|张|slides?|pages?)?", t)
    if m:
        found["slide_count_range"] = [int(m.group(1)), int(m.group(2))]
    patterns_max = [
        r"(?:不超过|最多|至多|上限|最多可|within|at most|up to|no more than|max(?:imum)?)\s*(\d+)\s*(?:页|張|张|slides?|pages?)",
        r"(\d+)\s*(?:页|張|张|slides?|pages?)(?:以内|之内|为上限|max(?:imum)?|\s+maximum|\s+max)",
        r"max(?:imum)?\s*(?:slides?|pages?)\s*[:=]?\s*(\d+)",
        r"slide[_ ]?count[_ ]?max\s*[:=]\s*(\d+)",
    ]
    for pat in patterns_max:
        mm = re.search(pat, t, re.IGNORECASE)
        if mm:
            found["slide_count_max"] = int(mm.group(1))
            break
    patterns_min = [
        r"(?:至少|最少|不小于|at least|minimum|min(?:imum)?)\s*(\d+)\s*(?:页|张|slides?|pages?)",
    ]
    for pat in patterns_min:
        mm = re.search(pat, t, re.IGNORECASE)
        if mm:
            found["slide_count_min"] = int(mm.group(1))
            break
    if "slide_count_max" not in found and "slide_count_range" not in found:
        mm = re.search(r"(?:恰好|正好|共|一共|exactly|a total of|fixed at)?\s*(\d+)\s*(?:页|张)\s*(?:幻灯片|slides?|deck|PPT)?", t, re.IGNORECASE)
        if mm:
            # Avoid picking the page count of the paper ("15 页 PDF"); require
            # a nearby slide/deck/PPT/幻灯片 cue when possible.
            ctx = t[max(0, mm.start() - 12):mm.end() + 14].casefold()
            if any(k in ctx for k in ("slide", "幻灯片", "ppt", "presentation", "deck", "页数", "页以内")):
                found["slide_count_exact_hint"] = int(mm.group(1))
    mm = re.search(r"(\d+)\s*(?:分钟|分鐘|minutes?|min\b)", t, re.IGNORECASE)
    if mm:
        found["duration_min"] = int(mm.group(1))
    mm = re.search(r"(受众|audience|听众|汇报对象|面向)[^\n]{0,30}?([\u4e00-\u9fffA-Za-z][\u4e00-\u9fffA-Za-z0-9 /()_-]{1,40})", t, re.IGNORECASE)
    if mm:
        found["audience_raw"] = mm.group(2).strip()
    mm = re.search(r"(组会|开题|中期|答辩|评审|基金申请|导师|同行|专家评审|review|defense|proposal|committee|seminar|group meeting)", t, re.IGNORECASE)
    if mm:
        found["audience_keyword"] = mm.group(1)
    mm = re.search(r"(中文|英文|汉语|英语|Chinese|English)", t)
    if mm:
        found["language_keyword"] = mm.group(1)
    found["edit_intent"] = bool(C.EDIT_INTENT_RE.search(t))
    found["generate_intent"] = bool(C.GENERATE_INTENT_RE.search(t))
    found["adapt_intent"] = bool(C.ADAPT_INTENT_RE.search(t))
    # More precise route signals: a migration verb means rebuild into the target
    # even when the target shares the source design; a local edit verb means
    # preserve untouched slides.
    found["migration_intent"] = bool(C.MIGRATION_INTENT_RE.search(t))
    found["local_edit_intent"] = bool(C.LOCAL_EDIT_INTENT_RE.search(t))
    found["migration_terms"] = sorted({m.group(0) for m in C.MIGRATION_INTENT_RE.finditer(t)})
    found["local_edit_terms"] = sorted({m.group(0) for m in C.LOCAL_EDIT_INTENT_RE.finditer(t)})
    return found


def collect_file_refs(case: Any, input_dir: Path) -> list[dict[str, Any]]:
    refs: list[dict[str, Any]] = []
    for prefix, key, val in C.walk_scalars(case):
        if not isinstance(val, str):
            continue
        v = val.strip()
        if not v or v.startswith(("http://", "https://", "data:")):
            continue
        looks_path = (
            any(v.lower().endswith(ext) for ext in C.DOC_EXTS) or
            "/" in v or "\\" in v or v.lower().endswith((".pptx", ".pdf"))
        )
        if not looks_path:
            continue
        resolved = C.resolve_ref(v, [input_dir])
        if resolved:
            refs.append({"ref": v, "path": resolved, "key_path": ".".join(prefix)})
        else:
            refs.append({"ref": v, "path": None, "key_path": ".".join(prefix)})
    return refs


def _explicit_constraints(case: Any) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    constraints: dict[str, Any] = {}
    ev: list[dict[str, Any]] = []
    exclude = ("output_contract", "outputcontract", "rubric", "scoring")
    for prefix, key, val in C.walk_scalars(case):
        if isinstance(val, (dict, list)):
            continue
        joined = ".".join(prefix).casefold()
        if any(x in joined for x in exclude):
            continue
        key_l = key.casefold()
        if not key_l:
            continue
        # Audience ---------------------------------------------------------
        if any(k in key_l for k in ("audience", "听众", "受众")) or key_l == "aud":
            if isinstance(val, str) and val.strip() and len(val) < 500:
                constraints.setdefault("audience", val.strip())
                ev.append({"field": "audience", "value": val, "source": "case.json:" + ".".join(prefix)})
        # Duration ----------------------------------------------------------
        if any(k in key_l for k in ("duration", "minutes", "minute", "时长", "时長", "talk_time")) or key_l in ("time_limit", "time_min"):
            n = C.flatten_numbers(val)
            if n is not None and 0 < n <= 600:
                constraints.setdefault("duration_min", int(n) if float(n).is_integer() else n)
                ev.append({"field": "duration_min", "value": n, "source": "case.json:" + ".".join(prefix)})
        # Slide count -------------------------------------------------------
        slide_key = (
            key_l in ("slide_count", "slidecount", "num_slides", "numslides", "target_slides",
                      "max_slides", "min_slides", "slide_limit", "slides_total", "total_slides",
                      "slides", "页数", "頁數") or
            ("slide" in key_l and any(k in key_l for k in ("count", "max", "min", "limit", "total", "target", "num"))) or
            ("页" in key_l and any(k in key_l for k in ("数", "上限", "最多")))
        )
        if slide_key and not any(k in key_l for k in ("width", "height", "size", "layout", "idx", "index", "number", "_id", "id_", "text", "preview", "list")):
            n = C.flatten_numbers(val)
            if n is not None and 0 < n <= 200:
                if any(k in key_l for k in ("max", "limit", "最多", "上限")):
                    field = "max_slides"
                elif any(k in key_l for k in ("min", "least", "至少", "最少")):
                    field = "min_slides"
                else:
                    field = "target_slides"
                constraints.setdefault(field, int(n) if float(n).is_integer() else n)
                ev.append({"field": field, "value": n, "source": "case.json:" + ".".join(prefix)})
        # Language ----------------------------------------------------------
        if any(k in key_l for k in ("language", "lang", "语言", "語言")):
            if isinstance(val, str) and val.strip() and len(val) < 80:
                constraints.setdefault("language", val.strip())
                ev.append({"field": "language", "value": val, "source": "case.json:" + ".".join(prefix)})
        # Title / paper title ----------------------------------------------
        if key_l in ("paper_title", "presentation_title", "deck_title", "study_title"):
            if isinstance(val, str) and val.strip():
                constraints.setdefault("presentation_title", val.strip())
                ev.append({"field": "presentation_title", "value": val, "source": "case.json:" + ".".join(prefix)})
    return constraints, ev


def _pptx_slide_count(path: str) -> int:
    try:
        return int(P.count_slides_zip(path))
    except Exception:
        return 0


def classify_files(input_dir: Path, case: Any, case_refs: list[dict[str, Any]],
                   edit_intent: bool, generate_intent: bool,
                   exclude_roots: list[Path] | None = None) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    discovered = C.discover_files(input_dir, exclude_roots=exclude_roots)
    by_path = {x["path"]: x for x in discovered}
    refs_by_path: dict[str, list[str]] = {}
    for r in case_refs:
        if r.get("path"):
            p = str(Path(r["path"]).resolve())
            refs_by_path.setdefault(p, []).append(r.get("key_path") or "")
            if p not in by_path:
                pth = Path(p)
                by_path[p] = {
                    "path": p, "ref": pth.name, "name": pth.name, "ext": pth.suffix.lower(),
                    "size_bytes": pth.stat().st_size if pth.is_file() else None,
                    "sha256": C.sha256_file(p) if pth.is_file() else None,
                    "mtime": None,
                }
    files: list[dict[str, Any]] = []
    for path, meta in by_path.items():
        pth = Path(path)
        ext = (meta.get("ext") or pth.suffix.lower()).lower()
        name_l = pth.name.casefold()
        role = "material"
        if name_l in ("task.md", "instruction.md", "instructions.md", "prompt.md", "request.md") or "instruction" in name_l:
            role = "instruction"
        if ext in (".pptx", ".potx"):
            role = "presentation_ambiguous"
        if ext in (".json", ".yaml", ".yml") and name_l not in ("task.json",):
            role = "config_or_metadata"
        files.append({
            "path": path, "rel": meta.get("ref") or pth.name, "name": pth.name,
            "ext": ext, "kind": C.file_kind(path), "size_bytes": meta.get("size_bytes"),
            "sha256": meta.get("sha256") or (C.sha256_file(path) if pth.is_file() else None),
            "role": role, "key_paths": sorted(set(refs_by_path.get(path, []))),
        })
    # Presentation role refinement.
    pptx = [f for f in files if f["ext"] in (".pptx", ".potx")]
    for f in pptx:
        f["slide_count"] = _pptx_slide_count(f["path"])
        txt = " ".join(f.get("key_paths") or []) + " " + f["name"] + " " + (f.get("rel") or "")
        tl = txt.casefold()
        template_hint = any(k in tl for k in ("template", "模板", "母版", "master deck", "slide master"))
        start_hint = any(k in tl for k in ("starting", "start_deck", "initial", "source_deck", "existing_deck",
                                           "current_deck", "baseline", "原稿", "初始", "起始", "待改", "已有"))
        if template_hint and not start_hint:
            f["role"] = "template"
        elif start_hint and not template_hint:
            f["role"] = "starting_deck"
        elif template_hint and start_hint:
            f["role"] = "presentation_ambiguous"
    # If roles are not explicit, resolve the common layouts.
    ambiguous = [f for f in pptx if f["role"] == "presentation_ambiguous"]
    templates = [f for f in pptx if f["role"] == "template"]
    starts = [f for f in pptx if f["role"] == "starting_deck"]
    if ambiguous:
        empty = [f for f in ambiguous if f.get("slide_count", 0) == 0]
        nonempty = [f for f in ambiguous if f.get("slide_count", 0) > 0]
        if len(ambiguous) == 1:
            f = ambiguous[0]
            if f.get("slide_count", 0) == 0 and not starts:
                f["role"] = "template"
            elif f.get("slide_count", 0) > 0 and not starts and not templates:
                if edit_intent and not generate_intent:
                    f["role"] = "starting_deck"
                elif generate_intent and not edit_intent:
                    f["role"] = "template"
                else:
                    # Could be a starting deck to edit or a template with sample slides.
                    f["role"] = "presentation_ambiguous"
            # If a separate template already exists and one non-empty deck remains:
            elif f.get("slide_count", 0) > 0 and templates:
                f["role"] = "starting_deck"
        else:
            # Two ambiguous files: an empty one is the template, a non-empty
            # one is very likely the starting deck.
            for f in empty:
                if f["role"] == "presentation_ambiguous":
                    f["role"] = "template"
                    templates.append(f)
            for f in nonempty:
                if f["role"] == "presentation_ambiguous":
                    f["role"] = "starting_deck"
                    starts.append(f)
    templates = [f for f in files if f["role"] == "template"]
    starts = [f for f in files if f["role"] == "starting_deck"]
    ambiguous = [f for f in files if f["role"] == "presentation_ambiguous"]
    primary_template = templates[0]["path"] if templates else (
        starts[0]["path"] if starts and generate_intent and not edit_intent else None
    )
    starting_deck = starts[0]["path"] if starts else None
    return files, {
        "template": primary_template,
        "starting_deck": starting_deck,
        "templates": [f["path"] for f in templates],
        "starting_decks": [f["path"] for f in starts],
        "ambiguous_presentations": [f["path"] for f in ambiguous],
    }


def instruction_markdown_files(input_dir: Path, files: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out = []
    for rel_name in ("task.md", "instruction.md", "instructions.md", "prompt.md", "request.md"):
        p = input_dir / rel_name
        if p.is_file():
            text = C.read_text_safe(p)
            out.append({"source": str(p), "text": text, "general": "true" if is_general_task_text(text) else "false"})
    for f in files:
        if f["role"] == "instruction" and Path(f["path"]).name.casefold() not in ("task.md", "instruction.md", "instructions.md", "prompt.md", "request.md"):
            text = C.read_text_safe(f["path"])
            out.append({"source": f["path"], "text": text, "general": "true" if is_general_task_text(text) else "false"})
    return out


def skeleton_result(case_id: str, contract_spec: Any, fields: list[str], route: str,
                    source_entries: list[dict[str, Any]], constraints: dict[str, Any],
                    template_info: dict[str, Any]) -> dict[str, Any]:
    reserved = {"case_id", "status", "generated_at", "route", "sources", "uncertainty"}
    result: dict[str, Any] = {
        "case_id": case_id,
        "status": "running",
        "generated_at": C.now_iso(),
        "route": route,
        "output_contract_spec": contract_spec,
        "constraints": constraints,
        "sources": source_entries,
        "template": template_info,
        "uncertainty": ["pipeline started; final artifacts have not been produced yet"],
    }
    null_reasons: dict[str, str] = {}
    for f in fields:
        if f in reserved:
            continue
        if f in ("output_contract", "output_contract_spec"):
            continue
        result[f] = None
        null_reasons[f] = "not produced yet (intake step)"
    result["null_reasons"] = null_reasons
    result["unanswered"] = [{"field": f, "reason": null_reasons[f]} for f in null_reasons]
    result["output_contract"] = {
        f: {"value": result.get(f) if f not in null_reasons else None,
            "null_reason": null_reasons.get(f)}
        for f in fields
    }
    return result


def _fmt_sha(s: str | None) -> str:
    return (s or "")[:12]


def build_template_quick(manifest: Any, manifest_path: Any) -> str:
    """Small, high-signal template facts so the agent need not read a large manifest."""
    if not isinstance(manifest, dict):
        return ""
    roles = manifest.get("role_preferred_safe") or {}
    ordered = []
    for key in ("title", "content", "two_column", "figure", "table", "section", "closing", "title_only", "blank"):
        val = roles.get(key)
        if isinstance(val, dict):
            ordered.append("%s=%s" % (key, val.get("name") or val.get("index")))
        elif val:
            ordered.append("%s=%s" % (key, val))
    floors = manifest.get("readability_floors_pt") or {}
    requested = manifest.get("readability_floors_requested_pt") or {}
    bases = manifest.get("template_base_font_pt") or {}
    theme = ((manifest.get("theme") or {}).get("primary") or {})
    fonts = theme.get("fonts") or {}
    chrome = manifest.get("chrome") or {}
    anomalies = manifest.get("anomalies") or []
    lines = ["## Template planning quick facts"]
    lines.append("- Target template: %s (sample slides=%s)" % (
        manifest_path or (manifest.get("template") or {}).get("path"),
        (manifest.get("template") or {}).get("slide_count")))
    if ordered:
        lines.append("- Safe role mapping: " + "; ".join(ordered))
    if floors:
        lines.append("- Effective readability floors (pt): " + ", ".join(
            "%s=%s" % (k, floors.get(k)) for k in ("title", "body", "caption") if k in floors))
    if requested and bases:
        lines.append("- Requested floors %s; template bases %s. Floors never raise a template's own type ladder." % (
            requested, bases))
    if fonts:
        lines.append("- Theme fonts: %s" % str(fonts)[:500])
    if chrome:
        lines.append("- Sample chrome: footer=%s, slide number=%s; layouts with footer=%s, slide number=%s." % (
            chrome.get("sample_slides_with_footer"), chrome.get("sample_slides_with_slide_number"),
            len(chrome.get("layouts_with_footer") or []), len(chrome.get("layouts_with_slide_number") or [])))
    if anomalies:
        lines.append("- Anomalies: " + ", ".join(str(a) for a in anomalies[:12]))
    note = manifest.get("readability_floors_note")
    if note:
        lines.append("- Floors policy: " + str(note))
    lines.append("- Full detail (font ladders, placeholders, raw digests) is in template_manifest.json; the builder/checker read it automatically.")
    return "\n".join(lines) + "\n"


def build_case_brief(case_id: str, route: str, route_evidence: dict[str, Any],
                     constraints: dict[str, Any], constraint_evidence: list[dict[str, Any]],
                     keyword_scan: dict[str, Any], files: list[dict[str, Any]],
                     instruction_docs: list[dict[str, Any]],
                     presentations: list[dict[str, Any]], materials: list[dict[str, Any]],
                     contract_spec: Any, contract_field_names: list[str],
                     warnings: list[str], workdir: Path, output_dir: Path) -> str:
    L: list[str] = []
    L.append("# Case brief: %s" % case_id)
    L.append("")
    L.append("Generated: %s" % C.now_iso())
    L.append("")
    L.append("## Route hint (confirm against task.md/case.json; a hint is not a verdict)")
    L.append("- hint: **%s**" % route)
    for k, v in route_evidence.items():
        L.append("- %s: %s" % (k, json.dumps(v, ensure_ascii=False)))
    L.append("")
    L.append("## Binding constraints (explicit values from case.json win over keyword scans)")
    if constraints:
        for k, v in constraints.items():
            L.append("- **%s**: %s" % (k, v))
    else:
        L.append("- (no explicit case.json constraint found; read the task wording carefully)")
    if constraint_evidence:
        L.append("")
        L.append("Sources:")
        for e in constraint_evidence[:30]:
            L.append("- %s = %s  ← %s" % (e.get("field"), e.get("value"), e.get("source")))
    if keyword_scan:
        L.append("")
        L.append("Keyword scan (hints only; verify):")
        for k, v in keyword_scan.items():
            L.append("- %s: %s" % (k, json.dumps(v, ensure_ascii=False)))
    L.append("")
    L.append("## Output contract")
    if contract_spec is not None:
        L.append("Original spec (also saved as `output_contract_spec` in result.json):")
        L.append("```json")
        L.append(json.dumps(contract_spec, ensure_ascii=False, indent=2)[:6000])
        L.append("```")
        L.append("Fields to mirror at the top level of result.json: %s" % ", ".join(contract_field_names or ["(none)"]))
    else:
        L.append("No output_contract in case.json. Use the default result fields and the schemas in references/output-contract.md.")
    L.append("")
    L.append("## Input files")
    L.append("| role | file | size | sha256 | notes |")
    L.append("|---|---|---|---|---|")
    for f in files[:80]:
        notes = []
        if f.get("slide_count") is not None:
            notes.append("slides=%s" % f["slide_count"])
        if f.get("key_paths"):
            notes.append("keys=" + ",".join(f["key_paths"][:3]))
        L.append("| %s | %s | %s | %s | %s |" % (
            f.get("role"), f.get("path"), f.get("size_bytes"), _fmt_sha(f.get("sha256")), "; ".join(notes)))
    if len(files) > 80:
        L.append("| ... | (%d more files; see case-parsed.json) | | | |" % (len(files) - 80))
    L.append("")
    L.append("## Instructions / task text")
    if instruction_docs:
        for d in instruction_docs:
            text = d["text"].strip()
            L.append("### %s%s" % (d["source"], "  (GENERAL task statement)" if d.get("general") == "true" else ""))
            if d.get("general") == "true":
                L.append("(The full general statement is available at the path above; not repeated here.)")
            else:
                L.append(text[:5000] + ("\n… (truncated)" if len(text) > 5000 else ""))
            L.append("")
    else:
        L.append("(no instruction/task text found beyond case.json)")
        L.append("")
    L.append("## Template / starting deck")
    if presentations:
        for pr in presentations:
            L.append("### %s (%s)" % (pr.get("path"), pr.get("role")))
            L.append("- slides: %s; python-pptx: %s" % (pr.get("slide_count"), pr.get("python_pptx")))
            ss = pr.get("slide_size")
            if ss:
                L.append("- slide size: %.3f × %.3f in (aspect %s)" % (
                    ss.get("width_in") or 0, ss.get("height_in") or 0, ss.get("aspect")))
            th = pr.get("theme") or {}
            if th.get("fonts"):
                L.append("- theme fonts: " + json.dumps(th.get("fonts"), ensure_ascii=False))
            if pr.get("declared_fonts"):
                L.append("- declared fonts: " + ", ".join(pr["declared_fonts"][:20]))
            if pr.get("layouts"):
                L.append("- layouts:")
                for lay in pr["layouts"][:24]:
                    ph_desc = ", ".join("%s(idx=%s)" % (p.get("type"), p.get("idx")) for p in lay.get("placeholders", [])[:8])
                    L.append("  - [%s] %s — roles: %s — placeholders: %s" % (
                        lay.get("index"), lay.get("name"), ",".join(lay.get("suggested_roles") or []), ph_desc or "(none)"))
                if len(pr["layouts"]) > 24:
                    L.append("  - ... %d more layouts in template_map.json" % (len(pr["layouts"]) - 24))
            if pr.get("slides"):
                L.append("- slides:")
                for s in pr["slides"][:30]:
                    L.append("  - %s. %s [layout: %s; notes: %s]" % (
                        s.get("index"), (s.get("title") or "").strip()[:100],
                        s.get("layout"), "yes" if s.get("has_notes") else "no"))
                if len(pr["slides"]) > 30:
                    L.append("  - ... %d more slides in deck_inventory.json" % (len(pr["slides"]) - 30))
            L.append("")
    else:
        L.append("(no .pptx/.potx input found; build must use the clean fallback style and record the limitation)")
        L.append("")
    L.append("## Source materials (parsed)")
    if materials:
        for m in materials[:20]:
            L.append("### %s" % m.get("path"))
            L.append("- kind=%s status=%s backend=%s pages=%s chars=%s needs_ocr=%s" % (
                m.get("kind"), m.get("status"), m.get("backend"), m.get("page_count", len(m.get("pages", []))),
                sum(p.get("chars", 0) for p in m.get("pages", [])), bool(m.get("needs_ocr"))))
            if m.get("title_guess"):
                L.append("- title guess: %s" % m["title_guess"])
            if m.get("abstract"):
                L.append("- abstract: %s" % re.sub(r"\s+", " ", m["abstract"])[:1200])
            if m.get("headings"):
                L.append("- headings: " + "; ".join("%s(p.%s)" % (h.get("text"), h.get("page")) for h in m["headings"][:30]))
            if m.get("sections") and not m.get("headings"):
                L.append("- sections: " + "; ".join(s.get("heading", "") for s in m["sections"][:20]))
            caps = [c for c in m.get("captions", []) if c.get("kind") in ("figure", "table")]
            if caps:
                L.append("- captions / figures / tables:")
                for c in caps[:30]:
                    imgs = c.get("embedded_images") or []
                    region = c.get("region_image")
                    L.append("  - %s (p.%s): %s | image=%s | candidates=%s%s" % (
                        c.get("kind"), c.get("page"), (c.get("caption") or "")[:200],
                        region or "(none)", imgs or "(none)",
                        " | csv=" + c.get("table_csv") if c.get("table_csv") else ""))
            if m.get("tables"):
                L.append("- extracted tables:")
                for t in m["tables"][:20]:
                    L.append("  - %s p.%s %sx%s csv=%s preview=%s" % (
                        t.get("label"), t.get("page"), t.get("rows"), t.get("cols"), t.get("csv"),
                        json.dumps(t.get("preview", []), ensure_ascii=False)[:300]))
            if m.get("warnings"):
                L.append("- warnings: " + " | ".join(str(w) for w in m["warnings"][:8]))
            L.append("")
        if len(materials) > 20:
            L.append("(%d more material files; see materials_index.json)" % (len(materials) - 20))
    else:
        L.append("(no research material found in the input directory)")
        L.append("")
    if warnings:
        L.append("## Global warnings")
        for w in warnings:
            L.append("- %s" % w)
        L.append("")
    L.append("## Workspace artifacts")
    L.append("- case parsed: %s" % (workdir / "case-parsed.json"))
    L.append("- materials index: %s" % (workdir / "materials_index.json"))
    L.append("- template / deck map: %s" % (workdir / "template_map.json"))
    L.append("- template capability manifest: %s" % (workdir / "template_manifest.json"))
    L.append("- starting-deck inventory (if present): %s" % (workdir / "deck_inventory.json"))
    L.append("- extracted starting-deck outline (adapt route): %s" % (workdir / "outline_from_deck.json"))
    L.append("- extracted starting-deck content report: %s" % (workdir / "source_deck_content.json"))
    L.append("- extracted figures: %s" % (workdir / "figures"))
    L.append("- tables: %s" % (workdir / "tables"))
    L.append("- page renders (if any): %s" % (workdir / "pages"))
    L.append("")
    L.append("## Next steps")
    L.append("1. Read the actual task.md/case.json wording; confirm route: **generate**, **adapt**, or **edit**.")
    L.append("2. Generate: read `/app/work/template_manifest.json`, author `/app/work/outline.json` using `references/outline-schema.md` and the manifest's role mapping/style ladders.")
    L.append("   Adapt: read `/app/work/outline_from_deck.json` + `/app/work/source_deck_content.json` + `/app/work/template_manifest.json`, edit the outline (roles, evidence, captions, target layouts) and build it into the target template.")
    L.append("   Edit (local changes; same-design target optional): copy `/app/work/outline_from_deck.json` to `/app/work/final_outline.json`, fill evidence for every final slide, and author `/app/work/ops.json` using `references/edit-operations.md`. With a different-design target, or explicit adapt/migrate/reformat wording even when the designs match, use adapt instead.")
    L.append("3. Build: `python /skills/weekly-skill/scripts/build_deck.py --outline /app/work/outline.json --template <target template> --out /app/output/deck.pptx --workdir /app/work --manifest /app/work/template_manifest.json`.")
    L.append("4. If edit (no target template): `python /skills/weekly-skill/scripts/edit_deck.py --deck <starting.pptx> --ops /app/work/ops.json --out /app/output/deck.pptx ...`.")
    L.append("5. Render the pptx with the container office/pdf tool, run `check_deck.py --template <target> --manifest /app/work/template_manifest.json --pdf <render.pdf>`, fix findings, then run `verify_deck.py` and `finalize_result.py`.")
    L.append("6. For adapt/edit, ensure the outline describes the FINAL slide order and has evidence for every slide; finalize_result.py uses it for result.slide_evidence_map.")
    L.append("")
    return "\n".join(L)


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", default="/input/case.json")
    ap.add_argument("--workdir", default="/app/work")
    ap.add_argument("--output-dir", default="/app/output")
    ap.add_argument("--max-pages", type=int, default=200)
    ap.add_argument("--no-page-renders", action="store_true")
    args = ap.parse_args()
    workdir = Path(args.workdir)
    out_dir = Path(args.output_dir)
    workdir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    C.append_log(workdir, "intake.py", sys.argv, "start", "intake started")
    input_path = Path(args.input)
    input_dir = input_path.resolve().parent
    warnings: list[str] = []
    # ---- case.json ---------------------------------------------------------
    try:
        if not input_path.is_file():
            raise FileNotFoundError("case.json not found: %s" % input_path)
        case = C.load_json(input_path)
    except Exception as exc:  # noqa: BLE001
        case = {}
        warnings.append("case.json could not be read: %s" % exc)
        result = {
            "case_id": None, "status": "failed_input", "generated_at": C.now_iso(),
            "route": "unknown", "error": str(exc), "sources": [],
            "uncertainty": ["case.json unreadable: %s" % exc],
            "output_contract": {}, "null_reasons": {}, "unanswered": [],
        }
        C.write_json(out_dir / "result.json", result)
        C.write_text(workdir / "case_brief.md", "# Case brief\n\nFailed to read %s: %s\n" % (input_path, exc))
        C.append_log(workdir, "intake.py", sys.argv, "error", "case.json unreadable: %s" % exc)
        print(json.dumps({"status": "error", "reason": "case.json unreadable: %s" % exc}, ensure_ascii=False))
        return 2
    # ---- case id / contract / instruction ---------------------------------
    case_id = None
    if isinstance(case, dict):
        for k in ("case_id", "caseId", "case-id", "id", "name"):
            if isinstance(case.get(k), (str, int)) and str(case.get(k)).strip():
                case_id = str(case[k]).strip()
                break
    if not case_id:
        case_id = input_path.stem or "case"
    contract_spec = C.contract_spec_from_case(case)
    fields = C.contract_fields(contract_spec)
    if not fields:
        fields = DEFAULT_FIELDS[:]
    case_instruction = collect_case_instruction_texts(case)
    files_text = instruction_markdown_files(input_dir, [])
    all_instruction_docs = case_instruction + files_text
    specific_text_parts = [x["text"] for x in all_instruction_docs if x.get("general") != "true"]
    general_text_parts = [x["text"] for x in all_instruction_docs if x.get("general") == "true"]
    specific_text = "\n".join(specific_text_parts)
    # ---- file refs / inventory / route -----------------------------------
    case_refs = collect_file_refs(case, input_dir)
    keyword_scan = scan_text_constraints(specific_text)
    edit_intent = bool(keyword_scan.get("edit_intent"))
    generate_intent = bool(keyword_scan.get("generate_intent"))
    explicit_constraints, constraint_evidence = _explicit_constraints(case)
    files, deck_info = classify_files(input_dir, case, case_refs, edit_intent, generate_intent,
                                      exclude_roots=[workdir, out_dir])
    # Update instruction docs now that files are known.
    all_instruction_docs = case_instruction + instruction_markdown_files(input_dir, files)
    specific_text_parts = [x["text"] for x in all_instruction_docs if x.get("general") != "true"]
    general_text_parts = [x["text"] for x in all_instruction_docs if x.get("general") == "true"]
    specific_text = "\n".join(specific_text_parts)
    keyword_scan = scan_text_constraints(specific_text)
    edit_intent = bool(keyword_scan.get("edit_intent"))
    generate_intent = bool(keyword_scan.get("generate_intent"))
    # Re-classify with the final intent (cheap; deterministic).
    files, deck_info = classify_files(input_dir, case, case_refs, edit_intent, generate_intent,
                                      exclude_roots=[workdir, out_dir])
    starts = deck_info.get("starting_decks") or []
    templates = deck_info.get("templates") or []
    ambiguous = deck_info.get("ambiguous_presentations") or []
    adapt_intent = bool(keyword_scan.get("adapt_intent"))
    migration_intent = bool(keyword_scan.get("migration_intent"))
    local_edit_intent = bool(keyword_scan.get("local_edit_intent"))
    same_file = False
    template_relation = "n/a"
    if templates and starts:
        # A target template plus a *different-design* existing deck is the
        # template-adaptation route: rebuild the source content into the target
        # template's real masters/layouts.  A starting deck already using the
        # target template's masters/layouts/theme is a local edit of that
        # template and must preserve untouched slides byte-for-byte.
        try:
            template_sigs = {C.sha256_file(p) for p in templates}
            same_file = any(C.sha256_file(s) in template_sigs for s in starts)
        except Exception:
            try:
                same_file = any(Path(t).resolve() == Path(s).resolve() for t in templates for s in starts)
            except Exception:
                same_file = False
        if same_file:
            template_relation = "same_file"
            route = "edit"
        else:
            try:
                def _design_sig(path: Any) -> dict[str, frozenset[str]]:
                    dig = P.package_canonical_digests(str(path))
                    return {bucket: frozenset((dig.get(bucket) or {}).values())
                            for bucket in ("themes", "masters", "layouts")}
                target_sigs = [_design_sig(t) for t in templates]
                start_sigs = [_design_sig(s) for s in starts]
                same_design = any(ts == ss for ts in target_sigs for ss in start_sigs)
                template_relation = "same_design" if same_design else "different_design"
            except Exception:
                same_design = False
                template_relation = "unknown"
            if same_design:
                # An explicit migration/adaptation verb rebuilds into the target
                # even if the two files happen to share the same design.  Otherwise
                # local-edit wording (retitle/replace/leave untouched/add chart...)
                # means preserve untouched slides; with no migration intent, a
                # same-design target is an edit reference.  The broad
                # edit/adapt flags remain fallbacks.
                if migration_intent:
                    route = "adapt"
                elif local_edit_intent:
                    route = "edit"
                elif edit_intent and not adapt_intent:
                    route = "edit"
                elif adapt_intent:
                    route = "adapt"
                else:
                    route = "edit"
            else:
                route = "adapt"
    elif starts and (local_edit_intent or edit_intent):
        route = "edit"
    elif starts and generate_intent and not edit_intent:
        route = "generate"
    elif starts and not edit_intent and not generate_intent:
        route = "edit"
    elif ambiguous:
        route = "edit-or-generate"
    elif templates:
        route = "generate"
    else:
        route = "generate"
    route_evidence = {
        "presentation_files": [f["path"] for f in files if f["ext"] in (".pptx", ".potx")],
        "templates": templates,
        "starting_decks": starts,
        "ambiguous_presentations": ambiguous,
        "edit_intent_keywords": edit_intent,
        "generate_intent_keywords": generate_intent,
        "adapt_intent_keywords": adapt_intent,
        "migration_intent_keywords": migration_intent,
        "local_edit_intent_keywords": local_edit_intent,
        "migration_terms": keyword_scan.get("migration_terms") or [],
        "local_edit_terms": keyword_scan.get("local_edit_terms") or [],
        "same_template_starting_file": same_file,
        "template_relation": template_relation,
        "instruction_sources": [x["source"] for x in all_instruction_docs],
        "note": "confirm route in task.md; different-design target => adapt; same-design target + explicit migration/adapt verb => adapt (rebuild into target); same-design target + local-edit wording (retitle/replace/leave untouched/add chart) => edit (preserve untouched slides); material+template => generate",
    }
    # ---- effective constraints -------------------------------------------
    constraints = dict(explicit_constraints)
    for k, v in keyword_scan.items():
        if k in ("edit_intent", "generate_intent", "adapt_intent", "migration_intent",
                 "local_edit_intent", "migration_terms", "local_edit_terms"):
            continue
        if k == "slide_count_exact_hint" and "target_slides" not in constraints:
            constraints["target_slides_hint"] = v
        elif k == "slide_count_max" and "max_slides" not in constraints:
            constraints["max_slides_hint"] = v
        elif k == "slide_count_min" and "min_slides" not in constraints:
            constraints["min_slides_hint"] = v
        elif k == "slide_count_range" and "target_slides" not in constraints and "max_slides" not in constraints:
            constraints["slide_count_range_hint"] = v
        elif k == "duration_min" and "duration_min" not in constraints:
            constraints["duration_min_hint"] = v
        elif k == "audience_raw" and "audience" not in constraints:
            constraints["audience_hint"] = v
        elif k == "audience_keyword" and "audience_keyword" not in constraints:
            constraints["audience_keyword"] = v
        elif k == "language_keyword" and "language" not in constraints:
            constraints["language_hint"] = v
    # ---- template analysis ------------------------------------------------
    presentations: list[dict[str, Any]] = []
    deck_inventory_path = None
    for f in files:
        if f["ext"] not in (".pptx", ".potx"):
            continue
        try:
            pr = P.analyze_pptx(f["path"], detailed=False)
            pr["role"] = f["role"]
            presentations.append(pr)
            # Write a detailed inventory for a starting deck.
            if f["role"] == "starting_deck" or (f["role"] == "presentation_ambiguous" and f.get("slide_count", 0) > 0):
                detailed = P.analyze_pptx(f["path"], detailed=True)
                inv_path = workdir / "deck_inventory.json"
                C.write_json(inv_path, detailed)
                deck_inventory_path = str(inv_path.resolve())
                pr["detailed_inventory"] = deck_inventory_path
                # For an edit route, give the agent a per-slide skeleton it
                # can fill with evidence for the final deck.
                if str(route).startswith("edit") or route == "edit-or-generate":
                    try:
                        if ID is not None:
                            skel = ID._outline_from_inventory(detailed, case_id or "")
                            C.write_json(workdir / "outline_from_deck.json", skel)
                    except Exception as exc:  # noqa: BLE001
                        warnings.append("could not write outline_from_deck.json: %s" % exc)
        except Exception as exc:  # noqa: BLE001
            warnings.append("presentation analysis failed for %s: %s" % (f["path"], exc))
    primary_template = deck_info.get("template")
    template_info = None
    if primary_template:
        for pr in presentations:
            if pr.get("path") == primary_template:
                template_info = {"path": primary_template, "sha256": pr.get("sha256"),
                                 "slide_count": pr.get("slide_count"),
                                 "slide_size": pr.get("slide_size"),
                                 "layouts": len(pr.get("layouts") or []),
                                 "theme_fonts": (pr.get("theme") or {}).get("fonts")}
                break
    # Template capability manifest (needed for real layout/theme inheritance,
    # readability floors and the consistency audit).
    template_manifest_path = None
    template_brief_path = None
    template_quick = ""
    if primary_template and AT is not None:
        try:
            manifest = AT.analyze_template(primary_template)
            mp = workdir / "template_manifest.json"
            C.write_json(mp, manifest)
            template_manifest_path = str(mp.resolve())
            template_quick = build_template_quick(manifest, str(mp.resolve()))
            if template_quick:
                tb = workdir / "template_brief.md"
                C.write_text(tb, template_quick)
                template_brief_path = str(tb.resolve())
            if template_info is None:
                template_info = {"path": primary_template}
            template_info["manifest"] = template_manifest_path
            template_info["template_brief"] = template_brief_path
            template_info["role_preferred"] = manifest.get("role_preferred")
            template_info["readability_floors_pt"] = manifest.get("readability_floors_pt")
            template_info["anomalies"] = manifest.get("anomalies")
        except Exception as exc:  # noqa: BLE001
            warnings.append("template manifest failed for %s: %s" % (primary_template, exc))
    # In the adapt route, extract the starting deck into an edit-ready outline
    # (text, tables, pictures, charts, notes and evidence) that will be rebuilt
    # inside the target template's real layouts.
    adapt_outline_path = None
    source_deck_content_path = None
    if route == "adapt" and deck_info.get("starting_deck") and ED is not None:
        try:
            start = str(deck_info["starting_deck"])
            op = workdir / "outline_from_deck.json"
            rp = workdir / "source_deck_content.json"
            ED.extract(start, outline_path=str(op), report_path=str(rp),
                       assets_dir=str(workdir / "source_assets"),
                       case_path=str(input_path), template=primary_template,
                       workdir=str(workdir))
            adapt_outline_path = str(op.resolve())
            source_deck_content_path = str(rp.resolve())
        except Exception as exc:  # noqa: BLE001
            warnings.append("starting-deck extraction failed: %s" % exc)
    # ---- materials --------------------------------------------------------
    materials: list[dict[str, Any]] = []
    materials_raw: list[dict[str, Any]] = []
    figures_dir = workdir / "figures"
    pages_dir = workdir / "pages"
    tables_dir = workdir / "tables"
    extracted_dir = workdir / "extracted"
    for f in files:
        if f["role"] in ("instruction", "template", "starting_deck", "presentation_ambiguous", "config_or_metadata"):
            continue
        if f["ext"] not in C.MATERIAL_EXTS and f["ext"] not in C.IMAGE_EXTS:
            continue
        try:
            item = PS.parse_file(f["path"], figures_dir, tables_dir, pages_dir,
                                 args.max_pages, not args.no_page_renders, extracted_dir)
            item["role"] = f["role"]
            materials_raw.append(item)
            materials.append(item)
        except Exception as exc:  # noqa: BLE001
            warnings.append("material parse failed for %s: %s" % (f["path"], exc))
    materials_index = {
        "schema_version": "materials-index/v1",
        "generated_at": C.now_iso(),
        "input_dir": str(input_dir),
        "items": materials_raw,
    }
    C.write_json(workdir / "materials_index.json", materials_index)
    # If a PDF extraction requested a sidecar and none existed, surface it.
    for m in materials:
        if m.get("needs_text_extraction"):
            warnings.append("PDF has no text backend: %s — use pdf-text-tool and save sidecar text to /app/work/extracted/<stem>.txt, then rerun intake" % m.get("path"))
        if m.get("needs_ocr"):
            warnings.append("Possible scanned PDF (needs OCR): %s" % m.get("path"))
        if m.get("kind") == "pdf_document" and not m.get("images") and m.get("captions"):
            warnings.append("No embedded figure images extracted from %s; vector figures may need the provided pdf-render-tool" % m.get("path"))
    # ---- template map -----------------------------------------------------
    template_map = {
        "schema_version": "template-map/v1",
        "generated_at": C.now_iso(),
        "primary_template": primary_template,
        "presentations": presentations,
    }
    C.write_json(workdir / "template_map.json", template_map)
    # ---- inventory / parsed case ------------------------------------------
    case_parsed = {
        "case_id": case_id,
        "generated_at": C.now_iso(),
        "input_file": str(input_path.resolve()),
        "input_dir": str(input_dir),
        "top_level_keys": sorted(case.keys()) if isinstance(case, dict) else [],
        "route_hint": route,
        "route_evidence": route_evidence,
        "constraints": constraints,
        "constraint_evidence": constraint_evidence,
        "keyword_scan": keyword_scan,
        "output_contract_fields": fields,
        "output_contract_spec": contract_spec,
        "files": files,
        "material_files": [f["path"] for f in files if f["role"] == "material"],
        "presentations": [f["path"] for f in files if f["ext"] in (".pptx", ".potx")],
        "template_manifest": template_manifest_path,
        "template_brief": template_brief_path,
        "adapt_outline": adapt_outline_path,
        "source_deck_content": source_deck_content_path,
        "instruction_docs": [{"source": d["source"], "general": d["general"]} for d in all_instruction_docs],
        "warnings": warnings,
    }
    C.write_json(workdir / "case-parsed.json", case_parsed)
    # ---- sources for result -----------------------------------------------
    source_entries = []
    for f in files:
        if f["role"] in ("instruction", "config_or_metadata"):
            continue
        source_entries.append({
            "path": f["path"], "sha256": f.get("sha256"), "role": f.get("role"),
            "kind": f.get("kind"), "pages_or_slides": f.get("slide_count") if f["ext"] in (".pptx", ".potx") else None,
        })
    # ---- skeleton result --------------------------------------------------
    result = skeleton_result(case_id, contract_spec, fields, route, source_entries,
                             constraints, template_info or {})
    result["sources"] = source_entries
    C.write_json(out_dir / "result.json", result)
    # ---- case brief -------------------------------------------------------
    brief = build_case_brief(case_id, route, route_evidence, constraints,
                             constraint_evidence, keyword_scan, files,
                             all_instruction_docs, presentations, materials,
                             contract_spec, fields, warnings, workdir, out_dir)
    if template_quick:
        brief = brief.rstrip() + "\n\n" + template_quick
    C.write_text(workdir / "case_brief.md", brief)
    C.write_text(out_dir / "case_brief.md", brief)
    # ---- summary ----------------------------------------------------------
    summary = {
        "status": "ok",
        "case_id": case_id,
        "route_hint": route,
        "constraints": constraints,
        "files": len(files),
        "materials": len(materials),
        "presentations": len(presentations),
        "template": primary_template,
        "starting_deck": deck_info.get("starting_deck"),
        "template_manifest": template_manifest_path,
        "template_brief": template_brief_path,
        "adapt_outline": adapt_outline_path,
        "source_deck_content": source_deck_content_path,
        "contract_fields": fields,
        "case_brief": str((out_dir / "case_brief.md").resolve()),
        "workdir": str(workdir.resolve()),
        "output_dir": str(out_dir.resolve()),
        "warnings": warnings,
        "result_skeleton": str((out_dir / "result.json").resolve()),
    }
    C.write_json(workdir / "intake-summary.json", summary)
    C.append_log(workdir, "intake.py", sys.argv, "ok", "case parsed", summary)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
