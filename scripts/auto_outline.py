#!/usr/bin/env python3
"""Prepare evidence candidates and a draft outline from the parsed material.

This is an authoring aid, not a finished deck plan: it ranks verbatim source
sentences for problem/method/result/limitation/conclusion roles, proposes a
role sequence that fits the requested slide count, attaches original figures
when available, and writes notes/claim drafts that the agent must review and
replace with its own content decisions before deliver.
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

SCHEMA = "auto-outline/v1"
WORD = re.compile(r"[A-Za-z0-9][A-Za-z0-9._%+\-/]*")
ACTION_WORDS = (
    "propose", "proposes", "introduce", "introduces", "present", "presents",
    "achieve", "achieves", "improve", "improves", "reduce", "reduces", "eliminate",
    "eliminates", "outperform", "outperforms", "exceed", "exceeds", "show", "shows",
    "demonstrate", "demonstrates", "establish", "establishes", "require", "requires",
    "limit", "limits", "preclude", "precludes", "enable", "enables", "allow", "allows",
    "become", "becomes", "remain", "remains", "use", "uses", "rely", "relies",
    "提出", "实现", "提升", "降低", "减少", "消除", "超过", "表明", "证明", "揭示",
    "保留", "取代", "避免", "支持", "优于", "达到", "显示", "需要", "限制",
)
ROLE_KEYWORDS = {
    "problem": (
        "problem", "challenge", "limitation", "bottleneck", "expensive", "costly",
        "sequential", "recurrent", "recurrence", "difficult", "cannot", "remains",
        "preclude", "precludes", "constraint", "however", "but", "lack", "slow",
        "问题", "挑战", "限制", "瓶颈", "昂贵", "顺序", "无法", "困难", "不足", "然而",
    ),
    "method": (
        "propose", "proposes", "introduce", "introduces", "present", "presents",
        "architecture", "method", "approach", "model", "mechanism", "algorithm",
        "we use", "consists", "encoder", "decoder", "attention", "layer", "module",
        "design", "framework", "训练", "方法", "架构", "模型", "机制", "算法", "提出",
    ),
    "result": (
        "result", "results", "achieve", "achieves", "improve", "improves", "outperform",
        "outperforms", "state-of-the-art", "sota", "bleu", "accuracy", "f1", "score",
        "table", "figure", "experiment", "experiments", "reduce", "reduces", "faster",
        "lower", "higher", "better", "显著", "结果", "实验", "提升", "降低", "优于", "达到",
    ),
    "limitation": (
        "limitation", "limitations", "future work", "caveat", "drawback", "remains",
        "however", "although", "cannot", "fail", "fails", "not handle", "open question",
        "局限", "不足", "未来工作", "展望", "然而", "尚不能", "未解决",
    ),
    "conclusion": (
        "conclusion", "conclude", "in this work", "we show", "we have shown", "summary",
        "takeaway", "finally", "in summary", "overall", "总之", "结论", "总结", "本文",
    ),
}


def now_utc() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def load_json(path: str | Path | None, default: Any = None) -> Any:
    if not path:
        return default
    p = Path(path)
    if not p.is_file():
        return default
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return default


def write_json(path: str | Path, obj: Any) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def sentences(text: str) -> list[str]:
    text = norm(text)
    if not text:
        return []
    # Split on sentence punctuation while preserving decimals / abbreviations reasonably.
    parts = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9\u4e00-\u9fff\"'“])", text)
    out = []
    for p in parts:
        p = p.strip()
        if len(p) < 35:
            continue
        if len(p) > 360:
            # split very long run-on on semicolons
            for q in re.split(r";\s+", p):
                q = q.strip()
                if len(q) >= 35:
                    out.append(q)
        else:
            out.append(p)
    return out


def shorten(text: str, limit: int = 68) -> str:
    text = norm(text)
    if len(text) <= limit:
        return text.rstrip(".,;:")
    cut = text[:limit]
    if " " in cut:
        cut = cut[:cut.rfind(" ")]
    return cut.rstrip(".,;:") + "…"


def strip_heading(text: str) -> str:
    t = norm(text)
    t = re.sub(r"^\d+(?:\.\d+)*\s+[A-Z][A-Za-z0-9 ,&/+\-]{1,70}\s+", "", t)
    t = re.sub(r"^(Figure|Table)\s+\d+[.:]?\s*", "", t)
    return t


def action_title(text: str, limit: int = 62) -> str:
    """Turn a sentence into a compact claim-like title draft."""
    t = shorten(strip_heading(text), limit)
    t = re.sub(r"^(We|Our|The paper|This paper|The authors)\s+", "", t, flags=re.I)
    t = t.rstrip(".,;:…")
    if t and t[0].islower():
        t = t[0].upper() + t[1:]
    return t


def bulletize(text: str, limit: int = 58) -> str:
    s = shorten(strip_heading(text), limit)
    s = re.sub(r"^(We|Our|The paper|This paper|The authors|This|These)\s+", "", s, flags=re.I)
    s = s.rstrip(".,;:…")
    if s and s[0].islower():
        s = s[0].upper() + s[1:]
    return s


def detect_language(parsed: dict, case: dict) -> tuple[str, str]:
    """Default presentation language from task.md/instruction docs.

    The Playground case instruction is often English boilerplate while task.md
    and the audience are Chinese; in that case Chinese is the better default.
    Explicit English/Chinese requests win.
    """
    texts: list[str] = []
    for doc in parsed.get("instruction_docs") or []:
        src = doc.get("source") if isinstance(doc, dict) else None
        if not src:
            continue
        if str(src).startswith("case.json:"):
            texts.append(str(case.get("instruction") or ""))
            continue
        p = Path(str(src))
        if p.is_file():
            try:
                texts.append(p.read_text(encoding="utf-8", errors="ignore"))
            except Exception:
                pass
    if not texts:
        texts.append(str(case.get("instruction") or ""))
    text = "\n".join(texts)
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    en_words = len(re.findall(r"\b[A-Za-z]{3,}\b", text))
    explicit_en = bool(re.search(r"(in English|English[- ]language|English presentation|write in English|用英文|英文汇报|英文演讲)", text, re.I))
    explicit_zh = bool(re.search(r"(用中文|中文汇报|中文演讲|Chinese presentation)", text, re.I))
    if explicit_en and not explicit_zh:
        return "en", "explicit English request in task/instruction"
    if explicit_zh:
        return "zh", "explicit Chinese request in task/instruction"
    if cjk >= 20 and cjk >= 0.12 * max(1, cjk + en_words):
        return "zh", "task/instruction text is predominantly Chinese; use Chinese for slide text and notes (evidence quotes stay verbatim in the source language)"
    return "en", "task/instruction text is predominantly English; use English for slide text and notes"


def read_items(workdir: Path) -> list[dict]:
    m = load_json(workdir / "materials_index.json", {}) or {}
    items = []
    for it in m.get("items") or []:
        if not isinstance(it, dict):
            continue
        kind = str(it.get("kind") or "")
        if kind in ("presentation", "image", "json", "config_or_metadata"):
            continue
        if it.get("status") not in (None, "ok", "partial"):
            continue
        items.append(it)
    return items


def item_pages(it: dict) -> list[dict]:
    pages = []
    for p in it.get("pages") or []:
        if isinstance(p, dict) and p.get("text"):
            pages.append({"page": p.get("page") or len(pages) + 1, "text": norm(str(p.get("text")))})
    if not pages:
        # markdown/docx/text item fallback
        txt = it.get("text") or it.get("content") or ""
        if not txt and it.get("path") and Path(str(it["path"])).is_file():
            try:
                txt = Path(str(it["path"])).read_text(encoding="utf-8", errors="ignore")
            except Exception:
                txt = ""
        if txt:
            pages.append({"page": 1, "text": norm(txt)})
    return pages


def find_page(pages: list[dict], quote: str) -> int | None:
    q = norm(quote)[:90]
    if not q:
        return None
    for p in pages:
        if q in p["text"]:
            return p["page"]
    # looser: first six words
    words = q.split()[:7]
    probe = " ".join(words)
    if probe:
        for p in pages:
            if probe in p["text"]:
                return p["page"]
    return None


def role_score(sentence: str, role: str) -> float:
    low = sentence.lower()
    score = 0.0
    for kw in ROLE_KEYWORDS.get(role, ()):
        if kw in low:
            score += 1.4 if len(kw) > 5 else 0.9
    if role == "result":
        nums = re.findall(r"\b\d+(?:\.\d+)?%?", sentence)
        if nums:
            score += min(2.2, 0.55 * len(nums))
        if re.search(r"\b(bleu|accuracy|f1|rmse|mae|score|improve|outperform|state-of-the-art)\b", low):
            score += 1.5
    if role in ("method", "conclusion") and any(v in low for v in ("propose", "introduce", "present", "we show")):
        score += 1.4
    if role == "problem" and any(v in low for v in ("however", "remain", "problem", "limitation", "cannot", "preclude")):
        score += 1.1
    if role == "limitation" and any(v in low for v in ("limitation", "future work", "caveat", "drawback", "open question")):
        score += 2.0
    if len(sentence) > 320:
        score -= 0.6
    if sentence.lower().startswith(("figure", "table", "abstract")):
        score -= 0.5
    return score


def collect_candidates(items: list[dict]) -> tuple[list[dict], list[dict], list[dict]]:
    candidates: list[dict] = []
    figures: list[dict] = []
    seen: set[str] = set()
    for it in items:
        pages = item_pages(it)
        if not pages:
            continue
        source_name = Path(str(it.get("path") or "material")).name
        # abstract candidates (page 1; highest priority)
        abstract = it.get("abstract") or ""
        for s in sentences(str(abstract)):
            key = norm(s).lower()
            if key in seen:
                continue
            seen.add(key)
            candidates.append({
                "source": source_name, "quote": norm(s), "locator": "Abstract, p.1",
                "page": 1, "scores": {r: role_score(s, r) for r in ROLE_KEYWORDS},
                "origin": "abstract",
            })
        # section candidates
        sections = it.get("sections") or []
        for sec in sections:
            if not isinstance(sec, dict):
                continue
            heading = norm(str(sec.get("heading") or ""))
            stext = str(sec.get("text") or "")
            if not stext:
                continue
            if re.match(r"^(references|acknowledg|bibliography|appendix)", heading, re.I):
                continue
            # drop the repeated section heading at the start so sentences do not
            # begin with "4 Why Self-Attention In this section ...".
            if heading:
                m = re.match(r"^\s*" + re.escape(heading) + r"\s*", stext, flags=re.I)
                if m:
                    stext = stext[m.end():]
            # Page numbers and table/figure captions are often interleaved with
            # body text by PDF extraction; split them out so a sentence never
            # swallows a page number or an unrelated caption.
            stext = re.sub(r"(?m)^\s*\d{1,3}\s*$", "\n\n", stext)
            stext = re.sub(r"(?m)^\s*(Table|Figure)\s+(\d+)\s*:", r"\n\n\1 \2: ", stext)
            stext = re.sub(r"(?<=[.:])\s+(Table|Figure)\s+(\d+)\s*:", r"\n\n\1 \2: ", stext)
            for s in sentences(stext):
                key = norm(s).lower()
                if key in seen:
                    continue
                if re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+", s):
                    continue
                if re.search(r"\barXiv\b", s) and len(s) < 80:
                    continue
                seen.add(key)
                page = find_page(pages, s)
                loc = (heading + (", p.%s" % page if page else "")) if heading else (
                    "p.%s" % page if page else source_name
                )
                candidates.append({
                    "source": source_name, "quote": norm(s), "locator": loc,
                    "page": page, "scores": {r: role_score(s, r) for r in ROLE_KEYWORDS},
                    "origin": "section", "section": heading,
                })
        # page fallback sentences (if no sections parsed)
        if not sections:
            for p in pages:
                # skip front matter / references pages
                if re.search(r"\breferences\b", p["text"], re.I) and p["page"] > 1:
                    continue
                for s in sentences(p["text"]):
                    key = norm(s).lower()
                    if key in seen:
                        continue
                    seen.add(key)
                    candidates.append({
                        "source": source_name, "quote": norm(s), "locator": "p.%s" % p["page"],
                        "page": p["page"], "scores": {r: role_score(s, r) for r in ROLE_KEYWORDS},
                        "origin": "page",
                    })
        # captions as figure/table candidates
        for cap in (it.get("captions") or []):
            if not isinstance(cap, dict):
                continue
            kind = str(cap.get("kind") or "")
            label = norm(str(cap.get("label") or ""))
            caption = norm(str(cap.get("caption") or ""))
            if label.startswith("Figure"):
                figures.append({
                    "kind": "figure", "label": label, "caption": caption,
                    "page": cap.get("page"), "images": cap.get("embedded_images") or [],
                    "source": source_name,
                })
            elif label.startswith("Table"):
                figures.append({
                    "kind": "table", "label": label, "caption": caption,
                    "page": cap.get("page"), "images": [],
                    "source": source_name,
                })
    # dedupe by quote
    uniq = {}
    for c in candidates:
        uniq.setdefault(c["quote"].lower()[:160], c)
    candidates = list(uniq.values())
    for c in candidates:
        c["best_role"] = max(c["scores"], key=lambda r: c["scores"].get(r, 0))
        c["best_score"] = c["scores"][c["best_role"]]
    return candidates, figures, []


def role_sequence(n: int) -> list[str]:
    n = max(1, int(n or 8))
    if n == 1:
        return ["title"]
    if n == 2:
        return ["title", "conclusion"]
    if n == 3:
        return ["title", "problem", "conclusion"]
    if n == 4:
        return ["title", "problem", "method", "conclusion"]
    if n == 5:
        return ["title", "problem", "method", "result", "conclusion"]
    if n == 6:
        return ["title", "problem", "method", "result", "limitation", "conclusion"]
    if n == 7:
        return ["title", "problem", "method", "method", "result", "limitation", "conclusion"]
    if n == 8:
        return ["title", "problem", "method", "method", "result", "result", "limitation", "conclusion"]
    body = n - 2  # title + conclusion
    if body <= 0:
        return ["title"]
    # at least one problem, one method, one result; extra slots go to results then method
    roles = ["problem"]
    rem = body - 1
    n_method = max(1, rem // 3)
    n_result = max(1, rem // 2)
    n_lim = 1 if rem >= 3 else 0
    if n_method + n_result + n_lim > rem:
        n_lim = max(0, rem - n_method - n_result)
    n_method = max(1, min(n_method, rem - 1 - n_lim))
    n_result = max(1, rem - n_method - n_lim)
    roles = ["problem"] + ["method"] * n_method + ["result"] * n_result
    if n_lim:
        roles.append("limitation")
    roles = roles[:body]
    return ["title"] + roles + ["conclusion"]


def choose_candidates(candidates: list[dict], role: str, used: set[str], count: int = 2) -> list[dict]:
    pool = sorted(candidates, key=lambda c: c["scores"].get(role, 0), reverse=True)
    out = []
    for c in pool:
        if c["quote"].lower()[:160] in used:
            continue
        if c["scores"].get(role, 0) <= 0 and out:
            continue
        out.append(c)
        used.add(c["quote"].lower()[:160])
        if len(out) >= count:
            break
    if not out:
        for c in pool:
            if c["quote"].lower()[:160] not in used:
                out.append(c)
                used.add(c["quote"].lower()[:160])
                break
    return out


def role_title(role: str) -> str:
    return {
        "problem": "The bottleneck this paper addresses",
        "method": "What the proposed method changes",
        "result": "What the evidence shows",
        "limitation": "Scope, limitations and open questions",
        "conclusion": "Takeaways and what to watch next",
    }.get(role, "Key point")


def note_draft(role: str, claim: str, ev: list[dict], prev_title: str = "") -> str:
    loc = "; ".join(e.get("locator", "") for e in ev[:2] if e.get("locator")) or "the cited source"
    quote = ""
    for e in ev:
        if e.get("quote"):
            quote = shorten(str(e["quote"]), 160)
            break
    cue = (' The source says: "%s".' % quote) if quote else ""
    if role == "title":
        return ("Open with the paper's single contribution and why this audience should care. "
                "The headline claim is: %s. Cite %s.%s Preview the problem-method-evidence arc and state the setting once."
                % (shorten(claim, 120), loc, cue))
    if role == "conclusion":
        return ("Close the loop: restate the main claim (%s), separate what the paper demonstrates from what it only suggests, "
                "and leave one decision-relevant takeaway. Cite %s.%s" % (shorten(claim, 120), loc, cue))
    if role == "limitation":
        return ("State what the evidence does not settle, then separate paper-stated limitations from presenter inference. "
                "Claim to qualify: %s. Cite %s.%s Anticipate a critical question about generalisation or cost."
                % (shorten(claim, 120), loc, cue))
    return ("Transition from the previous page%s. Emphasize the claim in one sentence (%s), then point to %s rather than reading the bullets.%s "
            "Anticipated question: what evidence would change this conclusion?" % (
                (" (%s)" % prev_title) if prev_title else "", shorten(claim, 120), loc, cue))


def assign_figures(figures: list[dict], slides: list[dict]) -> None:
    """Attach at most one original figure to a method/result slide when metadata allows."""
    fig_candidates = [f for f in figures if f.get("kind") == "figure" and f.get("images")]
    used: set[str] = set()
    for f in fig_candidates:
        cap = (f.get("caption") or "").lower()
        if any(k in cap for k in ("architecture", "model", "framework", "overview", "pipeline", "system")):
            target_role = "method"
        elif any(k in cap for k in ("result", "bleu", "performance", "comparison", "ablation", "accuracy", "training")):
            target_role = "result"
        elif any(k in cap for k in ("attention", "head", "layer", "module", "mechanism")):
            target_role = "method"
        else:
            target_role = "result"
        for s in slides:
            if s.get("role") != target_role or s.get("figures"):
                continue
            imgs = [x for x in f["images"] if Path(str(x)).is_file()]
            if not imgs:
                continue
            label = f.get("label") or "Figure"
            cap_text = f.get("caption") or ""
            page = f.get("page")
            figs = []
            for k, img in enumerate(imgs[:2], 1):
                part = (" (%s/%s)" % (k, min(2, len(imgs)))) if len(imgs) > 1 else ""
                figs.append({
                    "kind": "figure",
                    "image": str(img),
                    "caption": "%s%s: %s%s" % (label, part, cap_text, (" (p.%s)" % page) if page else ""),
                    "source_loc": "%s%s" % (label, (", p.%s" % page) if page else ""),
                    "paper_ref": label,
                    "page": page,
                    "alt": cap_text,
                })
            s["figures"] = figs
            if s.get("role") == "method":
                s["layout_hint"] = "figure"
            used.add(f["label"])
            break


def build_generation_outline(case: dict, parsed: dict, candidates: list[dict], figures: list[dict],
                             n: int, title: str) -> dict:
    seq = role_sequence(n)
    used: set[str] = set()
    slides: list[dict] = []
    for i, role in enumerate(seq):
        if role == "title":
            abstract_pool = [c for c in candidates if c.get("origin") == "abstract"]
            abstract_c = []
            for c in sorted(abstract_pool, key=lambda x: x["scores"].get("conclusion", 0), reverse=True):
                if c["quote"].lower()[:160] not in used:
                    abstract_c.append(c)
                    used.add(c["quote"].lower()[:160])
                    break
            if not abstract_c:
                abstract_c = choose_candidates(candidates, "conclusion", used, 1) or choose_candidates(candidates, "problem", used, 1)
            ev = [{
                "type": "quote", "locator": e.get("locator"), "page": e.get("page"),
                "quote": e.get("quote"), "supports": "paper title/contribution",
            } for e in abstract_c[:1]]
            slides.append({
                "role": "title", "title": title, "claim": title,
                "subtitle": "Paper reading · %s min · %s" % (
                    (parsed.get("constraints") or {}).get("duration_min") or "?",
                    (parsed.get("constraints") or {}).get("audience") or "seminar",
                ),
                "bullets": [], "evidence": ev, "notes": note_draft("title", title, ev),
                "layout_hint": "title", "semantic_role": "title", "_auto_draft": True,
            })
            continue
        count = 3 if role in ("method", "result", "limitation", "conclusion") else 2
        chosen = choose_candidates(candidates, role, used, count)
        if not chosen:
            chosen = choose_candidates(candidates, "problem", used, count)
        if not chosen:
            chosen = choose_candidates(candidates, "result", used, count)
        ev = [{
            "type": "quote", "locator": c.get("locator"), "page": c.get("page"),
            "quote": c.get("quote"), "supports": c.get("best_role") or role,
        } for c in chosen]
        claim_src = chosen[0]["quote"] if chosen else role_title(role)
        claim = shorten(strip_heading(claim_src), 150)
        title_draft = action_title(claim_src, 62) or role_title(role)
        bullets = [bulletize(c["quote"]) for c in chosen[:3]]
        if not bullets:
            bullets = [role_title(role)]
        # If a candidate is very short, add a second phrase from the same evidence.
        prev_title = slides[-1].get("title", "") if slides else ""
        slide = {
            "role": role, "title": title_draft, "claim": claim,
            "bullets": bullets, "evidence": ev,
            "notes": note_draft(role, claim, ev, prev_title),
            "layout_hint": "closing" if role == "conclusion" else "content",
            "semantic_role": role, "_auto_draft": True,
        }
        slides.append(slide)
    assign_figures(figures, slides)
    narrative = {
        "problem": next((c["quote"] for c in candidates if c["scores"].get("problem", 0) > 0), ""),
        "method": next((c["quote"] for c in candidates if c["scores"].get("method", 0) > 0), ""),
        "results": next((c["quote"] for c in candidates if c["scores"].get("result", 0) > 0), ""),
        "limitations": next((c["quote"] for c in candidates if c["scores"].get("limitation", 0) > 0), ""),
    }
    lang, lang_reason = detect_language(parsed, case)
    return {
        "schema_version": SCHEMA,
        "generated_at": now_utc(),
        "case_id": case.get("case_id") or parsed.get("case_id"),
        "meta": {
            "title": title,
            "target_slides": n,
            "max_slides": (parsed.get("constraints") or {}).get("max_slides") or n,
            "duration_min": (parsed.get("constraints") or {}).get("duration_min"),
            "audience": (parsed.get("constraints") or {}).get("audience"),
            "language": lang,
            "language_reason": lang_reason,
            "template": (parsed.get("template_manifest") or {}).get("template", {}).get("path")
            if isinstance(parsed.get("template_manifest"), dict) else None,
            "auto_generated": True,
        },
        "narrative": narrative,
        "slides": slides,
        "decisions": [
            {"action": "auto_role_sequence", "item": "slide roles", "reason": "draft sequence fitted to the requested slide count; revise against the paper's contribution"},
        ],
        "open_issues": [
            "AUTO DRAFT: replace generic titles/claims/bullets/notes with authored content grounded in the actual paper before deliver.",
            "LANGUAGE: the draft sentences are extracted source English; rewrite slide titles/bullets/notes in the target language from meta.language (evidence quotes stay verbatim).",
            "Auto-selected evidence quotes are verbatim candidates; verify each quote/locator and add stronger evidence where needed.",
            "Figures are original embedded source images; tables/charts must only be added when real values are available.",
            "VISUALS: when the paper has numeric tables, add at least one native table (and a native chart when there are ≥2 series/rows); use evidence_candidates figure/table captions and verify every value against the source page.",
        ],
    }


def adapt_outline(workdir: Path, case: dict, parsed: dict, candidates: list[dict],
                  figures: list[dict], n: int | None) -> dict | None:
    src = load_json(workdir / "outline_from_deck.json", None)
    if not src:
        return None
    slides = []
    used: set[str] = set()
    for s in src.get("slides") or []:
        if not isinstance(s, dict):
            continue
        os = dict(s)
        os["_auto_draft"] = True
        if not os.get("evidence"):
            chosen = choose_candidates(candidates, "conclusion", used, 2)
            os["evidence"] = [{
                "type": "quote", "locator": c.get("locator"), "page": c.get("page"),
                "quote": c.get("quote"), "supports": "auto-matched source evidence",
            } for c in chosen]
        if not os.get("notes"):
            os["notes"] = note_draft(os.get("role") or "content", os.get("claim") or "", os.get("evidence") or [])
        slides.append(os)
    target = n or (src.get("meta") or {}).get("target_slides") or len(slides)
    if target and len(slides) < int(target):
        existing_roles = {s.get("role") for s in slides}
        wanted = role_sequence(int(target))
        # append only up to the requested count; keep source slides first (source is the primary content)
        for role in wanted:
            if len(slides) >= int(target):
                break
            chosen = choose_candidates(candidates, role if role != "title" else "conclusion", used, 2)
            if not chosen:
                continue
            ev = [{
                "type": "quote", "locator": c.get("locator"), "page": c.get("page"),
                "quote": c.get("quote"), "supports": role,
            } for c in chosen]
            slides.append({
                "role": role, "title": role_title(role), "claim": shorten(chosen[0]["quote"], 150),
                "bullets": [bulletize(c["quote"]) for c in chosen[:3]], "evidence": ev,
                "notes": note_draft(role, chosen[0]["quote"], ev),
                "layout_hint": "closing" if role == "conclusion" else "content",
                "semantic_role": role, "_auto_draft": True, "_appended": True,
            })
        if slides:
            assign_figures(figures, slides)
    out = dict(src)
    out["schema_version"] = SCHEMA
    out["generated_at"] = now_utc()
    out["slides"] = slides
    lang, lang_reason = detect_language(parsed, case)
    out.setdefault("meta", {})["auto_generated"] = True
    out.setdefault("meta", {})["language"] = lang
    out.setdefault("meta", {})["language_reason"] = lang_reason
    out.setdefault("open_issues", [])
    if not any("AUTO" in str(x) for x in out["open_issues"]):
        out["open_issues"].append("AUTO DRAFT: source-outline extraction plus auto-matched evidence; author final claims/notes/evidence before deliver.")
    if not any("LANGUAGE" in str(x) for x in out["open_issues"]):
        out["open_issues"].append("LANGUAGE: rewrite/translate slide text and notes into meta.language; evidence quotes stay verbatim.")
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--workdir", default="/app/work")
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--route", default=None)
    ap.add_argument("--target-slides", type=int, default=None)
    ap.add_argument("--out", default=None, help="draft outline path (default workdir/auto_outline.json)")
    ap.add_argument("--evidence-out", default=None, help="candidate evidence path (default workdir/evidence_candidates.json)")
    args = ap.parse_args()
    wd = Path(args.workdir)
    case = load_json(args.case, {}) or {}
    parsed = load_json(wd / "case-parsed.json", {}) or {}
    route = (args.route or parsed.get("route_hint") or "generate").lower()
    constraints = parsed.get("constraints") or {}
    n = args.target_slides or constraints.get("target_slides") or constraints.get("max_slides") or 8
    items = read_items(wd)
    candidates, figures, _ = collect_candidates(items)
    title = ""
    for it in items:
        title = str(it.get("title_guess") or "").strip()
        if title:
            break
    if not title:
        title = (parsed.get("title") or case.get("title") or "Research presentation")
    out_path = Path(args.out) if args.out else wd / "auto_outline.json"
    ev_path = Path(args.evidence_out) if args.evidence_out else wd / "evidence_candidates.json"
    # Evidence candidate file: group by best role and keep top candidates.
    grouped = {}
    for c in sorted(candidates, key=lambda x: x.get("best_score", 0), reverse=True):
        grouped.setdefault(c.get("best_role") or "other", []).append({
            k: c.get(k) for k in ("source", "quote", "locator", "page", "scores", "best_role", "origin", "section")
        })
    for k in grouped:
        grouped[k] = grouped[k][:12]
    write_json(ev_path, {
        "schema": "evidence-candidates/v1",
        "generated_at": now_utc(),
        "case_id": case.get("case_id") or parsed.get("case_id"),
        "note": "Verbatim source-sentence candidates ranked by role; the agent must verify locators/pages and choose the strongest evidence.",
        "candidates_by_role": grouped,
        "figure_candidates": figures,
        "table_captions": [f for f in figures if f.get("kind") == "table"],
        "count": len(candidates),
    })
    if route == "edit":
        print(json.dumps({"ok": True, "route": "edit", "outline": None,
                          "evidence_candidates": str(ev_path), "candidates": len(candidates),
                          "note": "edit route: use inspect_deck/final_outline + ops.json; auto_outline skipped"},
                         ensure_ascii=False, indent=2))
        return 0
    if route == "adapt":
        out = adapt_outline(wd, case, parsed, candidates, figures, n)
        if out is None:
            out = build_generation_outline(case, parsed, candidates, figures, int(n), title)
    else:
        out = build_generation_outline(case, parsed, candidates, figures, int(n), title)
    write_json(out_path, out)
    print(json.dumps({
        "ok": True, "route": route, "outline": str(out_path), "evidence_candidates": str(ev_path),
        "slides": len(out.get("slides") or []), "target_slides": n,
        "candidates": len(candidates), "figures": len([f for f in figures if f.get("images")]),
        "note": "Draft only: author/replace claims, bullets, notes and evidence before deliver.",
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
