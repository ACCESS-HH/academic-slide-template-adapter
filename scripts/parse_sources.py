#!/usr/bin/env python3
"""Parse source materials into a locator-preserving JSON index.

The parser never invents content.  Every page/section/figure/table record
keeps a locator and provenance (file sha256, page, bbox) and any parsing
limitation is written into `warnings` / `status`.

CLI:
  python parse_sources.py --input paper.pdf --out work/materials_index.json \
      [--figures-dir work/figures] [--pages-dir work/pages]
      [--tables-dir work/tables] [--max-pages 200] [--no-page-renders]
      [--sidecar-dir work/extracted]
"""
from __future__ import annotations

import argparse
import csv
import html
import io
import json
import os
import re
import shutil
import statistics
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402


def _pymupdf():
    try:
        import pymupdf as fitz  # type: ignore
        return fitz, "pymupdf"
    except Exception:
        try:
            import fitz  # type: ignore
            return fitz, "fitz"
        except Exception:
            return None, None


def _safe_stem(s: str) -> str:
    s = re.sub(r"[^A-Za-z0-9_.-]+", "_", s).strip("_")
    return s[:60] or "source"


def _save_bytes(path: Path, data: bytes) -> str:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    return str(path.resolve())


def split_text_pages(text: str) -> tuple[list[dict[str, Any]], str]:
    """Split sidecar text into pages by form-feed or common page markers."""
    if "\f" in text:
        chunks = text.split("\f")
        return [{"page": i + 1, "text": c, "chars": len(c)} for i, c in enumerate(chunks) if c.strip()], "form_feed"
    # Common marker lines: "[page 3]", "--- page 3 ---", "Page 3 of 12", "第 3 页"
    marker = re.compile(
        r"^\s*(?:[-=]{2,}\s*)?(?:\[)?(?:page|p\.?|第)\s*(\d+)\s*(?:页)?(?:\]|of\s*\d+|/\s*\d+)?\s*(?:[-=]{2,})?\s*$",
        re.IGNORECASE,
    )
    lines = text.splitlines()
    hits = [(i, int(m.group(1))) for i, line in enumerate(lines) if (m := marker.match(line))]
    if hits:
        pages = []
        for n, (idx, pno) in enumerate(hits):
            end = hits[n + 1][0] if n + 1 < len(hits) else len(lines)
            body = "\n".join(lines[idx + 1:end]).strip("\n")
            if body.strip():
                pages.append({"page": pno, "text": body, "chars": len(body)})
        if pages:
            return pages, "marker_lines"
    return [{"page": None, "text": text, "chars": len(text)}], "no_pagination"


def extract_sections(text: str) -> list[dict[str, Any]]:
    sections: list[dict[str, Any]] = []
    cur = None
    lines = text.splitlines()
    for i, line in enumerate(lines, 1):
        heading = None
        m = re.match(r"^(#{1,4})\s+(.+?)\s*$", line)
        if m:
            heading = m.group(2).strip()
        if heading is None:
            m = re.match(r"^\s*\\\\(?:sub)*section\{([^}]+)\}", line)
            if m:
                heading = m.group(1).strip()
        if heading is None:
            m = re.match(r"^\s*((?:\d+(?:\.\d+)*)\s+[A-Z][A-Za-z0-9 &/,\-:]{2,80})\s*$", line)
            if m and not line.rstrip().endswith((".", "。", ";")):
                heading = m.group(1).strip()
        if heading:
            if cur:
                cur["text"] = "\n".join(lines[cur["line_start"] - 1:i - 1]).strip()
                cur["line_end"] = i - 1
                sections.append(cur)
            cur = {"heading": heading, "line_start": i}
    if cur:
        cur["text"] = "\n".join(lines[cur["line_start"] - 1:]).strip()
        cur["line_end"] = len(lines)
        sections.append(cur)
    return sections


_TITLE_BOILER = re.compile(
    r"(provided proper attribution|permission to reproduce|creative commons|"
    r"copyright|©|all rights reserved|arxiv:|preprint|doi:|received:|accepted:|"
    r"published:|journalistic|scholarly works|proceedings of|conference on|"
    r"this paper solely|under review|manuscript draft|page \d+\s+of\s+\d+)",
    re.IGNORECASE,
)


def _guess_title_from_lines(lines: list[str]) -> str | None:
    """Best-effort title guess from the first-page text lines (no geometry)."""
    for raw in (lines or [])[:28]:
        s = re.sub(r"\s+", " ", raw).strip()
        if len(s) < 4 or len(s) > 220:
            continue
        if _TITLE_BOILER.search(s):
            continue
        low = s.casefold()
        if low.startswith(("abstract", "introduction", "keywords", "index terms", "摘要", "引言", "关键词")):
            continue
        if s.endswith((".", "。")) and len(s) > 55:
            continue
        if "@" in s or s.startswith(("∗", "*", "†", "‡")):
            continue
        words = s.split()
        if len(words) < 2 and len(s) < 20:
            continue
        # Lines that are clearly an affiliation rather than the title.
        if re.match(r"^(?:[A-Z][a-z]+ ){0,4}(?:University|Institute|Department|Lab|Laboratory|Research|Google|Microsoft|Meta|Amazon|Nvidia|OpenAI)\b", s):
            continue
        return s
    return lines[0].strip() if lines else None


def _extract_abstract(text: str) -> str | None:
    patterns = [
        r"(?is)\babstract\b\s*[:：\-]?\s*(.{80,6000}?)(?=\n\s*(?:\d+\.?\s*)?(?:introduction|keywords?|index terms)\b|\n\s*摘要\b|\n\s*引言\b|$)",
        r"(?is)(?:摘要|内容提要)\s*[:：\-]?\s*(.{80,6000}?)(?=\n\s*(?:\d+\.?\s*)?(?:关键词|引言|1\s+引言|绪论)\b|$)",
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            body = m.group(1)
            body = re.split(r"\n\s*(?:∗|\*|†|‡|Equal contribution|Keywords|Index Terms|关键词|Key words)", body, maxsplit=1)[0]
            return re.sub(r"\s+", " ", body).strip()[:6000]
    return None


def _caption_region(caption: dict[str, Any], visuals: list[list[float]],
                    page_w: float, page_h: float, pad: float = 8.0) -> list[float] | None:
    """Find the visual cluster a caption most plausibly belongs to."""
    cap = caption.get("bbox") or []
    if len(cap) != 4:
        return None
    cx0, cy0, cx1, cy1 = [float(v) for v in cap]
    def overlap_x(r: list[float]) -> float:
        return max(0.0, min(r[2], cx1 + 24) - max(r[0], cx0 - 24))
    def near(r: list[float], u: list[float], margin: float) -> bool:
        return not (r[2] + margin < u[0] or r[0] - margin > u[2] or
                    r[3] + margin < u[1] or r[1] - margin > u[3])
    def union(rects: list[list[float]]) -> list[float]:
        return [min(r[0] for r in rects), min(r[1] for r in rects),
                max(r[2] for r in rects), max(r[3] for r in rects)]

    def cluster(side_rects: list[list[float]], distance_key) -> list[float] | None:
        if not side_rects:
            return None
        ordered = sorted(side_rects, key=distance_key)
        included: list[list[float]] = []
        u: list[float] | None = None
        margin = max(14.0, 0.03 * page_h)
        for r in ordered:
            if u is None:
                u = list(r)
                included.append(r)
                continue
            if near(r, u, margin) and overlap_x(r) > 0:
                included.append(r)
                u = union(included)
            elif overlap_x(r) > 0 and distance_key(r) <= distance_key(ordered[0]) * 1.4 + margin:
                included.append(r)
                u = union(included)
        if u is None:
            return None
        # Ignore implausibly tiny clusters (page rules, bullets, logos).
        if (u[2] - u[0]) < 45 or (u[3] - u[1]) < 30:
            return None
        if (u[2] - u[0]) * (u[3] - u[1]) < 0.006 * page_w * page_h:
            return None
        return u

    above = [r for r in visuals if r[3] <= cy0 + 6 and overlap_x(r) > 0]
    below = [r for r in visuals if r[1] >= cy1 - 6 and overlap_x(r) > 0]
    above.sort(key=lambda r: max(0.0, cy0 - r[3]))
    below.sort(key=lambda r: max(0.0, r[1] - cy1))
    if caption.get("kind") == "table":
        sides = [(below, lambda r: max(0.0, r[1] - cy1)), (above, lambda r: max(0.0, cy0 - r[3]))]
    else:
        sides = [(above, lambda r: max(0.0, cy0 - r[3])), (below, lambda r: max(0.0, r[1] - cy1))]
    for rects, key in sides:
        u = cluster(rects, key)
        if u:
            x0 = max(0.0, u[0] - pad)
            y0 = max(0.0, u[1] - pad)
            x1 = min(page_w, u[2] + pad)
            y1 = min(page_h, u[3] + pad)
            if caption.get("kind") == "table":
                if y0 < cy1:
                    y0 = min(y1 - 1, cy1 + 2)
            else:
                if y1 > cy0:
                    y1 = max(y0 + 1, cy0 - 2)
            if x1 - x0 >= 40 and y1 - y0 >= 30:
                return [x0, y0, x1, y1]
    return None


def _parse_pdf_fitz(path: str, figures_dir: Path, pages_dir: Path | None,
                    tables_dir: Path | None, max_pages: int, render_pages: bool) -> dict[str, Any]:
    fitz, backend = _pymupdf()
    assert fitz is not None
    doc = fitz.open(path)
    warnings: list[str] = []
    items: dict[str, Any] = {
        "path": os.path.abspath(path),
        "sha256": C.sha256_file(path),
        "kind": "pdf_document",
        "status": "ok",
        "backend": backend,
        "page_count_total": None,
        "pages": [],
        "headings": [],
        "captions": [],
        "figures": [],
        "images": [],
        "tables": [],
        "page_renders": [],
        "warnings": warnings,
    }
    try:
        if doc.needs_pass:
            items["status"] = "error"
            items["reason"] = "PDF is encrypted/password protected"
            warnings.append(items["reason"])
            return items
        page_count = int(doc.page_count)
        items["page_count_total"] = page_count
        items["metadata"] = {k: v for k, v in (doc.metadata or {}).items() if v not in (None, "")}
        limit = min(page_count, max_pages)
        if page_count > limit:
            warnings.append("only the first %d of %d pages were parsed" % (limit, page_count))
        _save_page_dir = pages_dir
        if _save_page_dir:
            _save_page_dir.mkdir(parents=True, exist_ok=True)
        page_texts = []
        image_cache: dict[int, dict[str, Any]] = {}
        all_captions: list[dict[str, Any]] = []
        max_images = 90
        first_page_title_guess = None
        for pno in range(1, limit + 1):
            page = doc.load_page(pno - 1)
            prect = page.rect
            pw, ph = float(prect.width), float(prect.height)
            try:
                pdict = page.get_text("dict")
            except Exception as exc:  # noqa: BLE001
                pdict = {"blocks": []}
                warnings.append("page %d text extraction failed: %s" % (pno, exc))
            lines: list[dict[str, Any]] = []
            blocks_text: list[dict[str, Any]] = []
            for block in pdict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                blines = []
                for line in block.get("lines", []):
                    spans = line.get("spans", [])
                    text = "".join(str(s.get("text", "")) for s in spans).strip()
                    if not text:
                        continue
                    size = max([float(s.get("size", 0) or 0) for s in spans] or [0.0])
                    rec = {
                        "text": text,
                        "bbox": [float(v) for v in line.get("bbox", [0, 0, 0, 0])],
                        "size": round(size, 2),
                    }
                    lines.append(rec)
                    blines.append(rec)
                if blines:
                    blocks_text.append({
                        "bbox": [float(v) for v in block.get("bbox", [0, 0, 0, 0])],
                        "lines": blines,
                        "text": "\n".join(x["text"] for x in blines),
                    })
            text = "\n".join(x["text"] for x in lines)
            page_texts.append(text)
            page_info = {
                "page": pno,
                "chars": len(text),
                "text": text,
                "n_lines": len(lines),
            }
            items["pages"].append(page_info)
            if pno == 1 and lines and not first_page_title_guess:
                max_size = max((l["size"] for l in lines), default=0.0)
                cands = [l["text"].strip() for l in lines
                         if l["size"] >= max_size * 0.88 and len(l["text"].strip()) > 2
                         and not _TITLE_BOILER.search(l["text"])]
                if cands:
                    first_page_title_guess = " ".join(cands[:3])[:300]
            sizes = [x["size"] for x in lines if x["size"] > 0]
            median = statistics.median(sizes) if sizes else 0.0
            # Headings: above-median text, short; deduplicate nearby repeats.
            for rec in lines:
                t = rec["text"].strip()
                if (median and rec["size"] >= max(median * 1.15, 9.0) and
                        2 <= len(t) <= 140 and not re.fullmatch(r"[\d\s.\-]+", t)):
                    if not items["headings"] or items["headings"][-1]["text"] != t:
                        items["headings"].append({"page": pno, "text": t, "size": rec["size"],
                                                   "bbox": rec["bbox"]})
            # Captions.  A caption may occupy several lines of one block.
            for block in blocks_text:
                blines = block["lines"]
                for li, rec in enumerate(blines):
                    cp = C.caption_parts(rec["text"])
                    if not cp:
                        continue
                    caption_lines = [cp["caption"]] if cp["caption"] else []
                    for nxt in blines[li + 1:li + 4]:
                        if C.caption_parts(nxt["text"]) or (median and nxt["size"] >= median * 1.2):
                            break
                        caption_lines.append(nxt["text"])
                    caption_text = re.sub(r"\s+", " ", " ".join(caption_lines)).strip()
                    all_captions.append({
                        "label": cp["label"],
                        "caption": caption_text,
                        "kind": C.label_kind(cp["label"]),
                        "page": pno,
                        "bbox": rec["bbox"],
                        "block_bbox": block["bbox"],
                    })
            page_caption_recs = [c for c in all_captions if c["page"] == pno]
            # Embedded images.
            infos: list[dict[str, Any]] = []
            try:
                infos = page.get_image_info(xrefs=True) or []
            except Exception as exc:  # noqa: BLE001
                warnings.append("page %d image info failed: %s" % (pno, exc))
            page_images: list[dict[str, Any]] = []
            for idx, info in enumerate(infos):
                xref = int(info.get("xref") or 0)
                if xref <= 0:
                    continue
                w = int(info.get("width") or 0)
                h = int(info.get("height") or 0)
                if w and h and (w < 30 or h < 30):
                    continue
                bbox = [float(v) for v in (info.get("bbox") or [0, 0, 0, 0])]
                if xref in image_cache:
                    rec = dict(image_cache[xref])
                    rec["bbox"] = bbox
                    rec["page"] = pno
                    page_images.append(rec)
                    items["images"].append(rec)
                    continue
                if len(image_cache) >= max_images:
                    warnings.append("image extraction capped at %d images" % max_images)
                    continue
                try:
                    extracted = doc.extract_image(xref)
                except Exception as exc:  # noqa: BLE001
                    warnings.append("page %d xref %d image extraction failed: %s" % (pno, xref, exc))
                    continue
                data = extracted.get("image") if isinstance(extracted, dict) else None
                if not data:
                    continue
                ext = str(extracted.get("ext") or "png").lower()
                if ext not in ("png", "jpg", "jpeg", "webp", "bmp", "gif", "tiff"):
                    ext = "png"
                out = figures_dir / ("embedded_p%02d_xref%d.%s" % (pno, xref, ext))
                try:
                    _save_bytes(out, data)
                except Exception as exc:  # noqa: BLE001
                    warnings.append("could not save image xref %d: %s" % (xref, exc))
                    continue
                rec = {
                    "page": pno, "xref": xref, "bbox": bbox,
                    "width": int(extracted.get("width") or w),
                    "height": int(extracted.get("height") or h),
                    "ext": ext, "path": str(out.resolve()),
                    "bytes": len(data), "sha256": C.sha256_file(out),
                    "source": "embedded",
                }
                image_cache[xref] = rec
                page_images.append(rec)
                items["images"].append(rec)
            # Vector/tables.  get_drawings can be expensive on diagram-heavy pages.
            visuals: list[list[float]] = []
            for rec in page_images:
                b = rec.get("bbox") or []
                if len(b) == 4 and (b[2] - b[0]) * (b[3] - b[1]) > 400:
                    visuals.append([float(v) for v in b])
            if page_caption_recs:
                try:
                    drawings = page.get_drawings() or []
                    if len(drawings) > 4000:
                        warnings.append("page %d has %d vector drawings; region detection capped" % (pno, len(drawings)))
                        drawings = drawings[:4000]
                    for d in drawings:
                        r = d.get("rect")
                        if r is None:
                            continue
                        rect = [float(r.x0), float(r.y0), float(r.x1), float(r.y1)]
                        if (rect[2] - rect[0]) < 8 or (rect[3] - rect[1]) < 8:
                            continue
                        if (rect[2] - rect[0]) * (rect[3] - rect[1]) > 0.85 * pw * ph:
                            continue
                        visuals.append(rect)
                except Exception as exc:  # noqa: BLE001
                    warnings.append("page %d vector drawing scan failed: %s" % (pno, exc))
            # Rich table extraction when the backend supports it and the page
            # actually has a table caption.
            page_tables: list[dict[str, Any]] = []
            try:
                finder = page.find_tables() if any(c["kind"] == "table" for c in page_caption_recs) else None
                for ti, table in enumerate(getattr(finder, "tables", []) or [] if finder is not None else []):
                    try:
                        data = table.extract() or []
                    except Exception:  # noqa: BLE001
                        continue
                    if not data:
                        continue
                    tbbox = [float(v) for v in getattr(table, "bbox", [0, 0, 0, 0])]
                    if tables_dir is not None:
                        tables_dir.mkdir(parents=True, exist_ok=True)
                        csv_path = tables_dir / ("%s_p%02d_table%d.csv" % (_safe_stem(Path(path).stem), pno, ti + 1))
                        try:
                            with csv_path.open("w", newline="", encoding="utf-8") as f:
                                csv.writer(f).writerows([["" if c is None else c for c in row] for row in data])
                            saved_under = str(csv_path.resolve())
                        except Exception:  # noqa: BLE001
                            saved_under = None
                    else:
                        saved_under = None
                    tinfo = {
                        "label": "Table P%d-#%d" % (pno, ti + 1),
                        "page": pno, "bbox": tbbox,
                        "rows": len(data),
                        "cols": max((len(r) for r in data), default=0),
                        "csv": saved_under,
                        "preview": [[("" if c is None else str(c))[:80] for c in row[:10]] for row in data[:4]],
                        "source": "pymupdf_find_tables",
                    }
                    page_tables.append(tinfo)
                    items["tables"].append(tinfo)
            except Exception:
                # find_tables is optional; no warning needed unless a table caption exists.
                page_tables = []
            # Associate page tables with table captions.
            for cap in page_caption_recs:
                if cap["kind"] != "table":
                    continue
                best = None
                for tinfo in page_tables:
                    tb = tinfo.get("bbox") or []
                    if len(tb) != 4:
                        continue
                    dist = min(abs(tb[1] - cap["bbox"][3]), abs(tb[3] - cap["bbox"][1]))
                    if best is None or dist < best[0]:
                        best = (dist, tinfo)
                if best:
                    cap["table_csv"] = best[1].get("csv")
                    cap["table_bbox"] = best[1].get("bbox")
                    cap["table_preview"] = best[1].get("preview")
            # Render a visual region for each caption on this page.
            for cap in page_caption_recs:
                region = _caption_region(cap, visuals, pw, ph)
                if region is None and cap["kind"] == "table":
                    # Prefer a matched table bbox when available.
                    tb = cap.get("table_bbox")
                    if tb and len(tb) == 4 and (tb[2] - tb[0]) > 30 and (tb[3] - tb[1]) > 20:
                        region = [max(0.0, tb[0] - 5), max(0.0, tb[1] - 5),
                                  min(pw, tb[2] + 5), min(ph, tb[3] + 5)]
                region_image = None
                if region and region[2] > region[0] and region[3] > region[1]:
                    try:
                        clip = fitz.Rect(*region)
                        pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), clip=clip, alpha=False)
                        cap_idx = page_caption_recs.index(cap) + 1
                        out = figures_dir / ("region_p%02d_%s_%d.png" % (
                            pno, _safe_stem(cap["label"]), cap_idx))
                        figures_dir.mkdir(parents=True, exist_ok=True)
                        pix.save(str(out))
                        region_image = str(out.resolve())
                    except Exception as exc:  # noqa: BLE001
                        warnings.append("page %d caption region render failed: %s" % (pno, exc))
                cap["region"] = region
                cap["region_image"] = region_image
                cap["embedded_images"] = []
                if region:
                    for rec in page_images:
                        b = rec.get("bbox") or []
                        if len(b) == 4 and not (b[2] < region[0] or b[0] > region[2] or
                                                b[3] < region[1] or b[1] > region[3]):
                            cap["embedded_images"].append(rec.get("path"))
            # Full-page render (useful for the agent's visual inspection/OCR).
            if render_pages and pages_dir is not None and pno <= 60:
                try:
                    out = pages_dir / ("page_%03d.png" % pno)
                    pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
                    pix.save(str(out))
                    items["page_renders"].append({"page": pno, "path": str(out.resolve())})
                except Exception as exc:  # noqa: BLE001
                    warnings.append("page %d full-page render failed: %s" % (pno, exc))
        # Captions are page-ordered because pages were processed in order.
        items["captions"] = all_captions
        items["figures"] = all_captions[:]
        total_chars = sum(len(t) for t in page_texts)
        if page_texts and total_chars < 80 * len(page_texts):
            items["needs_ocr"] = True
            warnings.append("very little text per page (%.0f chars/page) - likely a scanned PDF; OCR may be required" % (total_chars / len(page_texts)))
        full_text = "\n".join(page_texts)
        items["abstract"] = _extract_abstract(full_text)
        items["sections"] = extract_sections(full_text)
        if items["pages"]:
            first = items["pages"][0]
            items["first_page_chars"] = first["chars"]
        # A title guess from the largest first-page lines.
        if items["pages"]:
            lines = [l for l in (items["pages"][0].get("text") or "").splitlines() if l.strip()]
            items["first_lines"] = lines[:12]
        items["title_guess"] = (items.get("metadata") or {}).get("title") or first_page_title_guess
        items["page_count"] = len(items["pages"])
        return items
    finally:
        try:
            doc.close()
        except Exception:
            pass


def _try_render_pdf_pages(path: str, pages_dir: Path | None, limit: int) -> list[dict[str, Any]]:
    """Optional page render via common command-line PDF tools (no Python deps)."""
    if pages_dir is None or limit <= 0:
        return []
    renderers = [
        ("pdftoppm", lambda exe: [exe, "-png", "-r", "110", "-f", "1", "-l", str(limit), path, str(pages_dir / "page")]),
        ("pdftocairo", lambda exe: [exe, "-png", "-r", "110", "-f", "1", "-l", str(limit), path, str(pages_dir / "page")]),
        ("mutool", lambda exe: [exe, "draw", "-r", "110", "-o", str(pages_dir / "page-%03d.png"), path, "1-%d" % limit]),
    ]
    for name, argv in renderers:
        exe = shutil.which(name)
        if not exe:
            continue
        try:
            pages_dir.mkdir(parents=True, exist_ok=True)
            subprocess.run(argv(exe), stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                           timeout=180, check=False)
        except Exception:
            continue
        found = []
        for fp in sorted(pages_dir.glob("page-*.png")):
            m = re.search(r"(\d+)\.png$", fp.name)
            pno = int(m.group(1)) if m else None
            found.append({"page": pno, "path": str(fp.resolve()), "renderer": name})
        if found:
            return sorted(found, key=lambda x: (x.get("page") is None, x.get("page") or 0))
    return []


def _pypdf_images(reader, path: str, figures_dir: Path, max_images: int = 90) -> tuple[list[dict[str, Any]], list[str]]:
    images: list[dict[str, Any]] = []
    warnings: list[str] = []
    for pno, page in enumerate(reader.pages, 1):
        try:
            page_images = list(page.images)
        except Exception as exc:  # noqa: BLE001
            warnings.append("pypdf image extraction failed on page %d: %s" % (pno, exc))
            continue
        for idx, im in enumerate(page_images):
            if len(images) >= max_images:
                warnings.append("pypdf image extraction capped at %d images" % max_images)
                return images, warnings
            data = getattr(im, "data", None)
            name = str(getattr(im, "name", "image") or "image")
            if not data:
                continue
            ext = Path(name).suffix.lower().lstrip(".") or "png"
            if ext not in ("png", "jpg", "jpeg", "webp", "bmp", "gif", "tiff"):
                ext = "png"
            out = figures_dir / ("embedded_p%02d_img%02d.%s" % (pno, idx + 1, ext))
            try:
                _save_bytes(out, data)
            except Exception as exc:  # noqa: BLE001
                warnings.append("could not save pypdf image p%d/%d: %s" % (pno, idx + 1, exc))
                continue
            width = height = None
            try:
                from PIL import Image  # type: ignore
                with Image.open(io.BytesIO(data)) as pilim:
                    width, height = int(pilim.width), int(pilim.height)
            except Exception:
                pass
            if width is not None and height is not None and (width < 30 or height < 30):
                continue
            images.append({
                "page": pno, "name": name, "bbox": None,
                "width": width, "height": height, "ext": ext,
                "path": str(out.resolve()), "bytes": len(data),
                "sha256": C.sha256_file(out), "source": "pypdf",
            })
    return images, warnings


def _parse_pdf_with_other(path: str, figures_dir: Path | None, pages_dir: Path | None,
                          extracted_dir: Path | None, render_pages: bool,
                          max_pages: int = 200) -> dict[str, Any]:
    """Try pdfplumber / pypdf (text + embedded images), then a sidecar text."""
    warnings: list[str] = []
    pages: list[dict[str, Any]] = []
    images: list[dict[str, Any]] = []
    backend = None
    metadata: dict[str, Any] = {}
    reader = None
    try:
        from pypdf import PdfReader  # type: ignore
        reader = PdfReader(path)
        try:
            md = reader.metadata or {}
            metadata = {str(k).lstrip("/"): str(v) for k, v in dict(md).items()}
        except Exception:
            metadata = {}
        for i, page in enumerate(reader.pages[:min(len(reader.pages), max_pages)], 1):
            try:
                txt = page.extract_text() or ""
            except Exception as exc:  # noqa: BLE001
                txt = ""
                warnings.append("pypdf text extraction failed on page %d: %s" % (i, exc))
            pages.append({"page": i, "text": txt, "chars": len(txt)})
        backend = "pypdf"
        if figures_dir is not None:
            images, iwarnings = _pypdf_images(reader, path, figures_dir)
            warnings.extend(iwarnings)
    except Exception as exc:  # noqa: BLE001
        warnings.append("pypdf path failed: %s" % exc)
        pages = []
    if not pages:
        try:
            import pdfplumber  # type: ignore
            with pdfplumber.open(path) as pdf:
                for i, page in enumerate(pdf.pages[:max_pages], 1):
                    txt = page.extract_text() or ""
                    pages.append({"page": i, "text": txt, "chars": len(txt)})
            backend = "pdfplumber"
        except Exception:
            pages = []
    if not pages and extracted_dir is not None:
        for cand in (extracted_dir / (Path(path).stem + ".txt"),
                     extracted_dir / (Path(path).stem + ".md"),
                     Path(path).with_suffix(".txt")):
            if cand.is_file():
                text = C.read_text_safe(cand)
                pages, method = split_text_pages(text)
                warnings.append("PDF text backend unavailable; using sidecar text %s (paging: %s)" % (cand, method))
                backend = "sidecar:%s" % cand.name
                break
    if not pages:
        return {
            "path": os.path.abspath(path), "sha256": C.sha256_file(path),
            "kind": "pdf_document", "status": "error", "backend": None,
            "pages": [], "warnings": ["no PDF text backend (PyMuPDF/pdfplumber/pypdf) and no sidecar text found"],
            "needs_text_extraction": True,
        }
    if reader is not None and not images and figures_dir is not None:
        try:
            images, iwarnings = _pypdf_images(reader, path, figures_dir)
            warnings.extend(iwarnings)
        except Exception:
            pass
    full_text = "\n".join(p.get("text") or "" for p in pages)
    page_renders: list[dict[str, Any]] = []
    if render_pages:
        page_renders = _try_render_pdf_pages(path, pages_dir, min(len(pages), 60))
        if not page_renders and pages_dir is not None and pages_dir.is_dir():
            for fp in sorted(list(pages_dir.glob("page-*.png")) + list(pages_dir.glob("page_*.png"))):
                m = re.search(r"(\d+)\.png$", fp.name)
                page_renders.append({"page": int(m.group(1)) if m else None,
                                     "path": str(fp.resolve()), "renderer": "existing-file"})
            page_renders.sort(key=lambda x: (x.get("page") is None, x.get("page") or 0))
        if not page_renders:
            warnings.append("no page renderer found (pdftoppm/pdftocairo/mutool); use the provided pdf-render-tool if available")
    caps: list[dict[str, Any]] = []
    for p in pages:
        for line in (p.get("text") or "").splitlines():
            cp = C.caption_parts(line)
            if cp:
                caps.append({"label": cp["label"], "caption": cp["caption"],
                             "kind": C.label_kind(cp["label"]), "page": p.get("page"),
                             "region_image": None, "embedded_images": []})
    # Attach page-level embedded-image candidates to figure/table captions.
    images_by_page: dict[Any, list[dict[str, Any]]] = {}
    for im in images:
        images_by_page.setdefault(im.get("page"), []).append(im)
    for cap in caps:
        cands = images_by_page.get(cap.get("page"), [])
        cap["embedded_images"] = [im["path"] for im in cands]
        cap["image_candidates_note"] = ("page-level candidates only: positions are unavailable "
                                         "without a PDF geometry backend; inspect or use a renderer")
    out = {
        "path": os.path.abspath(path), "sha256": C.sha256_file(path),
        "kind": "pdf_document", "status": "ok" if backend else "error",
        "backend": backend, "pages": pages, "headings": [],
        "captions": caps, "figures": caps[:], "images": images, "tables": [],
        "page_renders": page_renders, "warnings": warnings,
        "abstract": _extract_abstract(full_text),
        "sections": extract_sections(full_text),
        "page_count": len(pages),
        "metadata": metadata,
        "title_guess": metadata.get("Title") or None,
    }
    if pages:
        lines = [l for l in (pages[0].get("text") or "").splitlines() if l.strip()]
        out["first_lines"] = lines[:12]
        if not out["title_guess"] and lines:
            out["title_guess"] = _guess_title_from_lines(lines)
    if pages and sum(len(p.get("text") or "") for p in pages) < 80 * len(pages):
        out["needs_ocr"] = True
        warnings.append("little text per page; OCR may be required")
    return out


def parse_pdf(path: str, figures_dir: Path, pages_dir: Path | None = None,
              tables_dir: Path | None = None, max_pages: int = 200,
              render_pages: bool = True, extracted_dir: Path | None = None) -> dict[str, Any]:
    fitz, _ = _pymupdf()
    if fitz is not None:
        try:
            return _parse_pdf_fitz(path, figures_dir, pages_dir, tables_dir, max_pages, render_pages)
        except Exception as exc:  # noqa: BLE001
            out = _parse_pdf_with_other(path, figures_dir, pages_dir, extracted_dir, render_pages, max_pages)
            out.setdefault("warnings", []).append("PyMuPDF path failed (%s); fell back to %s" % (exc, out.get("backend")))
            return out
    return _parse_pdf_with_other(path, figures_dir, pages_dir, extracted_dir, render_pages, max_pages)


def parse_text_like(path: str) -> dict[str, Any]:
    raw = C.read_text_safe(path)
    ext = Path(path).suffix.lower()
    if ext in (".html", ".htm"):
        content = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", raw)
        content = re.sub(r"(?i)</(p|div|h[1-6]|li|tr)>", "\n", content)
        content = re.sub(r"(?i)<br\s*/?>", "\n", content)
        content = re.sub(r"<[^>]+>", " ", content)
        content = html.unescape(content)
        raw = content
    pages, method = split_text_pages(raw)
    full_text = "\n".join(p.get("text") or "" for p in pages)
    caps = []
    for p in pages:
        for line in (p.get("text") or "").splitlines():
            cp = C.caption_parts(line)
            if cp:
                caps.append({"label": cp["label"], "caption": cp["caption"], "kind": C.label_kind(cp["label"]),
                             "page": p.get("page"), "region_image": None, "embedded_images": []})
    return {
        "path": os.path.abspath(path), "sha256": C.sha256_file(path),
        "kind": "text" if ext in (".txt", ".md") else ("latex" if ext == ".tex" else "html"),
        "status": "ok", "backend": "stdlib", "pagination": method,
        "pages": pages, "page_count": len(pages),
        "headings": [], "captions": caps, "figures": caps[:],
        "sections": extract_sections(full_text),
        "abstract": _extract_abstract(full_text),
        "warnings": [], "images": [], "tables": [],
    }


def parse_docx(path: str) -> dict[str, Any]:
    warnings: list[str] = []
    sections: list[dict[str, Any]] = []
    text_parts: list[str] = []
    try:
        import docx  # type: ignore
        d = docx.Document(path)
        cur = {"heading": "(front matter)", "parts": []}
        for p in d.paragraphs:
            txt = (p.text or "").strip()
            if not txt:
                continue
            style = (p.style.name or "").lower() if p.style is not None else ""
            if "heading" in style or style in ("title", "subtitle") or "标题" in style:
                if cur["parts"]:
                    cur["text"] = "\n".join(cur["parts"])
                    sections.append(cur)
                cur = {"heading": txt, "parts": []}
            else:
                cur["parts"].append(txt)
                text_parts.append(txt)
        if cur["parts"]:
            cur["text"] = "\n".join(cur["parts"])
            sections.append(cur)
        for t in d.tables:
            rows = [[c.text.strip() for c in row.cells] for row in t.rows]
            sections.append({"heading": "(table)", "text": "\n".join(" | ".join(r) for r in rows),
                             "table": rows})
        backend = "python-docx"
    except Exception:
        # Minimal OOXML fallback.
        try:
            with zipfile.ZipFile(path) as z:
                xml = z.read("word/document.xml").decode("utf-8", errors="replace")
            paras = re.findall(r"(?is)<w:p[ >].*?</w:p>", xml)
            for para in paras:
                txt = "".join(re.findall(r"(?is)<w:t[^>]*>(.*?)</w:t>", para))
                txt = html.unescape(txt).strip()
                if txt:
                    text_parts.append(txt)
            sections = [{"heading": "(document)", "text": "\n".join(text_parts)}]
            backend = "zipfile-ooxml"
        except Exception as exc:  # noqa: BLE001
            return {"path": os.path.abspath(path), "sha256": C.sha256_file(path),
                    "kind": "document", "status": "error", "reason": "cannot open docx: %s" % exc,
                    "warnings": ["docx extraction failed"], "pages": [], "sections": []}
    text = "\n".join(text_parts)
    return {
        "path": os.path.abspath(path), "sha256": C.sha256_file(path),
        "kind": "document", "status": "ok", "backend": backend,
        "pages": [{"page": None, "text": text, "chars": len(text), "note": "page numbers unavailable for DOCX; cite sections"}],
        "sections": sections, "warnings": warnings,
        "page_count": 1, "headings": [], "captions": [], "figures": [],
        "images": [], "tables": [], "abstract": _extract_abstract(text),
    }


def parse_pptx_source(path: str) -> dict[str, Any]:
    warnings: list[str] = []
    pages: list[dict[str, Any]] = []
    try:
        from pptx import Presentation  # type: ignore
        prs = Presentation(path)
        for i, slide in enumerate(prs.slides, 1):
            texts = []
            for sh in slide.shapes:
                if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                    t = sh.text_frame.text.strip()
                    if t:
                        texts.append(t)
            notes = ""
            try:
                notes = slide.notes_slide.notes_text_frame.text.strip()
            except Exception:
                pass
            pages.append({"page": i, "text": "\n".join(texts), "notes": notes,
                          "chars": len("\n".join(texts))})
        backend = "python-pptx"
    except Exception:
        try:
            with zipfile.ZipFile(path) as z:
                names = sorted(n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
                for n in names:
                    xml = z.read(n).decode("utf-8", errors="replace")
                    texts = [html.unescape(t) for t in re.findall(r"(?is)<a:t[^>]*>(.*?)</a:t>", xml)]
                    pages.append({"page": len(pages) + 1, "text": "\n".join(texts), "chars": sum(map(len, texts))})
            backend = "zipfile-ooxml"
        except Exception as exc:  # noqa: BLE001
            return {"path": os.path.abspath(path), "sha256": C.sha256_file(path),
                    "kind": "presentation", "status": "error", "reason": str(exc),
                    "warnings": ["pptx source extraction failed"], "pages": [], "sections": []}
    return {
        "path": os.path.abspath(path), "sha256": C.sha256_file(path),
        "kind": "presentation", "status": "ok", "backend": backend,
        "pages": pages, "sections": page_sections(pages), "warnings": warnings,
        "page_count": len(pages), "headings": [], "captions": [], "figures": [],
        "images": [], "tables": [], "notes_available": any(p.get("notes") for p in pages),
    }


def page_sections(pages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out = []
    for p in pages:
        out.append({"heading": "Page/Slide %s" % p.get("page"), "text": p.get("text") or "",
                    "page": p.get("page")})
    return out


def parse_table_file(path: str, tables_dir: Path | None) -> dict[str, Any]:
    ext = Path(path).suffix.lower()
    warnings: list[str] = []
    tables: list[dict[str, Any]] = []
    if ext == ".csv":
        raw = C.read_text_safe(path)
        try:
            rows = list(csv.reader(io.StringIO(raw)))
        except Exception as exc:  # noqa: BLE001
            return {"path": os.path.abspath(path), "sha256": C.sha256_file(path),
                    "kind": "table", "status": "error", "reason": str(exc), "warnings": [str(exc)]}
        rows = [r for r in rows if any(str(c).strip() for c in r)]
        if tables_dir:
            tables_dir.mkdir(parents=True, exist_ok=True)
            cp = tables_dir / (Path(path).stem + "_preview.csv")
            try:
                with cp.open("w", newline="", encoding="utf-8") as f:
                    csv.writer(f).writerows(rows[:200])
            except Exception as exc:  # noqa: BLE001
                warnings.append("could not save csv preview: %s" % exc)
            csv_path = str(cp.resolve())
        else:
            csv_path = os.path.abspath(path)
        tables.append({"label": Path(path).stem, "csv": csv_path,
                       "rows": max(0, len(rows) - 1), "cols": max((len(r) for r in rows), default=0),
                       "preview": rows[:6], "source": path})
    elif ext == ".xlsx":
        try:
            import openpyxl  # type: ignore
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            for ws in wb.worksheets:
                rows = []
                for ridx, row in enumerate(ws.iter_rows(values_only=True), 1):
                    if ridx > 500:
                        warnings.append("sheet %s truncated at 500 rows" % ws.title)
                        break
                    rows.append(["" if v is None else str(v) for v in row])
                rows = [r for r in rows if any(c.strip() for c in r)]
                csv_path = None
                if tables_dir:
                    tables_dir.mkdir(parents=True, exist_ok=True)
                    cp = tables_dir / ("%s_%s.csv" % (_safe_stem(Path(path).stem), _safe_stem(ws.title)))
                    try:
                        with cp.open("w", newline="", encoding="utf-8") as f:
                            csv.writer(f).writerows(rows)
                        csv_path = str(cp.resolve())
                    except Exception as exc:  # noqa: BLE001
                        warnings.append("could not save sheet preview: %s" % exc)
                tables.append({"label": ws.title, "sheet": ws.title, "csv": csv_path,
                               "rows": max(0, len(rows) - 1), "cols": max((len(r) for r in rows), default=0),
                               "preview": rows[:6], "source": path})
            wb.close()
            backend = "openpyxl"
        except Exception as exc:  # noqa: BLE001
            # Fallback: unzip and pull out basic sheet text.
            try:
                with zipfile.ZipFile(path) as z:
                    shared = []
                    if "xl/sharedStrings.xml" in z.namelist():
                        sx = z.read("xl/sharedStrings.xml").decode("utf-8", errors="replace")
                        shared = [html.unescape(x) for x in re.findall(r"(?is)<t[^>]*>(.*?)</t>", sx)]
                    for name in sorted(n for n in z.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)):
                        xml = z.read(name).decode("utf-8", errors="replace")
                        rows = []
                        for row in re.findall(r"(?is)<row[^>]*>(.*?)</row>", xml):
                            vals = []
                            for cell in re.findall(r"(?is)<c[^>]*?(?: t=\"([^\"]*)\")?[^>]*>(.*?)</c>", row):
                                typ, body = cell
                                v = re.search(r"(?is)<v>(.*?)</v>", body)
                                val = v.group(1) if v else ""
                                if typ == "s" and val.isdigit() and int(val) < len(shared):
                                    val = shared[int(val)]
                                vals.append(html.unescape(val))
                            rows.append(vals)
                        tables.append({"label": Path(name).stem, "csv": None, "rows": max(0, len(rows) - 1),
                                       "cols": max((len(r) for r in rows), default=0),
                                       "preview": rows[:6], "source": path})
                backend = "zipfile-ooxml"
            except Exception as exc2:  # noqa: BLE001
                return {"path": os.path.abspath(path), "sha256": C.sha256_file(path),
                        "kind": "spreadsheet", "status": "error", "reason": str(exc2), "warnings": [str(exc2)]}
    else:
        return {"path": os.path.abspath(path), "sha256": C.sha256_file(path),
                "kind": "other", "status": "skipped", "warnings": ["not a table file"]}
    return {
        "path": os.path.abspath(path), "sha256": C.sha256_file(path),
        "kind": "table" if ext == ".csv" else "spreadsheet", "status": "ok",
        "backend": locals().get("backend", "stdlib"), "pages": [],
        "tables": tables, "sections": [], "warnings": warnings,
        "page_count": 0, "headings": [], "captions": [], "figures": [], "images": [],
    }


def parse_image_file(path: str) -> dict[str, Any]:
    dims = None
    try:
        from PIL import Image  # type: ignore
        with Image.open(path) as im:
            dims = [int(im.width), int(im.height)]
    except Exception:
        pass
    return {
        "path": os.path.abspath(path), "sha256": C.sha256_file(path),
        "kind": "image", "status": "ok", "backend": "PIL" if dims else "stdlib",
        "dimensions": dims, "pages": [], "tables": [], "sections": [], "warnings": [],
        "page_count": 0, "headings": [], "captions": [], "figures": [], "images": [],
    }


def parse_file(path: str, figures_dir: Path, tables_dir: Path | None = None,
               pages_dir: Path | None = None, max_pages: int = 200,
               render_pages: bool = False, extracted_dir: Path | None = None) -> dict[str, Any]:
    ext = Path(path).suffix.lower()
    if ext == ".pdf":
        return parse_pdf(path, figures_dir, pages_dir, tables_dir, max_pages, render_pages, extracted_dir)
    if ext in (".md", ".txt", ".tex", ".html", ".htm"):
        return parse_text_like(path)
    if ext == ".docx":
        return parse_docx(path)
    if ext in (".pptx", ".potx"):
        return parse_pptx_source(path)
    if ext in (".csv", ".xlsx"):
        return parse_table_file(path, tables_dir)
    if ext in C.IMAGE_EXTS:
        return parse_image_file(path)
    if ext in (".json", ".yaml", ".yml"):
        return {"path": os.path.abspath(path), "sha256": C.sha256_file(path),
                "kind": "config", "status": "skipped", "pages": [], "sections": [],
                "warnings": [], "page_count": 0, "headings": [], "captions": [],
                "figures": [], "images": [], "tables": []}
    return {"path": os.path.abspath(path), "sha256": C.sha256_file(path),
            "kind": "other", "status": "skipped", "warnings": ["unsupported file type"],
            "pages": [], "sections": [], "page_count": 0, "headings": [],
            "captions": [], "figures": [], "images": [], "tables": []}


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", required=True, help="source file or directory")
    ap.add_argument("--out", required=True, help="output materials_index.json")
    ap.add_argument("--figures-dir", default=None)
    ap.add_argument("--pages-dir", default=None)
    ap.add_argument("--tables-dir", default=None)
    ap.add_argument("--extracted-dir", default=None, help="sidecar text directory for PDF fallback")
    ap.add_argument("--max-pages", type=int, default=200)
    ap.add_argument("--no-page-renders", action="store_true")
    args = ap.parse_args()
    inp = Path(args.input)
    out_dir = Path(args.out).resolve().parent
    figures_dir = Path(args.figures_dir).resolve() if args.figures_dir else out_dir / "figures"
    pages_dir = Path(args.pages_dir).resolve() if args.pages_dir else out_dir / "pages"
    tables_dir = Path(args.tables_dir).resolve() if args.tables_dir else out_dir / "tables"
    extracted_dir = Path(args.extracted_dir).resolve() if args.extracted_dir else None
    files = [inp] if inp.is_file() else [Path(x["path"]) for x in C.discover_files(inp)]
    items = []
    for fp in files:
        item = parse_file(str(fp), figures_dir, tables_dir, pages_dir,
                          args.max_pages, not args.no_page_renders, extracted_dir)
        items.append(item)
        print("parsed %s: status=%s pages=%s figures=%d tables=%d" % (
            fp.name, item.get("status"), item.get("page_count", len(item.get("pages", []))),
            len(item.get("figures", [])), len(item.get("tables", []))))
    C.write_json(args.out, {"schema_version": "materials-index/v1",
                            "generated_at": C.now_iso(), "input": str(inp.resolve()),
                            "items": items})
    C.append_log(out_dir.parent, "parse_sources.py", sys.argv, "ok",
                 "parsed %d file(s)" % len(items), {"out": str(Path(args.out).resolve())})
    return 0 if all(i.get("status") in ("ok", "skipped") for i in items) else 1


if __name__ == "__main__":
    raise SystemExit(main())
