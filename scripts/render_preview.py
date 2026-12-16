#!/usr/bin/env python3
"""Export a PPTX to PDF (LibreOffice if present) and check the rendered file.

The container may provide its own office/pdf renderer.  Render there (e.g.
office_convert / office_render / pdf-render-tool), save the PDF, then register
it with:

  python render_preview.py --pptx /app/output/deck.pptx \
      --pdf /path/to/rendered.pdf --outdir /app/output/render

If LibreOffice is available, this script can also run the conversion itself.
It records an honest failure when no renderer exists; it never invents a PDF.

Usage:
  python render_preview.py --pptx /app/output/deck.pptx \
      [--pdf /path/to/deck.pdf] [--outdir /app/output/render] \
      [--soffice PATH] [--report PATH] [--timeout 240]
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402
import pptx_common as P  # noqa: E402


def _find_soffice(explicit: str | None = None) -> str | None:
    cands = []
    if explicit:
        cands.append(explicit)
    if os.environ.get("SOFFICE"):
        cands.append(os.environ["SOFFICE"])
    for exe in ("soffice", "libreoffice"):
        which = shutil.which(exe)
        if which:
            cands.append(which)
    cands += [
        "/usr/bin/soffice", "/usr/local/bin/soffice",
        "/opt/libreoffice/program/soffice",
        "/usr/lib/libreoffice/program/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    cands += glob.glob("/opt/libreoffice*/program/soffice")
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return None


def _pypdf_reader(pdf: str):
    try:
        from pypdf import PdfReader  # type: ignore
        return PdfReader(pdf)
    except Exception:
        return None


def _page_count(pdf: str, reader: Any) -> tuple[int | None, str, str]:
    if reader is not None:
        try:
            return len(reader.pages), "pypdf", "high"
        except Exception:
            pass
    try:
        import pymupdf as fitz  # type: ignore
        doc = fitz.open(pdf)
        n = int(doc.page_count)
        doc.close()
        return n, "pymupdf", "high"
    except Exception:
        pass
    try:
        data = Path(pdf).read_bytes()
        n = len(re.findall(rb"/Type\s*/Page[^s]", data))
        if n > 0:
            return n, "regex /Type /Page", "low (PDF may use object streams)"
    except Exception:
        pass
    return None, "page count unavailable", "unknown"


def _pdf_text(reader: Any, page_no: int) -> str:
    if reader is None:
        return ""
    try:
        return reader.pages[page_no - 1].extract_text() or ""
    except Exception:
        return ""


def _pdf_fonts(reader: Any) -> list[str]:
    if reader is None:
        return []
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


def _loose(s: str) -> str:
    s = C.nfkc(s).casefold()
    return re.sub(r"[\W_]+", "", s, flags=re.UNICODE)


def _render_pngs(pdf: str, outdir: Path) -> list[str]:
    # Prefer PyMuPDF when available.
    try:
        import pymupdf as fitz  # type: ignore
        doc = fitz.open(pdf)
        out = []
        for i, page in enumerate(doc, 1):
            p = outdir / ("slide-%02d.png" % i)
            pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
            pix.save(str(p))
            out.append(str(p.resolve()))
        doc.close()
        return out
    except Exception:
        pass
    for name, args in (
        ("pdftoppm", ["pdftoppm", "-png", "-r", "110", pdf, str(outdir / "slide")]),
        ("pdftocairo", ["pdftocairo", "-png", "-r", "110", pdf, str(outdir / "slide")]),
    ):
        exe = shutil.which(name)
        if not exe:
            continue
        try:
            subprocess.run(args, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=180, check=False)
            files = sorted(glob.glob(str(outdir / "slide-*.png")) + glob.glob(str(outdir / "slide*.png")))
            if files:
                return [str(Path(f).resolve()) for f in files]
        except Exception:
            continue
    return []


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--outdir", default="/app/output/render")
    ap.add_argument("--pdf", default=None, help="existing rendered PDF to register/copy")
    ap.add_argument("--soffice", default=None)
    ap.add_argument("--report", default=None)
    ap.add_argument("--timeout", type=int, default=240)
    ap.add_argument("--no-png", action="store_true")
    args = ap.parse_args()
    pptx = Path(args.pptx).resolve()
    outdir = Path(args.outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    report_path = Path(args.report).resolve() if args.report else outdir / "render-report.json"
    report: dict[str, Any] = {
        "schema_version": "render-report/v1",
        "generated_at": C.now_iso(),
        "pptx": str(pptx),
        "render_status": "not_attempted",
        "issues": [],
        "warnings": [],
    }
    if not pptx.is_file():
        report["render_status"] = "failed"
        report["error"] = "PPTX not found: %s" % pptx
        C.write_json(report_path, report)
        print(json.dumps({"status": "error", "reason": report["error"]}, ensure_ascii=False))
        return 2
    try:
        analysis = P.analyze_pptx(str(pptx), detailed=False)
        slide_count = int(analysis.get("slide_count") or 0)
        titles = [s.get("title") or "" for s in analysis.get("slides") or []]
    except Exception as exc:  # noqa: BLE001
        slide_count = P.count_slides_zip(pptx)
        titles = []
        report["warnings"].append("python-pptx analysis unavailable: %s" % exc)
    report["slide_count"] = slide_count
    report["fonts_declared"] = P.declared_fonts_from_zip(str(pptx))
    pdf_path: Path | None = None
    renderer = None
    if args.pdf:
        src = Path(args.pdf).resolve()
        if not src.is_file():
            report["render_status"] = "failed"
            report["error"] = "provided PDF not found: %s" % src
            C.write_json(report_path, report)
            print(json.dumps({"status": "error", "reason": report["error"]}, ensure_ascii=False))
            return 2
        dst = outdir / (pptx.stem + ".pdf")
        try:
            if src.resolve() != dst.resolve():
                shutil.copyfile(src, dst)
            pdf_path = dst
            renderer = "provided-pdf"
        except Exception as exc:  # noqa: BLE001
            report["warnings"].append("could not copy provided PDF: %s" % exc)
            pdf_path = src
            renderer = "provided-pdf-in-place"
    else:
        # Existing PDF next to the deck/outdir (for example from office_convert).
        for cand in (outdir / (pptx.stem + ".pdf"), outdir / "deck.pdf", pptx.with_suffix(".pdf")):
            if cand.is_file():
                pdf_path = cand
                renderer = "existing-pdf"
                break
        if pdf_path is None:
            soffice = _find_soffice(args.soffice)
            if soffice:
                report["soffice"] = soffice
                cmd = [soffice, "--headless", "--norestore", "--convert-to", "pdf",
                       "--outdir", str(outdir), str(pptx)]
                try:
                    proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                          timeout=args.timeout, check=False)
                    expected = outdir / (pptx.stem + ".pdf")
                    if proc.returncode == 0 and expected.is_file():
                        pdf_path = expected
                        renderer = "soffice"
                    else:
                        report["warnings"].append("soffice exited %s; %s" % (
                            proc.returncode, proc.stderr.decode("utf-8", "replace")[-400:]))
                except Exception as exc:  # noqa: BLE001
                    report["warnings"].append("soffice conversion failed: %s" % exc)
    if pdf_path is None:
        report["render_status"] = "unavailable"
        report["error"] = ("no office/PDF renderer available. Use the container's office_convert / "
                           "office_render / pdf-render-tool and pass --pdf to register the result.")
        C.write_json(report_path, report)
        C.append_log(outdir.parent, "render_preview.py", sys.argv, "unavailable", report["error"])
        print(json.dumps({"status": "unavailable", "reason": report["error"],
                          "report": str(report_path)}, ensure_ascii=False, indent=2))
        return 1
    report["renderer"] = renderer
    report["pdf"] = str(pdf_path.resolve())
    report["pdf_size_bytes"] = pdf_path.stat().st_size
    reader = _pypdf_reader(str(pdf_path))
    count, method, confidence = _page_count(str(pdf_path), reader)
    report["pdf_page_count"] = count
    report["page_count_method"] = method
    report["page_count_confidence"] = confidence
    report["page_count_match"] = (count == slide_count) if count is not None else None
    if count is not None and count != slide_count:
        report["issues"].append("PDF has %s pages but deck has %s slides" % (count, slide_count))
    report["pdf_fonts"] = _pdf_fonts(reader)
    declared = report.get("fonts_declared") or []
    pdf_fonts_l = " ".join(f.casefold() for f in report.get("pdf_fonts") or [])
    report["declared_fonts_not_seen"] = [f for f in declared if f.casefold() not in pdf_fonts_l]
    if report["declared_fonts_not_seen"]:
        report["warnings"].append("some declared fonts were not found in the PDF font list (heuristic; font substitution may have occurred)")
    # Text-presence check for titles (a sanity check for missing glyphs/blank pages).
    title_checks = []
    if reader is not None and count is not None:
        for i in range(1, min(count, slide_count) + 1):
            text = _pdf_text(reader, i)
            title = titles[i - 1] if i - 1 < len(titles) else ""
            if title and len(_loose(title)) >= 4:
                ok = _loose(title) in _loose(text)
                title_checks.append({"slide": i, "title": title, "present": ok})
                if not ok:
                    report["issues"].append("title text not found in rendered page %d: %s" % (i, title[:80]))
            if not text.strip():
                report["issues"].append("rendered page %d has no extractable text" % i)
    report["title_text_match"] = title_checks
    report["render_status"] = "ok" if not report["issues"] else "ok_with_issues"
    report["pngs"] = [] if args.no_png else _render_pngs(str(pdf_path), outdir)
    if not report["pngs"]:
        report["warnings"].append("no page PNGs were generated; the PDF preview is still available")
    report["checks"] = {
        "page_count_equals_slides": report["page_count_match"],
        "titles_present_in_pdf": all(x["present"] for x in title_checks) if title_checks else None,
        "fonts_declared": report.get("fonts_declared"),
        "title_missing": [x for x in title_checks if not x["present"]][:10],
    }
    C.write_json(report_path, report)
    C.append_log(outdir.parent, "render_preview.py", sys.argv, "ok", "render preview",
                 {"pdf": str(pdf_path), "pages": count})
    summary = {
        "status": "ok" if not report["issues"] else "ok_with_issues",
        "pptx": str(pptx), "pdf": str(pdf_path.resolve()),
        "slide_count": slide_count, "pdf_page_count": count,
        "page_count_match": report["page_count_match"],
        "renderer": renderer, "report": str(report_path),
        "warnings": report.get("warnings"), "issues": report.get("issues"),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if report["render_status"] == "ok" else 1


if __name__ == "__main__":
    raise SystemExit(main())
