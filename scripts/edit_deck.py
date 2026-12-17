#!/usr/bin/env python3
"""Apply agent-authored surgical edits to an existing PPTX.

Ops are applied in order; 1-based slide indices refer to the deck state at that
moment.  Supported ops: replace_text, replace_bullets, append_bullets,
set_title, set_notes, find_replace, delete_slide, move_slide,
duplicate_slide, add_slide, insert_image, replace_image.

After python-pptx writes the edited package, untouched original parts are
restored byte-for-byte from the source zip (masters, layouts, themes,
untouched slides and their rels/notes).  This gives an evidence-grade
preservation matrix.

CLI:
  python edit_deck.py --deck /input/start.pptx --ops /app/work/ops.json \
      --out /app/output/deck.pptx [--report /app/work/edit_report.json] \
      [--workdir /app/work]
"""
from __future__ import annotations

import argparse
import copy
import io
import json
import os
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core as C  # noqa: E402
import pptx_common as P  # noqa: E402

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Emu, Pt  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
    from lxml import etree as LET  # type: ignore
except Exception as _exc:  # pragma: no cover
    Presentation = None  # type: ignore
    print(json.dumps({"status": "error",
                      "reason": "python-pptx/lxml are required for edit_deck.py: %s" % _exc},
                     ensure_ascii=False))
    raise SystemExit(4)

import build_deck as BD  # noqa: E402

EMU_PER_INCH = 914400
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_PREFIX = "{%s}" % REL_NS


def _slide(prs: Any, idx: Any) -> Any:
    try:
        i = int(idx)
    except Exception as exc:
        raise ValueError("slide index must be an integer: %r" % (idx,)) from exc
    if i < 1 or i > len(prs.slides):
        raise IndexError("slide %s out of range (1..%d)" % (i, len(prs.slides)))
    return prs.slides[i - 1]


def _zip_part(part: Any) -> str:
    return str(part.partname).lstrip("/")


def _slide_part_name(slide: Any) -> str:
    return _zip_part(slide.part)


def _rels_path_for(part_name: str) -> str:
    p = Path(part_name)
    return str(p.parent / "_rels" / (p.name + ".rels")).replace("\\", "/")


def _existing_notes_path(slide: Any) -> str | None:
    try:
        for _rid, rel in slide.part.rels.items():
            if str(rel.reltype).endswith("/notesSlide"):
                return _zip_part(rel.target_part)
    except Exception:
        pass
    return None


def _existing_notes_text(slide: Any) -> str:
    if not _existing_notes_path(slide):
        return ""
    try:
        return slide.notes_slide.notes_text_frame.text or ""
    except Exception:
        return ""


def _rect(shape: Any) -> list[int] | None:
    try:
        if shape is None:
            return None
        vals = [shape.left, shape.top, shape.width, shape.height]
        if any(v is None for v in vals):
            return None
        return [int(v) for v in vals]
    except Exception:
        return None


def _text_overlap_warnings(slide: Any, rect: list[int], target: Any = None,
                           removed_target: bool = False, slide_label: Any = None) -> list[str]:
    """Warn when a newly placed picture rectangle covers existing text."""
    warnings: list[str] = []
    x1, y1, w1, h1 = rect
    a1 = max(1, w1) * max(1, h1)
    for sh in slide.shapes:
        try:
            if removed_target and sh is target:
                continue
            if not getattr(sh, "has_text_frame", False):
                continue
            text = (sh.text_frame.text or "").strip() if getattr(sh, "text_frame", None) is not None else ""
            if not text:
                continue
            r = _rect(sh)
            if not r:
                continue
            x2, y2, w2, h2 = r
            ix = max(0, min(x1 + w1, x2 + w2) - max(x1, x2))
            iy = max(0, min(y1 + h1, y2 + h2) - max(y1, y2))
            inter = ix * iy
            if inter > 0.12 * min(a1, max(1, w2 * h2)):
                warnings.append(
                    "inserted picture overlaps text shape %r (%s) on slide %s; "
                    "use an empty placeholder, a free rect, or a new figure slide"
                    % (getattr(sh, "name", "?"), text[:60].replace("\n", " "),
                       slide_label if slide_label is not None else "?"))
        except Exception:
            continue
    return warnings[:6]


def _resolve_target(slide: Any, target: Any) -> Any:
    if target in (None, "", "body"):
        bodies = P.find_placeholders(slide, "body")
        if not bodies:
            raise LookupError("no body placeholder on this slide")
        return max(bodies, key=lambda s: (int(s.width or 0) * int(s.height or 0)))
    t = str(target).strip()
    if t == "title":
        ph = P.find_placeholder(slide, "title")
        if ph is None:
            raise LookupError("no title placeholder on this slide")
        return ph
    if t == "subtitle":
        ph = P.find_placeholder(slide, "subtitle")
        if ph is None:
            raise LookupError("no subtitle placeholder on this slide")
        return ph
    if t == "picture":
        ph = P.find_placeholder(slide, "picture")
        if ph is None:
            raise LookupError("no picture placeholder on this slide")
        return ph
    if t.startswith("idx:"):
        try:
            want = int(t.split(":", 1)[1])
        except Exception as exc:
            raise ValueError("bad idx target: %r" % t) from exc
        for ph in slide.placeholders:
            if int(ph.placeholder_format.idx) == want:
                return ph
        raise LookupError("placeholder idx %s not found" % want)
    if t.startswith("name:"):
        want = t.split(":", 1)[1]
        for sh in slide.shapes:
            if str(getattr(sh, "name", "")) == want:
                return sh
        raise LookupError("shape name %r not found" % want)
    if t.startswith("shape_id:") or t.startswith("id:"):
        try:
            want = int(t.split(":", 1)[1])
        except Exception as exc:
            raise ValueError("bad shape id target: %r" % t) from exc
        for sh in slide.shapes:
            if int(getattr(sh, "shape_id", -1)) == want:
                return sh
        raise LookupError("shape id %s not found" % want)
    # Last chance: a literal shape name.
    for sh in slide.shapes:
        if str(getattr(sh, "name", "")) == t:
            return sh
    raise LookupError("target %r not found" % target)


def _blocks_from_op(op: dict[str, Any]) -> list[tuple[str, int]]:
    raw = op.get("bullets")
    if raw is None:
        raw = op.get("paragraphs")
    if raw is not None:
        blocks = []
        for item in raw:
            if isinstance(item, str):
                blocks.append((item, 0))
            elif isinstance(item, dict):
                blocks.append((str(item.get("text") or item.get("content") or ""), int(item.get("level", 0) or 0)))
            else:
                blocks.append((str(item), 0))
        return [(t, l) for t, l in blocks if str(t).strip()]
    text = op.get("text")
    if text is None:
        return []
    text = str(text)
    if "\n" in text:
        return [(x.strip(), 0) for x in text.splitlines() if x.strip()]
    return [(text.strip(), 0)]


def _find_replace_tf(tf: Any, find: str, repl: str, limit: int | None = None) -> tuple[int, bool]:
    count = 0
    format_fallback = False
    for p in tf.paragraphs:
        if limit is not None and count >= limit:
            break
        full = p.text
        if find not in full:
            continue
        local = 0
        for r in p.runs:
            if find in r.text:
                n = r.text.count(find)
                if limit is not None:
                    n = min(n, limit - count)
                if n > 0:
                    r.text = r.text.replace(find, repl, n)
                    count += n
                    local += n
                if limit is not None and count >= limit:
                    break
        if local == 0:
            # The match crosses run boundaries.  Preserve the first run's
            # formatting and collapse the remaining runs in this paragraph.
            format_fallback = True
            new = full.replace(find, repl)
            if p.runs:
                p.runs[0].text = new
                for r in p.runs[1:]:
                    r._r.getparent().remove(r._r)
            else:
                p.text = new
            count += full.count(find)
            if limit is not None and count > limit:
                count = limit
    return count, format_fallback


def _notes_target(slide: Any, op: dict[str, Any]) -> bool:
    target = str(op.get("target") or "").strip().casefold()
    return target in ("notes", "speaker_notes") or bool(op.get("notes"))


def _apply_text_op(prs: Any, op: dict[str, Any], log: dict[str, Any], report: dict[str, Any],
                   touched_slides: set[str], touched_notes: set[str]) -> None:
    kind = str(op.get("op") or "").strip()
    slide = _slide(prs, op.get("slide"))
    if kind == "find_replace":
        find = str(op.get("find") or "")
        repl = str(op.get("replace") or "")
        if not find:
            raise ValueError("find_replace requires non-empty find")
        limit = op.get("count")
        try:
            limit = int(limit) if limit is not None else None
        except Exception:
            limit = None
        if _notes_target(slide, op):
            if not _existing_notes_path(slide):
                raise LookupError("find_replace target=notes but slide has no notes slide")
            count, fb = _find_replace_tf(slide.notes_slide.notes_text_frame, find, repl, limit)
            touched_slides.add(_slide_part_name(slide))
            touched_notes.add(_existing_notes_path(slide))
            log.update({"count": count, "format_fallback": fb})
        else:
            shape = _resolve_target(slide, op.get("target", "body"))
            if not getattr(shape, "has_text_frame", False):
                raise TypeError("target shape has no text frame")
            count, fb = _find_replace_tf(shape.text_frame, find, repl, limit)
            touched_slides.add(_slide_part_name(slide))
            log.update({"count": count, "format_fallback": fb, "target": op.get("target", "body")})
        if count == 0:
            raise LookupError("find_replace found no occurrence of %r on slide %s" % (find, op.get("slide")))
        return
    if kind == "set_title":
        shape = _resolve_target(slide, "title")
        text = str(op.get("title") or op.get("text") or "").strip()
        if not text:
            raise ValueError("set_title requires non-empty title")
        P.set_text_preserving_format(shape.text_frame, [(text, 0)])
        touched_slides.add(_slide_part_name(slide))
        log.update({"target": "title"})
        return
    if kind == "set_notes":
        notes = op.get("notes")
        if notes is None:
            notes = op.get("text") or ""
        before_notes = _existing_notes_path(slide)
        P.set_notes(slide, str(notes))
        after_notes = _existing_notes_path(slide)
        touched_slides.add(_slide_part_name(slide))
        if after_notes:
            # Mark the notes part as explicitly produced so the raw-package
            # merger takes the new bytes (also covers newly created notes).
            touched_notes.add(after_notes)
            log["notes_part"] = after_notes
        log["notes_length"] = len(str(notes))
        return
    # replace_text / replace_bullets / append_bullets
    shape = _resolve_target(slide, op.get("target", "body"))
    if not getattr(shape, "has_text_frame", False):
        raise TypeError("target shape has no text frame")
    if kind == "append_bullets":
        blocks = [(p.text, int(p.level or 0)) for p in shape.text_frame.paragraphs if p.text.strip()]
        blocks += _blocks_from_op(op)
    else:
        blocks = _blocks_from_op(op)
    if not blocks:
        raise ValueError("%s requires text, bullets, or paragraphs" % kind)
    P.set_text_preserving_format(shape.text_frame, blocks)
    touched_slides.add(_slide_part_name(slide))
    log.update({"target": op.get("target", "body"), "paragraphs": len(blocks)})


def _mark_notes_created(slide: Any, before_notes: str | None, created_notes: set[str]) -> None:
    after = _existing_notes_path(slide)
    if after and after != before_notes:
        created_notes.add(after)


def _add_slide_from_op(prs: Any, op: dict[str, Any], workdir: Path, input_dir: Path | None,
                       outline_dir: Path, created_slides: set[str], created_notes: set[str],
                       touched_notes: set[str], report: dict[str, Any],
                       layout_warnings: list[str]) -> None:
    raw: dict[str, Any] = {}
    for key in ("role", "type", "title", "claim", "subtitle", "bullets", "notes", "evidence",
                "qa", "layout", "layout_hint", "layout_index", "image", "figures", "tables",
                "charts", "caption", "left", "right", "priority"):
        if key in op:
            raw[key] = op[key]
    raw.setdefault("role", op.get("role") or op.get("type") or "content")
    plan = BD._normalize_slide(raw, len(prs.slides) + 1, {}, outline_dir, workdir, input_dir)
    tmp = {"warnings": [], "adaptations": []}
    layout, info = BD._pick_layout(prs, plan, tmp, allow_picture_layouts=False)
    slide = prs.slides.add_slide(layout)
    created_slides.add(_slide_part_name(slide))
    fill_report = {"warnings": [], "adaptations": []}
    BD._fill_slide(prs, slide, plan, fill_report, {})
    notes_text, missing = BD._notes_text(plan)
    P.set_notes(slide, notes_text)
    after_notes = _existing_notes_path(slide)
    if after_notes:
        created_notes.add(after_notes)
    if missing:
        tmp["warnings"].append("notes fallback used on added slide")
    report["warnings"].extend(tmp["warnings"] + fill_report.get("warnings", []))
    report["adaptations"].extend(tmp.get("adaptations", []) + fill_report.get("adaptations", []))
    after = op.get("after")
    if after is not None:
        try:
            after = int(after)
        except Exception as exc:
            raise ValueError("add_slide.after must be an integer") from exc
        if after < 0 or after > len(prs.slides) - 1:
            raise IndexError("add_slide.after %s out of range" % after)
        new_idx = len(prs.slides) - 1  # 0-based, appended at end
        target_idx = after  # inserting after slide `after` means 0-based index = after (for after=0 -> start)
        if new_idx != target_idx:
            _move_slide(prs, new_idx + 1, target_idx + 1)


def _clone_slide(prs: Any, index: int, report: dict[str, Any],
                 created_slides: set[str], created_notes: set[str]) -> Any:
    src = _slide(prs, index)
    new = prs.slides.add_slide(src.slide_layout)
    created_slides.add(_slide_part_name(new))
    # Remove all shapes that add_slide copied from the layout; source shapes
    # (including its placeholders) will be cloned in their place.
    for sh in list(new.shapes):
        try:
            new.shapes._spTree.remove(sh._element)
        except Exception:
            pass
    rel_map: dict[str, str] = {}

    def remap(el: Any) -> Any:
        for sub in el.iter():
            for attr, val in list(sub.attrib.items()):
                if not str(attr).startswith(REL_PREFIX):
                    continue
                old = str(val)
                if old in rel_map:
                    sub.set(attr, rel_map[old])
                    continue
                try:
                    rel = src.part.rels[old]
                except Exception:
                    raise LookupError("source relationship %s missing while duplicating slide" % old)
                if str(rel.reltype).endswith(("/notesSlide", "/slideLayout")):
                    raise ValueError("cannot clone a shape relationship of type %s" % rel.reltype)
                if getattr(rel, "is_external", False):
                    new_id = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    new_id = new.part.relate_to(rel.target_part, rel.reltype)
                rel_map[old] = new_id
                sub.set(attr, new_id)
        return el

    # Copy slide background if it is slide-specific.
    try:
        src_bg = src._element.cSld.find(qn("p:bg"))
        if src_bg is not None:
            bg = remap(copy.deepcopy(src_bg))
            dst_csld = new._element.cSld
            old_bg = dst_csld.find(qn("p:bg"))
            if old_bg is not None:
                dst_csld.remove(old_bg)
            dst_csld.insert(0, bg)
    except Exception as exc:  # noqa: BLE001
        report["warnings"].append("duplicate_slide background copy skipped: %s" % exc)
    # Copy color-map override.
    try:
        src_cmo = src._element.find(qn("p:clrMapOvr"))
        if src_cmo is not None:
            dst_cmo = new._element.find(qn("p:clrMapOvr"))
            if dst_cmo is not None:
                new._element.remove(dst_cmo)
            new_csld = new._element.find(qn("p:cSld"))
            if new_csld is not None:
                new_csld.addnext(copy.deepcopy(src_cmo))
            else:
                new._element.append(copy.deepcopy(src_cmo))
    except Exception:
        pass
    # Copy shapes and renumber cNvPr ids.
    src_spTree = src.shapes._spTree
    dst_spTree = new.shapes._spTree
    used_ids = set()
    for el in dst_spTree.iter():
        if str(el.tag).endswith("}cNvPr") and el.get("id"):
            try:
                used_ids.add(int(el.get("id")))
            except Exception:
                pass
    next_id = max(used_ids or {1}) + 1
    copied = 0
    for child in list(src_spTree):
        local = str(child.tag).split("}")[-1]
        if local in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        try:
            el = copy.deepcopy(child)
            el = remap(el)
            for sub in el.iter():
                if str(sub.tag).endswith("}cNvPr"):
                    sub.set("id", str(next_id))
                    next_id += 1
            ext = dst_spTree.find(qn("p:extLst"))
            if ext is not None:
                ext.addprevious(el)
            else:
                dst_spTree.append(el)
            copied += 1
        except Exception as exc:  # noqa: BLE001
            report["warnings"].append("duplicate_slide skipped a shape: %s" % exc)
    # Copy notes text if the source has a notes slide.
    src_notes = _existing_notes_text(src)
    if src_notes:
        before = _existing_notes_path(new)
        P.set_notes(new, src_notes)
        after = _existing_notes_path(new)
        if after:
            created_notes.add(after)
    report["adaptations"].append("duplicated slide %s: copied %d shape(s); slide animations are not cloned" % (index, copied))
    # Insert the duplicate immediately after the source.
    new_idx = len(prs.slides)
    if new_idx != index + 1:
        _move_slide(prs, new_idx, index + 1)
    return new


def _move_slide(prs: Any, from_idx: int, to_idx: int) -> None:
    sldIdLst = prs.slides._sldIdLst
    items = list(sldIdLst)
    if not (1 <= from_idx <= len(items) and 1 <= to_idx <= len(items)):
        raise IndexError("move_slide indices out of range (1..%d)" % len(items))
    if from_idx == to_idx:
        return
    item = items[from_idx - 1]
    items.pop(from_idx - 1)
    items.insert(to_idx - 1, item)
    for el in list(sldIdLst):
        sldIdLst.remove(el)
    for el in items:
        sldIdLst.append(el)


def _delete_slide(prs: Any, index: int) -> str:
    sldIdLst = prs.slides._sldIdLst
    item = list(sldIdLst)[index - 1]
    deleted = None
    rId = item.get(qn("r:id")) if qn is not None else None
    if rId:
        try:
            rel = prs.part.rels[rId]
            deleted = _zip_part(rel.target_part)
        except Exception:
            pass
    if rId:
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass
    sldIdLst.remove(item)
    return deleted or ""


def _add_caption(slide: Any, rect: list[int], text: str) -> Any:
    if not text:
        return None
    # Keep captions inside their allotted region; the caller provides a
    # caption strip below the image.
    tb = slide.shapes.add_textbox(int(rect[0]), int(rect[1]), int(rect[2]), int(rect[3]))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = str(text)
    for run in p.runs:
        run.font.size = Pt(10)
    return tb


def _insert_image_op(prs: Any, op: dict[str, Any], workdir: Path, input_dir: Path | None,
                     touched_slides: set[str]) -> dict[str, Any]:
    slide = _slide(prs, op.get("slide"))
    image = op.get("image") or op.get("path")
    if not image:
        raise ValueError("insert_image requires image")
    image_path = BD._resolve_asset(str(image), workdir, workdir, input_dir)
    if not image_path:
        raise FileNotFoundError("image not found: %r" % image)
    caption = str(op.get("caption") or "").strip()
    target = None
    if op.get("target"):
        target = _resolve_target(slide, op.get("target"))
    if op.get("rect_in"):
        l, t, w, h = [float(x) for x in op["rect_in"]]
        region = [int(l * EMU_PER_INCH), int(t * EMU_PER_INCH),
                  int(w * EMU_PER_INCH), int(h * EMU_PER_INCH)]
    elif op.get("rect_emu"):
        l, t, w, h = [int(x) for x in op["rect_emu"]]
        region = [l, t, w, h]
    elif target is not None:
        region = _rect(target) or BD._safe_rect_below_title(prs, slide)
    else:
        region = BD._safe_rect_below_title(prs, slide)
    # If the agent targets an existing picture placeholder, fill the
    # placeholder (keeps it matched) and resize it to contain the image.
    if target is not None and getattr(target, "is_placeholder", False) and P.ph_type_name(target) == "PICTURE":
        dims = BD._px_size(image_path)
        cap_h = BD._caption_height(caption, region[2]) if caption else 0
        if cap_h > region[3] * 0.45:
            cap_h = int(region[3] * 0.45)
        img_rect, cap_rect = BD._fit_rect(region, dims[0] if dims else 1, dims[1] if dims else 1, cap_h)
        warnings = _text_overlap_warnings(slide, [int(v) for v in img_rect], target=target,
                                          removed_target=False, slide_label=op.get("slide"))
        try:
            target.left, target.top = int(img_rect[0]), int(img_rect[1])
            target.width, target.height = int(img_rect[2]), int(img_rect[3])
            target.insert_picture(image_path)
            if caption:
                _add_caption(slide, cap_rect, caption)
            touched_slides.add(_slide_part_name(slide))
            return {"image": image_path, "rect": img_rect, "caption": caption,
                    "used_picture_placeholder": True, "warnings": warnings}
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError("could not insert into picture placeholder: %s" % exc) from exc
    dims = BD._px_size(image_path)
    if not dims:
        raise ValueError("could not read image dimensions: %s" % image_path)
    cap_h = BD._caption_height(caption, region[2]) if caption else 0
    if cap_h > region[3] * 0.45:
        cap_h = int(region[3] * 0.45)
    img_rect, cap_rect = BD._fit_rect(region, dims[0], dims[1], cap_h)
    replace = str(op.get("replace_placeholder", op.get("replace", False))).lower() in ("true", "1", "yes")
    warnings = _text_overlap_warnings(slide, [int(v) for v in img_rect], target=target,
                                      removed_target=replace, slide_label=op.get("slide"))
    try:
        pic = slide.shapes.add_picture(image_path, int(img_rect[0]), int(img_rect[1]),
                                       width=int(img_rect[2]), height=int(img_rect[3]))
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError("picture insertion failed: %s" % exc) from exc
    if caption:
        _add_caption(slide, cap_rect, caption)
    if target is not None:
        if replace:
            try:
                slide.shapes._spTree.remove(target._element)
            except Exception:
                pass
        elif getattr(target, "has_text_frame", False) and getattr(target, "text_frame", None) is not None and target.text_frame.text.strip():
            pass
    touched_slides.add(_slide_part_name(slide))
    return {"image": image_path, "rect": img_rect, "caption": caption,
            "used_picture_placeholder": False, "warnings": warnings}


def _replace_image_op(prs: Any, op: dict[str, Any], workdir: Path, input_dir: Path | None,
                      touched_slides: set[str]) -> dict[str, Any]:
    slide = _slide(prs, op.get("slide"))
    image = op.get("image") or op.get("path")
    if not image:
        raise ValueError("replace_image requires image")
    image_path = BD._resolve_asset(str(image), workdir, workdir, input_dir)
    if not image_path:
        raise FileNotFoundError("image not found: %r" % image)
    target = _resolve_target(slide, op.get("target", "picture"))
    region = _rect(target)
    if not region:
        raise ValueError("target image shape has no geometry")
    caption = str(op.get("caption") or "").strip()
    is_ph = getattr(target, "is_placeholder", False) and P.ph_type_name(target) == "PICTURE"
    if is_ph:
        dims = BD._px_size(image_path)
        cap_h = BD._caption_height(caption, region[2]) if caption else 0
        if cap_h > region[3] * 0.45:
            cap_h = int(region[3] * 0.45)
        img_rect, cap_rect = BD._fit_rect(region, dims[0] if dims else 1, dims[1] if dims else 1, cap_h)
        target.left, target.top = int(img_rect[0]), int(img_rect[1])
        target.width, target.height = int(img_rect[2]), int(img_rect[3])
        target.insert_picture(image_path)
        if caption:
            _add_caption(slide, cap_rect, caption)
        touched_slides.add(_slide_part_name(slide))
        return {"image": image_path, "rect": img_rect, "used_picture_placeholder": True}
    # Remove the old shape and add a contained picture in the same rectangle.
    try:
        slide.shapes._spTree.remove(target._element)
    except Exception:
        pass
    dims = BD._px_size(image_path)
    cap_h = BD._caption_height(caption, region[2]) if caption else 0
    if cap_h > region[3] * 0.45:
        cap_h = int(region[3] * 0.45)
    img_rect, cap_rect = BD._fit_rect(region, dims[0] if dims else 1, dims[1] if dims else 1, cap_h)
    slide.shapes.add_picture(image_path, int(img_rect[0]), int(img_rect[1]),
                             width=int(img_rect[2]), height=int(img_rect[3]))
    if caption:
        _add_caption(slide, cap_rect, caption)
    touched_slides.add(_slide_part_name(slide))
    return {"image": image_path, "rect": img_rect}


def _apply_op(prs: Any, op: dict[str, Any], workdir: Path, input_dir: Path | None,
              outline_dir: Path, touched_slides: set[str], touched_notes: set[str],
              created_slides: set[str], created_notes: set[str], deleted_slides: set[str],
              report: dict[str, Any]) -> dict[str, Any]:
    kind = str(op.get("op") or "").strip()
    log: dict[str, Any] = {"op": kind, "status": "ok"}
    if op.get("slide") is not None:
        log["slide"] = op.get("slide")
    if kind in ("replace_text", "replace_bullets", "set_bullets", "append_bullets", "set_title",
                "set_notes", "find_replace"):
        _apply_text_op(prs, op, log, report, touched_slides, touched_notes)
        return log
    if kind == "delete_slide":
        slide = _slide(prs, op.get("slide"))
        path = _slide_part_name(slide)
        notes = _existing_notes_path(slide)
        _delete_slide(prs, int(op.get("slide")))
        deleted_slides.add(path)
        if notes:
            deleted_slides.add(notes)
        log["deleted_part"] = path
        return log
    if kind == "move_slide":
        _move_slide(prs, int(op.get("from")), int(op.get("to")))
        log.update({"from": op.get("from"), "to": op.get("to")})
        return log
    if kind == "duplicate_slide":
        new = _clone_slide(prs, int(op.get("slide")), report, created_slides, created_notes)
        log["new_part"] = _slide_part_name(new)
        return log
    if kind == "add_slide":
        _add_slide_from_op(prs, op, workdir, input_dir, outline_dir, created_slides, created_notes,
                           touched_notes, report, report.setdefault("warnings", []))
        log["new_part_marker"] = "created"
        return log
    if kind == "insert_image":
        res = _insert_image_op(prs, op, workdir, input_dir, touched_slides)
        log.update(res)
        for w in res.get("warnings") or []:
            report.setdefault("warnings", []).append(w)
        return log
    if kind == "replace_image":
        res = _replace_image_op(prs, op, workdir, input_dir, touched_slides)
        log.update(res)
        return log
    raise ValueError("unknown op: %r" % kind)


STRUCTURAL_NEW_PARTS = {
    "[Content_Types].xml",
    "_rels/.rels",
    "ppt/presentation.xml",
    "ppt/_rels/presentation.xml.rels",
    "ppt/presProps.xml",
    "ppt/viewProps.xml",
    "docProps/app.xml",
    "docProps/core.xml",
    "docProps/custom.xml",
}


def _use_new_parts(original_names: set[str], new_names: set[str], touched_slides: set[str],
                   created_slides: set[str], touched_notes: set[str], created_notes: set[str]) -> set[str]:
    use = set(STRUCTURAL_NEW_PARTS)
    use |= set(new_names) - original_names
    for p in list(touched_slides) + list(created_slides):
        use.add(p)
        use.add(_rels_path_for(p))
    for p in list(touched_notes) + list(created_notes):
        use.add(p)
        use.add(_rels_path_for(p))
    return use & new_names


def _merge_preserved_parts(original_path: str, new_path: str, out_path: str,
                           touched_slides: set[str], created_slides: set[str],
                           touched_notes: set[str], created_notes: set[str]) -> dict[str, Any]:
    """Merge original bytes for all unchanged parts; new bytes for changes."""
    info: dict[str, Any] = {"merged": False, "preserved_original_parts": [], "new_parts": []}
    with zipfile.ZipFile(original_path) as oz, zipfile.ZipFile(new_path) as nz:
        original_names = set(oz.namelist())
        new_names = set(nz.namelist())
        use_new = _use_new_parts(original_names, new_names, touched_slides, created_slides,
                                 touched_notes, created_notes)
        tmp_out = str(out_path) + ".merge.tmp"
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as outz:
            for name in nz.namelist():
                if name in original_names and name not in use_new:
                    data = oz.read(name)
                    info["preserved_original_parts"].append(name)
                else:
                    data = nz.read(name)
                    info["new_parts"].append(name)
                outz.writestr(name, data)
        os.replace(tmp_out, out_path)
        info["merged"] = True
        info["original_parts"] = len(original_names)
        info["new_parts_count"] = len(new_names)
    return info


def _xml_bytes(path: str, name: str) -> bytes | None:
    try:
        with zipfile.ZipFile(path) as z:
            return z.read(name)
    except Exception:
        return None


def _structural_slide_digest(xml_bytes: bytes) -> str:
    import hashlib
    from xml.etree import ElementTree as ET
    try:
        root = ET.fromstring(xml_bytes)
        for el in root.iter():
            for attr in list(el.attrib):
                if str(attr).startswith(REL_PREFIX):
                    el.attrib[attr] = "REL"
        canon = ET.canonicalize(ET.tostring(root, encoding="utf-8"), strip_text=True)
        return hashlib.sha256(canon.encode("utf-8")).hexdigest()
    except Exception:
        return "invalid"


def _preservation_report(original_path: str, final_path: str, original_ptx: Any, final_ptx: Any,
                         touched_slides: set[str], touched_notes: set[str],
                         created_slides: set[str], created_notes: set[str],
                         deleted_slides: set[str]) -> dict[str, Any]:
    # Slide parts known to python-pptx before and after.
    orig_parts = {_slide_part_name(s) for s in original_ptx.slides}
    final_slides = list(final_ptx.slides)
    final_parts = {_slide_part_name(s) for s in final_slides}
    untouched_expected = orig_parts - touched_slides - created_slides - deleted_slides
    # The source may have been reordered but this is set-based.
    untouched_expected &= orig_parts
    raw_matches = 0
    struct_matches = 0
    untouched_raw = 0
    orig_struct = {}
    for p in sorted(orig_parts):
        data = _xml_bytes(original_path, p)
        if data is None:
            continue
        orig_struct[p] = _structural_slide_digest(data)
    for p in sorted(final_parts):
        data = _xml_bytes(final_path, p)
        if data is None:
            continue
        # match against original by part name or digest (covers a possible rename)
        od = _xml_bytes(original_path, p)
        if od is not None and od == data:
            raw_matches += 1
        if _structural_slide_digest(data) in set(orig_struct.values()):
            struct_matches += 1
        if p in untouched_expected and od is not None and od == data:
            untouched_raw += 1
    res = {
        "source_slides": len(original_ptx.slides),
        "edited_slides": len(final_ptx.slides),
        "slides_identical_raw": raw_matches,
        "slides_identical_structural": struct_matches,
        "untouched_slides_expected": len(untouched_expected),
        "untouched_slides_raw_identical": untouched_raw,
        "untouched_slide_paths": sorted(untouched_expected),
        "touched_slide_paths": sorted(touched_slides),
        "touched_notes_paths": sorted(touched_notes),
        "created_slide_paths": sorted(created_slides),
        "created_notes_paths": sorted(created_notes),
        "deleted_slide_paths": sorted(deleted_slides),
    }
    try:
        before_raw = P.package_digests(original_path)
        after_raw = P.package_digests(final_path)
        before_can = P.package_canonical_digests(original_path)
        after_can = P.package_canonical_digests(final_path)
        def raw_ok(kind: str) -> bool:
            b = before_raw.get(kind, {})
            a = after_raw.get(kind, {})
            return all(a.get(k) == v for k, v in b.items())
        def can_ok(kind: str) -> bool:
            b = before_can.get(kind, {})
            a = after_can.get(kind, {})
            return all(a.get(k) == v for k, v in b.items())
        res.update({
            "masters_untouched_raw": raw_ok("masters"),
            "layouts_untouched_raw": raw_ok("layouts"),
            "themes_untouched_raw": raw_ok("themes"),
            "masters_untouched_canonical": can_ok("masters"),
            "layouts_untouched_canonical": can_ok("layouts"),
            "themes_untouched_canonical": can_ok("themes"),
        })
    except Exception as exc:  # noqa: BLE001
        res["package_preservation_error"] = str(exc)
    return res


def main() -> int:
    C.configure_stdio()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--deck", required=True, help="starting deck (.pptx), never modified")
    ap.add_argument("--ops", required=True, help="edit operations JSON")
    ap.add_argument("--out", required=True, help="output deck (.pptx)")
    ap.add_argument("--report", default=None)
    ap.add_argument("--workdir", default="/app/work")
    ap.add_argument("--input-dir", default=None)
    args = ap.parse_args()
    workdir = Path(args.workdir)
    workdir.mkdir(parents=True, exist_ok=True)
    report_path = Path(args.report) if args.report else workdir / "edit_report.json"
    src_path = Path(args.deck).resolve()
    out_path = Path(args.out).resolve()
    if not src_path.is_file():
        print(json.dumps({"status": "error", "reason": "starting deck not found: %s" % src_path}, ensure_ascii=False))
        return 2
    if src_path == out_path:
        print(json.dumps({"status": "error", "reason": "refusing to overwrite the source deck in place"}, ensure_ascii=False))
        return 2
    try:
        ops_doc = C.load_json(args.ops)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "error", "reason": "ops.json unreadable: %s" % exc}, ensure_ascii=False))
        return 2
    ops = ops_doc.get("ops") if isinstance(ops_doc, dict) else ops_doc
    if not isinstance(ops, list):
        ops = []
    report: dict[str, Any] = {
        "schema_version": "edit-report/v1",
        "generated_at": C.now_iso(),
        "deck": str(src_path),
        "output": str(out_path),
        "ops_total": len(ops),
        "ops_log": [],
        "warnings": [],
        "adaptations": [],
        "saved": False,
    }
    input_dir = Path(args.input_dir).resolve() if args.input_dir else None
    cp = workdir / "case-parsed.json"
    if input_dir is None and cp.is_file():
        try:
            raw_in = C.load_json(cp).get("input_dir")
            if raw_in:
                input_dir = Path(raw_in).resolve()
                if not input_dir.is_dir():
                    input_dir = None
        except Exception:
            pass
    outline_dir = workdir
    C.append_log(workdir, "edit_deck.py", sys.argv, "start", "edit started")
    try:
        prs = Presentation(str(src_path))
    except Exception as exc:  # noqa: BLE001
        report["warnings"].append("cannot open starting deck: %s" % exc)
        C.write_json(report_path, report)
        print(json.dumps({"status": "error", "reason": "cannot open starting deck: %s" % exc}, ensure_ascii=False))
        return 2
    # Snapshot of source state for preservation.
    orig_slide_parts = {_slide_part_name(s) for s in prs.slides}
    orig_analysis = None
    try:
        orig_analysis = P.analyze_pptx(str(src_path), detailed=False)
    except Exception:
        pass
    touched_slides: set[str] = set()
    touched_notes: set[str] = set()
    created_slides: set[str] = set()
    created_notes: set[str] = set()
    deleted_slides: set[str] = set()
    failed = None
    for i, op in enumerate(ops, 1):
        if not isinstance(op, dict):
            failed = "op %d is not an object" % i
            report["ops_log"].append({"index": i, "status": "failed", "error": failed})
            break
        try:
            log = _apply_op(prs, op, workdir, input_dir, outline_dir, touched_slides, touched_notes,
                            created_slides, created_notes, deleted_slides, report)
            log["index"] = i
            report["ops_log"].append(log)
        except Exception as exc:  # noqa: BLE001
            failed = "op %d (%s) failed: %s" % (i, op.get("op"), exc)
            report["ops_log"].append({"index": i, "op": op.get("op"), "status": "failed", "error": str(exc)})
            break
    if failed:
        report["saved"] = False
        report["error"] = failed
        C.write_json(report_path, report)
        C.append_log(workdir, "edit_deck.py", sys.argv, "error", failed)
        print(json.dumps({"status": "error", "reason": failed, "report": str(report_path.resolve())}, ensure_ascii=False, indent=2))
        return 1
    out_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = str(out_path) + ".pptx.tmp"
    try:
        prs.save(temp_path)
        merge_info = _merge_preserved_parts(str(src_path), temp_path, str(out_path),
                                            touched_slides, created_slides, touched_notes, created_notes)
        try:
            final_prs = Presentation(str(out_path))
        except Exception:
            # If the raw merge cannot be opened, fall back to the python-pptx save.
            shutil.copyfile(temp_path, out_path)
            merge_info = {"merged": False, "warning": "merged package failed to reopen; used python-pptx output"}
            final_prs = Presentation(str(out_path))
            report["warnings"].append(merge_info["warning"])
        try:
            os.remove(temp_path)
        except OSError:
            pass
        final_analysis = None
        try:
            final_analysis = P.analyze_pptx(str(out_path), detailed=False)
        except Exception:
            pass
        pres = _preservation_report(str(src_path), str(out_path), Presentation(str(src_path)),
                                    final_prs, touched_slides, touched_notes, created_slides,
                                    created_notes, deleted_slides)
        report.update({
            "saved": True,
            "slide_count_before": len(orig_slide_parts),
            "slide_count_after": len(final_prs.slides),
            "merge": merge_info,
            "preservation": pres,
            "touched_slides": sorted(touched_slides),
            "touched_notes": sorted(touched_notes),
            "created_slides": sorted(created_slides),
            "created_notes": sorted(created_notes),
            "deleted_slides": sorted(deleted_slides),
        })
        if orig_analysis is not None and final_analysis is not None:
            report["version_diff"] = {
                "before_titles": [s.get("title") for s in orig_analysis.get("slides", [])],
                "after_titles": [s.get("title") for s in final_analysis.get("slides", [])],
                "before_slide_count": orig_analysis.get("slide_count"),
                "after_slide_count": final_analysis.get("slide_count"),
                "touched_slides": sorted(touched_slides),
                "created_slides": sorted(created_slides),
                "deleted_slides": sorted(deleted_slides),
                "notes_touched": sorted(touched_notes),
            }
        C.write_json(report_path, report)
        C.write_json(workdir / "version_diff.json", report.get("version_diff") or {})
        C.append_log(workdir, "edit_deck.py", sys.argv, "ok", "edited deck",
                     {"out": str(out_path), "slides": len(final_prs.slides)})
        summary = {
            "status": "ok", "out": str(out_path), "ops_total": len(ops),
            "ops_applied": len(report["ops_log"]),
            "slide_count_before": report.get("slide_count_before"),
            "slide_count_after": report.get("slide_count_after"),
            "preservation": report.get("preservation"),
            "warnings": report.get("warnings"),
            "report": str(report_path.resolve()),
            "version_diff": str((workdir / "version_diff.json").resolve()),
        }
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:  # noqa: BLE001
        report["saved"] = False
        report["error"] = str(exc)
        C.write_json(report_path, report)
        C.append_log(workdir, "edit_deck.py", sys.argv, "error", str(exc))
        print(json.dumps({"status": "error", "reason": str(exc), "report": str(report_path.resolve())}, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
