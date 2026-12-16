#!/usr/bin/env python3
"""Office/PowerPoint helpers shared by intake, build, inspect and verify.

python-pptx is optional at import time.  Pure-zip helpers (slide count, theme,
declared fonts, package digests, XML layout fallback) work without it.
"""
from __future__ import annotations

import copy
import hashlib
import math
import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

try:  # python-pptx is available in the normal scientific-python runtime
    from pptx import Presentation  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore
    from pptx.util import Emu, Inches  # type: ignore
    PPTX_OK = True
except Exception:  # pragma: no cover - fallback path
    Presentation = None  # type: ignore
    qn = None  # type: ignore
    Emu = None  # type: ignore
    Inches = None  # type: ignore
    PPTX_OK = False

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
TITLE_TYPES = ("TITLE", "CENTER_TITLE")
SUBTITLE_TYPES = ("SUBTITLE",)
BODY_TYPES = ("BODY", "OBJECT")
CHROME_TYPES = ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")
PICTURE_TYPES = ("PICTURE",)
EMU_PER_INCH = 914400
EMU_PER_PT = 12700


def emu_to_in(value: Any) -> float | None:
    try:
        return round(float(value) / EMU_PER_INCH, 4)
    except Exception:
        return None


def ph_type_name(ph: Any) -> str:
    try:
        raw = str(ph.placeholder_format.type)
        return raw.split()[0].split(".")[-1].upper()
    except Exception:
        return "UNKNOWN"


def placeholder_kind(ph_type: str) -> str:
    t = (ph_type or "").upper()
    if t in TITLE_TYPES:
        return "title"
    if t in SUBTITLE_TYPES:
        return "subtitle"
    if t in BODY_TYPES:
        return "body"
    if t in PICTURE_TYPES:
        return "picture"
    if t in ("TABLE", "CHART"):
        return t.lower()
    if t == "DATE":
        return "date"
    if t == "FOOTER":
        return "footer"
    if t == "SLIDE_NUMBER":
        return "slide_number"
    return "other"


def find_placeholder(container: Any, kind: str):
    """Return a placeholder of a semantic kind, or None."""
    if container is None or not hasattr(container, "placeholders"):
        return None
    for ph in container.placeholders:
        t = ph_type_name(ph)
        if kind == "title" and t in TITLE_TYPES:
            return ph
        if kind == "subtitle" and t in SUBTITLE_TYPES:
            return ph
        if kind == "body" and t in BODY_TYPES:
            return ph
        if kind == "picture" and t in PICTURE_TYPES:
            return ph
        if kind in ("table", "chart") and t == kind.upper():
            return ph
        if kind == "any" and t not in CHROME_TYPES:
            return ph
    return None


def find_placeholders(container: Any, kind: str) -> list[Any]:
    if container is None or not hasattr(container, "placeholders"):
        return []
    out = []
    for ph in container.placeholders:
        t = ph_type_name(ph)
        if kind == "title" and t in TITLE_TYPES:
            out.append(ph)
        elif kind == "subtitle" and t in SUBTITLE_TYPES:
            out.append(ph)
        elif kind == "body" and t in BODY_TYPES:
            out.append(ph)
        elif kind == "picture" and t in PICTURE_TYPES:
            out.append(ph)
    return out


def ensure_placeholder(slide: Any, kind: str):
    """Find a slide-level placeholder; clone it from the layout if missing.

    Writing text into a layout placeholder does not make it appear on the
    slide.  A slide-level clone is mandatory.
    """
    ph = find_placeholder(slide, kind)
    if ph is not None:
        return ph, "slide"
    lph = find_placeholder(slide.slide_layout, kind)
    if lph is None:
        return None, "absent"
    try:
        el = copy.deepcopy(lph._element)
        # Give the cloned shape a unique id.
        ids = set()
        for shape in slide.shapes:
            try:
                ids.add(int(shape.shape_id))
            except Exception:
                pass
        nv = el.find(qn("p:nvSpPr")) if qn is not None else None
        if nv is not None:
            c = nv.find(qn("p:cNvPr"))
            if c is not None:
                c.set("id", str(max(ids or {1}) + 1))
        slide.shapes._spTree.append(el)
        cloned = find_placeholder(slide, kind)
        return cloned, "cloned-from-layout"
    except Exception:
        return None, "clone-failed"


def capture_text_format(tf: Any) -> dict[str, Any]:
    fmt: dict[str, Any] = {}
    try:
        if not tf.paragraphs:
            return fmt
        p0 = tf.paragraphs[0]._p
        pPr = p0.find(qn("a:pPr")) if qn is not None else None
        if pPr is not None:
            fmt["pPr"] = copy.deepcopy(pPr)
        rPr = None
        if tf.paragraphs[0].runs:
            rPr = tf.paragraphs[0].runs[0]._r.find(qn("a:rPr")) if qn is not None else None
        if rPr is None:
            rPr = p0.find(qn("a:endParaRPr")) if qn is not None else None
        if rPr is not None:
            fmt["rPr"] = copy.deepcopy(rPr)
    except Exception:
        pass
    return fmt


def set_text_preserving_format(tf: Any, blocks: list[tuple[str, int]]) -> Any:
    """Rewrite a text frame, reusing the template's first paragraph/run format."""
    fmt = capture_text_format(tf)
    tf.clear()
    for i, (text, level) in enumerate(blocks):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        safe = str(text).replace("\r", " ").replace("\n", " ").strip()
        p.text = safe
        try:
            if fmt.get("pPr") is not None and qn is not None:
                old = p._p.find(qn("a:pPr"))
                if old is not None:
                    p._p.remove(old)
                p._p.insert(0, copy.deepcopy(fmt["pPr"]))
            p.level = max(0, min(8, int(level or 0)))
            if fmt.get("rPr") is not None and p.runs and qn is not None:
                r = p.runs[0]._r
                old = r.find(qn("a:rPr"))
                if old is not None:
                    r.remove(old)
                r.insert(0, copy.deepcopy(fmt["rPr"]))
        except Exception:
            pass
    return tf


def set_body_bullets(ph: Any, bullets: list[Any]) -> Any:
    blocks: list[tuple[str, int]] = []
    for b in bullets or []:
        if isinstance(b, str):
            text, level = b, 0
        elif isinstance(b, dict):
            text = b.get("text") or b.get("content") or b.get("bullet") or ""
            level = b.get("level", 0) or 0
        else:
            text, level = str(b), 0
        if str(text).strip():
            blocks.append((str(text), int(level or 0)))
    return set_text_preserving_format(ph.text_frame, blocks)


def set_notes(slide: Any, text: str) -> bool:
    try:
        if text is None:
            return False
        slide.notes_slide.notes_text_frame.text = str(text)
        return True
    except Exception:
        return False


def shape_text(shape: Any, limit: int | None = None) -> str:
    try:
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            t = shape.text_frame.text
        elif getattr(shape, "has_table", False) and shape.has_table:
            rows = []
            for row in shape.table.rows:
                rows.append(" | ".join(cell.text for cell in row.cells))
            t = "\n".join(rows)
        else:
            t = ""
    except Exception:
        t = ""
    if limit is not None and len(t) > limit:
        t = t[:limit] + "…"
    return t


def shape_is_picture(shape: Any) -> bool:
    try:
        tag = str(shape._element.tag)
        if tag.endswith("}pic") or tag.endswith(":pic"):
            return True
    except Exception:
        pass
    try:
        return str(shape.shape_type) == "PICTURE (13)"
    except Exception:
        return False


def shape_kind(shape: Any) -> str:
    try:
        if getattr(shape, "is_placeholder", False):
            kind = placeholder_kind(ph_type_name(shape))
            if shape_is_picture(shape):
                return "picture-in-placeholder"
            return "placeholder:" + kind
        if getattr(shape, "has_table", False) and shape.has_table:
            return "table"
        if getattr(shape, "has_chart", False) and shape.has_chart:
            return "chart"
        if shape_is_picture(shape):
            return "picture"
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            return "text_box"
        if str(getattr(shape, "shape_type", "")).startswith("GROUP"):
            return "group"
        return "shape"
    except Exception:
        return "shape"


def layout_placeholder_info(layout: Any) -> list[dict[str, Any]]:
    out = []
    for ph in layout.placeholders:
        t = ph_type_name(ph)
        geo = None
        try:
            if ph.left is not None and ph.top is not None and ph.width is not None and ph.height is not None:
                geo = [emu_to_in(ph.left), emu_to_in(ph.top), emu_to_in(ph.width), emu_to_in(ph.height)]
        except Exception:
            geo = None
        out.append({
            "idx": getattr(ph.placeholder_format, "idx", None),
            "type": t,
            "kind": placeholder_kind(t),
            "name": getattr(ph, "name", ""),
            "geometry_in": geo,
        })
    return out


def suggested_layout_roles(layout: Any) -> list[str]:
    name = (getattr(layout, "name", "") or "").lower()
    types = [ph_type_name(ph) for ph in layout.placeholders]
    has_title = any(t in TITLE_TYPES for t in types)
    has_subtitle = any(t in SUBTITLE_TYPES for t in types)
    bodies = sum(1 for t in types if t in BODY_TYPES)
    has_picture = any(t in PICTURE_TYPES for t in types)
    roles: list[str] = []
    if any(k in name for k in ("title slide", "cover", "封面", "标题幻灯片")):
        roles.append("title")
    if any(k in name for k in ("section", "章节", "过渡")):
        roles.append("section")
    if any(k in name for k in ("closing", "ending", "thank", "致谢", "结尾")):
        roles.append("closing")
    if any(k in name for k in ("two content", "comparison", "two column", "two-column", "两栏", "对比")):
        roles.append("two_column")
    if has_picture or any(k in name for k in ("picture", "image", "图片", "图像", "figure")):
        roles.append("figure")
    if has_title and bodies >= 2:
        roles.append("two_column")
    if has_title and bodies >= 1:
        roles.append("content")
        roles.append("backup")
    if has_title and bodies == 0:
        roles.append("section")
        roles.append("title_only")
    if has_subtitle:
        roles.append("title")
    if not has_title and not bodies and not has_picture:
        roles.append("blank")
    # Preserve order, de-duplicate.
    seen = set()
    out = []
    for r in roles:
        if r not in seen:
            seen.add(r)
            out.append(r)
    return out


def _theme_from_zip(path: str | Path) -> dict[str, Any]:
    out: dict[str, Any] = {"themes": []}
    try:
        with zipfile.ZipFile(path) as z:
            names = sorted(n for n in z.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
            for name in names:
                try:
                    root = ET.fromstring(z.read(name))
                except Exception:
                    continue
                cs = root.find(".//a:clrScheme", NS)
                colors = {}
                if cs is not None:
                    for child in list(cs):
                        tag = child.tag.split("}")[-1]
                        val = None
                        for el in list(child):
                            t = el.tag.split("}")[-1]
                            if t == "srgbClr":
                                val = el.get("val")
                            elif t == "sysClr":
                                val = el.get("lastClr") or el.get("val")
                        colors[tag] = val
                fonts = {}
                fs = root.find(".//a:fontScheme", NS)
                if fs is not None:
                    for which in ("majorFont", "minorFont"):
                        node = fs.find("a:" + which, NS)
                        if node is None:
                            continue
                        for script in ("latin", "ea", "cs"):
                            el = node.find("a:" + script, NS)
                            fonts[which + "_" + script] = el.get("typeface") if el is not None else None
                out["themes"].append({"part": name, "name": root.get("name"),
                                      "colors": colors, "fonts": fonts})
    except Exception as exc:
        out["error"] = str(exc)
    if out["themes"]:
        out.update(out["themes"][0])
    return out


def declared_fonts_from_zip(path: str | Path) -> list[str]:
    fonts: set[str] = set()
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if not (name.startswith("ppt/slides/") or name.startswith("ppt/slideLayouts/") or
                        name.startswith("ppt/slideMasters/") or name.startswith("ppt/theme/") or
                        name.startswith("ppt/notesSlides/") or name.startswith("ppt/notesMasters/")):
                    continue
                if not name.endswith(".xml"):
                    continue
                try:
                    root = ET.fromstring(z.read(name))
                except Exception:
                    continue
                for el in root.iter():
                    tag = el.tag.split("}")[-1]
                    if tag in ("latin", "ea", "cs", "sym"):
                        tf = el.get("typeface")
                        if tf and not tf.startswith("+"):
                            fonts.add(tf)
    except Exception:
        pass
    return sorted(fonts)


def package_digests(path: str | Path) -> dict[str, Any]:
    """SHA-256 for masters/layouts/themes, used by preservation checks."""
    out: dict[str, Any] = {"masters": {}, "layouts": {}, "themes": {}, "notesMasters": {}}
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if not name.endswith(".xml"):
                    continue
                if name.startswith("ppt/slideMasters/slideMaster"):
                    out["masters"][name] = hashlib.sha256(z.read(name)).hexdigest()
                elif name.startswith("ppt/slideLayouts/slideLayout"):
                    out["layouts"][name] = hashlib.sha256(z.read(name)).hexdigest()
                elif name.startswith("ppt/theme/theme"):
                    out["themes"][name] = hashlib.sha256(z.read(name)).hexdigest()
                elif name.startswith("ppt/notesMasters/notesMaster"):
                    out["notesMasters"][name] = hashlib.sha256(z.read(name)).hexdigest()
    except Exception:
        pass
    return out


def package_canonical_digests(path: str | Path) -> dict[str, Any]:
    """Canonical-XML digest for masters/layouts/themes (serializer-tolerant)."""
    out: dict[str, Any] = {"masters": {}, "layouts": {}, "themes": {}, "notesMasters": {}}
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if not name.endswith(".xml"):
                    continue
                bucket = None
                if name.startswith("ppt/slideMasters/slideMaster"):
                    bucket = "masters"
                elif name.startswith("ppt/slideLayouts/slideLayout"):
                    bucket = "layouts"
                elif name.startswith("ppt/theme/theme"):
                    bucket = "themes"
                elif name.startswith("ppt/notesMasters/notesMaster"):
                    bucket = "notesMasters"
                if bucket is None:
                    continue
                data = z.read(name)
                try:
                    canon = ET.canonicalize(data.decode("utf-8", errors="replace"), strip_text=True)
                    out[bucket][name] = hashlib.sha256(canon.encode("utf-8")).hexdigest()
                except Exception:
                    out[bucket][name] = hashlib.sha256(data).hexdigest()
    except Exception:
        pass
    return out


def image_dimensions(path: str | Path) -> tuple[int, int] | None:
    """Return (width, height) in pixels using PIL or a tiny stdlib fallback."""
    try:
        from PIL import Image  # type: ignore
        with Image.open(path) as im:
            return int(im.width), int(im.height)
    except Exception:
        pass
    try:
        raw = Path(path).read_bytes()[:262144]
        if raw[:8] == b"\x89PNG\r\n\x1a\n" and len(raw) >= 24:
            return int.from_bytes(raw[16:20], "big"), int.from_bytes(raw[20:24], "big")
        if raw[:2] == b"\xff\xd8":
            i = 2
            while i + 9 < len(raw):
                if raw[i] != 0xFF:
                    i += 1
                    continue
                marker = raw[i + 1]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h = int.from_bytes(raw[i + 5:i + 7], "big")
                    w = int.from_bytes(raw[i + 7:i + 9], "big")
                    return w, h
                if marker in (0xD8, 0xD9):
                    i += 2
                    continue
                seglen = int.from_bytes(raw[i + 2:i + 4], "big")
                i += 2 + max(seglen, 2)
    except Exception:
        pass
    return None


def count_slides_zip(path: str | Path) -> int:
    try:
        with zipfile.ZipFile(path) as z:
            if "ppt/presentation.xml" in z.namelist():
                root = ET.fromstring(z.read("ppt/presentation.xml"))
                lst = root.find("p:sldIdLst", NS)
                if lst is not None:
                    return len(list(lst))
            return len([n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")])
    except Exception:
        return 0


def _zip_layouts(path: str | Path) -> list[dict[str, Any]]:
    layouts = []
    try:
        with zipfile.ZipFile(path) as z:
            names = sorted(n for n in z.namelist() if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml"))
            for i, name in enumerate(names, 1):
                try:
                    root = ET.fromstring(z.read(name))
                except Exception:
                    continue
                cs = root.find("p:cSld", NS)
                lname = cs.get("name") if cs is not None else ""
                phs = []
                for sp in root.findall(".//p:sp", NS):
                    ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                    if ph is None:
                        continue
                    phs.append({
                        "idx": ph.get("idx"),
                        "type": (ph.get("type") or "obj").upper(),
                        "kind": placeholder_kind((ph.get("type") or "obj").upper()),
                    })
                ltype = {"title": False, "picture": False, "bodies": 0}
                types = [p["type"] for p in phs]
                if any(t in TITLE_TYPES for t in types):
                    ltype["title"] = True
                if any(t in PICTURE_TYPES for t in types):
                    ltype["picture"] = True
                ltype["bodies"] = sum(1 for t in types if t in BODY_TYPES)
                roles = []
                ln = (lname or "").lower()
                if "title slide" in ln or "cover" in ln or "封面" in ln:
                    roles.append("title")
                if "section" in ln or "章节" in ln:
                    roles.append("section")
                if "two content" in ln or "comparison" in ln or "two column" in ln:
                    roles.append("two_column")
                if ltype["picture"]:
                    roles.append("figure")
                if ltype["title"] and ltype["bodies"] >= 1:
                    roles += ["content", "backup"]
                if ltype["title"] and ltype["bodies"] == 0:
                    roles += ["section", "title_only"]
                if not ltype["title"] and ltype["bodies"] == 0 and not ltype["picture"]:
                    roles.append("blank")
                layouts.append({"index": i, "name": lname, "part": name,
                                "placeholders": phs, "suggested_roles": list(dict.fromkeys(roles))})
    except Exception:
        pass
    return layouts


def analyze_pptx(path: str, detailed: bool = False) -> dict[str, Any]:
    """Return a JSON-safe description of a presentation/template."""
    p = str(Path(path).resolve())
    out: dict[str, Any] = {
        "path": p,
        "sha256": hashlib.sha256(Path(p).read_bytes()).hexdigest() if Path(p).is_file() else None,
        "python_pptx": PPTX_OK,
        "slide_count": count_slides_zip(p),
        "theme": _theme_from_zip(p),
        "declared_fonts": declared_fonts_from_zip(p),
        "package_digests": package_digests(p),
        "layouts": [],
        "masters": [],
        "slides": [],
        "warnings": [],
    }
    if not PPTX_OK:
        out["warnings"].append("python-pptx is not installed; layout analysis is the XML fallback only")
        out["layouts"] = _zip_layouts(p)
        return out
    try:
        prs = Presentation(p)
    except Exception as exc:
        out["warnings"].append("python-pptx could not open presentation: %s" % exc)
        out["layouts"] = _zip_layouts(p)
        return out
    try:
        out["slide_size"] = {
            "width_emu": int(prs.slide_width), "height_emu": int(prs.slide_height),
            "width_in": emu_to_in(prs.slide_width), "height_in": emu_to_in(prs.slide_height),
            "aspect": round(float(prs.slide_width) / float(prs.slide_height), 4) if prs.slide_height else None,
        }
    except Exception:
        out["slide_size"] = None
    master_list = list(prs.slide_masters)
    layout_index = 0
    for mi, master in enumerate(master_list, 1):
        mname = getattr(master, "name", "") or ("master-%d" % mi)
        layouts_info = []
        for layout in master.slide_layouts:
            layout_index += 1
            info = {
                "index": layout_index,
                "master_index": mi,
                "master_name": mname,
                "name": getattr(layout, "name", ""),
                "placeholders": layout_placeholder_info(layout),
                "suggested_roles": suggested_layout_roles(layout),
            }
            out["layouts"].append(info)
            layouts_info.append({"index": layout_index, "name": info["name"]})
        out["masters"].append({"index": mi, "name": mname, "layouts": layouts_info})
    for si, slide in enumerate(prs.slides, 1):
        shapes_info = []
        for sh in slide.shapes:
            info = {
                "name": getattr(sh, "name", ""),
                "shape_id": getattr(sh, "shape_id", None),
                "kind": shape_kind(sh),
                "placeholder_type": ph_type_name(sh) if getattr(sh, "is_placeholder", False) else None,
                "placeholder_idx": (getattr(sh.placeholder_format, "idx", None)
                                    if getattr(sh, "is_placeholder", False) else None),
                "text": shape_text(sh, None if detailed else 300),
                "geometry_in": None,
            }
            try:
                if sh.left is not None and sh.top is not None and sh.width is not None and sh.height is not None:
                    info["geometry_in"] = [emu_to_in(sh.left), emu_to_in(sh.top),
                                           emu_to_in(sh.width), emu_to_in(sh.height)]
            except Exception:
                pass
            shapes_info.append(info)
        try:
            notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            notes = ""
        title = ""
        tph = find_placeholder(slide, "title")
        if tph is not None:
            title = shape_text(tph, 300)
        if not title:
            for si_info in shapes_info:
                if si_info["text"].strip():
                    title = si_info["text"].strip()[:120]
                    break
        slide_info = {
            "index": si,
            "layout": getattr(slide.slide_layout, "name", ""),
            "title": title,
            "shape_count": len(shapes_info),
            "shapes": shapes_info,
            "notes": notes if detailed else notes[:400],
            "has_notes": bool(notes.strip()),
        }
        out["slides"].append(slide_info)
    out["slide_count"] = len(out["slides"])
    return out


def dump_pptx_json(path: str, out: str, detailed: bool = True) -> dict[str, Any]:
    import json
    data = analyze_pptx(path, detailed=detailed)
    p = Path(out)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return data


# ---------------------------------------------------------------------------
# Template text-style ladders and chrome (footer / slide number) helpers
# ---------------------------------------------------------------------------
def _style_levels(style_el: Any) -> dict[str, float]:
    """Extract {level: pt} from an a:lstStyle / p:titleStyle element."""
    out: dict[str, float] = {}
    if style_el is None or qn is None:
        return out
    for lvl in range(1, 10):
        node = style_el.find(qn("a:lvl%dpPr" % lvl))
        if node is None:
            continue
        defr = node.find(qn("a:defRPr"))
        if defr is None:
            continue
        sz = defr.get("sz")
        if sz:
            try:
                out[str(lvl)] = round(int(sz) / 100.0, 2)
            except Exception:
                pass
    return out


def _placeholder_style_category(typ: str) -> str:
    t = (typ or "").upper()
    if t in TITLE_TYPES:
        return "title"
    if t in BODY_TYPES or t in SUBTITLE_TYPES:
        return "body"
    return "other"


def master_text_styles(prs: Any) -> dict[str, Any]:
    """Return type-style ladders from every slide master (primary first)."""
    out: dict[str, Any] = {"masters": [], "primary": {}}
    if prs is None or qn is None:
        return out
    for mi, master in enumerate(prs.slide_masters, 1):
        styles: dict[str, dict[str, float]] = {"title": {}, "body": {}, "other": {}}
        try:
            tx = master._element.find(qn("p:txStyles"))
        except Exception:
            tx = None
        if tx is not None:
            for xml_key, cat in (("titleStyle", "title"), ("bodyStyle", "body"),
                                 ("otherStyle", "other")):
                node = tx.find(qn("p:" + xml_key))
                if node is not None:
                    styles[cat] = _style_levels(node)
        out["masters"].append({
            "index": mi, "name": getattr(master, "name", ""),
            "title": styles["title"], "body": styles["body"], "other": styles["other"],
        })
        if mi == 1:
            out["primary"] = styles
    return out


def layout_placeholder_style(ph: Any, primary_styles: dict[str, dict[str, float]] | None = None) -> dict[str, Any]:
    """Effective level sizes for one layout placeholder (layout override -> master)."""
    typ = ph_type_name(ph)
    cat = _placeholder_style_category(typ)
    primary = primary_styles or {}
    master_levels = dict(primary.get(cat, {}) or {})
    layout_levels: dict[str, float] = {}
    try:
        txb = ph._element.find(qn("p:txBody"))
        if txb is not None:
            lst = txb.find(qn("a:lstStyle"))
            layout_levels = _style_levels(lst)
    except Exception:
        layout_levels = {}
    merged = dict(master_levels)
    merged.update(layout_levels)
    return {
        "type": typ,
        "kind": placeholder_kind(typ),
        "style_category": cat,
        "layout_levels_pt": layout_levels,
        "master_levels_pt": master_levels,
        "effective_levels_pt": merged,
        "base_pt": merged.get("1"),
    }


def template_text_styles(prs: Any) -> dict[str, Any]:
    """Master ladders plus per-layout placeholder effective sizes and sample runs."""
    masters = master_text_styles(prs)
    primary = masters.get("primary", {})
    layouts: list[dict[str, Any]] = []
    observed: dict[str, list[float]] = {}
    if prs is not None:
        for li, layout in enumerate(prs.slide_layouts, 1):
            phs = []
            for ph in layout.placeholders:
                info = layout_placeholder_style(ph, primary)
                info.update({
                    "idx": getattr(ph.placeholder_format, "idx", None),
                    "name": getattr(ph, "name", ""),
                })
                phs.append(info)
            layouts.append({"index": li, "name": getattr(layout, "name", ""), "placeholders": phs})
        for slide in prs.slides:
            for sh in slide.shapes:
                if not getattr(sh, "has_text_frame", False) or not sh.has_text_frame:
                    continue
                kind = shape_kind(sh)
                for p in sh.text_frame.paragraphs:
                    for run in p.runs:
                        try:
                            sz = run.font.size.pt if run.font.size is not None else None
                        except Exception:
                            sz = None
                        if sz:
                            observed.setdefault(kind, []).append(round(float(sz), 2))
    for kind, vals in observed.items():
        vals.sort()
    return {"masters": masters.get("masters", []), "primary": primary,
            "layouts": layouts, "observed_sample_font_sizes_pt": observed}


def chrome_summary(prs: Any) -> dict[str, Any]:
    def counts(container: Any) -> dict[str, int]:
        c = {"footer": 0, "date": 0, "slide_number": 0}
        try:
            iterable = container.placeholders
        except Exception:
            iterable = []
        for ph in iterable:
            k = placeholder_kind(ph_type_name(ph))
            if k in c:
                c[k] += 1
        return c
    layouts = []
    if prs is not None:
        for layout in prs.slide_layouts:
            layouts.append({"layout": getattr(layout, "name", ""), **counts(layout)})
    slides = []
    if prs is not None:
        for i, slide in enumerate(prs.slides, 1):
            slides.append({"slide": i, **counts(slide)})
    return {
        "layouts_with_footer": [x["layout"] for x in layouts if x["footer"]],
        "layouts_with_slide_number": [x["layout"] for x in layouts if x["slide_number"]],
        "layouts_with_date": [x["layout"] for x in layouts if x["date"]],
        "layout_chrome": layouts,
        "slide_chrome": slides,
        "sample_slides_with_footer": sum(1 for x in slides if x["footer"]),
        "sample_slides_with_slide_number": sum(1 for x in slides if x["slide_number"]),
    }


# ---------------------------------------------------------------------------
# CJK-aware text-height estimation (used by the builder ladder and check_deck)
# ---------------------------------------------------------------------------
def char_em_width(ch: str) -> float:
    if not ch or ch in " \t":
        return 0.30
    code = ord(ch)
    if code >= 0x2E80 or 0xFF00 <= code <= 0xFFEF:
        return 1.0
    if ch in "ilI.,;:'|!":
        return 0.28
    if ch in "mwMW@":
        return 0.90
    if ch.isdigit() or ch.isupper():
        return 0.68
    # Conservative average for Latin sans/serif faces such as Verdana/Georgia;
    # the previous 0.52 under-estimated real wrapping and let body text clip.
    return 0.62


def text_em_width(text: str, *, bold: bool = False) -> float:
    factor = 1.04 if bold else 1.0
    return sum(char_em_width(ch) for ch in str(text or "")) * factor


def _length_pt(value: Any, default: float = 0.0) -> float:
    try:
        if value is None:
            return default
        return float(value.pt)
    except Exception:
        return default


def _estimate_wrap_lines(text: str, size_pt: float, line_width_pt: float) -> int:
    """Word/CJK-aware greedy line count for a paragraph.

    Continuous character-count approximations underestimate real PPT wrapping
    because PowerPoint cannot break Latin words at arbitrary characters.  This
    greedy wrapper uses word tokens (and individual CJK characters), matching
    the observed slide behavior closely while remaining dependency-free.
    """
    if not text or not text.strip():
        return 1
    tokens = re.findall(r"\s+|[\u2e80-\u9fff]|[^\s\u2e80-\u9fff]+", text)
    line_w = max(1.0, float(line_width_pt))
    lines = 1
    current = 0.0
    pending_space = 0.0
    for tok in tokens:
        w = text_em_width(tok) * size_pt
        if tok.isspace():
            if current > 0:
                pending_space = w
            continue
        if current > 0 and current + pending_space + w > line_w:
            lines += 1
            current = w
            pending_space = 0.0
        else:
            current += pending_space + w
            pending_space = 0.0
        while current > line_w:
            lines += 1
            current -= line_w
    return max(1, lines)


def estimate_text_frame_height(tf: Any, width_emu: int, *,
                                base_size_pt: float = 18.0,
                                level_sizes: dict[str, float] | None = None,
                                bullet_indent_pt: float = 0.0,
                                ) -> dict[str, Any]:
    """Estimate required text height in EMU for a text frame at a given width.

    The estimate is deliberately conservative (CJK = 1 em, Latin ~0.52 em,
    wrap inefficiency 1.06, 1.2 line height) and is only a proxy for rendered
    height.  It is used to drive the readable-size ladder and the independent
    audit; the rendered PDF must still be inspected.
    """
    level_sizes = level_sizes or {}
    if tf is None:
        return {"required_emu": 0, "available_emu": None, "ratio": 0.0, "lines": 0,
                "paragraphs": [], "base_size_pt": base_size_pt}
    try:
        width_pt = max(1.0, float(width_emu) / float(EMU_PER_PT))
    except Exception:
        width_pt = 1.0
    left_in = _length_pt(tf.margin_left, 0.10 * 72.0)
    right_in = _length_pt(tf.margin_right, 0.10 * 72.0)
    top_pt = _length_pt(tf.margin_top, 0.05 * 72.0)
    bottom_pt = _length_pt(tf.margin_bottom, 0.05 * 72.0)
    total_pt = top_pt + bottom_pt
    total_lines = 0
    paras: list[dict[str, Any]] = []
    for p in tf.paragraphs:
        text = p.text or ""
        # A blank paragraph still consumes a line of vertical space.
        level = int(getattr(p, "level", 0) or 0)
        default_sz = float(level_sizes.get(str(level + 1), base_size_pt) or base_size_pt)
        run_sizes = []
        weighted = 0.0
        bold_any = False
        for r in p.runs:
            t = r.text or ""
            sz = None
            try:
                sz = r.font.size.pt if r.font.size is not None else None
            except Exception:
                sz = None
            eff = float(sz) if sz else default_sz
            run_sizes.append(eff)
            bold_any = bold_any or bool(getattr(r.font, "bold", False))
            weighted += text_em_width(t, bold=bool(getattr(r.font, "bold", False))) * eff
        if not run_sizes:
            weighted = text_em_width(text) * default_sz
            run_sizes = [default_sz]
        size_pt = max(run_sizes) if run_sizes else default_sz
        line_w = max(1.0, width_pt - left_in - right_in
                     - level * 0.25 * 72.0 - float(bullet_indent_pt or 0.0))
        lines = _estimate_wrap_lines(text, size_pt, line_w * 0.98) if text.strip() else 1
        space_before = _length_pt(getattr(p, "space_before", None), 0.0)
        space_after = _length_pt(getattr(p, "space_after", None), 0.0)
        h_pt = lines * size_pt * 1.2 + space_before + space_after
        total_pt += h_pt
        total_lines += lines
        paras.append({
            "text": text[:80], "level": level, "size_pt": round(size_pt, 2),
            "lines": lines, "height_pt": round(h_pt, 2),
            "space_before_pt": round(space_before, 2),
            "space_after_pt": round(space_after, 2),
        })
    return {
        "required_emu": int(total_pt * EMU_PER_PT),
        "required_pt": round(total_pt, 2),
        "lines": total_lines,
        "paragraphs": paras,
        "base_size_pt": base_size_pt,
        "level_sizes": dict(level_sizes),
        "width_emu": int(width_emu),
    }


def estimate_shape_text_overflow(shape: Any, *, base_size_pt: float = 18.0,
                                 level_sizes: dict[str, float] | None = None,
                                 bullet_indent_pt: float = 0.0) -> dict[str, Any]:
    """Estimate whether text in a shape exceeds its box height."""
    out: dict[str, Any] = {"available_emu": None, "required_emu": 0, "ratio": 0.0}
    try:
        tf = shape.text_frame
        width = int(shape.width or 0)
        height = int(shape.height or 0)
        est = estimate_text_frame_height(tf, width, base_size_pt=base_size_pt,
                                         level_sizes=level_sizes,
                                         bullet_indent_pt=bullet_indent_pt)
        req = int(est.get("required_emu") or 0)
        out.update(est)
        out["available_emu"] = height
        out["ratio"] = round(req / height, 3) if height > 0 else 0.0
        out["overflow"] = bool(height > 0 and req > height * 1.05)
    except Exception:
        out["overflow"] = False
    return out
