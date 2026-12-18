#!/usr/bin/env python3
"""Shared helpers for the academic-slide-template-adapter skill.

Only the Python standard library is imported at module import time.  Optional
XML / Office / PDF libraries are imported lazily by the scripts that need
them, so the intake and result-contract tools still work in a minimal
container.
"""
from __future__ import annotations

import datetime
import hashlib
import json
import os
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any, Iterable, Iterator

SKILL_NAME = "academic-slide-template-adapter"
SKILL_VERSION = "3.0.0"

DOC_EXTS = {
    ".pdf", ".pptx", ".potx", ".docx", ".md", ".txt", ".tex", ".csv",
    ".xlsx", ".json", ".yaml", ".yml", ".html", ".htm", ".png", ".jpg",
    ".jpeg", ".webp", ".svg", ".bmp",
}
MATERIAL_EXTS = {
    ".pdf", ".md", ".txt", ".tex", ".docx", ".html", ".htm", ".csv",
    ".xlsx", ".pptx", ".potx",
}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".svg", ".bmp"}
IGNORE_DIRS = {
    ".git", "__pycache__", "node_modules", ".venv", "venv", ".mypy_cache",
    ".pytest_cache", ".ipynb_checkpoints", ".cache",
}

CAPTION_RE = re.compile(
    r"^\s*((?:Extended\s+Data\s+|Supplementary\s+|Appendix\s+|附录\s*)?"
    r"(?:Figure|Fig\.?|Table|Tab\.?|图|表)\s*[A-Za-z]?\d+(?:[.\-]\d+)*[A-Za-z]?)"
    r"\s*([:：.、\-–—]?)\s*(.*)$",
    re.IGNORECASE,
)
NUMBER_RE = re.compile(
    r"(?<![A-Za-z0-9])[-+±]?\d+(?:[.,]\d+)*(?:[eE][-+]?\d+)?%?"
)
EDIT_INTENT_RE = re.compile(
    r"(修改|编辑|改编|压缩|扩写|换受众|调整|删掉|删去|替换|插入|增加|删除|重排|"
    r"edit|revise|modify|adapt|compress|rewrite|shorten|update|redesign|reformat|"
    r"add\s+(?:a\s+)?slide|remove\s+(?:a\s+)?slide|reorder)",
    re.IGNORECASE,
)
GENERATE_INTENT_RE = re.compile(
    r"(生成|新建|创建|制作|从.*(?:论文|材料|paper).*(?:PPT|幻灯片|slides?)|"
    r"create|generate|build|make).*(?:PPT|幻灯片|slides?|deck|presentation)",
    re.IGNORECASE,
)
ADAPT_INTENT_RE = re.compile(
    r"(模板|母版|版式|套用|迁移|适配|换模板|改版|template|master\s+layout|layout|"
    r"adapt|migrate|restyle|reformat|redesign)",
    re.IGNORECASE,
)
# The broad intent regexes above overlap (e.g. "adapt" is in EDIT_INTENT_RE and
# every mention of "template" is in ADAPT_INTENT_RE).  Route decisions use these
# two more precise signals instead:
#   * migration = move/rebuild the deck into a target template;
#   * local edit = change specific slides while leaving others untouched.
# A same-design target + starting deck is only an edit when the instruction asks
# for local changes; an explicit migration/adaptation verb still means rebuild.
MIGRATION_INTENT_RE = re.compile(
    r"(迁移|适配|套用|套进|套到|换成.{0,8}模板|按.{0,8}模板.{0,8}(?:重排|重做|重建)|"
    r"重建|改版|"
    r"\b(?:adapt|migrate|reformat|restyle|redesign|rebuild|convert|transfer)\b|"
    r"apply\s+(?:the\s+)?(?:target\s+)?template|"
    r"(?:move|transform|convert)\s+.{0,80}?\binto\s+(?:the\s+)?(?:target\s+)?template)",
    re.IGNORECASE,
)
LOCAL_EDIT_INTENT_RE = re.compile(
    r"(局部|只改|仅改|修改|编辑|改写|压缩|扩写|替换|插入|增加|删除|重排|"
    r"保留.{0,10}(?:其余|其他|未改|不动)|只动|不动|"
    r"leave\s+.{0,50}?\b(?:untouched|unchanged|as\s+is)\b|"
    r"preserve\s+.{0,50}?\b(?:untouched|unchanged)\b|"
    r"keep\s+.{0,50}?\b(?:untouched|unchanged|as\s+is)\b|"
    r"local\s*(?:edit|change|revision|modification)|"
    r"\b(?:edit|revise|modify|retitle|rewrite|replace|compress|shorten|expand|update|insert|delete|reorder)\b|"
    r"\b(?:add|remove)\s+(?:a\s+)?(?:slide|chart|table|figure|page)\b|"
    r"only\s+(?:change|edit|modify))",
    re.IGNORECASE,
)


def now_iso() -> str:
    return datetime.datetime.now(datetime.timezone.utc).isoformat(
        timespec="seconds"
    ).replace("+00:00", "Z")


def nfkc(text: Any) -> str:
    return unicodedata.normalize("NFKC", "" if text is None else str(text))


def norm_match(text: Any) -> str:
    """Normalize text for quote/number evidence matching (not for display)."""
    s = nfkc(text)
    s = s.replace("\u00ad", "").replace("\u200b", "").replace("\ufeff", "")
    # Join words hyphenated across a line break before collapsing whitespace.
    s = re.sub(r"-\s*\n\s*", "", s)
    s = s.replace("\u2014", "-").replace("\u2013", "-")
    s = (
        s.replace("\u2018", "'").replace("\u2019", "'")
        .replace("\u201c", '"').replace("\u201d", '"')
    )
    s = re.sub(r"\s+", " ", s).strip().casefold()
    return s


def quote_in_text(quote: str, text: str) -> bool:
    """True if the quote (or each ellipsis-separated fragment) is in text.

    Besides whitespace-normalized matching, a punctuation/space-insensitive
    fallback handles PDF artifacts such as "English- to-German" vs
    "English-to-German" and column/line breaks.
    """
    q = norm_match(quote)
    t = norm_match(text)
    if not q:
        return True
    if q in t:
        return True
    parts = [p for p in re.split(r"\.{2,}|…", quote) if len(norm_match(p)) >= 6]
    if len(parts) > 1 and all(norm_match(p) in t for p in parts):
        return True
    def loose(s: str) -> str:
        s = nfkc(s).casefold()
        return re.sub(r"[\W_]+", "", s, flags=re.UNICODE)
    ql, tl = loose(quote), loose(text)
    if ql and ql in tl:
        return True
    if len(parts) > 1 and all(loose(p) in tl for p in parts):
        return True
    return False


def caption_parts(line: str) -> dict[str, str] | None:
    """Return a caption label + caption text when the line looks like a caption.

    Body references such as "Figure 1 shows ..." are rejected unless they carry
    a separator (":" / "." / "：" / "、") or the remainder looks like a title.
    """
    m = CAPTION_RE.match(line or "")
    if not m:
        return None
    label, sep, rest = m.group(1), m.group(2), m.group(3)
    rest = rest.strip()
    if not sep and rest and re.match(
        r"(shows?|illustrates?|presents?|demonstrates?|compares?|reports?|"
        r"summari[sz]es?|describes?|gives?|is|are|was|were|给出|展示|显示|表明|对比)\b",
        rest, re.IGNORECASE,
    ):
        return None
    if not sep and not rest:
        return None
    if not sep and rest and not (rest[0].isupper() or re.match(r"[\u4e00-\u9fff]", rest[0])):
        return None
    label_norm = re.sub(r"\s+", " ", label.strip())
    caption = (sep + " " + rest).strip() if sep else rest
    caption = re.sub(r"\s+", " ", caption).strip(" .:：、-–—")
    return {"label": label_norm, "caption": caption}


def label_kind(label: str) -> str:
    s = label.casefold()
    if "table" in s or "tab." in s or s.startswith("表"):
        return "table"
    return "figure"


def extract_numbers(text: str) -> list[str]:
    """Digit-bearing tokens in text (for the unsupported-number check)."""
    if not text:
        return []
    clean = re.sub(r"\[[0-9,;\-\s]+\]", " ", text)  # citation markers
    out = []
    for m in NUMBER_RE.finditer(clean):
        token = m.group(0)
        # Ignore bare punctuation-like tokens and single digits that are only
        # list markers ("1."), while retaining meaningful single digits like
        # "h = 8" or "p = 0.1".
        if not re.search(r"\d", token):
            continue
        out.append(token)
    return out


def sha256_file(path: str | os.PathLike[str]) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def read_text_safe(path: str | os.PathLike[str]) -> str:
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "utf-16", "gb18030", "latin-1"):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, UnicodeError):
            continue
    return raw.decode("utf-8", errors="replace")


def load_json(path: str | os.PathLike[str]) -> Any:
    return json.loads(read_text_safe(path))


def write_json(path: str | os.PathLike[str], obj: Any) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def write_text(path: str | os.PathLike[str], text: str) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding="utf-8")


def walk_scalars(obj: Any, prefix: tuple[str, ...] = ()) -> Iterator[tuple[tuple[str, ...], str, Any]]:
    """Yield ((key path), key, scalar value) for nested JSON-like data."""
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from walk_scalars(v, prefix + (str(k),))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from walk_scalars(v, prefix + (str(i),))
    else:
        key = prefix[-1] if prefix else ""
        yield prefix, key, obj


def walk_strings(obj: Any) -> Iterator[str]:
    if isinstance(obj, str):
        yield obj
    elif isinstance(obj, dict):
        for v in obj.values():
            yield from walk_strings(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from walk_strings(v)


def flatten_numbers(value: Any) -> float | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    m = re.search(r"-?\d+(?:\.\d+)?", nfkc(value))
    return float(m.group(0)) if m else None


def discover_files(root: str | os.PathLike[str], limit: int = 600,
                   exclude_roots: Iterable[str | os.PathLike[str]] | None = None) -> list[dict[str, Any]]:
    root = Path(root)
    found: list[dict[str, Any]] = []
    if not root.exists():
        return found
    excluded = []
    for x in exclude_roots or []:
        try:
            excluded.append(Path(x).resolve())
        except Exception:
            pass
    for dirpath, dirnames, filenames in os.walk(root):
        dp = Path(dirpath).resolve()
        if any(dp == ex or ex in dp.parents for ex in excluded):
            dirnames[:] = []
            continue
        dirnames[:] = sorted(d for d in dirnames if d not in IGNORE_DIRS)
        for fn in sorted(filenames):
            p = Path(dirpath) / fn
            if p.suffix.lower() not in DOC_EXTS:
                continue
            try:
                st = p.stat()
            except OSError:
                continue
            if st.st_size > 250 * 1024 * 1024:
                continue
            found.append({
                "path": str(p.resolve()),
                "ref": str(p.relative_to(root).as_posix()) if root in p.parents or p != root else p.name,
                "name": p.name,
                "ext": p.suffix.lower(),
                "size_bytes": st.st_size,
                "sha256": sha256_file(p),
                "mtime": datetime.datetime.fromtimestamp(st.st_mtime, datetime.timezone.utc).isoformat(timespec="seconds"),
            })
            if len(found) >= limit:
                return found
    return found


def resolve_ref(ref: str, bases: Iterable[str | os.PathLike[str]]) -> str | None:
    """Resolve a file reference against the given base directories."""
    if not isinstance(ref, str) or not ref.strip():
        return None
    ref = ref.strip()
    if ref.startswith(("http://", "https://", "data:")):
        return None
    # Some organizers write Windows separators into a JSON path; tolerate them.
    variants = [ref]
    if "\\" in ref:
        variants.append(ref.replace("\\", "/"))
    for v in variants:
        p = Path(v)
        if p.is_absolute() and p.exists():
            return str(p.resolve())
    for base in bases:
        if not base:
            continue
        basep = Path(base)
        for v in variants:
            for cand in (basep / v, basep / Path(v).name):
                try:
                    if cand.is_file():
                        return str(cand.resolve())
                except OSError:
                    continue
    return None


def contract_spec_from_case(case: Any) -> Any:
    """Find output_contract (any common shape/casing) in a case JSON."""
    if not isinstance(case, dict):
        return None
    for key in ("output_contract", "outputContract", "output_spec", "outputSpec", "deliverables_contract"):
        if key in case and case[key] is not None:
            return case[key]
    # A nested instruction/config object may carry it.
    for v in case.values():
        if isinstance(v, dict):
            got = contract_spec_from_case(v)
            if got is not None:
                return got
    return None


def _contract_view(spec: Any) -> Any:
    """Unwrap a metadata wrapper such as {"schema_version":1,"fields":{...}}."""
    if isinstance(spec, dict):
        meta = {"schema_version", "schemaversion", "version", "description", "desc",
                "readme", "$schema", "title", "name", "required"}
        for wrapper in ("fields", "properties"):
            inner = spec.get(wrapper)
            if isinstance(inner, (dict, list)) and inner and all(
                    str(k) in meta or str(k) == wrapper for k in spec.keys()):
                return inner
    return spec


def contract_fields(spec: Any) -> list[str]:
    """Field names required by an output_contract of any supported shape."""
    spec = _contract_view(spec)
    fields: list[str] = []
    if isinstance(spec, dict):
        fields = [str(k) for k in spec.keys()]
    elif isinstance(spec, list):
        for item in spec:
            if isinstance(item, str):
                fields.append(item)
            elif isinstance(item, dict):
                for key in ("name", "field", "id", "key", "title"):
                    if item.get(key):
                        fields.append(str(item[key]))
                        break
    elif isinstance(spec, str):
        # A comma/newline separated list is the only sane string form.
        fields = [x.strip() for x in re.split(r"[,，\n]+", spec) if x.strip()]
    # Deduplicate while preserving order; ignore comments/ids that are not fields.
    seen = set()
    out = []
    for f in fields:
        f = f.strip()
        if not f or f in seen:
            continue
        if f in ("$schema", "version", "description", "readme"):
            continue
        seen.add(f)
        out.append(f)
    return out


def contract_description(spec: Any, field: str) -> str:
    spec = _contract_view(spec)
    if isinstance(spec, dict):
        v = spec.get(field)
        if isinstance(v, dict):
            for k in ("description", "desc", "requirement", "required", "hint", "type"):
                if v.get(k):
                    return str(v[k])[:500]
            return json.dumps(v, ensure_ascii=False)[:500]
        return str(v)[:500] if v is not None else ""
    if isinstance(spec, list):
        for item in spec:
            if isinstance(item, dict):
                name = next((item.get(k) for k in ("name", "field", "id", "key") if item.get(k)), None)
                if str(name) == field:
                    return json.dumps(item, ensure_ascii=False)[:500]
            elif isinstance(item, str) and item == field:
                return item
    return ""


def append_log(workdir: str | os.PathLike[str] | None, script: str, argv: list[str] | None = None,
               status: str = "ok", message: str = "", extra: dict[str, Any] | None = None) -> None:
    """Append one line to <workdir>/pipeline_log.jsonl. Never raises."""
    if not workdir:
        return
    try:
        p = Path(workdir) / "pipeline_log.jsonl"
        p.parent.mkdir(parents=True, exist_ok=True)
        entry = {
            "time": now_iso(),
            "script": script,
            "argv": argv if argv is not None else sys.argv,
            "status": status,
            "message": message,
        }
        if extra:
            entry["extra"] = extra
        with p.open("a", encoding="utf-8") as f:
            f.write(json.dumps(entry, ensure_ascii=False) + "\n")
    except Exception:
        pass


def read_log(workdir: str | os.PathLike[str] | None) -> list[dict[str, Any]]:
    if not workdir:
        return []
    p = Path(workdir) / "pipeline_log.jsonl"
    if not p.exists():
        return []
    out = []
    for line in p.read_text(encoding="utf-8", errors="replace").splitlines():
        try:
            out.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return out


def configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def file_kind(path: str) -> str:
    ext = Path(path).suffix.lower()
    return {
        ".pdf": "pdf_document", ".pptx": "presentation", ".potx": "presentation",
        ".docx": "document", ".md": "text", ".txt": "text", ".tex": "latex",
        ".csv": "table", ".xlsx": "spreadsheet", ".json": "json",
        ".yaml": "yaml", ".yml": "yaml", ".html": "html", ".htm": "html",
    }.get(ext, "image" if ext in IMAGE_EXTS else "other")


def scalar_or_none(v: Any) -> Any:
    if isinstance(v, (str, int, float, bool)) or v is None:
        return v
    return json.dumps(v, ensure_ascii=False)


