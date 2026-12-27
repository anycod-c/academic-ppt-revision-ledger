"""Shared low-level helpers: hashing, atomic JSON, OOXML zip navigation.

Only the Python standard library is imported here so diagnostics stay usable
even when optional presentation libraries are missing.
"""
from __future__ import annotations

import hashlib
import json
import os
import posixpath
import re
import tempfile
import zipfile
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from typing import Any

from lxml import etree

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
P = "{%s}" % NS["p"]
A = "{%s}" % NS["a"]
R = "{%s}" % NS["r"]
REL = "{%s}" % NS["rel"]
CT = "{%s}" % NS["ct"]
REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"


def now_utc() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: str | Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def file_record(path: str | Path, role: str | None = None) -> dict[str, Any]:
    p = Path(path)
    rec: dict[str, Any] = {"path": str(p), "exists": p.is_file()}
    if role:
        rec["role"] = role
    if p.is_file():
        rec.update({"bytes": p.stat().st_size, "sha256": sha256_file(p)})
    return rec


def read_json(path: str | Path) -> Any:
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def _atomic_write(path: str | Path, data: bytes) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".tmp-", suffix=p.suffix, dir=str(p.parent))
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, p)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def write_json_atomic(path: str | Path, obj: Any) -> None:
    text = json.dumps(obj, ensure_ascii=False, indent=2, default=str) + "\n"
    _atomic_write(path, text.encode("utf-8"))


def write_bytes_atomic(path: str | Path, data: bytes) -> None:
    _atomic_write(path, data)


def append_jsonl(path: str | Path, obj: Any) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "a", encoding="utf-8") as f:
        f.write(json.dumps(obj, ensure_ascii=False, default=str) + "\n")


def zip_members(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(BytesIO(data), "r") as z:
        return {n: z.read(n) for n in z.namelist()}


def zip_members_safe(data: bytes) -> dict[str, bytes]:
    """Read a zip while rejecting absolute or traversal member names."""
    out: dict[str, bytes] = {}
    with zipfile.ZipFile(BytesIO(data), "r") as z:
        for info in z.infolist():
            name = info.filename.replace("\\", "/")
            if name.startswith("/") or ".." in name.split("/"):
                raise ValueError("unsafe zip member: %s" % name)
            out[name] = z.read(info.filename)
    return out


def make_zip(members: dict[str, bytes], order: list[str] | None = None) -> bytes:
    names = list(order or []) + [n for n in members if n not in set(order or [])]
    seen: set[str] = set()
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for n in names:
            if n in seen or n not in members:
                continue
            seen.add(n)
            z.writestr(n, members[n])
    return buf.getvalue()


def parse_xml(data: bytes) -> etree._Element:
    return etree.fromstring(data)


def xml_bytes(el: etree._Element) -> bytes:
    return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)


def rels_path(member: str) -> str:
    d, b = posixpath.split(member)
    return posixpath.join(d, "_rels", b + ".rels")


def resolve_target(member: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(posixpath.dirname(member), target))


def rels_map(members: dict[str, bytes], member: str) -> dict[str, dict[str, str]]:
    """Return rId -> {type, target, mode, resolved} for a part."""
    raw = members.get(rels_path(member))
    if not raw:
        return {}
    out: dict[str, dict[str, str]] = {}
    for rel in parse_xml(raw):
        rid = rel.get("Id")
        if not rid:
            continue
        target = rel.get("Target", "")
        out[rid] = {
            "type": rel.get("Type", ""),
            "target": target,
            "mode": rel.get("TargetMode", ""),
            "resolved": resolve_target(member, target),
        }
    return out


def slide_refs(members: dict[str, bytes]) -> list[dict[str, Any]]:
    """Slides in sldIdLst order with their part paths and relationship ids."""
    pres = parse_xml(members["ppt/presentation.xml"])
    rels = rels_map(members, "ppt/presentation.xml")
    out: list[dict[str, Any]] = []
    for i, sid in enumerate(pres.findall("p:sldIdLst/p:sldId", NS) or []):
        rid = sid.get(R + "id")
        rel = rels.get(rid or "")
        if not rel:
            raise ValueError("dangling slide relationship: %s" % rid)
        out.append({"index": i + 1, "rid": rid, "id": sid.get("id"), "part": rel["resolved"]})
    return out


def notes_path_for(members: dict[str, bytes], slide_part: str) -> str | None:
    for rel in rels_map(members, slide_part).values():
        if rel["type"].endswith("/notesSlide"):
            return rel["resolved"]
    return None


def norm_ws(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def find_rel_target(members: dict[str, bytes], member: str, predicate) -> str | None:
    for rel in rels_map(members, member).values():
        if predicate(rel):
            return rel["resolved"]
    return None


def is_valid_pptx_bytes(data: bytes) -> tuple[bool, str]:
    try:
        if not data.startswith(b"PK"):
            return False, "not a ZIP/OOXML package"
        with zipfile.ZipFile(BytesIO(data)) as z:
            bad = z.testzip()
            if bad:
                return False, "corrupt zip member: %s" % bad
            names = set(z.namelist())
            for need in ("[Content_Types].xml", "ppt/presentation.xml"):
                if need not in names:
                    return False, "missing %s (not a PPTX presentation)" % need
        return True, "ok"
    except zipfile.BadZipFile:
        return False, "bad zip archive"
    except Exception as exc:  # never crash diagnostic callers
        return False, "%s: %s" % (type(exc).__name__, exc)


def safe_slug(text: str, limit: int = 48) -> str:
    s = re.sub(r"[^0-9A-Za-z._\-\u4e00-\u9fff]+", "-", text or "").strip("-")
    return (s or "item")[:limit]
