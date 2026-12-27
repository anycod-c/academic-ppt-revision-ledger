"""Environment discovery, case asset discovery, template/deck inspection and
read-only material indexing. Nothing here changes an input file."""
from __future__ import annotations

import csv
import importlib.util
import io
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from .common import (
    NS, P, A, R, REL, now_utc, read_json, sha256_bytes, sha256_file, file_record,
    zip_members_safe, parse_xml, slide_refs, notes_path_for, rels_map, norm_ws,
    write_json_atomic, is_valid_pptx_bytes,
)

SUPPORTED_EXT = {
    ".pptx", ".pdf", ".md", ".markdown", ".txt", ".rst", ".tex", ".csv", ".tsv",
    ".docx", ".xlsx", ".json", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff",
}
TEXT_EXT = {".md", ".markdown", ".txt", ".rst", ".tex"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
IMAGE_MAGIC = (b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff", b"GIF87a", b"GIF89a", b"BM")


def _version(mod: str) -> str | None:
    try:
        from importlib import metadata
        return metadata.version(mod)
    except Exception:
        return None


def _tool(name: str, env_names: tuple[str, ...] = (), extras: tuple[str, ...] = ()) -> dict[str, Any]:
    for ev in env_names:
        val = os.environ.get(ev)
        if val and Path(val).is_file() and os.access(val, os.X_OK if os.name != "nt" else os.F_OK):
            return {"available": True, "path": str(Path(val)), "source": "env:" + ev}
    found = shutil.which(name)
    if found:
        return {"available": True, "path": found, "source": "PATH"}
    for cand in extras:
        if cand and Path(cand).is_file():
            return {"available": True, "path": str(Path(cand)), "source": "conventional-location"}
    return {"available": False, "path": None, "source": None}


def discover_renderers() -> dict[str, Any]:
    """Discover local renderers. Harness document_convert/document_render are
    separate Agent tools and cannot be probed from a Python subprocess."""
    exe = "soffice.exe" if os.name == "nt" else "soffice"
    extras: list[str] = []
    if os.name == "nt":
        for env in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            base = os.environ.get(env)
            if base:
                p = Path(base)
                for pattern in ("LibreOffice*/program/soffice.exe", "Programs/LibreOffice*/program/soffice.exe"):
                    extras.extend(str(x) for x in p.glob(pattern))
    elif sys.platform == "darwin":
        extras.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    soffice = _tool("soffice", ("SOFFICE", "LIBREOFFICE_BIN"), tuple(extras))
    if not soffice["available"]:
        soffice = _tool("libreoffice", ("LIBREOFFICE_BIN",))
    pdftoppm = _tool("pdftoppm", ("PDFTOPPM",))
    has_fitz = importlib.util.find_spec("fitz") is not None
    return {
        "soffice": soffice,
        "pdftoppm": pdftoppm,
        "python_pdf_rasterizer": {"available": has_fitz, "module": "fitz/PyMuPDF"},
        "harness_tool_bridge": {
            "note": "The skill scripts cannot call Harness tools directly. If document_convert/document_render are available in the Agent's tool list, export the current deck with them and feed the real PDF/PNG back through ingest-export.",
        },
    }


def doctor_report() -> dict[str, Any]:
    mods = {}
    for name, pip_name in (("pptx", "python-pptx"), ("lxml", "lxml"), ("PIL", "Pillow"),
                           ("pypdf", "pypdf"), ("docx", "python-docx"), ("openpyxl", "openpyxl")):
        try:
            ok = importlib.util.find_spec(name) is not None
        except Exception:
            ok = False
        mods[name] = {"available": ok, "version": _version(pip_name) if ok else None}
    rp = discover_renderers()
    return {
        "schema": "academic-ppt.doctor/1",
        "generated_at": now_utc(),
        "platform": sys.platform,
        "python": sys.version.split()[0],
        "python_executable": sys.executable,
        "python_ok": sys.version_info >= (3, 9),
        "modules": mods,
        "required_ready": bool(mods["pptx"]["available"] and mods["lxml"]["available"]),
        "renderers": rp,
        "local_export_ready": bool(rp["soffice"]["available"]),
        "local_raster_ready": bool(rp["pdftoppm"]["available"] or rp["python_pdf_rasterizer"]["available"]),
        "notes": [
            "Missing optional modules lower capability only; they are never reported as installed.",
            "A local export being ready does not by itself verify fonts, overflow, facts or visual quality.",
        ],
    }


def _looks_like_path(s: str) -> bool:
    s = s.strip()
    if not s or len(s) > 600 or "\n" in s or "\x00" in s:
        return False
    return Path(s).suffix.lower() in SUPPORTED_EXT


def load_case_obj(case_arg: str | Path | None) -> tuple[dict[str, Any], Path | None]:
    if not case_arg:
        return {}, None
    p = Path(case_arg).expanduser()
    if p.is_dir():
        p = p / "case.json"
    p = p.resolve()
    if not p.is_file():
        raise FileNotFoundError("case file not found: %s" % p)
    obj = read_json(p)
    if not isinstance(obj, dict):
        raise ValueError("case.json must contain a JSON object")
    return obj, p


def discover_case_assets(case_arg: str | Path | None) -> list[dict[str, Any]]:
    """Find file-like strings in an unknown-schema case.json without assuming
    official field names. Role is inferred conservatively from the key path."""
    case, case_file = load_case_obj(case_arg)
    if not case_file:
        return []
    bases = [case_file.parent, case_file.parent.parent, Path.cwd()]
    found: dict[str, dict[str, Any]] = {}

    def add(raw: str, role: str, keypath: str) -> None:
        raw_p = Path(raw).expanduser()
        resolved = None
        if raw_p.is_absolute():
            resolved = raw_p
        else:
            for b in bases:
                if (b / raw_p).exists():
                    resolved = (b / raw_p).resolve()
                    break
            if resolved is None:
                resolved = (bases[0] / raw_p).resolve()
        key = str(resolved).lower()
        if key not in found:
            found[key] = {"path": str(resolved), "role": role, "case_key": keypath, "exists": resolved.exists()}
        elif role == "template" and found[key]["role"] != "template":
            found[key]["role"] = role

    def walk(obj: Any, keypath: list[str]) -> None:
        if isinstance(obj, dict):
            for k, v in obj.items():
                walk(v, keypath + [str(k)])
        elif isinstance(obj, list):
            for v in obj:
                walk(v, keypath)
        elif isinstance(obj, str) and _looks_like_path(obj):
            ext = Path(obj.strip()).suffix.lower()
            kp = " ".join(keypath).lower()
            role = "material"
            if ext == ".pptx":
                if any(w in kp for w in ("template", "templ", "模板", "母版")):
                    role = "template"
                elif any(w in kp for w in ("deck", "base", "start", "existing", "起始", "已有", "原稿", "presentation")):
                    role = "deck"
                else:
                    role = "unresolved_pptx"
            add(obj.strip(), role, ".".join(keypath))

    walk(case, [])
    return list(found.values())


def resolve_path(raw: str | None, bases: list[Path]) -> Path | None:
    if not raw:
        return None
    p = Path(str(raw)).expanduser()
    if p.is_absolute():
        return p.resolve()
    for b in bases:
        cand = (Path(b) / p).resolve()
        if cand.exists():
            return cand
    return (Path(bases[0]) / p).resolve() if bases else p.resolve()


def find_theme_fonts(members: dict[str, bytes]) -> dict[str, list[str]]:
    theme: set[str] = set()
    explicit: set[str] = set()
    for name, raw in members.items():
        if not name.endswith(".xml"):
            continue
        if name.startswith("ppt/theme/") and name.endswith(".xml"):
            try:
                root = parse_xml(raw)
                for el in root.xpath(".//a:majorFont/a:latin|.//a:majorFont/a:ea|.//a:minorFont/a:latin|.//a:minorFont/a:ea", namespaces=NS):
                    tf = (el.get("typeface") or "").strip()
                    if tf and not tf.startswith("+"):
                        theme.add(tf)
            except Exception:
                pass
        elif name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/")):
            try:
                root = parse_xml(raw)
                for el in root.xpath(".//a:latin|.//a:ea|.//a:cs", namespaces=NS):
                    tf = (el.get("typeface") or "").strip()
                    if tf and not tf.startswith("+"):
                        explicit.add(tf)
            except Exception:
                pass
    return {"theme_fonts": sorted(theme), "explicit_fonts": sorted(explicit)}


def _shape_brief(sh: Any) -> dict[str, Any]:
    rec: dict[str, Any] = {"id": int(sh.shape_id), "name": sh.name, "type": str(sh.shape_type)}
    if getattr(sh, "is_placeholder", False):
        try:
            rec["placeholder_idx"] = int(sh.placeholder_format.idx)
            rec["placeholder_type"] = str(sh.placeholder_format.type)
        except Exception:
            pass
    if getattr(sh, "has_text_frame", False):
        rec["paragraphs"] = [p.text for p in sh.text_frame.paragraphs]
    if getattr(sh, "has_table", False):
        tbl = sh.table
        rec["table"] = {"rows": len(tbl.rows), "cols": len(tbl.columns),
                        "cells": [[c.text for c in row.cells] for row in tbl.rows]}
    if getattr(sh, "has_chart", False):
        try:
            chart = sh.chart
            rec["chart_type"] = str(chart.chart_type)
            rec["chart_series"] = [s.name for s in chart.series]
        except Exception as exc:
            rec["chart_warning"] = str(exc)
    if getattr(sh, "has_text_frame", False) is False and hasattr(sh, "image"):
        try:
            rec["image"] = {"sha256": sha256_bytes(sh.image.blob), "content_type": sh.image.content_type,
                            "size": list(sh.image.size)}
        except Exception:
            pass
    return rec


def inspect_pptx_bytes(data: bytes, include_slides: bool = True) -> dict[str, Any]:
    """Inspect a real PPTX using python-pptx; raise ValueError if unreadable."""
    ok, why = is_valid_pptx_bytes(data)
    if not ok:
        raise ValueError(why)
    try:
        from pptx import Presentation
    except Exception as exc:
        raise RuntimeError("python-pptx unavailable: %s" % exc)
    prs = Presentation(io.BytesIO(data))
    members = zip_members_safe(data)
    layouts_out = []
    for li, lay in enumerate(prs.slide_layouts):
        phs = []
        for ph in lay.placeholders:
            ptype = str(ph.placeholder_format.type)
            cloneable = not any(tok in ptype for tok in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"))
            phs.append({
                "idx": int(ph.placeholder_format.idx), "name": ph.name, "type": ptype,
                "cloneable": cloneable,
                "geometry_in": {k: round(getattr(ph, k) / 914400.0, 4) for k in ("left", "top", "width", "height")},
            })
        layouts_out.append({"index": li, "name": lay.name, "placeholders": phs})
    info: dict[str, Any] = {
        "slide_width_in": round(prs.slide_width / 914400.0, 4),
        "slide_height_in": round(prs.slide_height / 914400.0, 4),
        "slide_count": len(prs.slides),
        "master_count": len(prs.slide_masters),
        "layouts": layouts_out,
        "fonts": find_theme_fonts(members),
    }
    if include_slides:
        slides_out = []
        for si, slide in enumerate(prs.slides, 1):
            shapes = []
            for sh in slide.shapes:
                try:
                    shapes.append(_shape_brief(sh))
                except Exception as exc:
                    shapes.append({"name": getattr(sh, "name", "?"), "inspect_error": str(exc)})
            try:
                notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            except Exception as exc:
                notes = ""
                shapes.append({"notes_inspect_error": str(exc)})
            slides_out.append({
                "index": si, "layout": slide.slide_layout.name, "shapes": shapes,
                "notes": notes, "notes_present": bool(notes.strip()),
            })
        info["slides"] = slides_out
    return info


def static_hashes(members: dict[str, bytes]) -> dict[str, str]:
    """Style-defining package members whose bytes an in-place edit must keep."""
    prefixes = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")
    return {n: sha256_bytes(b) for n, b in members.items()
            if n.startswith(prefixes) and n.endswith(".xml")}


def _blocks_from_lines(text: str, locator_prefix: str = "L") -> list[dict[str, str]]:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks: list[dict[str, str]] = []
    cur: list[str] = []
    start = 0
    for i, line in enumerate(lines + [""], 1):
        if line.strip():
            if not cur:
                start = i
            cur.append(line.rstrip())
        elif cur:
            blocks.append({"locator": "%s%d-%s%d" % (locator_prefix, start, locator_prefix, i - 1),
                           "text": "\n".join(cur)})
            cur = []
    return blocks


def _read_text_file(path: Path) -> tuple[str, list[str]]:
    warnings: list[str] = []
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("utf-8", errors="replace")
        warnings.append("not_utf8_replaced_characters")
    return text, warnings


def index_material(mat_id: str, raw: dict[str, Any]) -> dict[str, Any]:
    path = Path(raw["path"])
    ext = path.suffix.lower()
    rec: dict[str, Any] = {"id": mat_id, "path": str(path), "role": raw.get("role", "material"),
                           "kind": ext.lstrip("."), "exists": path.is_file(), "blocks": [], "warnings": []}
    if not path.is_file():
        rec["warnings"].append("missing_material_file")
        return rec
    data = path.read_bytes()
    rec.update({"bytes": len(data), "sha256": sha256_bytes(data), "text_chars": 0, "inspectable": False})
    blocks: list[dict[str, str]] = []
    warnings: list[str] = rec["warnings"]
    try:
        if ext in TEXT_EXT:
            text, w = _read_text_file(path)
            warnings.extend(w)
            blocks = _blocks_from_lines(text)
            if not blocks:
                warnings.append("empty_material")
        elif ext == ".json":
            text, w = _read_text_file(path)
            warnings.extend(w)
            blocks = _blocks_from_lines(text)
        elif ext in (".csv", ".tsv"):
            text, w = _read_text_file(path)
            warnings.extend(w)
            delim = "\t" if ext == ".tsv" else ","
            rows = list(csv.reader(io.StringIO(text), delimiter=delim))
            for i, row in enumerate(rows, 1):
                if any(str(c).strip() for c in row):
                    blocks.append({"locator": "row %d" % i, "text": " | ".join(row)})
            if not blocks:
                warnings.append("empty_material")
        elif ext == ".pdf":
            try:
                from pypdf import PdfReader
            except Exception:
                PdfReader = None
                warnings.append("optional_dependency_missing:pypdf")
            if PdfReader is not None:
                try:
                    reader = PdfReader(io.BytesIO(data))
                    if reader.is_encrypted:
                        try:
                            reader.decrypt("")
                        except Exception:
                            pass
                    for i, page in enumerate(reader.pages, 1):
                        try:
                            txt = page.extract_text() or ""
                        except Exception as exc:
                            txt = ""
                            warnings.append("pdf_text_extract_failed:p%d:%s" % (i, type(exc).__name__))
                        if txt.strip():
                            blocks.append({"locator": "p.%d" % i, "text": txt.strip()})
                        else:
                            warnings.append("pdf_page_has_no_extractable_text:p%d" % i)
                except Exception as exc:
                    warnings.append("pdf_parse_failed:%s" % type(exc).__name__)
        elif ext == ".docx":
            try:
                import docx  # type: ignore
                doc = docx.Document(io.BytesIO(data))
                for i, para in enumerate(doc.paragraphs, 1):
                    if para.text.strip():
                        blocks.append({"locator": "paragraph %d" % i, "text": para.text})
                for ti, table in enumerate(doc.tables, 1):
                    for ri, row in enumerate(table.rows, 1):
                        txt = " | ".join(c.text for c in row.cells)
                        if txt.strip():
                            blocks.append({"locator": "table %d row %d" % (ti, ri), "text": txt})
                if not blocks:
                    warnings.append("empty_material")
            except Exception as exc:
                warnings.append("optional_dependency_missing_or_docx_failed:python-docx:%s" % type(exc).__name__)
        elif ext == ".xlsx":
            try:
                import openpyxl  # type: ignore
                wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
                for ws in wb.worksheets:
                    for ri, row in enumerate(ws.iter_rows(values_only=True), 1):
                        vals = ["" if v is None else str(v) for v in row]
                        if any(v.strip() for v in vals):
                            blocks.append({"locator": "sheet %s row %d" % (ws.title, ri), "text": " | ".join(vals)})
                wb.close()
                warnings.append("xlsx_read_as_cached_values_only")
                if not blocks:
                    warnings.append("empty_material")
            except Exception as exc:
                warnings.append("optional_dependency_missing_or_xlsx_failed:openpyxl:%s" % type(exc).__name__)
        elif ext in IMAGE_EXT:
            warnings.append("bitmap_only_no_underlying_data")
            rec["inspectable"] = False
            rec["bitmap"] = True
            if members_like_magic(data):
                try:
                    from PIL import Image
                    with Image.open(io.BytesIO(data)) as im:
                        rec["image"] = {"format": im.format, "width": im.size[0], "height": im.size[1], "mode": im.mode}
                except Exception:
                    warnings.append("image_header_unreadable_by_Pillow")
            else:
                warnings.append("not_a_valid_recognized_raster_image")
        else:
            warnings.append("unsupported_material_format")
    except Exception as exc:
        warnings.append("material_index_failed:%s:%s" % (type(exc).__name__, exc))
    rec["blocks"] = blocks
    rec["text_chars"] = sum(len(b["text"]) for b in blocks)
    rec["inspectable"] = bool(blocks) and not rec.get("bitmap")
    return rec


def members_like_magic(data: bytes) -> bool:
    if any(data.startswith(m) for m in IMAGE_MAGIC):
        return True
    return data[:4] == b"RIFF" and data[8:12] == b"WEBP"


def build_materials_index(materials: list[dict[str, Any]]) -> dict[str, Any]:
    srcs = [index_material("M%d" % i, m) for i, m in enumerate(materials, 1)]
    return {"schema": "academic-ppt.materials/1", "generated_at": now_utc(), "sources": srcs}


def material_summary(mat: dict[str, Any]) -> dict[str, Any]:
    return {k: v for k, v in mat.items() if k != "blocks"} | {"block_count": len(mat.get("blocks", []))}


def total_index_text(mat: dict[str, Any]) -> str:
    return "\n".join(b.get("text", "") for b in mat.get("blocks", []))


def run_inspect(materials: list[dict[str, Any]], template_path: str | Path | None,
                deck_path: str | Path | None, case_path: str | Path | None,
                out_dir: str | Path | None) -> tuple[dict[str, Any], dict[str, Any] | None]:
    """Build inspection summary and (optionally) persist inspection/material index."""
    warnings: list[str] = []
    inputs: list[dict[str, Any]] = []
    index = build_materials_index(materials)
    if case_path:
        inputs.append(file_record(case_path, "case"))
    template_info = None
    if template_path:
        tp = Path(template_path)
        rec = file_record(tp, "template")
        inputs.append(rec)
        try:
            template_info = inspect_pptx_bytes(tp.read_bytes(), include_slides=True)
            template_info.update({"path": str(tp.resolve()), "sha256": rec.get("sha256")})
        except Exception as exc:
            template_info = {"path": str(tp.resolve()), "error": str(exc)}
            warnings.append("template_unreadable:%s" % exc)
    deck_info = None
    if deck_path:
        dp = Path(deck_path)
        rec = file_record(dp, "base_deck")
        inputs.append(rec)
        try:
            deck_info = inspect_pptx_bytes(dp.read_bytes(), include_slides=True)
            deck_info.update({"path": str(dp.resolve()), "sha256": rec.get("sha256")})
        except Exception as exc:
            deck_info = {"path": str(dp.resolve()), "error": str(exc)}
            warnings.append("deck_unreadable:%s" % exc)
    for src in index["sources"]:
        inputs.append({"role": "material", "id": src["id"], "path": src["path"], "exists": src["exists"],
                       **({"sha256": src["sha256"], "bytes": src["bytes"]} if src.get("sha256") else {})})
    summary = {
        "schema": "academic-ppt.inspection/1", "generated_at": now_utc(),
        "inputs": inputs, "template": template_info, "base_deck": deck_info,
        "materials": [material_summary(s) for s in index["sources"]],
        "renderers": discover_renderers(), "warnings": warnings,
        "next_step_hint": "Use template.layouts[].placeholders and materials[].id in a plan. Never invent missing content.",
    }
    if out_dir:
        od = Path(out_dir)
        od.mkdir(parents=True, exist_ok=True)
        write_json_atomic(od / "inspection.json", summary)
        write_json_atomic(od / "material_index.json", index)
    return summary, index
