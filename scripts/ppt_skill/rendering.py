"""Real-export helpers and read-only audits.

Local export is optional. With no local renderer the workflow returns an
honest partial result and explains the Harness tool bridge; nothing here
fabricates a PDF or a successful visual check.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from .common import sha256_bytes, sha256_file, now_utc
from .inspect_materials import discover_renderers, find_theme_fonts, _version


def probe_fonts(fonts: list[str]) -> dict[str, Any]:
    """Best-effort local font-family availability probe.

    Only a successful enumeration is treated as evidence. If no enumerator is
    available the result is 'unknown', never 'missing'.
    """
    fonts = sorted(set(f for f in fonts if f))
    if not fonts:
        return {"probe_available": True, "probe_method": "none-needed", "available": [], "missing": [], "unknown": []}
    family_blob: str | None = None
    method = ""
    try:
        if sys.platform.startswith("linux") or sys.platform == "darwin":
            fc = shutil.which("fc-list")
            if fc:
                cp = subprocess.run([fc, ":", "family"], capture_output=True, timeout=20)
                if cp.returncode == 0:
                    family_blob = cp.stdout.decode("utf-8", errors="replace").lower()
                    method = "fc-list"
        if family_blob is None and os.name == "nt":
            import winreg
            vals: list[str] = []
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                i = 0
                while True:
                    try:
                        name, value, _ = winreg.EnumValue(key, i)
                    except OSError:
                        break
                    vals.append(str(name))
                    i += 1
            family_blob = "\n".join(vals).lower()
            method = "windows-font-registry"
    except Exception:
        family_blob = None
        method = ""
    if family_blob is None:
        return {"probe_available": False, "probe_method": None, "available": [], "missing": [], "unknown": fonts}
    available, missing = [], []
    for f in fonts:
        key = re.sub(r"\s+", " ", f.strip().lower())
        # Registry values look like "Arial (TrueType)"; fc-list lists families.
        if key in family_blob or re.sub(r"[\s\-]", "", key) in re.sub(r"[\s\-]", "", family_blob):
            available.append(f)
        else:
            missing.append(f)
    return {"probe_available": True, "probe_method": method, "available": available, "missing": missing, "unknown": []}


def _norm_font(s: str) -> str:
    s = re.sub(r"^[A-Z]{6}\+", "", s or "")
    return re.sub(r"[^a-z0-9]", "", s.lower())


def audit_pdf(pdf_path: str | Path, expected_pages: int, declared_fonts: list[str]) -> dict[str, Any]:
    """Audit a real PDF with pypdf when available. Records limitations."""
    pdf_path = Path(pdf_path)
    out: dict[str, Any] = {"schema": "academic-ppt.pdf-audit/1", "checked_at": now_utc(), "path": str(pdf_path),
                           "bytes": pdf_path.stat().st_size if pdf_path.is_file() else 0,
                           "sha256": sha256_file(pdf_path) if pdf_path.is_file() else None,
                           "expected_pages": expected_pages, "pages": None, "page_count_matches": False,
                           "declared_fonts": sorted(set(declared_fonts)), "fonts": [], "errors": [], "warnings": []}
    if not pdf_path.is_file():
        out["errors"].append("pdf_missing")
        return out
    data = pdf_path.read_bytes()
    if not data.startswith(b"%PDF-"):
        out["errors"].append("not_a_pdf_magic_header")
        return out
    try:
        from pypdf import PdfReader
    except Exception:
        out["warnings"].append("optional_dependency_missing:pypdf")
        out["errors"].append("pdf_audit_unavailable")
        return out
    try:
        reader = PdfReader(str(pdf_path), strict=False)
        if reader.is_encrypted:
            out["encrypted"] = True
            try:
                res = reader.decrypt("")
                if not res:
                    out["errors"].append("pdf_encrypted_cannot_read")
            except Exception:
                out["errors"].append("pdf_encrypted_cannot_read")
        try:
            n = len(reader.pages)
        except Exception as exc:
            out["errors"].append("pdf_pages_unreadable:%s" % type(exc).__name__)
            return out
        out["pages"] = n
        out["page_count_matches"] = n == int(expected_pages)
        if not out["page_count_matches"]:
            out["errors"].append("pdf_page_count_mismatch:%d_expected_%d" % (n, int(expected_pages)))
        fonts: dict[str, dict[str, Any]] = {}
        text_chars: list[int] = []
        for pi, page in enumerate(reader.pages, 1):
            try:
                text = page.extract_text() or ""
                text_chars.append(len(text))
            except Exception:
                text_chars.append(0)
                out["warnings"].append("pdf_page_text_extract_failed:p%d" % pi)
            try:
                res = page.get("/Resources")
                res = res.get_object() if hasattr(res, "get_object") else res
                if not res:
                    continue
                fdict = res.get("/Font")
                fdict = fdict.get_object() if hasattr(fdict, "get_object") else fdict
                if not fdict:
                    continue
                for _, ref in fdict.items():
                    f = ref.get_object() if hasattr(ref, "get_object") else ref
                    base = str(f.get("/BaseFont", ""))
                    subtype = str(f.get("/Subtype", ""))
                    embedded: bool | None = None
                    descriptor = f.get("/FontDescriptor")
                    if descriptor is None and "/DescendantFonts" in f:
                        try:
                            df = f["/DescendantFonts"][0].get_object()
                            descriptor = df.get("/FontDescriptor")
                        except Exception:
                            descriptor = None
                    if descriptor is not None:
                        descriptor = descriptor.get_object() if hasattr(descriptor, "get_object") else descriptor
                        embedded = any(k in descriptor for k in ("/FontFile", "/FontFile2", "/FontFile3"))
                    elif subtype == "/Type3":
                        embedded = True
                    elif subtype:
                        embedded = False
                    key = (base, subtype)
                    font_key = "%s|%s" % key
                    if font_key not in fonts:
                        fonts[font_key] = {"base_font": base or "(unknown)", "subtype": subtype,
                                          "embedded": embedded, "pages": []}
                    if pi not in fonts[font_key]["pages"]:
                        fonts[font_key]["pages"].append(pi)
            except Exception as exc:
                out["warnings"].append("pdf_font_scan_failed:p%d:%s" % (pi, type(exc).__name__))
        out["fonts"] = list(fonts.values())
        out["per_page_text_chars"] = text_chars
        non_embed = [f["base_font"] for f in out["fonts"] if f["embedded"] is False]
        out["non_embedded_fonts"] = non_embed
        out["fonts_all_embedded"] = (not non_embed) if out["fonts"] else None
        if non_embed:
            out["warnings"].append("pdf_fonts_not_embedded_or_not_marked:" + ",".join(non_embed))
        det_norm = [_norm_font(f["base_font"]) for f in out["fonts"]]
        decl_seen = []
        for d in sorted(set(declared_fonts)):
            nd = _norm_font(d)
            if nd and any(nd in x or x in nd for x in det_norm if x):
                decl_seen.append(d)
        out["declared_fonts_seen_in_pdf"] = decl_seen
        out["font_substitution_suspected"] = bool(declared_fonts and out["fonts"] and not decl_seen)
        if out["font_substitution_suspected"]:
            out["warnings"].append("declared_fonts_not_seen_in_pdf_font_names_possible_substitution")
    except Exception as exc:
        out["errors"].append("pdf_parse_failed:%s:%s" % (type(exc).__name__, exc))
    return out


def rasterize_pdf(pdf_path: str | Path, preview_dir: str | Path, expected_pages: int, dpi: int = 110) -> dict[str, Any]:
    """Rasterize ALL pages to preview_dir/slide-NNN.png using a real renderer."""
    pdf_path, preview_dir = Path(pdf_path), Path(preview_dir)
    preview_dir.mkdir(parents=True, exist_ok=True)
    for old in preview_dir.glob("slide-*.png"):
        try:
            old.unlink()
        except OSError:
            pass
    rp = discover_renderers()
    with tempfile.TemporaryDirectory(prefix="ppt-raster-", dir=str(preview_dir.parent)) as td:
        td = Path(td)
        if rp["pdftoppm"]["available"]:
            prefix = td / "page"
            cmd = [rp["pdftoppm"]["path"], "-png", "-r", str(dpi), str(pdf_path), str(prefix)]
            try:
                cp = subprocess.run(cmd, capture_output=True, timeout=240)
            except Exception as exc:
                return {"ok": False, "renderer": "pdftoppm", "error": "rasterizer_execution_failed:%s" % type(exc).__name__}
            if cp.returncode != 0:
                return {"ok": False, "renderer": "pdftoppm", "error": "pdftoppm_exit_%d" % cp.returncode,
                        "stderr_tail": cp.stderr.decode("utf-8", errors="replace")[-1200:]}
            produced = sorted(td.glob("page-*.png"), key=lambda p: int(re.search(r"(\d+)$", p.stem).group(1)) if re.search(r"(\d+)$", p.stem) else 0)
            tool = "pdftoppm"
        elif rp["python_pdf_rasterizer"]["available"]:
            try:
                import fitz  # type: ignore
                doc = fitz.open(str(pdf_path))
                produced = []
                for i, page in enumerate(doc, 1):
                    pix = page.get_pixmap(dpi=dpi)
                    out = td / ("page-%d.png" % i)
                    pix.save(str(out))
                    produced.append(out)
                doc.close()
                tool = "PyMuPDF"
            except Exception as exc:
                return {"ok": False, "renderer": "PyMuPDF", "error": "rasterizer_execution_failed:%s: %s" % (type(exc).__name__, exc)}
        else:
            return {"ok": False, "renderer": None, "error": "rasterizer_missing"}
        if len(produced) != int(expected_pages):
            return {"ok": False, "renderer": tool, "error": "rasterized_page_count_mismatch:%d_vs_%d" % (len(produced), int(expected_pages))}
        width = max(3, len(str(len(produced))))
        files = []
        for i, src in enumerate(produced, 1):
            dst = preview_dir / ("slide-%0*d.png" % (width, i))
            shutil.copyfile(src, dst)
            files.append({"page": i, "file": dst.name, "bytes": dst.stat().st_size, "sha256": sha256_file(dst)})
        return {"ok": True, "renderer": tool, "dpi": dpi, "pages": len(files), "files": files}


def try_local_export(pptx_path: str | Path, pdf_path: str | Path, timeout_s: int = 240) -> dict[str, Any]:
    """Try LibreOffice headless. Never installs anything."""
    rp = discover_renderers()
    info: dict[str, Any] = {"attempted_at": now_utc(), "engine": "libreoffice-headless"}
    if not rp["soffice"]["available"]:
        info.update({"ok": False, "kind": "renderer_missing",
                     "message": "No soffice/libreoffice executable discovered from env, PATH or conventional install locations.",
                     "checked": ["env:SOFFICE", "env:LIBREOFFICE_BIN", "PATH:soffice/libreoffice", "OS conventional locations"],
                     "next_action": "If the Agent has Harness document_convert/document_render tools, export the current deck to PDF there, copy it into the workspace as a file, and run ingest-export. Otherwise ask the user to install LibreOffice or provide a rendered PDF."})
        return info
    pptx_path, pdf_path = Path(pptx_path), Path(pdf_path)
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="ppt-lo-", dir=str(pdf_path.parent)) as td:
        td = Path(td)
        profile = td / "profile"
        cmd = [rp["soffice"]["path"], "--headless", "--norestore", "--nolockcheck",
               "-env:UserInstallation=" + profile.as_uri(), "--convert-to", "pdf", "--outdir", str(td), str(pptx_path)]
        try:
            cp = subprocess.run(cmd, capture_output=True, timeout=timeout_s)
        except Exception as exc:
            info.update({"ok": False, "kind": "export_failed", "message": "%s: %s" % (type(exc).__name__, exc)})
            return info
        produced = td / (pptx_path.stem + ".pdf")
        if cp.returncode != 0 or not produced.is_file() or produced.stat().st_size == 0:
            info.update({"ok": False, "kind": "export_failed", "exit_code": cp.returncode,
                         "stderr_tail": cp.stderr.decode("utf-8", errors="replace")[-1200:],
                         "stdout_tail": cp.stdout.decode("utf-8", errors="replace")[-600:]})
            return info
        shutil.copyfile(produced, pdf_path)
        info.update({"ok": True, "kind": "exported", "renderer": rp["soffice"]["path"],
                     "pdf_sha256": sha256_file(pdf_path), "bytes": pdf_path.stat().st_size})
        return info
