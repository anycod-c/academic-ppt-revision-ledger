"""Template-slot based editable deck builder.

All content comes from the caller's plan. A fill that cannot be honoured is
reported as a failed op and converted by the workflow into an uncertainty;
this module never substitutes fake figures or guessed numbers.
"""
from __future__ import annotations

import io
import math
from pathlib import Path
from typing import Any

from .common import (
    NS, P, A, R, REL, sha256_bytes, zip_members_safe, make_zip, parse_xml, xml_bytes,
    now_utc, write_bytes_atomic,
)
from .inspect_materials import IMAGE_EXT, resolve_path

STYLE_PREFIXES = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")

BODY_TYPES = ("BODY", "OBJECT", "TEXT", "VERTICAL_BODY", "VERTICAL_OBJECT", "VERTICAL_TEXT")
TYPE_PRIORITY = {
    "title": ("TITLE", "CENTER_TITLE"),
    "subtitle": ("SUBTITLE",),
    "body": BODY_TYPES,
    "content": BODY_TYPES,
    "text": BODY_TYPES,
    "bullets": BODY_TYPES,
    "caption": BODY_TYPES,
    "picture": ("PICTURE",),
    "image": ("PICTURE",),
    "figure": ("PICTURE",),
    "chart": ("CHART",),
    "table": ("TABLE",),
}


class OpFailure(Exception):
    def __init__(self, kind: str, message: str, **details: Any):
        super().__init__(message)
        self.kind, self.message, self.details = kind, message, details


def set_textframe_plain(tf, paragraphs: list[str]) -> None:
    """Set whole-placeholder text. Used only on fresh template placeholders."""
    tf.clear()
    p0 = tf.paragraphs[0]
    p0.text = paragraphs[0] if paragraphs else ""
    for txt in paragraphs[1:]:
        tf.add_paragraph().text = txt


def _para_list(spec: dict[str, Any]) -> list[str]:
    if "paragraphs" in spec:
        paras = spec["paragraphs"]
        if not isinstance(paras, list) or not all(isinstance(x, (str, int, float)) for x in paras):
            raise OpFailure("invalid_fill", "paragraphs must be a list of strings")
        return [str(x) for x in paras]
    if "text" in spec and spec["text"] is not None:
        return str(spec["text"]).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    raise OpFailure("invalid_fill", "set_text requires text or paragraphs")


def resolve_layout(prs, spec: dict[str, Any]):
    layouts = list(prs.slide_layouts)
    if "layout_index" in spec and spec["layout_index"] is not None:
        try:
            i = int(spec["layout_index"])
            if 0 <= i < len(layouts):
                return layouts[i], i, None
        except Exception:
            pass
        return None, None, OpFailure("layout_not_found", "layout_index %r is not in 0..%d" % (spec.get("layout_index"), len(layouts) - 1))
    name = spec.get("layout")
    if not isinstance(name, str) or not name.strip():
        return None, None, OpFailure("layout_not_found", "slide has no layout name or layout_index")
    want = name.strip().casefold()
    matches = [(i, l) for i, l in enumerate(layouts) if l.name.strip().casefold() == want]
    if not matches:
        return None, None, OpFailure("layout_not_found", "layout %r not found; available: %s" % (name, [l.name for l in layouts]))
    i, l = matches[0]
    return l, i, None


def _ph_list(slide) -> list[dict[str, Any]]:
    out = []
    for ph in slide.placeholders:
        try:
            ptype = str(ph.placeholder_format.type)
        except Exception:
            ptype = ""
        out.append({"idx": int(ph.placeholder_format.idx), "name": ph.name, "type": ptype,
                    "object": ph, "cloneable": not any(t in ptype for t in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"))})
    return out


def _type_base(ptype: str) -> str:
    return ptype.split(" ")[0].split("(")[0].strip().upper()


def resolve_placeholder(slide, spec: dict[str, Any], used_idx: set[int]) -> dict[str, Any] | None:
    """Resolve by placeholder_idx / placeholder_name / semantic slot.

    Returns None only when no placeholder matched; callers may then accept an
    explicit free region for picture/chart/table. Explicit-but-missing ids
    raise OpFailure so a typo never silently lands somewhere else.
    """
    phs = _ph_list(slide)
    if spec.get("placeholder_idx") is not None:
        try:
            idx = int(spec["placeholder_idx"])
        except Exception:
            raise OpFailure("invalid_fill", "placeholder_idx must be an integer")
        for ph in phs:
            if ph["idx"] == idx:
                return ph
        raise OpFailure("slot_not_found", "placeholder_idx %d not found on this slide; available: %s" %
                        (idx, [(p["idx"], p["name"], p["type"]) for p in phs]))
    if spec.get("placeholder_name"):
        want = str(spec["placeholder_name"]).strip().casefold()
        matches = [p for p in phs if p["name"].strip().casefold() == want]
        if len(matches) == 1:
            return matches[0]
        if not matches:
            raise OpFailure("slot_not_found", "placeholder named %r not found; available: %s" %
                            (spec["placeholder_name"], [(p["idx"], p["name"]) for p in phs]))
        raise OpFailure("slot_ambiguous", "placeholder name %r occurs more than once" % spec["placeholder_name"])
    slot = spec.get("slot")
    if not isinstance(slot, str) or not slot.strip():
        raise OpFailure("invalid_fill", "one of placeholder_idx, placeholder_name or slot is required")
    s = slot.strip()
    # Exact name match is the least surprising semantic mapping.
    exact = [p for p in phs if p["name"].strip().casefold() == s.casefold()]
    if len(exact) == 1:
        return exact[0]
    key = s.casefold()
    alias = {"图": "picture", "图片": "picture", "图像": "picture", "图注": "caption", "标题": "title",
             "副标题": "subtitle", "正文": "body", "要点": "body", "表格": "table", "图表": "chart"}.get(s, key)
    priorities = TYPE_PRIORITY.get(alias)
    if priorities:
        def want(ph):
            base = _type_base(ph["type"])
            if alias == "chart":
                return base == "CHART" or hasattr(ph["object"], "insert_chart")
            if alias == "table":
                return base == "TABLE" or hasattr(ph["object"], "insert_table")
            if alias == "picture":
                return base == "PICTURE" or hasattr(ph["object"], "insert_picture")
            return base in priorities
        cands = [p for p in phs if p["cloneable"] and p["idx"] not in used_idx and want(p)]
        for prio in priorities:
            tier = [p for p in cands if _type_base(p["type"]) == prio]
            if tier:
                if alias == "caption" and len(tier) > 1:
                    # On multi-body layouts the later body is normally the caption.
                    named = [p for p in tier if any(tok in p["name"].casefold() for tok in ("caption", "图注", "说明"))]
                    return (named or tier)[-1]
                return tier[0]
        # If no type-tier candidate, allow a matching type token even if marked non-cloneable? No.
        raise OpFailure("slot_not_found", "no unused placeholder matches slot %r; available: %s" %
                        (slot, [(p["idx"], p["name"], p["type"]) for p in phs]))
    # last resort: normalized token contained in name
    loose = [p for p in phs if p["cloneable"] and p["idx"] not in used_idx and key in p["name"].casefold()]
    if len(loose) == 1:
        return loose[0]
    raise OpFailure("slot_not_found", "slot %r is not a known semantic alias and did not match one placeholder name" % slot)


def _region_emu(spec: dict[str, Any]):
    if "region" not in spec or spec["region"] is None:
        return None
    from pptx.util import Inches
    reg = spec["region"]
    if isinstance(reg, dict):
        try:
            vals = [float(reg[k]) for k in ("left", "top", "width", "height")]
        except Exception:
            raise OpFailure("invalid_fill", "region must contain numeric left, top, width, height in inches")
    elif isinstance(reg, (list, tuple)) and len(reg) == 4:
        try:
            vals = [float(v) for v in reg]
        except Exception:
            raise OpFailure("invalid_fill", "region list must contain four numbers in inches")
    else:
        raise OpFailure("invalid_fill", "region must be {left,top,width,height} in inches or [l,t,w,h]")
    if vals[2] <= 0 or vals[3] <= 0:
        raise OpFailure("invalid_fill", "region width/height must be positive")
    return tuple(int(Inches(v)) for v in vals)


def _ph_region(ph):
    return int(ph.left), int(ph.top), int(ph.width), int(ph.height)


def _optional_placeholder(slide, spec: dict[str, Any], used_idx: set[int]):
    """None when the caller supplied only an explicit region for a figure/table/chart."""
    if not any(spec.get(k) is not None for k in ("placeholder_idx", "placeholder_name", "slot")):
        return None
    return resolve_placeholder(slide, spec, used_idx)


def _clean_fill_spec(spec: dict[str, Any]) -> dict[str, Any]:
    return {k: v for k, v in spec.items() if k not in ("region", "path", "paragraphs", "text", "rows", "categories", "series", "values")}


def _do_text(slide, spec: dict[str, Any], used_idx: set[int]) -> dict[str, Any]:
    ph = resolve_placeholder(slide, spec, used_idx)
    obj = ph["object"]
    if not getattr(obj, "has_text_frame", False):
        raise OpFailure("slot_not_text", "placeholder %r (%s) has no text frame" % (ph["name"], ph["type"]))
    paras = _para_list(spec)
    set_textframe_plain(obj.text_frame, paras)
    used_idx.add(ph["idx"])
    return {"placeholder_idx": ph["idx"], "placeholder_name": ph["name"], "paragraph_count": len(paras)}


def _do_picture(slide, spec: dict[str, Any], used_idx: set[int], bases: list[Path]) -> dict[str, Any]:
    raw = spec.get("path")
    if not isinstance(raw, str) or not raw.strip():
        raise OpFailure("invalid_fill", "set_picture requires path")
    path = resolve_path(raw, bases)
    if path is None or not path.is_file():
        raise OpFailure("missing_figure", "figure file not found: %s (searched relative to plan/case/working directories)" % raw,
                        requested_path=raw, searched=[str(b) for b in bases])
    if path.suffix.lower() not in IMAGE_EXT and path.suffix.lower() not in (".svg", ".emf", ".wmf"):
        raise OpFailure("invalid_image", "unsupported picture extension: %s" % path.suffix)
    data = path.read_bytes()
    if not data:
        raise OpFailure("invalid_image", "picture file is empty: %s" % raw)
    want_ph = None
    try:
        want_ph = _optional_placeholder(slide, spec, used_idx)
    except OpFailure as exc:
        if exc.kind != "slot_not_found":
            raise
        # A semantic slot missing on the layout may still be placed using an explicit region.
    region = _region_emu(spec)
    used_geometry = False
    target_ph = want_ph
    if target_ph is not None and hasattr(target_ph["object"], "insert_picture"):
        try:
            pic = target_ph["object"].insert_picture(str(path))
        except Exception as exc:
            raise OpFailure("invalid_image", "python-pptx could not insert %s: %s: %s" % (raw, type(exc).__name__, exc))
        used_idx.add(target_ph["idx"])
        used_geometry = True
        method = "picture_placeholder"
    else:
        if region is None and target_ph is not None:
            region = _ph_region(target_ph["object"])
        if region is None:
            raise OpFailure("slot_not_found", "no picture placeholder matched and no explicit region was provided", requested=spec.get("slot"))
        try:
            pic = slide.shapes.add_picture(str(path), region[0], region[1], region[2], region[3])
        except Exception as exc:
            raise OpFailure("invalid_image", "python-pptx could not add picture %s: %s: %s" % (raw, type(exc).__name__, exc))
        method = "explicit_region" if "region" in spec and spec.get("region") is not None else "placeholder_geometry_fallback"
        if target_ph is not None:
            # picture was added at the non-picture placeholder's rectangle; consume it.
            used_idx.add(target_ph["idx"])
            try:
                target_ph["element"] = target_ph["object"]._element
                target_ph["object"]._element.getparent().remove(target_ph["object"]._element)
            except Exception:
                pass
    if spec.get("alt_text"):
        try:
            pic._element.nvPicPr.cNvPr.set("descr", str(spec["alt_text"]))
        except Exception:
            pass
    return {"shape_id": int(pic.shape_id), "shape_name": pic.name, "inserted_by": method,
            "source_file": str(path), "source_sha256": sha256_bytes(data), "bytes": len(data)}


def _chart_type(name: str):
    from pptx.enum.chart import XL_CHART_TYPE
    table = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED, "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED, "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
        "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
        "line": XL_CHART_TYPE.LINE_MARKERS, "line_markers": XL_CHART_TYPE.LINE_MARKERS,
        "line_plain": XL_CHART_TYPE.LINE,
        "pie": XL_CHART_TYPE.PIE, "doughnut": XL_CHART_TYPE.DOUGHNUT,
        "area": XL_CHART_TYPE.AREA, "area_stacked": XL_CHART_TYPE.AREA_STACKED,
    }
    if not isinstance(name, str) or name.lower() not in table:
        raise OpFailure("unsupported_chart_type", "chart_type must be one of %s" % sorted(table))
    return table[name.lower()]


def _do_chart(slide, spec: dict[str, Any], used_idx: set[int]) -> dict[str, Any]:
    from pptx.chart.data import CategoryChartData
    ctype = _chart_type(spec.get("chart_type"))
    cats = spec.get("categories")
    series = spec.get("series")
    if not isinstance(cats, list) or not cats:
        raise OpFailure("invalid_chart_data", "categories must be a non-empty list")
    if not isinstance(series, list) or not series:
        raise OpFailure("invalid_chart_data", "series must be a non-empty list of {name, values}")
    data = CategoryChartData()
    data.categories = [str(c) for c in cats]
    total_points = 0
    for si, s in enumerate(series, 1):
        if not isinstance(s, dict) or not isinstance(s.get("values"), list):
            raise OpFailure("invalid_chart_data", "series[%d] needs name and values" % si)
        vals = []
        for v in s["values"]:
            if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(float(v)):
                raise OpFailure("invalid_chart_data", "series[%d] contains a non-finite or non-numeric value: %r" % (si, v))
            vals.append(float(v))
        if len(vals) != len(cats):
            raise OpFailure("invalid_chart_data", "series[%d] has %d values for %d categories" % (si, len(vals), len(cats)))
        data.add_series(str(s.get("name", "Series %d" % si)), vals)
        total_points += len(vals)
    if str(spec.get("chart_type", "")).lower() in ("pie", "doughnut") and len(series) != 1:
        raise OpFailure("invalid_chart_data", "pie/doughnut charts require exactly one series")
    ph = None
    try:
        ph = _optional_placeholder(slide, spec, used_idx)
    except OpFailure as exc:
        if exc.kind != "slot_not_found":
            raise
    region = _region_emu(spec)
    try:
        if ph is not None and hasattr(ph["object"], "insert_chart"):
            frame = ph["object"].insert_chart(ctype, data)
            used_idx.add(ph["idx"])
            method = "chart_placeholder"
        else:
            if region is None and ph is not None:
                region = _ph_region(ph["object"])
            if region is None:
                raise OpFailure("slot_not_found", "no chart placeholder matched and no explicit region was provided")
            frame = slide.shapes.add_chart(ctype, region[0], region[1], region[2], region[3], data)
            method = "explicit_region" if spec.get("region") else "placeholder_geometry_fallback"
            if ph is not None:
                used_idx.add(ph["idx"])
                try:
                    ph["object"]._element.getparent().remove(ph["object"]._element)
                except Exception:
                    pass
    except OpFailure:
        raise
    except Exception as exc:
        raise OpFailure("chart_insert_failed", "python-pptx could not create chart: %s: %s" % (type(exc).__name__, exc))
    chart = frame.chart
    if spec.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = str(spec["title"])
    else:
        chart.has_title = False
    try:
        chart.has_legend = bool(spec.get("legend", len(series) > 1))
        if chart.has_legend:
            chart.legend.include_in_layout = False
        if spec.get("data_labels"):
            chart.plots[0].has_data_labels = True
    except Exception:
        pass
    return {"shape_id": int(frame.shape_id), "shape_name": frame.name, "inserted_by": method,
            "chart_type": spec.get("chart_type"), "series_count": len(series), "point_count": total_points,
            "data": {"categories": [str(c) for c in cats], "series": series}, "editable_word_table": False}


def _do_table(slide, spec: dict[str, Any], used_idx: set[int]) -> dict[str, Any]:
    rows_in = spec.get("rows")
    if not isinstance(rows_in, list) or not rows_in or not all(isinstance(r, list) for r in rows_in):
        raise OpFailure("invalid_table_data", "rows must be a non-empty list of row lists")
    nrows, ncols = len(rows_in), max(len(r) for r in rows_in)
    if ncols == 0:
        raise OpFailure("invalid_table_data", "table needs at least one column")
    rows = [[("" if c is None else str(c)) for c in r] + [""] * (ncols - len(r)) for r in rows_in]
    ph = None
    try:
        ph = _optional_placeholder(slide, spec, used_idx)
    except OpFailure as exc:
        if exc.kind != "slot_not_found":
            raise
    region = _region_emu(spec)
    try:
        if ph is not None and hasattr(ph["object"], "insert_table"):
            frame = ph["object"].insert_table(nrows, ncols)
            used_idx.add(ph["idx"])
            method = "table_placeholder"
        else:
            if region is None and ph is not None:
                region = _ph_region(ph["object"])
            if region is None:
                raise OpFailure("slot_not_found", "no table placeholder matched and no explicit region was provided")
            frame = slide.shapes.add_table(nrows, ncols, region[0], region[1], region[2], region[3])
            method = "explicit_region" if spec.get("region") else "placeholder_geometry_fallback"
            if ph is not None:
                used_idx.add(ph["idx"])
                try:
                    ph["object"]._element.getparent().remove(ph["object"]._element)
                except Exception:
                    pass
    except OpFailure:
        raise
    except Exception as exc:
        raise OpFailure("table_insert_failed", "python-pptx could not create table: %s: %s" % (type(exc).__name__, exc))
    table = frame.table
    if spec.get("col_widths") and len(spec["col_widths"]) == ncols:
        from pptx.util import Inches
        try:
            for i, w in enumerate(spec["col_widths"]):
                table.columns[i].width = Inches(float(w))
        except Exception:
            pass
    if spec.get("row_heights") and len(spec["row_heights"]) == nrows:
        from pptx.util import Inches
        try:
            for i, h in enumerate(spec["row_heights"]):
                table.rows[i].height = Inches(float(h))
        except Exception:
            pass
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            table.cell(ri, ci).text = val
    if spec.get("font_size_pt"):
        from pptx.util import Pt
        try:
            for ri in range(nrows):
                for ci in range(ncols):
                    for para in table.cell(ri, ci).text_frame.paragraphs:
                        for run in para.runs:
                            run.font.size = Pt(float(spec["font_size_pt"]))
        except Exception:
            pass
    return {"shape_id": int(frame.shape_id), "shape_name": frame.name, "inserted_by": method,
            "rows": nrows, "cols": ncols, "editable_table": True, "shape_hash": sha256_bytes(xml_bytes(frame._element))}


def apply_fills(slide, fills: list[dict[str, Any]], bases: list[Path], op_log: list[dict[str, Any]],
                failures: list[dict[str, Any]], slide_uid: str) -> set[int]:
    used_idx: set[int] = set()
    for fi, fill in enumerate(fills):
        if not isinstance(fill, dict):
            failures.append({"slide_uid": slide_uid, "fill_index": fi + 1, "kind": "invalid_fill", "message": "fill must be an object"})
            continue
        op = fill.get("op")
        rec: dict[str, Any] = {"slide_uid": slide_uid, "fill_index": fi + 1, "op": op, "slot": fill.get("slot"),
                               "placeholder_idx": fill.get("placeholder_idx"), "claim_ids": fill.get("claim_ids", [])}
        try:
            if op == "set_text":
                res = _do_text(slide, fill, used_idx)
            elif op == "set_picture":
                res = _do_picture(slide, fill, used_idx, bases)
            elif op == "set_chart":
                res = _do_chart(slide, fill, used_idx)
            elif op == "set_table":
                res = _do_table(slide, fill, used_idx)
            elif op == "set_notes":
                res = {"notes_set": True}
            else:
                raise OpFailure("unsupported_operation", "unsupported fill op: %r" % op)
            rec.update({"status": "applied", **res})
            op_log.append(rec)
        except OpFailure as exc:
            rec.update({"status": "blocked", "error_kind": exc.kind, "message": exc.message, "details": exc.details})
            op_log.append(rec)
            failures.append({"slide_uid": slide_uid, "fill_index": fi + 1, "op": op, "slot": fill.get("slot"),
                             "kind": exc.kind, "message": exc.message, "details": exc.details})
        except Exception as exc:
            rec.update({"status": "failed", "error_kind": "op_error", "message": "%s: %s" % (type(exc).__name__, exc)})
            op_log.append(rec)
            failures.append({"slide_uid": slide_uid, "fill_index": fi + 1, "op": op, "slot": fill.get("slot"),
                             "kind": "op_error", "message": "%s: %s" % (type(exc).__name__, exc)})
    return used_idx


def _cleanup_unfilled(slide, used_idx: set[int]) -> list[dict[str, Any]]:
    removed = []
    for ph in _ph_list(slide):
        if ph["idx"] in used_idx or not ph["cloneable"]:
            continue
        # A placeholder left empty in a newly generated deck is removed so that
        # no "click to add text" prompt masquerades as content. Layouts stay intact.
        try:
            name, ptype, idx = ph["name"], ph["type"], ph["idx"]
            ph["object"]._element.getparent().remove(ph["object"]._element)
            removed.append({"idx": idx, "name": name, "type": ptype})
        except Exception:
            pass
    return removed


def set_notes_plain(slide, text: str) -> None:
    tf = slide.notes_slide.notes_text_frame
    set_textframe_plain(tf, text.replace("\r\n", "\n").replace("\r", "\n").split("\n"))


def _fix_app_stats(members: dict[str, bytes]) -> None:
    raw = members.get("docProps/app.xml")
    if not raw:
        return
    try:
        root = parse_xml(raw)
        EP = "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}"
        slides_n = sum(1 for n in members if n.startswith("ppt/slides/slide") and n.endswith(".xml"))
        notes_n = sum(1 for n in members if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml"))
        for tag, val in (("Slides", slides_n), ("Notes", notes_n)):
            el = root.find(EP + tag)
            if el is not None:
                el.text = str(val)
        members["docProps/app.xml"] = xml_bytes(root)
    except Exception:
        pass


def build_from_template(template_path: str | Path, slide_specs: list[dict[str, Any]], bases: list[Path]) -> dict[str, Any]:
    """Build a fresh deck using only the template's masters/layouts.

    Returns bytes plus per-op truth. Caller decides how runtime failures map
    to uncertainties and overall status.
    """
    from pptx import Presentation
    template_path = Path(template_path)
    tbytes = template_path.read_bytes()
    prs = Presentation(io.BytesIO(tbytes))
    sld_list = prs.slides._sldIdLst
    for sld_id in list(sld_list):
        rid = sld_id.get(R + "id")
        try:
            prs.part.drop_rel(rid)
        except Exception:
            pass
        sld_list.remove(sld_id)
    op_log: list[dict[str, Any]] = []
    failures: list[dict[str, Any]] = []
    built: list[dict[str, Any]] = []
    for spec in slide_specs:
        uid = str(spec.get("id") or "slide-%d" % (len(built) + 1))
        layout, li, lerr = resolve_layout(prs, spec)
        if lerr is not None:
            failures.append({"slide_uid": uid, "kind": lerr.kind, "message": lerr.message, "op": "layout"})
            op_log.append({"slide_uid": uid, "op": "layout", "status": "blocked", "error_kind": lerr.kind, "message": lerr.message})
            continue
        try:
            slide = prs.slides.add_slide(layout)
        except Exception as exc:
            failures.append({"slide_uid": uid, "kind": "slide_create_failed", "message": "%s: %s" % (type(exc).__name__, exc), "op": "layout"})
            continue
        fills = spec.get("fills") or []
        if not isinstance(fills, list):
            fills = []
            failures.append({"slide_uid": uid, "kind": "invalid_fill", "message": "fills must be a list"})
        used = apply_fills(slide, fills, bases, op_log, failures, uid)
        notes = spec.get("notes")
        notes_set = False
        for fill in fills:
            if isinstance(fill, dict) and fill.get("op") == "set_notes":
                try:
                    set_notes_plain(slide, str(fill.get("text", "")))
                    notes_set = True
                except Exception as exc:
                    failures.append({"slide_uid": uid, "kind": "notes_write_failed", "op": "set_notes",
                                     "message": "%s: %s" % (type(exc).__name__, exc)})
        if isinstance(notes, str):
            try:
                set_notes_plain(slide, notes)
                notes_set = bool(notes.strip())
            except Exception as exc:
                failures.append({"slide_uid": uid, "kind": "notes_write_failed", "op": "notes",
                                 "message": "%s: %s" % (type(exc).__name__, exc)})
        removed = _cleanup_unfilled(slide, used)
        built.append({"uid": uid, "index": len(built) + 1, "layout_index": li, "layout": layout.name,
                      "part": str(slide.part.partname).lstrip("/"), "notes_set": notes_set, "removed_empty_placeholders": removed})
    buf = io.BytesIO()
    prs.save(buf)
    members = zip_members_safe(buf.getvalue())
    orig = zip_members_safe(tbytes)
    restored = []
    for name, raw in orig.items():
        if name.startswith(STYLE_PREFIXES) and name.endswith(".xml"):
            members[name] = raw
            restored.append(name)
    _fix_app_stats(members)
    out = make_zip(members, list(orig.keys()))
    # Independent reopen check after zip post-processing.
    chk = Presentation(io.BytesIO(out))
    if len(chk.slides) != len(built):
        raise RuntimeError("post-save slide count mismatch: %d vs %d" % (len(chk.slides), len(built)))
    return {"bytes": out, "ops": op_log, "failures": failures, "slides": built,
            "template_style_parts_restored": restored}
