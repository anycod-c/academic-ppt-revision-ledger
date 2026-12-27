"""Per-page and package diff computed from actual PPTX bytes.

The diff records what changed, never what the plan claimed should change.
"""
from __future__ import annotations

import posixpath
from typing import Any

from .common import (
    NS, P, A, R, REL, sha256_bytes, zip_members_safe, parse_xml, slide_refs,
    notes_path_for, rels_path, rels_map,
)

STYLE_PREFIXES = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")


def _cnvpr(el):
    for path in ("p:nvSpPr/p:cNvPr", "p:nvPicPr/p:cNvPr", "p:nvGraphicFramePr/p:cNvPr", "p:nvGrpSpPr/p:cNvPr"):
        found = el.find(path, NS)
        if found is not None:
            return found
    return None


def _paragraph_texts(tx_body) -> list[str]:
    if tx_body is None:
        return []
    return ["".join(t.text or "" for t in p.findall(".//a:t", NS)) for p in tx_body.findall("a:p", NS)]


def _notes_text(members: dict[str, bytes], part: str | None) -> str:
    if not part or part not in members:
        return ""
    try:
        root = parse_xml(members[part])
        for sp in root.findall(".//p:sp", NS):
            ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", NS)
            if ph is not None and ph.get("type") == "body":
                return "\n".join(_paragraph_texts(sp.find("./p:txBody", NS)))
        # fallback: any non-placeholder text shape
        return "\n".join("\n".join(_paragraph_texts(sp.find("./p:txBody", NS))) for sp in root.findall(".//p:sp", NS)).strip()
    except Exception:
        return ""


def slide_core(members: dict[str, bytes], part: str) -> dict[str, Any]:
    xml = members[part]
    rels = rels_map(members, part)
    root = parse_xml(xml)
    texts: list[dict[str, Any]] = []
    pictures: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    charts: list[dict[str, Any]] = []
    title = ""
    for sp in root.findall("./p:cSld/p:spTree/p:sp", NS):
        cnv = _cnvpr(sp)
        sid = int(cnv.get("id", "0")) if cnv is not None else 0
        name = cnv.get("name", "") if cnv is not None else ""
        paras = _paragraph_texts(sp.find("./p:txBody", NS))
        ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", NS)
        ptype = ph.get("type") if ph is not None else None
        rec = {"shape_id": sid, "name": name, "paragraphs": paras}
        if ptype:
            rec["placeholder_type"] = ptype
        texts.append(rec)
        if ptype in ("title", "ctrTitle") and not title:
            title = " ".join(p for p in paras if p).strip()
    for pic in root.findall("./p:cSld/p:spTree/p:pic", NS):
        cnv = _cnvpr(pic)
        sid = int(cnv.get("id", "0")) if cnv is not None else 0
        name = cnv.get("name", "") if cnv is not None else ""
        blip = pic.find("./p:blipFill/a:blip", NS)
        rid = blip.get(R + "embed") if blip is not None else None
        target = rels.get(rid or "", {}).get("resolved")
        sha = sha256_bytes(members[target]) if target in members else None
        src_rect = pic.find("./p:blipFill/a:srcRect", NS)
        crop = {k: src_rect.get(k, "0") for k in ("l", "t", "r", "b")} if src_rect is not None else {}
        xfrm = pic.find("./p:spPr/a:xfrm", NS)
        geom = {}
        if xfrm is not None:
            off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
            if off is not None and ext is not None:
                geom = {"x": int(off.get("x", "0")), "y": int(off.get("y", "0")),
                        "cx": int(ext.get("cx", "0")), "cy": int(ext.get("cy", "0"))}
        pictures.append({"shape_id": sid, "name": name, "media_sha256": sha, "target": target,
                         "crop": crop, "geometry_emu": geom, "descr": cnv.get("descr", "") if cnv is not None else ""})
    for gf in root.findall("./p:cSld/p:spTree/p:graphicFrame", NS):
        cnv = _cnvpr(gf)
        sid = int(cnv.get("id", "0")) if cnv is not None else 0
        name = cnv.get("name", "") if cnv is not None else ""
        tbl = gf.find(".//a:tbl", NS)
        if tbl is not None:
            rows = []
            for tr in tbl.findall("./a:tr", NS):
                row = []
                for tc in tr.findall("./a:tc", NS):
                    row.append("\n".join(p for p in _paragraph_texts(tc.find("./a:txBody", NS))))
                rows.append(row)
            tables.append({"shape_id": sid, "name": name, "rows": rows})
        chart_ref = gf.find(".//c:chart", {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"})
        if chart_ref is not None:
            rid = chart_ref.get(R + "id")
            target = rels.get(rid or "", {}).get("resolved")
            charts.append({"shape_id": sid, "name": name, "target": target,
                           "sha256": sha256_bytes(members[target]) if target in members else None})
    npart = notes_path_for(members, part)
    notes = _notes_text(members, npart)
    layout_part = None
    for rel in rels.values():
        if rel["type"].endswith("/slideLayout"):
            layout_part = rel["resolved"]
            break
    layout_sha = sha256_bytes(members[layout_part]) if layout_part in members else None
    rel_items = sorted((rid, r["type"], r["target"], sha256_bytes(members[r["resolved"]]) if r["resolved"] in members else None)
                       for rid, r in rels.items())
    effective = sha256_bytes((xml + repr([(a, b, c, d) for a, b, c, d in rel_items]).encode()
                              + (members.get(npart, b"") if npart else b"")))
    return {
        "part": part, "title": title, "texts": texts, "pictures": pictures, "tables": tables,
        "charts": charts, "notes": notes, "notes_sha256": sha256_bytes(members[npart]) if npart in members else None,
        "notes_part": npart, "layout_part": layout_part, "layout_sha256": layout_sha,
        "xml_sha256": sha256_bytes(xml), "rels_sha256": sha256_bytes(members.get(rels_path(part), b"")),
        "content_sha256": effective,
    }


def _modified_detail(old: dict[str, Any], new: dict[str, Any]) -> dict[str, Any]:
    components: list[str] = []
    detail: dict[str, Any] = {}
    if old["title"] != new["title"]:
        detail["title"] = {"old": old["title"], "new": new["title"]}
        components.append("title")
    if old["notes_sha256"] != new["notes_sha256"]:
        detail["notes"] = {"old": old["notes"], "new": new["notes"]}
        components.append("notes")
    if old["layout_part"] != new["layout_part"]:
        detail["layout"] = {"old": old["layout_part"], "new": new["layout_part"]}
        components.append("layout")
    old_texts = {t["shape_id"]: t for t in old["texts"]}
    new_texts = {t["shape_id"]: t for t in new["texts"]}
    text_changes, text_added, text_removed = [], [], []
    for sid in sorted(set(old_texts) | set(new_texts)):
        a, b = old_texts.get(sid), new_texts.get(sid)
        if a is None:
            text_added.append(b)
        elif b is None:
            text_removed.append(a)
        elif a["paragraphs"] != b["paragraphs"]:
            changed = [i + 1 for i in range(max(len(a["paragraphs"]), len(b["paragraphs"])))
                       if (a["paragraphs"][i] if i < len(a["paragraphs"]) else None) !=
                          (b["paragraphs"][i] if i < len(b["paragraphs"]) else None)]
            text_changes.append({"shape_id": sid, "name": b["name"], "changed_paragraphs_1based": changed,
                                 "old_paragraphs": a["paragraphs"], "new_paragraphs": b["paragraphs"]})
            components.append("text:%s" % b["name"])
    if text_added or text_removed:
        detail["shapes_added"] = text_added
        detail["shapes_removed"] = text_removed
    if text_changes:
        detail["text_changes"] = text_changes
    old_pics = {p["shape_id"]: p for p in old["pictures"]}
    new_pics = {p["shape_id"]: p for p in new["pictures"]}
    pic_changes = []
    for sid in sorted(set(old_pics) & set(new_pics)):
        a, b = old_pics[sid], new_pics[sid]
        if a != b:
            change = {"shape_id": sid, "name": b["name"], "old_media_sha256": a["media_sha256"],
                      "new_media_sha256": b["media_sha256"], "geometry_changed": a["geometry_emu"] != b["geometry_emu"],
                      "crop_changed": a["crop"] != b["crop"]}
            if a["media_sha256"] != b["media_sha256"]:
                components.append("image:%s" % b["name"])
            if a["crop"] != b["crop"]:
                components.append("crop:%s" % b["name"])
            pic_changes.append(change)
    if pic_changes:
        detail["picture_changes"] = pic_changes
    if [p for p in old["pictures"] if p["shape_id"] not in new_pics] or [p for p in new["pictures"] if p["shape_id"] not in old_pics]:
        detail["pictures_added_or_removed"] = True
        components.append("pictures_added_or_removed")
    old_tbl = {t["shape_id"]: t for t in old["tables"]}
    new_tbl = {t["shape_id"]: t for t in new["tables"]}
    table_changes = []
    for sid in sorted(set(old_tbl) & set(new_tbl)):
        a, b = old_tbl[sid], new_tbl[sid]
        if a["rows"] != b["rows"]:
            cells = []
            for ri in range(max(len(a["rows"]), len(b["rows"]))):
                ra = a["rows"][ri] if ri < len(a["rows"]) else []
                rb = b["rows"][ri] if ri < len(b["rows"]) else []
                for ci in range(max(len(ra), len(rb))):
                    va = ra[ci] if ci < len(ra) else None
                    vb = rb[ci] if ci < len(rb) else None
                    if va != vb:
                        cells.append({"row_1based": ri + 1, "col_1based": ci + 1, "old": va, "new": vb})
            table_changes.append({"shape_id": sid, "name": b["name"], "cells": cells})
            components.append("table:%s" % b["name"])
    if table_changes:
        detail["table_changes"] = table_changes
    old_ch = {c["shape_id"]: c for c in old["charts"]}
    new_ch = {c["shape_id"]: c for c in new["charts"]}
    chart_changes = []
    for sid in sorted(set(old_ch) & set(new_ch)):
        if old_ch[sid]["sha256"] != new_ch[sid]["sha256"]:
            chart_changes.append({"shape_id": sid, "name": new_ch[sid]["name"],
                                  "old_sha256": old_ch[sid]["sha256"], "new_sha256": new_ch[sid]["sha256"]})
            components.append("chart:%s" % new_ch[sid]["name"])
    if chart_changes:
        detail["chart_changes"] = chart_changes
    if old["xml_sha256"] != new["xml_sha256"] and not components:
        components.append("xml:other")
        detail["other_xml_changed"] = True
    elif old["xml_sha256"] != new["xml_sha256"] and "xml" not in [c.split(":")[0] for c in components]:
        # formatting/geometry may have changed without a text-visible difference
        detail["other_xml_changed"] = True
    if old["rels_sha256"] != new["rels_sha256"]:
        components.append("relationships")
    detail["components_changed"] = sorted(set(components))
    return detail


def _pack_public(core: dict[str, Any]) -> dict[str, Any]:
    return {k: core[k] for k in ("part", "title", "texts", "tables", "charts", "notes", "notes_sha256", "layout_part")} | {
        "pictures": [{k: p[k] for k in ("shape_id", "name", "media_sha256", "crop", "descr")} for p in core["pictures"]],
        "layout_sha256": core["layout_sha256"], "xml_sha256": core["xml_sha256"],
    }


def diff_decks(old_bytes: bytes, new_bytes: bytes, old_uids: list[str] | None = None,
               new_uids: list[str] | None = None) -> dict[str, Any]:
    old_m, new_m = zip_members_safe(old_bytes), zip_members_safe(new_bytes)
    old_refs, new_refs = slide_refs(old_m), slide_refs(new_m)
    old_uids = old_uids or [str(i + 1) for i in range(len(old_refs))]
    new_uids = new_uids or [str(i + 1) for i in range(len(new_refs))]
    if len(old_uids) != len(old_refs) or len(new_uids) != len(new_refs):
        raise ValueError("uid count does not match slide count")
    if len(set(old_uids)) != len(old_uids) or len(set(new_uids)) != len(new_uids):
        raise ValueError("slide uids must be unique")
    old_cores = {uid: slide_core(old_m, ref["part"]) for uid, ref in zip(old_uids, old_refs)}
    new_cores = {uid: slide_core(new_m, ref["part"]) for uid, ref in zip(new_uids, new_refs)}
    pages: list[dict[str, Any]] = []
    for ni, uid in enumerate(new_uids, 1):
        nc = new_cores[uid]
        if uid not in old_cores:
            pages.append({"uid": uid, "change": "added", "old_index": None, "new_index": ni,
                          "title": nc["title"], "snapshot": _pack_public(nc)})
            continue
        oc = old_cores[uid]
        oi = old_uids.index(uid) + 1
        if oc["content_sha256"] == nc["content_sha256"] and oc["content_sha256"] == nc["content_sha256"]:
            # content hash equality is a sufficient same-page test, not a claim about every byte.
            pages.append({"uid": uid, "change": "moved" if oi != ni else "unchanged", "old_index": oi,
                          "new_index": ni, "title": nc["title"], "old_title": oc["title"]})
        else:
            pages.append({"uid": uid, "change": "modified", "old_index": oi, "new_index": ni,
                          "title": oc["title"], "new_title": nc["title"], "details": _modified_detail(oc, nc)})
    for oi, uid in enumerate(old_uids, 1):
        if uid not in new_cores:
            pages.append({"uid": uid, "change": "removed", "old_index": oi, "new_index": None,
                          "title": old_cores[uid]["title"], "snapshot": _pack_public(old_cores[uid])})
    pages.sort(key=lambda p: (p["new_index"] is None, p["new_index"] or 0, p["old_index"] or 0))
    counts = {k: sum(1 for p in pages if p["change"] == k) for k in ("added", "modified", "removed", "unchanged", "moved")}
    changed_members = sorted(n for n in set(old_m) & set(new_m) if old_m[n] != new_m[n])
    added_members = sorted(n for n in set(new_m) - set(old_m))
    removed_members = sorted(n for n in set(old_m) - set(new_m))
    style_changed = [n for n in changed_members if n.startswith(STYLE_PREFIXES)]
    style_removed = [n for n in removed_members if n.startswith(STYLE_PREFIXES)]
    style_added = [n for n in added_members if n.startswith(STYLE_PREFIXES)]
    return {
        "schema": "academic-ppt.diff/1",
        "summary": counts | {
            "changed_pages_new_indexes": [p["new_index"] for p in pages if p["change"] in ("modified", "added")],
            "untouched_pages_new_indexes": [p["new_index"] for p in pages if p["change"] == "unchanged"],
            "removed_pages_old_indexes": [p["old_index"] for p in pages if p["change"] == "removed"],
        },
        "pages": pages,
        "package": {
            "changed_member_count": len(changed_members), "added_member_count": len(added_members),
            "removed_member_count": len(removed_members), "changed_members": changed_members,
            "added_members": added_members, "removed_members": removed_members,
            "style_parts_changed_or_removed": style_changed + style_removed,
            "style_parts_added": style_added, "style_parts_intact": not style_changed and not style_removed,
        },
    }
