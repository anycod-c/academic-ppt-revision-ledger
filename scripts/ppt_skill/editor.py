"""Atomic local edits on real PPTX packages.

User-facing numbering is 1-based: slide, paragraph, table row/column. All
addresses in one edit plan refer to the immutable base version, not to
intermediate states created by earlier ops in that same plan.

python-pptx is used only for structural bookkeeping (inserted/deleted slides
and adding a missing notes slide). Paragraph text, notes, table cells and image
parts are changed directly in OOXML; untouched base members are restored from
the base zip to guarantee byte preservation.
"""
from __future__ import annotations

import copy
import io
import posixpath
from pathlib import Path
from typing import Any

from lxml import etree

from .common import (
    NS, P, A, R, REL, CT, xml_bytes, parse_xml, zip_members_safe, make_zip,
    slide_refs, notes_path_for, rels_path, sha256_bytes, now_utc,
)
from . import builder
from .builder import OpFailure, set_notes_plain, apply_fills, _cleanup_unfilled
from .inspect_materials import resolve_path, IMAGE_EXT

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
PROTECTED_PREFIXES = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")
IMAGE_CT = {".png": "image/png", ".jpeg": "image/jpeg", ".jpg": "image/jpeg", ".gif": "image/gif",
            ".bmp": "image/bmp", ".tiff": "image/tiff", ".tif": "image/tiff", ".webp": "image/webp"}


class EditFailure(Exception):
    def __init__(self, kind: str, message: str, **details: Any):
        super().__init__(message)
        self.kind, self.message, self.details = kind, message, details


def _set_space(t_el, text: str) -> None:
    if text[:1].isspace() or text[-1:].isspace():
        t_el.set(XML_SPACE, "preserve")


def _is_blank(p) -> bool:
    return False


def new_paragraph_like(template, text: str):
    """New <a:p> with pPr/run rPr cloned from template; hyperlinks stripped."""
    if template is None:
        p = etree.Element(A + "p", nsmap={"a": NS["a"]})
        r = etree.SubElement(p, A + "r")
        t = etree.SubElement(r, A + "t")
        t.text = text
        _set_space(t, text)
        return p
    p = etree.Element(A + "p")
    ppr = template.find("./a:pPr", NS)
    end = template.find("./a:endParaRPr", NS)
    run0 = template.find("./a:r", NS)
    if ppr is not None:
        p.append(copy.deepcopy(ppr))
    run = copy.deepcopy(run0) if run0 is not None else etree.Element(A + "r")
    rpr = run.find("./a:rPr", NS)
    if rpr is not None:
        for tag in ("a:hlinkClick", "a:hlinkMouseOver", "a:hlinkMouseOut"):
            for h in rpr.findall(tag, NS):
                rpr.remove(h)
    t = run.find("./a:t", NS)
    if t is None:
        t = etree.SubElement(run, A + "t")
    t.text = text
    _set_space(t, text)
    p.append(run)
    if end is not None:
        p.append(copy.deepcopy(end))
    return p


def rewrite_txbody(txbody, new_paras: list[str], paragraph_1based: int | None = None) -> None:
    old = list(txbody.findall("./a:p", NS))
    if paragraph_1based is not None:
        if not isinstance(paragraph_1based, int) or not (1 <= paragraph_1based <= len(old)):
            raise EditFailure("paragraph_out_of_range", "paragraph %r out of range 1..%d" % (paragraph_1based, len(old)))
        if len(new_paras) != 1:
            raise EditFailure("invalid_paragraph_edit", "a single-paragraph rewrite must supply exactly one paragraph")
        oldp = old[paragraph_1based - 1]
        txbody.replace(oldp, new_paragraph_like(oldp, new_paras[0]))
    else:
        templates = [old[i] if i < len(old) else (old[-1] if old else None) for i in range(len(new_paras))]
        for op in old:
            txbody.remove(op)
        for i, txt in enumerate(new_paras):
            txbody.append(new_paragraph_like(templates[i], txt))


def _replace_occurrence_in_paragraph(p, needle: str, repl: str, occurrence: int) -> tuple[int, bool]:
    t_nodes = []
    for r in p.findall("./a:r", NS):
        t = r.find("./a:t", NS)
        if t is not None:
            t_nodes.append(t)
    texts = [t.text or "" for t in t_nodes]
    hay = "".join(texts)
    starts: list[int] = []
    pos = 0
    while True:
        i = hay.find(needle, pos)
        if i < 0:
            break
        starts.append(i)
        pos = i + len(needle)
    if len(starts) < occurrence:
        return len(starts), False
    s = starts[occurrence - 1]
    e = s + len(needle)
    offset = 0
    inserted = False
    for t, txt in zip(t_nodes, texts):
        ns, ne = offset, offset + len(txt)
        offset = ne
        if ne <= s or ns >= e:
            continue
        a = max(s, ns) - ns
        b = min(e, ne) - ns
        inject = repl if not inserted else ""
        inserted = True
        nt = txt[:a] + inject + txt[b:]
        t.text = nt
        _set_space(t, nt)
    return len(starts), True


def _shape_index(root) -> list[dict[str, Any]]:
    tree = root.find("./p:cSld/p:spTree", NS)
    out = []
    if tree is None:
        return out
    for el in tree:
        tag = etree.QName(el).localname
        if tag not in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            continue
        cnv = None
        for path in ("p:nvSpPr/p:cNvPr", "p:nvPicPr/p:cNvPr", "p:nvGraphicFramePr/p:cNvPr", "p:nvGrpSpPr/p:cNvPr", "p:nvCxnSpPr/p:cNvPr"):
            cnv = el.find(path, NS)
            if cnv is not None:
                break
        try:
            sid = int(cnv.get("id")) if cnv is not None else None
        except Exception:
            sid = None
        name = cnv.get("name", "") if cnv is not None else ""
        ph = el.find(".//p:nvPr/p:ph", NS)
        pidx = None
        if ph is not None:
            try:
                pidx = int(ph.get("idx", "0"))
            except Exception:
                pidx = 0
        out.append({"el": el, "kind": tag, "shape_id": sid, "name": name, "placeholder_idx": pidx})
    return out


def find_shape(root, target: Any) -> dict[str, Any]:
    if not isinstance(target, dict):
        raise EditFailure("invalid_target", "target must be an object with name, shape_id and/or placeholder_idx")
    sid = target.get("shape_id", target.get("id"))
    name = target.get("name", target.get("shape"))
    pidx = target.get("placeholder_idx")
    if sid is None and name is None and pidx is None:
        raise EditFailure("invalid_target", "target needs name, shape_id or placeholder_idx")
    matches = []
    for s in _shape_index(root):
        if sid is not None:
            try:
                if s["shape_id"] != int(sid):
                    continue
            except Exception:
                raise EditFailure("invalid_target", "shape_id must be an integer")
        if name is not None and s["name"] != str(name):
            continue
        if pidx is not None:
            try:
                if s["placeholder_idx"] != int(pidx):
                    continue
            except Exception:
                raise EditFailure("invalid_target", "placeholder_idx must be an integer")
        matches.append(s)
    if not matches:
        raise EditFailure("shape_not_found", "target %r not found on slide; available: %s" %
                          (target, [(s["shape_id"], s["name"], s["placeholder_idx"]) for s in _shape_index(root)]))
    if len(matches) > 1:
        raise EditFailure("shape_ambiguous", "target %r matches %d shapes; add shape_id" % (target, len(matches)))
    return matches[0]


def _txbody_of(shape):
    el = shape["el"]
    if shape["kind"] == "sp":
        return el.find("./p:txBody", NS)
    return None


def _do_rewrite_paragraphs(root, op) -> dict[str, Any]:
    shape = find_shape(root, op.get("target"))
    txbody = _txbody_of(shape)
    if txbody is None:
        raise EditFailure("target_not_text", "target %r has no text body" % op.get("target"))
    target = op["target"]
    p = target.get("paragraph")
    if p is not None and (isinstance(p, bool) or not isinstance(p, int) or p < 1):
        raise EditFailure("invalid_target", "target.paragraph must be a 1-based integer")
    paras = op.get("paragraphs")
    if not isinstance(paras, list) or not paras or not all(isinstance(x, (str, int, float)) for x in paras):
        raise EditFailure("invalid_paragraph_edit", "paragraphs must be a non-empty list of strings")
    rewrite_txbody(txbody, [str(x) for x in paras], p)
    old_count = len(txbody.findall("./a:p", NS))
    return {"shape_id": shape["shape_id"], "shape_name": shape["name"], "target_paragraph_1based": p,
            "new_paragraph_count": len(paras), "resulting_paragraph_count": old_count}


def _do_replace_text(root, op) -> dict[str, Any]:
    shape = find_shape(root, op.get("target"))
    txbody = _txbody_of(shape)
    if txbody is None:
        raise EditFailure("target_not_text", "target %r has no text body" % op.get("target"))
    find_text, repl = op.get("find"), op.get("replace")
    if not isinstance(find_text, str) or find_text == "" or not isinstance(repl, str):
        raise EditFailure("invalid_text_edit", "replace_text requires non-empty find and string replace")
    occ = op.get("occurrence", 1)
    if isinstance(occ, bool) or not isinstance(occ, int) or occ < 1:
        raise EditFailure("invalid_text_edit", "occurrence must be a positive integer")
    target = op["target"]
    pidx = target.get("paragraph")
    old_all = list(txbody.findall("./a:p", NS))
    if pidx is not None:
        if isinstance(pidx, bool) or not isinstance(pidx, int) or not (1 <= pidx <= len(old_all)):
            raise EditFailure("paragraph_out_of_range", "paragraph %r out of range" % pidx)
        candidates = [old_all[pidx - 1]]
    else:
        candidates = old_all
    remaining = occ
    for p in candidates:
        # Count matches first without changing anything.
        hay = "".join((t.text or "") for t in (r.find("./a:t", NS) for r in p.findall("./a:r", NS)) if t is not None)
        cnt = 0
        pos = 0
        while True:
            i = hay.find(find_text, pos)
            if i < 0:
                break
            cnt += 1
            pos = i + len(find_text)
        if cnt < remaining:
            remaining -= cnt
            continue
        cnt2, ok = _replace_occurrence_in_paragraph(p, find_text, repl, remaining)
        if ok:
            return {"shape_id": shape["shape_id"], "shape_name": shape["name"],
                    "paragraph_1based": old_all.index(p) + 1, "occurrence": occ, "find": find_text, "replace": repl}
    raise EditFailure("text_not_found", "find text %r (occurrence %d) was not found in the targeted runs" % (find_text, occ))


def _do_table_cell(root, op) -> dict[str, Any]:
    shape = find_shape(root, op.get("target"))
    if shape["kind"] != "graphicFrame":
        raise EditFailure("target_not_table", "target is not a graphicFrame/table")
    tbl = shape["el"].find(".//a:tbl", NS)
    if tbl is None:
        raise EditFailure("target_not_table", "target graphicFrame contains no table")
    cell = op.get("cell")
    if not isinstance(cell, dict):
        raise EditFailure("invalid_table_edit", "cell must be {row, col} 1-based")
    try:
        r, c = int(cell["row"]), int(cell["col"])
    except Exception:
        raise EditFailure("invalid_table_edit", "cell.row and cell.col must be integers")
    rows = tbl.findall("./a:tr", NS)
    if not (1 <= r <= len(rows)):
        raise EditFailure("cell_out_of_range", "row %d out of range 1..%d" % (r, len(rows)))
    cells = rows[r - 1].findall("./a:tc", NS)
    if not (1 <= c <= len(cells)):
        raise EditFailure("cell_out_of_range", "col %d out of range 1..%d" % (c, len(cells)))
    tc = cells[c - 1]
    if tc.get("hMerge") == "1" or tc.get("vMerge") == "1":
        raise EditFailure("cell_merged", "cell (%d,%d) is a merged continuation cell; target the origin cell" % (r, c))
    txbody = tc.find("./a:txBody", NS)
    if txbody is None:
        raise EditFailure("target_not_text", "table cell has no text body")
    text = op.get("text")
    if not isinstance(text, str):
        raise EditFailure("invalid_table_edit", "text must be a string")
    paras = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    rewrite_txbody(txbody, paras, None)
    return {"shape_id": shape["shape_id"], "shape_name": shape["name"], "row_1based": r, "col_1based": c,
            "new_text": text, "paragraphs_written": len(paras)}


def _do_replace_image(root, members: dict[str, bytes], slide_part: str, op, bases: list[Path]) -> dict[str, Any]:
    shape = find_shape(root, op.get("target"))
    if shape["kind"] != "pic":
        raise EditFailure("target_not_picture", "target is not a picture shape")
    pic = shape["el"]
    raw_path = op.get("path")
    if not isinstance(raw_path, str) or not raw_path.strip():
        raise EditFailure("invalid_image", "replace_image requires path")
    path = resolve_path(raw_path, bases)
    if path is None or not path.is_file():
        raise EditFailure("missing_figure", "replacement figure file not found: %s" % raw_path, requested_path=raw_path)
    data = path.read_bytes()
    if not data:
        raise EditFailure("invalid_image", "replacement figure file is empty")
    try:
        from PIL import Image
        with Image.open(io.BytesIO(data)) as im:
            fmt = (im.format or "").upper()
            iw, ih = im.size
    except Exception as exc:
        raise EditFailure("invalid_image", "cannot decode replacement raster image (%s): %s" % (type(exc).__name__, exc))
    ext_map = {"PNG": ".png", "JPEG": ".jpeg", "JPG": ".jpeg", "GIF": ".gif", "BMP": ".bmp", "TIFF": ".tiff", "WEBP": ".webp"}
    ext = ext_map.get(fmt)
    if not ext or not iw or not ih:
        raise EditFailure("invalid_image", "unsupported or dimension-less image format for replacement: %r" % fmt)
    blip = pic.find("./p:blipFill/a:blip", NS)
    if blip is None or not blip.get(R + "embed"):
        raise EditFailure("image_structure_unexpected", "picture has no embedded blip relationship")
    rid = blip.get(R + "embed")
    spath = rels_path(slide_part)
    rels_raw = members.get(spath)
    if rels_raw is None:
        raise EditFailure("image_structure_unexpected", "slide relationships part missing")
    srel_root = parse_xml(rels_raw)
    rel_el = None
    for rel in srel_root:
        if rel.get("Id") == rid:
            rel_el = rel
            break
    if rel_el is None:
        raise EditFailure("image_structure_unexpected", "image relationship %s not found" % rid)
    old_target = rel_el.get("Target", "")
    old_resolved = posixpath.normpath(posixpath.join(posixpath.dirname(slide_part), old_target))
    old_sha = sha256_bytes(members[old_resolved]) if old_resolved in members else None
    digest = sha256_bytes(data)
    media_part = "ppt/media/ledger_%s%s" % (digest[:12], ext)
    members[media_part] = data
    # Content type default for this extension (add only when missing).
    ct_raw = members.get("[Content_Types].xml")
    if ct_raw is None:
        raise EditFailure("image_structure_unexpected", "[Content_Types].xml missing")
    ct_root = parse_xml(ct_raw)
    ext_bare = ext.lstrip(".")
    have = False
    for d in ct_root.findall("ct:Default", NS):
        if (d.get("Extension") or "").lower() == ext_bare:
            if (d.get("ContentType") or "") != IMAGE_CT[ext]:
                raise EditFailure("image_structure_unexpected", "extension %s already mapped to a different content type" % ext)
            have = True
            break
    if not have:
        etree.SubElement(ct_root, CT + "Default", Extension=ext_bare, ContentType=IMAGE_CT[ext])
        members["[Content_Types].xml"] = xml_bytes(ct_root)
    rel_el.set("Target", posixpath.relpath(media_part, posixpath.dirname(slide_part)))
    members[spath] = xml_bytes(srel_root)
    # Geometry is preserved; aspect handling via srcRect only (no saved shape geometry writes).
    xfrm = pic.find("./p:spPr/a:xfrm", NS)
    frame_aspect = None
    if xfrm is not None:
        ext_el = xfrm.find("a:ext", NS)
        if ext_el is not None:
            try:
                frame_aspect = int(ext_el.get("cx")) / int(ext_el.get("cy"))
            except Exception:
                frame_aspect = None
    mode = op.get("crop_mode", "cover")
    if mode not in ("keep", "cover", "stretch"):
        raise EditFailure("invalid_image", "crop_mode must be keep, cover or stretch")
    img_aspect = iw / ih
    fracs = {"l": 0.0, "t": 0.0, "r": 0.0, "b": 0.0}
    if mode == "cover" and frame_aspect:
        if img_aspect > frame_aspect:
            fracs["l"] = fracs["r"] = (1.0 - frame_aspect / img_aspect) / 2.0
        elif img_aspect < frame_aspect:
            fracs["t"] = fracs["b"] = (1.0 - img_aspect / frame_aspect) / 2.0
    bf = pic.find("./p:blipFill", NS)
    sr = pic.find("./p:blipFill/a:srcRect", NS)
    if mode == "keep":
        if sr is not None:
            try:
                fracs = {k: int(sr.get(k, "0")) / 100000.0 for k in ("l", "t", "r", "b")}
            except Exception:
                pass
    elif mode == "stretch":
        if sr is not None:
            bf.remove(sr)
    else:  # cover
        if sr is None:
            sr = etree.Element(A + "srcRect")
            blip2 = bf.find("./a:blip", NS)
            bf.insert(bf.index(blip2) + 1 if blip2 is not None else 0, sr)
        # remove any unrelated attrs; set the four canonical sides
        for k in ("l", "t", "r", "b"):
            sr.set(k, str(int(round(fracs[k] * 100000))))
    if op.get("alt_text") is not None:
        cnv = pic.find("./p:nvPicPr/p:cNvPr", NS)
        if cnv is not None:
            cnv.set("descr", str(op["alt_text"]))
    return {"shape_id": shape["shape_id"], "shape_name": shape["name"], "old_media_part": old_resolved,
            "old_media_sha256": old_sha, "new_media_part": media_part, "new_media_sha256": digest,
            "new_bytes": len(data), "image_format": fmt, "image_pixels": [iw, ih],
            "crop_mode": mode, "crop_fractions": {k: round(v, 6) for k, v in fracs.items()},
            "geometry_preserved": True, "source_file": str(path)}


def _do_set_notes_raw(members: dict[str, bytes], slide_part: str, paragraphs: list[str]) -> dict[str, Any] | None:
    npart = notes_path_for(members, slide_part)
    if not npart or npart not in members:
        return None
    root = parse_xml(members[npart])
    body = None
    for sp in root.findall(".//p:sp", NS):
        ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is not None and (ph.get("type") == "body"):
            body = sp.find("./p:txBody", NS)
            break
    if body is None:
        raise EditFailure("notes_structure_unexpected", "notes slide has no body placeholder text shape")
    rewrite_txbody(body, paragraphs, None)
    members[npart] = xml_bytes(root)
    return {"notes_part": npart, "paragraph_count": len(paragraphs)}


def apply_edits(base_bytes: bytes, base_uids: list[str], plan: dict[str, Any], bases: list[Path]) -> dict[str, Any]:
    """Apply all ops or raise EditFailure before returning any new package."""
    base_members = zip_members_safe(base_bytes)
    refs = slide_refs(base_members)
    if len(refs) != len(base_uids):
        raise EditFailure("base_uid_mismatch", "base uid count does not match deck slide count")
    by_slide = {i: ref for i, ref in enumerate(refs, 1)}
    edits = plan.get("edits") or []
    members = dict(base_members)
    raw_dirty = False
    records: dict[int, dict[str, Any]] = {}
    touched_uids: set[str] = set()
    deleted: set[int] = set(op["slide"] for op in edits if op.get("op") == "delete_slide")
    inserted_ops: list[tuple[int, dict[str, Any]]] = []
    pending_notes: dict[int, list[str]] = {}
    notes_present_overrides: dict[int, bool] = {}

    # Pre-compute inserted slide uids.
    used_uids = set(base_uids)
    insert_uids: dict[int, str] = {}
    for ei, op in enumerate(edits):
        if op.get("op") == "insert_slide_after":
            spec = op["slide"]
            uid = spec.get("id") if isinstance(spec.get("id"), str) and spec.get("id").strip() else "ins:%s" % (op.get("id") or ("E%d" % (ei + 1)))
            if uid in used_uids:
                raise EditFailure("duplicate_slide_id", "inserted slide id %r collides with an existing/inserted slide" % uid)
            used_uids.add(uid)
            insert_uids[ei] = uid

    for ei, op in enumerate(edits):
        opid = op.get("id") or "E%d" % (ei + 1)
        kind = op.get("op")
        try:
            if kind in ("insert_slide_after", "delete_slide"):
                if kind == "insert_slide_after":
                    inserted_ops.append((ei, op))
                rec = {"op_id": opid, "op": kind, "status": "applied", "slide": op.get("after") or op.get("slide"),
                       "staged": True}
                if kind == "delete_slide":
                    rec["slide"] = op["slide"]
                records[ei] = rec
                continue
            si = op["slide"]
            if si in deleted:
                raise EditFailure("invalid_edit_plan", "slide %d is both edited and deleted in the same transaction" % si)
            ref = by_slide[si]
            uid = base_uids[si - 1]
            spart = ref["part"]
            root = parse_xml(members[spart])
            touched_uids.add(uid)
            if kind == "rewrite_paragraphs":
                det = _do_rewrite_paragraphs(root, op)
                members[spart] = xml_bytes(root)
                raw_dirty = True
            elif kind == "replace_text":
                det = _do_replace_text(root, op)
                members[spart] = xml_bytes(root)
                raw_dirty = True
            elif kind == "update_table_cell":
                det = _do_table_cell(root, op)
                members[spart] = xml_bytes(root)
                raw_dirty = True
            elif kind == "replace_image":
                det = _do_replace_image(root, members, spart, op, bases)
                members[spart] = xml_bytes(root)
                raw_dirty = True
            elif kind == "set_notes":
                paras = op.get("paragraphs") if isinstance(op.get("paragraphs"), list) else str(op.get("text", "")).replace("\r\n", "\n").replace("\r", "\n").split("\n")
                paras = [str(p) for p in paras]
                res = _do_set_notes_raw(members, spart, paras)
                if res is None:
                    pending_notes[si] = paras
                    det = {"notes_created_via": "python-pptx-notes-master-helper", "paragraph_count": len(paras)}
                else:
                    det = res
                    raw_dirty = True
                notes_present_overrides[si] = any(str(p).strip() for p in paras)
            else:
                raise EditFailure("unsupported_operation", "unsupported edit op %r" % kind)
            records[ei] = {"op_id": opid, "op": kind, "status": "applied", "slide": si, "uid": uid, **({"claim_ids": op.get("claim_ids")} if op.get("claim_ids") is not None else {}), "details": det}
        except EditFailure as exc:
            raise EditFailure(exc.kind, "%s (op %s on slide %s)" % (exc.message, opid, op.get("slide", op.get("after"))), op_id=opid, op=kind, partial_ops=records) from exc
        except OpFailure as exc:
            raise EditFailure(exc.kind, "%s (op %s)" % (exc.message, opid), op_id=opid, op=kind) from exc
        except Exception as exc:
            raise EditFailure("op_error", "op %s failed: %s: %s" % (opid, type(exc).__name__, exc), op_id=opid, op=kind) from exc

    raw_members = dict(members)
    raw_changed = {n for n in raw_members if n in base_members and raw_members[n] != base_members[n]} if raw_dirty or pending_notes else set()
    raw_changed = {n for n in raw_changed if n not in ("[Content_Types].xml",)}
    raw_added = [n for n in raw_members if n not in base_members]
    need_helper = bool(inserted_ops or deleted or pending_notes) or raw_dirty
    # Even raw-only edits are reopened with python-pptx to certify the package is readable.
    from pptx import Presentation
    new_uids: list[str]
    if inserted_ops or deleted or pending_notes:
        prs = Presentation(io.BytesIO(make_zip(raw_members)))
        sld_lst = prs.slides._sldIdLst
        old_elements = list(sld_lst)
        if len(old_elements) != len(refs):
            raise EditFailure("postcondition_failed", "unexpected slide id list length before structural edits")
        # Notes creation for base slides must happen while base indexes are still intact.
        for si, paras in pending_notes.items():
            if si in deleted:
                continue
            try:
                slide = prs.slides[si - 1]
                set_notes_plain(slide, "\n".join(paras))
            except Exception as exc:
                raise EditFailure("notes_write_failed", "could not create notes slide for slide %d: %s: %s" % (si, type(exc).__name__, exc))
        for si in sorted(deleted):
            el = old_elements[si - 1]
            rid = el.get(R + "id")
            sld_lst.remove(el)
            try:
                prs.part.drop_rel(rid)
            except Exception:
                pass
        new_elems_by_anchor: dict[int, list[tuple[Any, str, dict[str, Any]]]] = {}
        for ei, op in inserted_ops:
            spec = op["slide"]
            uid = insert_uids[ei]
            layout, li, lerr = builder.resolve_layout(prs, spec)
            if lerr is not None:
                raise EditFailure(lerr.kind, "%s (insert %s)" % (lerr.message, op.get("id") or ei + 1), op_id=op.get("id"), op="insert_slide_after")
            try:
                ns = prs.slides.add_slide(layout)
            except Exception as exc:
                raise EditFailure("slide_create_failed", "could not create inserted slide: %s: %s" % (type(exc).__name__, exc))
            new_el = list(sld_lst)[-1]
            fails: list[dict[str, Any]] = []
            oplog: list[dict[str, Any]] = []
            fills = spec.get("fills") or []
            used = apply_fills(ns, fills, bases, oplog, fails, uid)
            if fails:
                f = fails[0]
                raise EditFailure(f["kind"], "inserted slide %s: %s" % (uid, f["message"]), op_id=op.get("id"), fill_failure=f)
            notes_ok = False
            try:
                for fill in fills:
                    if isinstance(fill, dict) and fill.get("op") == "set_notes":
                        set_notes_plain(ns, str(fill.get("text", "")))
                if isinstance(spec.get("notes"), str):
                    set_notes_plain(ns, spec["notes"])
                try:
                    notes_ok = bool(ns.notes_slide.notes_text_frame.text.strip())
                except Exception:
                    notes_ok = False
            except Exception as exc:
                raise EditFailure("notes_write_failed", "could not write notes on inserted slide: %s: %s" % (type(exc).__name__, exc))
            removed = _cleanup_unfilled(ns, used)
            anchor = int(op.get("after", 0))
            new_elems_by_anchor.setdefault(anchor, []).append((new_el, uid, {
                "slide_id": spec.get("id") or uid, "layout_index": li, "layout": layout.name,
                "notes_present": notes_ok, "removed_empty_placeholders": removed,
                "fills": [{k: v for k, v in r.items() if k not in ("data",)} for r in oplog],
            }))
        # Rebuild slide order: inserted after anchor; base order preserved otherwise.
        final_elements: list[Any] = []
        final_uids: list[str] = []
        for el, uid, info in new_elems_by_anchor.get(0, []):
            final_elements.append(el)
            final_uids.append(uid)
        for si in range(1, len(refs) + 1):
            if si not in deleted:
                final_elements.append(old_elements[si - 1])
                final_uids.append(base_uids[si - 1])
            for el, uid, info in new_elems_by_anchor.get(si, []):
                final_elements.append(el)
                final_uids.append(uid)
        for el in list(sld_lst):
            sld_lst.remove(el)
        for el in final_elements:
            sld_lst.append(el)
        buf = io.BytesIO()
        prs.save(buf)
        s2 = zip_members_safe(buf.getvalue())
        new_uids = final_uids
        # Fill staged op records for inserted slides (address uid in details).
        for ei, op in inserted_ops:
            uid = insert_uids[ei]
            for anchor, items in new_elems_by_anchor.items():
                for _, iuid, info in items:
                    if iuid == uid:
                        records[ei]["uid"] = uid
                        records[ei]["new_index"] = new_uids.index(uid) + 1
                        records[ei]["details"] = info
                        notes_present_overrides[("new", uid)] = info["notes_present"]
        for ei, op in enumerate(edits):
            if op.get("op") == "delete_slide":
                records[ei]["uid"] = base_uids[op["slide"] - 1]
    else:
        s2 = raw_members
        new_uids = list(base_uids)
    # ------------------------- preserve / restore boundary -------------------------
    final = dict(s2)
    # Existing style parts are always byte-identical to base. Newly created notes
    # master/theme parts (absent in base) stay.
    for n in base_members:
        if n.startswith(PROTECTED_PREFIXES) and n in final:
            final[n] = base_members[n]
    # Raw-edit results must survive any python-pptx save.
    for n in raw_changed:
        if n in final and final[n] == base_members[n] and n in raw_members:
            final[n] = raw_members[n]
    for n in raw_added:
        if n not in final and n in raw_members:
            final[n] = raw_members[n]
    # Allowed base membership changes from the structural helper.
    deleted_parts: set[str] = set()
    for si in deleted:
        p = by_slide[si]["part"]
        deleted_parts.add(p)
        deleted_parts.add(rels_path(p))
        np = notes_path_for(base_members, p)
        if np:
            deleted_parts.add(np)
            deleted_parts.add(rels_path(np))
    # Untouched base slides (not raw-edited, not pending-notes rel targets) get raw base bytes back.
    for si, ref in by_slide.items():
        p = ref["part"]
        if si in deleted:
            continue
        uid = base_uids[si - 1]
        touched = uid in touched_uids or si in pending_notes
        if not touched:
            if p not in final:
                raise EditFailure("unexpected_slide_loss", "untouched slide %d disappeared from saved package" % si)
            final[p] = base_members[p]
            rp = rels_path(p)
            if rp in base_members and rp in final:
                final[rp] = base_members[rp]
            np = notes_path_for(base_members, p)
            if np and np in base_members and np in final:
                final[np] = base_members[np]
                nr = rels_path(np)
                if nr in base_members and nr in final:
                    final[nr] = base_members[nr]
    # Reject any access to removed base parts except the explicitly deleted slides.
    for n in base_members:
        if n not in final and n not in deleted_parts:
            # python-pptx may drop unreferenced media after deleting slides; that is allowed only for deleted-slide media.
            media_replacement = any(x.startswith("ppt/slides/_rels/") and x.endswith(".rels") for x in raw_changed)
            if not ((deleted or media_replacement) and (n.startswith("ppt/media/") or n.startswith("ppt/charts/") or n.startswith("ppt/embeddings/"))):
                raise EditFailure("unexpected_part_removed", "base package member disappeared: %s" % n)
    # Invariant checks before returning bytes.
    for n in base_members:
        if n.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")) and n in final and final[n] != base_members[n]:
            raise EditFailure("transaction_boundary_violation", "style part changed: %s" % n)
    out_bytes = make_zip(final, list(s2.keys()) + [n for n in final if n not in s2])
    # Independent reopen and slide count check.
    try:
        reopened = Presentation(io.BytesIO(out_bytes))
        if len(reopened.slides) != len(new_uids):
            raise EditFailure("postcondition_failed", "reopened slide count %d != expected %d" % (len(reopened.slides), len(new_uids)))
        if len(new_uids) == 0:
            raise EditFailure("postcondition_failed", "edit would leave a deck with zero slides")
    except EditFailure:
        raise
    except Exception as exc:
        raise EditFailure("postcondition_failed", "saved package cannot be reopened: %s: %s" % (type(exc).__name__, exc))
    return {"bytes": out_bytes, "new_uids": new_uids,
            "ops": [records[i] for i in sorted(records)],
            "notes_present_overrides": {str(k): v for k, v in notes_present_overrides.items()},
            "raw_changed_parts": sorted(raw_changed)}
