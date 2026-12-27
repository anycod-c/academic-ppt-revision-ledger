"""Revision-ledger workflow: build, adopt, edit, rollback, export bridge,
audit and honest result persistence. All state lives inside the workspace."""
from __future__ import annotations

import copy
import os
import re
import shutil
import time
from pathlib import Path
from typing import Any

from . import SKILL_NAME, SKILL_VERSION
from .common import (
    now_utc, read_json, write_json_atomic, write_bytes_atomic, append_jsonl, sha256_bytes,
    sha256_file, file_record, zip_members_safe, make_zip, slide_refs, sha256_file as sha_file,
    is_valid_pptx_bytes,
)
from .inspect_materials import (
    discover_case_assets, load_case_obj, discover_renderers, inspect_pptx_bytes, run_inspect,
    build_materials_index, resolve_path, total_index_text, norm_ws, material_summary,
)
from .builder import build_from_template
from .diffing import diff_decks, slide_core
from .inspect_materials import find_theme_fonts
from .editor import apply_edits, EditFailure
from .rendering import (
    audit_pdf, rasterize_pdf, try_local_export, probe_fonts, discover_renderers as _rp,
)

PLAN_SCHEMA = "academic-ppt.plan/1"
FILL_OPS = {"set_text", "set_picture", "set_chart", "set_table", "set_notes"}
EDIT_OPS = {"rewrite_paragraphs", "replace_text", "set_notes", "replace_image", "insert_slide_after", "delete_slide", "update_table_cell"}
CLAIM_STATUS = {"supported", "uncertain", "missing", "conflicting"}
MANAGED_RESULT_KEYS = {
    "schema", "skill", "generated_at", "case_id", "status", "status_reasons", "request", "inputs",
    "outputs", "slide_plan", "evidence_map", "claims", "sources", "change_ledger", "diff_path",
    "audit_path", "uncertainties", "omissions", "render", "versions", "checks", "contract",
    "next_actions", "limitations", "advisories", "last_attempt",
}
LIMITATIONS = [
    "Technical checks (openable PPTX, notes present, evidence links, page-count diff, PDF page count) do not certify scientific correctness or presentation quality.",
    "Quote verification is exact-substring based on the locally extracted material index after whitespace normalisation; PDF extraction/optional parser limits can yield quote_not_found.",
    "PDF ingestion binds an Agent-provided real export to the current version by hash/time; scripts cannot cryptographically prove which tool produced it.",
    "Visual review is recorded from the named reviewer's page-by-page inspection and is not an automated vision judgement.",
    "Automatic replay of a partially applied plan is intentionally disabled; start a new output workspace from the desired plan.",
]
DISPOSITION = {
    "missing_figure": "未插入缺失图片，未生成任何替代曲线/占位图；保留图注并请求原图或可核验数据后重试。",
    "missing_material": "保留其他已核实内容；向用户请求缺失材料，不以推测补写。",
    "layout_not_found": "停止生成该页；对照 inspection.template.layouts 的名称或 layout_index 修订 plan。",
    "slot_not_found": "模板槽位不足：该槽位未写入；改用 inspection 中可用 placeholder_idx，或为图/表/图提供显式 region。",
    "slot_not_text": "该槽位不支持文本；检查 placeholder 类型并换用标题/正文/图注槽位。",
    "slot_ambiguous": "槽位不唯一；改用 placeholder_idx 或 shape_id 精确定位。",
    "invalid_image": "未替换图片；提供可解码的 PNG/JPEG/GIF/BMP/TIFF/WEBP 原图后重试。",
    "invalid_chart_data": "未创建图表；核对 categories/series 长度与有限数值，绝不从位图反推精确数值。",
    "unsupported_chart_type": "未创建图表；改用支持的可编辑图表类型。",
    "unsupported_operation": "未执行该操作；检查计划中的 op 名称。",
    "notes_missing": "该页无讲稿；补充 notes 后重建或修订；当前页保留但不算完整成功。",
    "page_budget_omitted": "按显式降级策略省略；可另存附录、放宽页数限制，或拆分汇报。",
    "page_budget_underflow": "未补造额外页面；放宽精确页数或提供更多已核实内容。",
    "required_role_missing": "缺少必需叙事角色；补充对应内容页或调整约束（不得静默改约束）。",
    "claim_uncertain": "保留不确定标注；补充证据或请求作者确认。",
    "claim_missing": "该主张缺证据；删除/改写为明确缺口，或补充来源。",
    "claim_conflicting": "并列呈现冲突来源且不作无依据裁决；请求一手数据或作者澄清。",
    "claim_without_evidence": "补充定位到具体页/段/表/行的证据；未核实前不得标为 supported。",
    "direct_quote_unverified": "直接引语未在索引文本中定位；核对原文、修正引语，或降级为有定位的转述。",
    "evidence_locator_missing": "补充具体定位（页、节、段、表、行）后再作为支持证据。",
    "missing_font": "本机字体枚举未发现声明字体；在目标机器确认/安装字体后用真实渲染复核，可能发生替换。",
}
PROTECTED = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")


def _rid(n: int) -> str:
    return "RV%03d" % n


def _issues(state: dict[str, Any]) -> list[dict[str, Any]]:
    return [x for x in state.get("delivery_issues", []) if x.get("blocking", True)] + list(state.get("audit_issues") or [])


def _issue(code: str, message: str, blocking: bool = True, **extra: Any) -> dict[str, Any]:
    return {"code": code, "message": message, "blocking": blocking, **{k: v for k, v in extra.items() if v is not None}}


def _blocking_unc(u: dict[str, Any]) -> bool:
    return bool(u.get("blocks_success") is True or u.get("severity") in ("blocking", "error", "fatal"))


def _add_unc(state: dict[str, Any], unc: dict[str, Any], *, runtime: bool = False) -> dict[str, Any]:
    u = dict(unc)
    if runtime or not u.get("id"):
        n = state["counters"]["runtime_uncertainty"] + 1
        state["counters"]["runtime_uncertainty"] = n
        u["id"] = _rid(n)
        u.setdefault("source", "runtime")
    else:
        u.setdefault("source", "plan")
    u.setdefault("severity", "warning")
    if runtime:
        u["severity"] = "blocking"
        u["blocks_success"] = True
    u.setdefault("kind", "unspecified")
    u.setdefault("disposition", DISPOSITION.get(u.get("kind"), "记录为未决事项；补充材料或能力后重试。"))
    state["uncertainties"].append(u)
    return u


def _runtime_unc_for_failure(state: dict[str, Any], failure: dict[str, Any], slides_by_uid: dict[str, dict[str, Any]]) -> dict[str, Any]:
    uid = failure.get("slide_uid")
    info = slides_by_uid.get(uid, {})
    return _add_unc(state, {
        "kind": failure.get("kind", "op_error"), "message": failure.get("message", "operation failed"),
        "severity": "blocking", "blocks_success": True, "source": "runtime",
        "slide_uid": uid, "slide_id": info.get("id"), "slide_title": info.get("title"),
        "op": failure.get("op"), "fill_index": failure.get("fill_index"), "details": failure.get("details"),
    }, runtime=True)


def _bases(*items: Any) -> list[Path]:
    out: list[Path] = []
    for it in items:
        if not it:
            continue
        p = Path(it)
        if p.is_file():
            p = p.parent
        try:
            p = p.resolve()
        except Exception:
            pass
        if p not in out:
            out.append(p)
    return out


def _case_id(case: dict[str, Any]) -> Any:
    for k in ("case_id", "caseId", "id"):
        v = case.get(k)
        if isinstance(v, (str, int)) and not isinstance(v, bool) and str(v).strip():
            return v
    return None


def _required_fields(case: dict[str, Any]) -> list[str]:
    oc = case.get("output_contract") if isinstance(case, dict) else None
    req: list[str] = []
    if isinstance(oc, list):
        req = [x for x in oc if isinstance(x, str)]
    elif isinstance(oc, dict):
        for k in ("required", "required_fields", "fields"):
            v = oc.get(k)
            if isinstance(v, list):
                req += [x for x in v if isinstance(x, str)]
        props = oc.get("properties")
        if isinstance(props, dict):
            for k, v in props.items():
                if isinstance(v, dict) and v.get("required") is True:
                    req.append(k)
    out = []
    for x in req:
        if x not in out:
            out.append(x)
    return out


# --------------------------------------------------------------------------- validation

def load_plan(path: str | Path) -> tuple[dict[str, Any], Path]:
    p = Path(path).expanduser().resolve()
    if not p.is_file():
        raise ValueError("plan file not found: %s" % p)
    try:
        plan = read_json(p)
    except Exception as exc:
        raise ValueError("plan is not valid UTF-8 JSON: %s" % exc)
    if not isinstance(plan, dict):
        raise ValueError("plan root must be a JSON object")
    return plan, p


def validate_plan(plan: dict[str, Any], expected: str) -> list[str]:
    errors: list[str] = []
    if not isinstance(plan, dict):
        return ["plan root must be a JSON object"]
    mode = plan.get("mode")
    if mode not in (expected, "new", "new_from_template" if expected == "new_from_template" else expected):
        errors.append("plan.mode is %r but this command needs %r" % (mode, expected))
    if "schema" in plan and not (isinstance(plan["schema"], str) and plan["schema"].startswith("academic-ppt.plan/")):
        errors.append("unsupported plan schema: %r" % plan.get("schema"))
    for key in ("slides", "claims", "sources", "uncertainties", "omissions", "edits", "claims_remove"):
        if key in plan and plan[key] is not None and not isinstance(plan[key], list):
            errors.append("%s must be a list" % key)
    for key in ("slides", "claims", "sources", "uncertainties"):
        seen: set[str] = set()
        for i, item in enumerate(plan.get(key) or []):
            if not isinstance(item, dict):
                errors.append("%s[%d] must be an object" % (key, i))
                continue
            ident = item.get("id")
            if key != "slides" or "id" in item:
                if not isinstance(ident, str) or not ident.strip():
                    errors.append("%s[%d].id must be a non-empty string" % (key, i))
                elif ident in seen:
                    errors.append("duplicate %s id: %s" % (key, ident))
                else:
                    seen.add(ident)
    for i, s in enumerate(plan.get("sources") or []):
        if isinstance(s, dict) and not isinstance(s.get("path"), str):
            errors.append("sources[%d].path must be a string" % i)
    for i, c in enumerate(plan.get("claims") or []):
        if not isinstance(c, dict):
            continue
        if c.get("status") not in CLAIM_STATUS:
            errors.append("claims[%d].status must be one of %s" % (i, sorted(CLAIM_STATUS)))
        if not isinstance(c.get("text"), str) or not c.get("text", "").strip():
            errors.append("claims[%d].text must be a non-empty string" % i)
        ev = c.get("evidence", [])
        if ev is not None and not isinstance(ev, list):
            errors.append("claims[%d].evidence must be a list" % i)
        if isinstance(ev, list):
            for j, e in enumerate(ev):
                if not isinstance(e, dict) or not isinstance(e.get("source"), str):
                    errors.append("claims[%d].evidence[%d] needs a string source id" % (i, j))
    for i, u in enumerate(plan.get("uncertainties") or []):
        if isinstance(u, dict) and not isinstance(u.get("kind"), str):
            errors.append("uncertainties[%d].kind must be a string" % i)
    schema_mode = expected
    if schema_mode in ("new_from_template", "adopt_existing"):
        slides = plan.get("slides")
        if not isinstance(slides, list) or not slides:
            errors.append("slides must be a non-empty list")
            slides = []
        for i, s in enumerate(slides):
            if not isinstance(s, dict):
                errors.append("slides[%d] must be an object" % i)
                continue
            if not isinstance(s.get("role"), str) or not s.get("role", "").strip():
                errors.append("slides[%d].role must be a non-empty string" % i)
            for k in ("claim_ids", "fills"):
                if k in s and s[k] is not None and not isinstance(s[k], list):
                    errors.append("slides[%d].%s must be a list" % (i, k))
            if schema_mode == "new_from_template":
                if s.get("layout") is None and s.get("layout_index") is None:
                    errors.append("slides[%d] needs layout name or layout_index" % i)
                for j, f in enumerate(s.get("fills") or []):
                    if not isinstance(f, dict) or f.get("op") not in FILL_OPS:
                        errors.append("slides[%d].fills[%d] has unknown op %r" % (i, j, (f or {}).get("op") if isinstance(f, dict) else f))
        constraints = plan.get("constraints") or {}
        if not isinstance(constraints, dict):
            errors.append("constraints must be an object")
        else:
            for k in ("exact_slides", "max_slides", "min_slides"):
                v = constraints.get(k)
                if v is not None and (isinstance(v, bool) or not isinstance(v, int) or v < 0):
                    errors.append("constraints.%s must be a non-negative integer" % k)
            if constraints.get("on_overflow") not in (None, "block", "degrade"):
                errors.append("constraints.on_overflow must be block or degrade")
            if constraints.get("on_underflow") not in (None, "block", "degrade"):
                errors.append("constraints.on_underflow must be block or degrade")
    if schema_mode == "edit_existing":
        edits = plan.get("edits")
        if not isinstance(edits, list) or not edits:
            errors.append("edits must be a non-empty list")
            edits = []
        for i, e in enumerate(edits):
            if not isinstance(e, dict):
                errors.append("edits[%d] must be an object" % i)
                continue
            op = e.get("op")
            if op not in EDIT_OPS:
                errors.append("edits[%d] has unknown op %r" % (i, op))
                continue
            if op == "insert_slide_after":
                if not isinstance(e.get("slide"), dict):
                    errors.append("edits[%d].slide must be an object" % i)
                continue
            if isinstance(e.get("slide"), bool) or not isinstance(e.get("slide"), int) or e["slide"] < 1:
                errors.append("edits[%d].slide must be a 1-based integer" % i)
            if op not in ("delete_slide", "set_notes") and not isinstance(e.get("target"), dict):
                errors.append("edits[%d].target must be an object" % i)
            if op == "rewrite_paragraphs":
                ps = e.get("paragraphs")
                if not isinstance(ps, list) or not ps or not all(isinstance(x, str) for x in ps):
                    errors.append("edits[%d].paragraphs must be a non-empty list of strings" % i)
                elif isinstance(e.get("target"), dict) and e["target"].get("paragraph") is not None and len(ps) != 1:
                    errors.append("edits[%d] rewrites a single paragraph so must provide exactly one paragraph" % i)
            if op == "replace_text" and (not isinstance(e.get("find"), str) or not e.get("find") or not isinstance(e.get("replace"), str)):
                errors.append("edits[%d] replace_text needs non-empty find and string replace" % i)
            if op == "replace_image" and not isinstance(e.get("path"), str):
                errors.append("edits[%d].path must be a string" % i)
            if op == "set_notes" and not isinstance(e.get("text"), str) and not isinstance(e.get("paragraphs"), list):
                errors.append("edits[%d] set_notes needs text or paragraphs" % i)
            if op == "update_table_cell" and (not isinstance(e.get("cell"), dict) or not isinstance(e.get("text"), str)):
                errors.append("edits[%d] update_table_cell needs cell {row,col} and text" % i)
    return errors


def normalize_plan(plan: dict[str, Any]) -> dict[str, Any]:
    p = copy.deepcopy(plan)
    for i, s in enumerate(p.get("slides") or []):
        if isinstance(s, dict) and not s.get("id"):
            s["id"] = "s%d" % (i + 1)
    if "edits" in p and isinstance(p["edits"], list):
        for i, e in enumerate(p["edits"]):
            if isinstance(e, dict) and not e.get("id"):
                e["id"] = "E%d" % (i + 1)
    p.setdefault("claims", [])
    p.setdefault("sources", [])
    p.setdefault("uncertainties", [])
    p.setdefault("omissions", [])
    return p


def validate_edit_against_base(plan: dict[str, Any], base_uids: list[str]) -> list[str]:
    errs: list[str] = []
    n = len(base_uids)
    edits = plan.get("edits") or []
    deleted = set()
    for i, e in enumerate(edits):
        if not isinstance(e, dict):
            continue
        op = e.get("op")
        if op == "delete_slide":
            if isinstance(e.get("slide"), int) and not (1 <= e["slide"] <= n):
                errs.append("edits[%d].slide %r out of base range 1..%d" % (i, e.get("slide"), n))
            else:
                deleted.add(e.get("slide"))
        if op == "insert_slide_after":
            a = e.get("after", 0)
            if isinstance(a, bool) or not isinstance(a, int) or not (0 <= a <= n):
                errs.append("edits[%d].after must be 0..%d (0 means before slide 1)" % (i, n))
        if op != "insert_slide_after" and isinstance(e.get("slide"), int) and e["slide"] > n:
            errs.append("edits[%d].slide %d out of base range 1..%d" % (i, e["slide"], n))
    for i, e in enumerate(edits):
        if not isinstance(e, dict):
            continue
        if e.get("op") != "insert_slide_after" and e.get("op") != "delete_slide" and e.get("slide") in deleted:
            errs.append("edits[%d] targets slide %s which is deleted in the same plan" % (i, e.get("slide")))
        if e.get("op") == "insert_slide_after":
            a = e.get("after", 0)
            if a in deleted:
                errs.append("edits[%d] inserts after slide %s which is deleted in the same plan" % (i, a))
        if e.get("op") == "insert_slide_after" and isinstance(e.get("slide"), dict):
            s = e["slide"]
            if not isinstance(s.get("role"), str) or not s.get("role", "").strip():
                errs.append("edits[%d].slide.role must be a non-empty string" % i)
            for k in ("claim_ids", "fills"):
                if k in s and s[k] is not None and not isinstance(s[k], list):
                    errs.append("edits[%d].slide.%s must be a list" % (i, k))
            for j, f in enumerate(s.get("fills") or []):
                if not isinstance(f, dict) or f.get("op") not in FILL_OPS:
                    errs.append("edits[%d].slide.fills[%d] has unknown op" % (i, j))
            sid = s.get("id")
            if isinstance(sid, str) and sid in base_uids:
                errs.append("edits[%d].slide.id %r collides with an existing slide uid" % (i, sid))
        if "claim_ids" in e and e["claim_ids"] is not None and not isinstance(e["claim_ids"], list):
            errs.append("edits[%d].claim_ids must be a list" % i)
    for k, v in (plan.get("slide_claims") or {}).items() if isinstance(plan.get("slide_claims"), dict) else []:
        try:
            si = int(k)
        except Exception:
            errs.append("slide_claims key %r is not a slide number" % k)
            continue
        if not (1 <= si <= n) or si in deleted:
            errs.append("slide_claims references missing/deleted base slide %s" % k)
        if not isinstance(v, list) or not all(isinstance(x, str) for x in v):
            errs.append("slide_claims[%r] must be a list of claim ids" % k)
    if "slide_claims" in plan and not isinstance(plan["slide_claims"], dict):
        errs.append("slide_claims must be an object mapping base slide number to claim id list")
    return errs


def _resolve_sources(sources: list[dict[str, Any]], bases: list[Path], material_index: dict[str, Any] | None) -> dict[str, dict[str, Any]]:
    idx = (material_index or {}).get("sources", [])
    by_path = {os.path.normcase(str(Path(s["path"]).resolve())): s for s in idx if s.get("path")}
    by_id = {s.get("id"): s for s in idx}
    by_sha = {s.get("sha256"): s for s in idx if s.get("sha256")}
    out: dict[str, dict[str, Any]] = {}
    for s in sources:
        sid = s["id"]
        p = resolve_path(s.get("path"), bases)
        sha = sha_file(p) if p and p.is_file() else None
        mat = None
        if p:
            mat = by_path.get(os.path.normcase(str(p)))
        if mat is None:
            mat = by_id.get(sid) or (by_sha.get(sha) if sha else None)
        out[sid] = {"id": sid, "path": str(p) if p else s.get("path"), "sha256": sha,
                    "input_exists": bool(p and p.is_file()), "material_id": mat.get("id") if mat else None,
                    "locator_tip": s.get("locator")}
    return out


def _claim_output(claim: dict[str, Any], sources: dict[str, dict[str, Any]], mat_sources: dict[str, dict[str, Any]]) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    c = copy.deepcopy(claim)
    evs_out: list[dict[str, Any]] = []
    problems: list[dict[str, Any]] = []
    cid = c.get("id")
    for ev in c.get("evidence") or []:
        e = copy.deepcopy(ev)
        sid = e.get("source")
        src = sources.get(sid)
        e["source_path"] = src.get("path") if src else None
        e["source_sha256"] = src.get("sha256") if src else None
        mat = mat_sources.get(src.get("material_id")) if src and src.get("material_id") else None
        quote = e.get("quote")
        kind = e.get("kind", "paraphrase")
        e["kind"] = kind
        if not isinstance(e.get("locator"), str) or not e["locator"].strip():
            e["verification"] = "locator_missing"
            problems.append(_issue("evidence_locator_missing", "claim %s has evidence without a locator" % cid, claim_id=cid))
        elif mat is None:
            e["verification"] = "source_not_indexed"
        elif not isinstance(quote, str) or not quote.strip():
            e["verification"] = "not_checked_no_quote"
        elif not mat.get("inspectable", False):
            e["verification"] = "source_not_text_indexable"
            if kind == "direct":
                problems.append(_issue("direct_quote_unverified", "claim %s: direct quote cannot be checked because source %s is not text-indexable" % (cid, sid), claim_id=cid))
        else:
            hay = norm_ws(total_index_text(mat))
            needle = norm_ws(quote)
            if needle and needle in hay:
                e["verification"] = "quote_found"
            else:
                e["verification"] = "quote_not_found"
                if kind == "direct":
                    problems.append(_issue("direct_quote_unverified", "claim %s: direct quote not found in indexed text of %s" % (cid, sid), claim_id=cid))
        evs_out.append(e)
    c["evidence"] = evs_out
    status = c.get("status")
    if status == "supported":
        if not evs_out:
            problems.append(_issue("claim_without_evidence", "supported claim %s has no evidence" % cid, claim_id=cid))
    else:
        problems.append(_issue("claim_%s" % status, "claim %s is marked %s; it cannot count as fully supported" % (cid, status), claim_id=cid))
    c["evidence_count"] = len(evs_out)
    c["verification_summary"] = sorted(set(e.get("verification", "") for e in evs_out))
    return c, problems


def build_evidence_map(state: dict[str, Any], slides_meta: list[dict[str, Any]], material_index: dict[str, Any] | None) -> tuple[dict[str, Any], list[dict[str, Any]], dict[str, dict[str, Any]]]:
    sources = _resolve_sources(state.get("sources") or [], state.get("bases") or [Path.cwd()], material_index)
    mat_by_id = {s.get("id"): s for s in (material_index or {}).get("sources", [])}
    claims_out: dict[str, dict[str, Any]] = {}
    issues: list[dict[str, Any]] = []
    for claim in state.get("claims") or []:
        if not isinstance(claim, dict) or not claim.get("id"):
            continue
        co, probs = _claim_output(claim, sources, mat_by_id)
        claims_out[co["id"]] = co
        issues.extend(probs)
    slides_out: list[dict[str, Any]] = []
    for i, meta in enumerate(slides_meta, 1):
        cids = meta.get("claim_ids") or []
        if not isinstance(cids, list):
            cids = []
        absent = [c for c in cids if c not in claims_out]
        for c in absent:
            issues.append(_issue("claim_reference_missing", "slide %d (%s) references undefined claim %s" % (i, meta.get("uid"), c)))
        if not cids and not meta.get("evidence_exempt"):
            issues.append(_issue("evidence_exemption_missing", "slide %d (%s) has no claim_ids and is not explicitly evidence-exempt" % (i, meta.get("uid"))))
        if not cids and meta.get("evidence_exempt") and not str(meta.get("exemption_reason") or "").strip():
            issues.append(_issue("evidence_exemption_reason_missing", "slide %d is evidence-exempt without exemption_reason" % i))
        sc = [claims_out[c] for c in cids if c in claims_out]
        slides_out.append({
            "index": i, "uid": meta.get("uid"), "id": meta.get("id", meta.get("uid")), "role": meta.get("role"),
            "title": meta.get("title", ""), "layout": meta.get("layout"), "claim_ids": cids,
            "claims": sc, "evidence_exempt": bool(meta.get("evidence_exempt")),
            "exemption_reason": meta.get("exemption_reason"), "notes_present": bool(meta.get("notes_present")),
            "uncertainty_ids": [],
        })
    # Add flattened evidence view for quick audit.
    for so in slides_out:
        so["evidence"] = [{"claim_id": c["id"], **e} for c in so["claims"] for e in c.get("evidence", [])]
    evidence_map = {
        "schema": "academic-ppt.evidence-map/1", "generated_at": now_utc(),
        "sources": [{"id": s["id"], "path": s["path"], "sha256": s["sha256"], "input_exists": s["input_exists"], "material_id": s["material_id"]} for s in sources.values()],
        "slides": slides_out, "claims": list(claims_out.values()),
    }
    return evidence_map, _dedupe_issues(issues), sources


def _dedupe_issues(issues: list[dict[str, Any]]) -> list[dict[str, Any]]:
    seen = set()
    out = []
    for it in issues:
        key = (it.get("code"), it.get("message"))
        if key in seen:
            continue
        seen.add(key)
        out.append(it)
    return out


def _refresh_evidence_links(evidence_map: dict[str, Any], uncertainties: list[dict[str, Any]]) -> dict[str, Any]:
    em = copy.deepcopy(evidence_map)
    for s in em.get("slides", []):
        uid = s.get("uid")
        s["uncertainty_ids"] = [u.get("id") for u in uncertainties
                                if u.get("slide_uid") == uid or uid in (u.get("slide_uids") or [])]
    return em


def _deck_meta(deck_bytes: bytes) -> list[dict[str, Any]]:
    from pptx import Presentation
    from io import BytesIO
    prs = Presentation(BytesIO(deck_bytes))
    out = []
    for s in prs.slides:
        title = ""
        try:
            if s.shapes.title is not None:
                title = (s.shapes.title.text or "").strip()
        except Exception:
            pass
        if not title:
            for sh in s.shapes:
                if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                    title = sh.text_frame.text.strip().split("\n")[0][:160]
                    break
        try:
            notes = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ""
        except Exception:
            notes = ""
        out.append({"title": title, "layout": s.slide_layout.name, "notes_present": bool(notes.strip()), "notes": notes})
    return out


# --------------------------------------------------------------------------- state & result

def _new_state(out: Path, case: dict[str, Any], case_path: Path | None, plan_path: Path | None, *, bases: list[Path]) -> dict[str, Any]:
    return {
        "schema": "academic-ppt.workspace/1", "skill": {"name": SKILL_NAME, "version": SKILL_VERSION},
        "created_at": now_utc(), "updated_at": now_utc(),
        "case_id": _case_id(case), "case_snapshot": case or {}, "case_path": str(case_path) if case_path else None,
        "case_sha256": sha_file(case_path) if case_path else None,
        "plan_path": str(plan_path) if plan_path else None,
        "bases": [str(b) for b in bases], "inputs": [],
        "current_version": None, "versions": [], "slide_order": [],
        "counters": {"version": 0, "runtime_uncertainty": 0, "attempt": 0},
        "material_index_path": "inspection/material_index.json",
        "claims": [], "sources": [], "uncertainties": [], "omissions": [], "delivery_issues": [],
        "advisories": [], "render": {"version_id": None, "pdf": None, "pdf_audit": None, "previews": None,
                                    "visual_review": None, "last_attempt": None, "history": []},
        "renderer_last_attempt": None,
        "last_attempt": None, "checks": {}, "last_request": {},
    }


def _load_state(out: Path) -> dict[str, Any]:
    sp = out / "workspace.json"
    if not sp.is_file():
        raise FileNotFoundError("workspace.json not found in %s; run build or adopt first" % out)
    return read_json(sp)


def _save_state(out: Path, state: dict[str, Any]) -> None:
    state["updated_at"] = now_utc()
    clean = {k: v for k, v in state.items() if not str(k).startswith("_")}
    write_json_atomic(out / "workspace.json", clean)
    write_json_atomic(out / "versions" / "index.json", {"schema": "academic-ppt.versions/1", "current_version": state.get("current_version"), "versions": state.get("versions", [])})


def _load_ledger(out: Path) -> dict[str, Any]:
    p = out / "change_ledger.json"
    if p.is_file():
        try:
            return read_json(p)
        except Exception:
            pass
    return {"schema": "academic-ppt.ledger/1", "created_at": now_utc(), "revisions": [], "evidence_changes": [], "failed_attempts": []}


def _save_ledger(out: Path, ledger: dict[str, Any]) -> None:
    write_json_atomic(out / "change_ledger.json", ledger)


def _append_ledger(out: Path, revision: dict[str, Any], evidence_change: dict[str, Any] | None = None) -> None:
    ledger = _load_ledger(out)
    ledger["revisions"].append(revision)
    if evidence_change is not None:
        ledger["evidence_changes"].append(evidence_change)
    _save_ledger(out, ledger)


def _log(out: Path, event: dict[str, Any]) -> None:
    append_jsonl(out / "logs" / "run.jsonl", event)


def _render_issues(state: dict[str, Any], out: Path) -> list[dict[str, Any]]:
    cur = state.get("current_version")
    r = state.get("render") or {}
    nslides = len(state.get("slide_order") or [])
    issues: list[dict[str, Any]] = []
    if not cur:
        return [_issue("no_deliverable", "No deck version exists yet.")]
    if r.get("version_id") != cur or not r.get("pdf"):
        stale = bool(r.get("version_id") and r.get("version_id") != cur)
        issues.append(_issue("export_missing_or_stale" if stale else "export_missing",
                             "Current version %s has no ingested real PDF export%s." % (cur, " (an older export is stale)" if stale else "")))
        la = state.get("renderer_last_attempt")
        if la and la.get("kind") == "renderer_missing":
            issues.append(_issue("local_renderer_missing", la.get("message", "local renderer missing")))
        return issues
    pdf = r.get("pdf") or {}
    pp = out / pdf.get("path", "exports/deck.pdf")
    if not pp.is_file() or sha_file(pp) != pdf.get("sha256"):
        issues.append(_issue("export_file_missing_or_changed", "Recorded PDF is absent or its hash no longer matches workspace provenance."))
        return issues
    pa = r.get("pdf_audit") or {}
    for e in pa.get("errors") or []:
        issues.append(_issue("export_audit_error", str(e)))
    if pa.get("pages") is not None and pa.get("pages") != nslides:
        issues.append(_issue("export_page_count_mismatch", "PDF has %s pages but current deck has %d slides." % (pa.get("pages"), nslides)))
    if pa.get("fonts_all_embedded") is False:
        issues.append(_issue("font_not_embedded", "PDF font descriptors not marked embedded for: %s" % ", ".join(pa.get("non_embedded_fonts") or [])))
    if pa.get("font_substitution_suspected"):
        issues.append(_issue("font_substitution_suspected", "None of the declared deck fonts was seen in PDF font names; possible font substitution."))
    prev = r.get("previews") or {}
    files = prev.get("files") or []
    if not prev.get("ok") or len(files) != nslides:
        issues.append(_issue("previews_missing_or_incomplete", "Real per-page raster previews are missing or incomplete."))
    else:
        for f in files:
            fp = out / "exports" / "previews" / f.get("file", "")
            if not fp.is_file() or sha_file(fp) != f.get("sha256"):
                issues.append(_issue("preview_file_missing_or_changed", "Preview file %s is absent or changed." % f.get("file")))
                break
    vr = r.get("visual_review")
    if not vr or vr.get("version_id") != cur or vr.get("pdf_sha256") != pdf.get("sha256"):
        issues.append(_issue("visual_review_missing_or_stale", "No page-by-page visual review recorded for the current version and PDF hash."))
    else:
        pages = vr.get("pages") or []
        bad = [p.get("page") for p in pages if p.get("verdict") != "ok"]
        if len(pages) != nslides or sorted(p.get("page") for p in pages if isinstance(p.get("page"), int)) != list(range(1, nslides + 1)):
            issues.append(_issue("visual_review_incomplete", "Visual review must contain one entry for every page 1..%d." % nslides))
        if bad:
            issues.append(_issue("visual_review_reports_issues", "Visual review reports issues on pages: %s" % bad))
    return issues


def _summary_outputs(out: Path, state: dict[str, Any]) -> dict[str, Any]:
    cur = state.get("current_version")
    r = state.get("render") or {}
    em = state.get("_evidence_map_cache")
    deck_rel = "deck.pptx"
    dp = out / deck_rel
    inv = r.get("version_id") == cur and r.get("pdf")
    return {
        "deck": {"path": deck_rel, "exists": dp.is_file(), "version_id": cur,
                 "sha256": sha_file(dp) if dp.is_file() else None, "bytes": dp.stat().st_size if dp.is_file() else None,
                 "editable": bool(dp.is_file()), "slide_count": len(state.get("slide_order") or []),
                 "format": "OOXML PPTX (python-pptx/lxml editable shapes)"},
        "evidence_map": "evidence_map.json", "change_ledger": "change_ledger.json", "diff": "diff.json",
        "result": "result.json", "audit": "audit.json",
        "versions_index": "versions/index.json",
        "exports": {
            "pdf": ({"path": r["pdf"]["path"], "sha256": r["pdf"]["sha256"], "bytes": r["pdf"].get("bytes"),
                     "pages": (r.get("pdf_audit") or {}).get("pages"), "version_id": r.get("version_id")}
                    if inv else None),
            "previews_dir": ("exports/previews" if inv and (r.get("previews") or {}).get("ok") else None),
            "visual_review": ("exports/visual_review.json" if inv and r.get("visual_review") else None),
            "status": ("verified" if inv and r.get("visual_review") and not _render_issues(state, out) else
                       "pdf_ingested_pending_review" if inv else ("stale" if r.get("version_id") and r.get("version_id") != cur else "not_exported")),
        },
    }


def _next_actions(issues: list[dict[str, Any]], state: dict[str, Any]) -> list[str]:
    acts: list[str] = []
    codes = {i.get("code") for i in issues}
    if codes & {"export_missing", "export_missing_or_stale", "export_file_missing_or_changed"}:
        acts.append("Run local `export`; if it reports renderer_missing, use Harness document_convert/document_render (if available) and `ingest-export --pdf <real PDF> --previews <dir>` or let ingest rasterize.")
    if codes & {"previews_missing_or_incomplete", "preview_file_missing_or_changed"}:
        acts.append("Provide a rasterizer (pdftoppm or PyMuPDF) or real PNG previews, then re-run ingest-export.")
    if codes & {"visual_review_missing_or_stale", "visual_review_incomplete", "visual_review_reports_issues"}:
        acts.append("Open every rendered preview page, fix real issues found, then record an honest page-by-page `record-review` for this exact version and PDF.")
    if codes & {"font_not_embedded", "font_substitution_suspected", "local_renderer_missing"}:
        acts.append("Check fonts/renderer in the target environment; install the declared fonts or export where they exist, then re-import the real export.")
    for c in sorted(codes):
        if c.startswith("claim_") or c in ("direct_quote_unverified", "evidence_locator_missing", "evidence_exemption_missing", "evidence_exemption_reason_missing", "claim_reference_missing"):
            acts.append("Review evidence/claims: %s. Fix the plan/claims, or explicitly mark the limit; never silently upgrade a claim to supported." % c)
    if any(i.get("code", "").startswith("uncertainty") or i.get("uncertainty_id") for i in issues):
        acts.append("Read uncertainties[] for missing/uncertain/conflicting items and follow each disposition; partial delivery is the honest result until material is supplied.")
    return list(dict.fromkeys(acts))


def _result_contract(state: dict[str, Any], result: dict[str, Any]) -> dict[str, Any]:
    req = _required_fields(state.get("case_snapshot") or {})
    missing = [k for k in req if k not in result or result[k] is None]
    return {"requested": (state.get("case_snapshot") or {}).get("output_contract"), "checked_required_fields": req,
            "missing_fields": missing, "note": "Unknown official output_contract is handled generically; add missing case-specific fields to result.json, then run audit. Scripts preserve additive top-level fields."}


def persist_result(out: Path, state: dict[str, Any], *, status_override: str | None = None, fatal_issues: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    out.mkdir(parents=True, exist_ok=True)
    # Preserve additive, case-specific fields an Agent added to result.json.
    extras: dict[str, Any] = {}
    rp = out / "result.json"
    if rp.is_file():
        try:
            old = read_json(rp)
            if isinstance(old, dict):
                extras = {k: v for k, v in old.items() if k not in MANAGED_RESULT_KEYS}
        except Exception:
            pass
    em = state.get("_evidence_map_cache")
    if em is None:
        emp = out / "evidence_map.json"
        em = read_json(emp) if emp.is_file() else {"schema": "academic-ppt.evidence-map/1", "slides": [], "claims": [], "sources": []}
    else:
        em = _refresh_evidence_links(em, state.get("uncertainties") or [])
        write_json_atomic(out / "evidence_map.json", em)
    if state.get("current_version"):
        cur = state["current_version"]
        archived = out / "versions" / cur / "diff.json"
        if archived.is_file():
            write_json_atomic(out / "diff.json", read_json(archived))
    ledger = _load_ledger(out)
    deck_ok = bool(state.get("current_version")) and (out / "deck.pptx").is_file()
    delivery = _issues(state)
    render_i = _render_issues(state, out) if deck_ok else []
    base_issues = list(fatal_issues or []) if fatal_issues is not None else delivery + render_i
    # Draft result first so required-field contract can be evaluated against extras.
    draft: dict[str, Any] = {}
    draft.update(extras)
    draft.update({
        "schema": "academic-ppt.result/1", "generated_at": now_utc(),
        "skill": {"name": SKILL_NAME, "version": SKILL_VERSION},
        "case_id": state.get("case_id"), "status": "success" if deck_ok and not base_issues else ("partial" if deck_ok else (status_override or state.get("fatal_status") or "blocked")),
        "status_reasons": base_issues,
        "request": state.get("last_request") or {},
        "inputs": state.get("inputs") or [],
        "outputs": _summary_outputs(out, state) if deck_ok else {"deck": None, "evidence_map": "evidence_map.json" if (out / "evidence_map.json").is_file() else None},
        "slide_plan": [{k: s.get(k) for k in ("index", "uid", "id", "role", "title", "layout", "claim_ids", "evidence_exempt", "exemption_reason", "notes_present", "uncertainty_ids")} for s in em.get("slides", [])],
        "evidence_map": em,
        "claims": em.get("claims", []), "sources": em.get("sources", []),
        "change_ledger": {"path": "change_ledger.json", "revision_count": len(ledger.get("revisions", [])),
                          "current_version": state.get("current_version"),
                          "latest_revision": (ledger.get("revisions") or [None])[-1]},
        "diff_path": "diff.json", "audit_path": "audit.json" if (out / "audit.json").is_file() else None,
        "uncertainties": state.get("uncertainties") or [], "omissions": state.get("omissions") or [],
        "advisories": state.get("advisories") or [],
        "render": {k: (state.get("render") or {}).get(k) for k in ("version_id", "pdf", "pdf_audit", "previews", "visual_review")} |
                  {"last_attempt": state.get("renderer_last_attempt"), "verified": deck_ok and not _render_issues(state, out),
                   "status": ("verified" if deck_ok and not _render_issues(state, out) else "pending_or_partial")},
        "versions": state.get("versions") or [],
        "checks": state.get("checks") or {},
        "last_attempt": state.get("last_attempt"),
        "limitations": LIMITATIONS,
        "next_actions": _next_actions(base_issues, state),
    })
    contract = _result_contract(state, draft)
    draft["contract"] = contract
    all_issues = list(base_issues)
    if deck_ok and contract["missing_fields"]:
        for k in contract["missing_fields"]:
            all_issues.append(_issue("output_contract_gap", "result.json is missing case-required field: %s (add it and run audit)" % k))
            draft["next_actions"].append("Add case-required field `%s` to result.json (top-level additive fields survive audit), then run audit." % k)
        draft["status_reasons"] = all_issues
    if deck_ok:
        draft["status"] = "success" if not all_issues else "partial"
    elif status_override:
        draft["status"] = status_override
    else:
        draft["status"] = "blocked"
    # Rewrite managed keys and keep extras (which may be required fields).
    final = dict(extras)
    final.update({k: v for k, v in draft.items() if k != "generated_at" or True})
    final["generated_at"] = draft["generated_at"]
    write_json_atomic(rp, final)
    # Reflect status back into state/versions for audit and reporting.
    state["status"] = final["status"]
    if state.get("current_version"):
        for v in state.get("versions") or []:
            if v.get("id") == state["current_version"]:
                v["status"] = final["status"]
    _save_state(out, state)
    write_json_atomic(out / "versions" / "index.json", {"schema": "academic-ppt.versions/1", "current_version": state.get("current_version"), "versions": state.get("versions", [])})
    return final


def _exit_for(status: str) -> int:
    return {"success": 0, "partial": 3, "blocked": 2, "failed": 2}.get(status, 2)


# --------------------------------------------------------------------------- asset + snapshot helpers

def _material_inputs(case_arg: str | Path | None, plan: dict[str, Any], bases: list[Path]) -> tuple[list[dict[str, Any]], list[dict[str, Any]], Any, Path | None]:
    case, case_file = load_case_obj(case_arg)
    assets = discover_case_assets(case_arg) if case_arg else []
    records = []
    seen: set[str] = set()
    for a in assets:
        if a.get("role") == "material":
            records.append({"path": a["path"], "role": "material", "exists": a.get("exists", False), "case_key": a.get("case_key")})
            seen.add(os.path.normcase(str(Path(a["path"]))))
    # Plan-declared sources are also indexed when they exist on disk.
    for s in plan.get("sources") or []:
        if not isinstance(s, dict) or not isinstance(s.get("path"), str):
            continue
        p = resolve_path(s["path"], bases)
        if p and p.is_file() and p.suffix.lower() != ".pptx":
            key = os.path.normcase(str(p.resolve()))
            if key not in seen:
                records.append({"path": str(p), "role": "material", "exists": True, "declared_by": "plan.sources", "source_id": s.get("id")})
                seen.add(key)
    return records, assets, case, case_file


def _write_inspection(out: Path, materials: list[dict[str, Any]], template_path: Path | None, deck_path: Path | None, case_path: Path | None) -> tuple[dict[str, Any], dict[str, Any]]:
    inspection, index = run_inspect(materials, template_path, deck_path, case_path, None)
    (out / "inspection").mkdir(parents=True, exist_ok=True)
    write_json_atomic(out / "inspection" / "inspection.json", inspection)
    write_json_atomic(out / "inspection" / "material_index.json", index)
    return inspection, index


def _load_material_index(out: Path) -> dict[str, Any]:
    p = out / "inspection" / "material_index.json"
    try:
        return read_json(p) if p.is_file() else {"schema": "academic-ppt.materials/1", "sources": []}
    except Exception:
        return {"schema": "academic-ppt.materials/1", "sources": []}


def _make_snapshot(out: Path, state: dict[str, Any], deck_bytes: bytes, diff: dict[str, Any], *, kind: str, reason: str, label: str, evidence_map: dict[str, Any]) -> str:
    seq = state["counters"]["version"] + 1
    state["counters"]["version"] = seq
    vid = "v%04d" % seq
    vdir = out / "versions" / vid
    vdir.mkdir(parents=True, exist_ok=True)
    dp = vdir / "deck.pptx"
    write_bytes_atomic(dp, deck_bytes)
    try:
        os.chmod(dp, 0o444)
    except Exception:
        pass
    write_json_atomic(vdir / "diff.json", diff)
    em = _refresh_evidence_links(evidence_map, state.get("uncertainties") or [])
    write_json_atomic(vdir / "evidence_map.json", em)
    snap = {
        "schema": "academic-ppt.snapshot/1", "version_id": vid, "created_at": now_utc(), "kind": kind,
        "parent": state.get("current_version"), "reason": reason, "label": label,
        "deck_sha256": sha256_bytes(deck_bytes), "deck_bytes": len(deck_bytes),
        "slide_order": list(state.get("slide_order") or []),
        "evidence_map": em,
        "uncertainties": copy.deepcopy(state.get("uncertainties") or []),
        "omissions": copy.deepcopy(state.get("omissions") or []),
        "delivery_issues": copy.deepcopy(state.get("delivery_issues") or []),
        "advisories": copy.deepcopy(state.get("advisories") or []),
        "claims": copy.deepcopy(state.get("claims") or []),
        "sources": copy.deepcopy(state.get("sources") or []),
        "checks": copy.deepcopy(state.get("checks") or {}),
        "material_index_present": (state.get("_material_index") is not None),
    }
    write_json_atomic(vdir / "snapshot.json", snap)
    state["versions"].append({
        "id": vid, "seq": seq, "kind": kind, "parent": snap["parent"], "created_at": snap["created_at"],
        "reason": reason, "label": label, "deck": "versions/%s/deck.pptx" % vid,
        "sha256": snap["deck_sha256"], "bytes": snap["deck_bytes"], "slide_count": len(snap["slide_order"]),
        "immutable": True, "evidence_map": "versions/%s/evidence_map.json" % vid, "snapshot": "versions/%s/snapshot.json" % vid,
        "diff": "versions/%s/diff.json" % vid,
    })
    state["current_version"] = vid
    state["_last_diff_cache"] = diff
    return vid


def _evidence_change(old_map: dict[str, Any] | None, new_map: dict[str, Any], old_unc: list[dict[str, Any]], new_unc: list[dict[str, Any]], version_id: str) -> dict[str, Any]:
    def cdict(m):
        return {c["id"]: c for c in (m or {}).get("claims", [])}
    oc, nc = cdict(old_map), cdict(new_map)
    added = [nc[k] for k in nc if k not in oc]
    removed = [oc[k] for k in oc if k not in nc]
    changed = []
    for k in nc:
        if k in oc and (oc[k].get("text"), oc[k].get("status"), oc[k].get("evidence")) != (nc[k].get("text"), nc[k].get("status"), nc[k].get("evidence")):
            changed.append({"claim_id": k, "old": oc[k], "new": nc[k]})
    def evsig(m):
        return {c["id"]: [(e.get("source"), e.get("locator"), e.get("quote"), e.get("kind")) for e in c.get("evidence", [])] for c in (m or {}).get("claims", [])}
    oe, ne = evsig(old_map), evsig(new_map)
    ev_changed = [k for k in ne if k in oe and oe[k] != ne[k]]
    oldu = {u.get("id"): u for u in old_unc or []}
    newu = {u.get("id"): u for u in new_unc or []}
    return {"version_id": version_id, "claims_added": [c["id"] for c in added], "claims_removed": [c["id"] for c in removed],
            "claims_changed": [{"claim_id": c["claim_id"], "old_status": c["old"].get("status"), "new_status": c["new"].get("status"),
                                "text_changed": c["old"].get("text") != c["new"].get("text"),
                                "evidence_changed": c["claim_id"] in ev_changed} for c in changed],
            "evidence_changed_claims": ev_changed,
            "uncertainties_added": [u for k, u in newu.items() if k not in oldu],
            "uncertainties_resolved_or_removed": [u for k, u in oldu.items() if k not in newu],
            "slide_claim_links": [{"uid": s.get("uid"), "claim_ids": s.get("claim_ids")} for s in new_map.get("slides", [])]}


def _record_failed_attempt(out: Path | None, state: dict[str, Any] | None, *, command: str, reason: str, kind: str, message: str, details: Any = None, rolled_back: bool = True) -> None:
    rec = {"attempted_at": now_utc(), "command": command, "kind": kind, "message": message,
           "details": details, "rolled_back": rolled_back, "current_version_unchanged": state.get("current_version") if state else None}
    if out is not None:
        try:
            ledger = _load_ledger(out)
            ledger.setdefault("failed_attempts", []).append(rec)
            _save_ledger(out, ledger)
            _log(out, {"event": "failed_attempt", **rec})
        except Exception:
            pass
    if state is not None:
        state["last_attempt"] = rec
        state["counters"]["attempt"] = state["counters"].get("attempt", 0) + 1


def _dirs_contained(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except Exception:
        return False


# --------------------------------------------------------------------------- build / adopt

def _prepare_common(out: Path, plan: dict[str, Any], plan_path: Path, case_arg: str | Path | None, extra_bases: list[Path]) -> tuple[dict[str, Any], Path | None, list[dict[str, Any]], dict[str, Any], list[dict[str, Any]], list[Path]]:
    case, case_file = load_case_obj(case_arg)
    bases = _bases(plan_path.parent, case_file.parent if case_file else None, out, *extra_bases)
    materials, assets, case, case_file = _material_inputs(case_arg, plan, bases)
    state = _new_state(out, case, case_file, plan_path, bases=bases)
    return state, case_file, materials, assets, [], bases


def cmd_build(case_arg: str | Path | None, plan_arg: str | Path, out_dir: str | Path, template_arg: str | Path | None = None,
              label: str | None = None, reason: str | None = None) -> tuple[int, dict[str, Any]]:
    t0 = time.time()
    out = Path(out_dir).expanduser().resolve()
    if (out / "workspace.json").exists():
        return 2, {"error": "workspace_exists", "message": "Output workspace already has workspace.json; build never overwrites a ledger. Choose a new output directory or use edit/rollback."}
    plan, plan_path = load_plan(plan_arg)
    errs = validate_plan(plan, "new_from_template")
    plan = normalize_plan(plan) if not errs else plan
    out.mkdir(parents=True, exist_ok=True)
    (out / "logs").mkdir(exist_ok=True)
    state, case_file, materials, assets, _, bases = _prepare_common(out, plan, plan_path, case_arg, [])
    template_path = resolve_path(str(template_arg), bases) if template_arg else resolve_path(plan.get("template"), bases)
    # If multiple template candidates exist and neither CLI nor plan chose one, refuse to guess.
    if template_path is None:
        cands = [a for a in assets if a.get("role") == "template" and a.get("exists")]
        if len(cands) == 1:
            template_path = Path(cands[0]["path"]).resolve()
        elif len(cands) > 1:
            errs.append("case.json contains multiple template candidates; pass --template explicitly")
        else:
            errs.append("no template .pptx found; pass --template or set plan.template")
    if template_path is None or not template_path.is_file():
        errs.append("template file not found: %r" % (str(template_path) if template_path else None))
    state["last_request"] = {"command": "build", "mode": "new_from_template", "plan": str(plan_path), "label": label or plan.get("label"), "reason": reason or plan.get("reason")}
    state["inputs"] = [file_record(plan_path, "plan")] + ([file_record(case_file, "case")] if case_file else []) + ([file_record(template_path, "template")] if template_path and template_path.exists() else [])
    if errs:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "build", "kind": "plan_or_input_invalid", "messages": errs, "rolled_back": True}
        write_json_atomic(out / "inspection" / "material_index.json", build_materials_index(materials))
        r = persist_result(out, state, status_override="blocked", fatal_issues=[_issue("plan_or_input_invalid", m) for m in errs])
        _log(out, {"event": "build_blocked", "exit_code": _exit_for(r["status"]), "reasons": [m for m in errs], "elapsed_s": round(time.time() - t0, 3)})
        return _exit_for(r["status"]), r
    # Inspection/index (pure read of inputs).
    inspection, _ = _write_inspection(out, materials, template_path.resolve(), None, case_file)
    mat_index = _load_material_index(out)
    state["_material_index"] = mat_index
    state["inputs"] += [{"role": "material", "id": s["id"], "path": s["path"], "exists": s["exists"], **({"sha256": s["sha256"], "bytes": s["bytes"]} if s.get("sha256") else {})} for s in mat_index.get("sources", [])]
    state["claims"] = copy.deepcopy(plan.get("claims") or [])
    state["sources"] = copy.deepcopy(plan.get("sources") or [])
    # Declared uncertainties / omissions.
    for u in plan.get("uncertainties") or []:
        _add_unc(state, u)
        if _blocking_unc(u):
            state["delivery_issues"].append(_issue("declared_uncertainty", "declared %s uncertainty %s: %s" % (u.get("kind"), u.get("id"), u.get("message", "")), uncertainty_id=u.get("id"), kind=u.get("kind")))
    for o in plan.get("omissions") or []:
        if isinstance(o, dict):
            state["omissions"].append(copy.deepcopy(o))
    for o in state["omissions"]:
        state["delivery_issues"].append(_issue("declared_omission", "declared omission: %s — %s" % (o.get("what", ""), o.get("reason", ""))))
    # ---- page budget selection (conservative defaults, explicit degrade required for required pages).
    slides = copy.deepcopy(plan.get("slides") or [])
    c = plan.get("constraints") or {}
    exact, maxs, mins = c.get("exact_slides"), c.get("max_slides"), c.get("min_slides")
    on_over, on_under = c.get("on_overflow", "block"), c.get("on_underflow", "block")
    cap = None
    for v in (exact, maxs):
        if v is not None:
            cap = v if cap is None else min(cap, v)
    omit_ids: set[str] = set()
    degrade_msgs: list[str] = []
    if cap is not None and len(slides) > cap:
        optional = [s for s in slides if s.get("priority") == "optional" and s.get("id") not in omit_ids]
        for s in reversed(optional):
            if len(slides) - len(omit_ids) <= cap:
                break
            omit_ids.add(s["id"])
            degrade_msgs.append("slide %s (%s) omitted: optional, page cap %s" % (s["id"], s.get("role"), cap))
        if len(slides) - len(omit_ids) > cap:
            if on_over == "degrade":
                for s in reversed([x for x in slides if x.get("id") not in omit_ids]):
                    if len(slides) - len(omit_ids) <= cap:
                        break
                    omit_ids.add(s["id"])
                    degrade_msgs.append("slide %s (%s) omitted: required, explicit on_overflow=degrade, page cap %s" % (s["id"], s.get("role"), cap))
            else:
                state["last_attempt"] = {"attempted_at": now_utc(), "command": "build", "kind": "page_budget_exceeded", "rolled_back": True,
                                          "message": "plan has %d slides, cap is %s, required slides exceed cap and on_overflow is not 'degrade'" % (len(slides), cap)}
                r = persist_result(out, state, status_override="blocked", fatal_issues=[_issue("page_budget_exceeded", state["last_attempt"]["message"], cap=cap, planned=len(slides))])
                _log(out, {"event": "build_blocked", "kind": "page_budget_exceeded", "exit_code": 2})
                return 2, r
    for s in slides:
        if s.get("id") in omit_ids:
            state["omissions"].append({"what": "slide %s: %s" % (s["id"], s.get("title") or s.get("role")), "slide_id": s["id"], "reason": next((m for m in degrade_msgs if ("slide %s " % s["id"]) in m), "page budget")})
            u = _add_unc(state, {"kind": "page_budget_omitted", "severity": "blocking", "blocks_success": True, "message": next((m for m in degrade_msgs if ("slide %s " % s["id"]) in m), "omitted due to page budget"), "slide_id": s["id"]}, runtime=True)
            state["delivery_issues"].append(_issue("page_budget_omitted", u["message"], uncertainty_id=u["id"]))
    selected = [s for s in slides if s.get("id") not in omit_ids]
    if not selected:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "build", "kind": "no_slides_left", "rolled_back": True}
        r = persist_result(out, state, status_override="blocked", fatal_issues=[_issue("page_budget_exceeded", "all slides were omitted by the page budget")])
        return 2, r
    req_roles = c.get("required_roles") or c.get("required_sections") or []
    present_roles = {str(s.get("role")).strip().casefold() for s in selected}
    for role in req_roles:
        if isinstance(role, str) and role.strip().casefold() not in present_roles:
            u = _add_unc(state, {"kind": "required_role_missing", "severity": "blocking", "blocks_success": True, "message": "required narrative role missing after budget selection: %s" % role}, runtime=True)
            state["delivery_issues"].append(_issue("required_role_missing", u["message"], uncertainty_id=u["id"]))
    selected_uids = [s["id"] for s in selected]
    if (exact is not None and len(selected) != exact) or (mins is not None and len(selected) < mins):
        msg = "final planned slides=%d, exact=%r, min=%r" % (len(selected), exact, mins)
        if on_under == "degrade":
            u = _add_unc(state, {"kind": "page_budget_underflow", "severity": "blocking", "blocks_success": True, "message": msg}, runtime=True)
            state["delivery_issues"].append(_issue("page_budget_underflow", msg, uncertainty_id=u["id"]))
        else:
            state["last_attempt"] = {"attempted_at": now_utc(), "command": "build", "kind": "page_budget_underflow", "rolled_back": True, "message": msg}
            r = persist_result(out, state, status_override="blocked", fatal_issues=[_issue("page_budget_underflow", msg)])
            _log(out, {"event": "build_blocked", "kind": "page_budget_underflow", "exit_code": 2})
            return 2, r
    # ---- build for real.
    try:
        built = build_from_template(template_path, selected, bases)
    except Exception as exc:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "build", "kind": "build_failed", "message": "%s: %s" % (type(exc).__name__, exc), "rolled_back": True}
        r = persist_result(out, state, status_override="failed", fatal_issues=[_issue("build_failed", "%s: %s" % (type(exc).__name__, exc))])
        _log(out, {"event": "build_failed", "exit_code": 2, "error": str(exc)})
        return 2, r
    if not built["slides"]:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "build", "kind": "no_slide_built", "rolled_back": True, "failures": built["failures"]}
        r = persist_result(out, state, status_override="blocked", fatal_issues=[_issue("no_slide_built", "No slide could be created; see inspection/layouts and failures: %s" % "; ".join(f.get("message", "") for f in built["failures"][:3]))])
        _log(out, {"event": "build_blocked", "kind": "no_slide_built", "exit_code": 2})
        return 2, r
    deck_bytes = built["bytes"]
    actual_meta = _deck_meta(deck_bytes)
    built_uids = [b["uid"] for b in built["slides"]]
    state["slide_order"] = built_uids
    spec_by_uid = {s["id"]: s for s in selected}
    # Runtime failures -> uncertainties. For layout failure there is no slide in actual meta.
    slides_by_uid: dict[str, dict[str, Any]] = {}
    for i, uid in enumerate(built_uids):
        sp = spec_by_uid.get(uid, {})
        meta = actual_meta[i]
        slides_by_uid[uid] = {"id": uid, "role": sp.get("role"), "title": meta["title"], "layout": meta["layout"], "notes_present": meta["notes_present"]}
    for f in built["failures"]:
        u = _runtime_unc_for_failure(state, f, slides_by_uid)
        state["delivery_issues"].append(_issue(u["kind"], u["message"], uncertainty_id=u["id"], slide_id=f.get("slide_uid")))
        if f.get("op") == "layout":
            state["omissions"].append({"what": "slide %s: layout could not be resolved" % f.get("slide_uid"), "reason": f.get("message"), "slide_id": f.get("slide_uid")})
    # Speaker notes are required for every delivered slide.
    for i, uid in enumerate(built_uids):
        if not actual_meta[i]["notes_present"]:
            u = _add_unc(state, {"kind": "notes_missing", "severity": "blocking", "blocks_success": True, "message": "slide %s has no speaker notes" % uid, "slide_uid": uid}, runtime=True)
            state["delivery_issues"].append(_issue("notes_missing", u["message"], uncertainty_id=u["id"], slide_uid=uid))
    slides_meta = []
    for i, uid in enumerate(built_uids):
        sp = spec_by_uid.get(uid, {})
        meta = actual_meta[i]
        slides_meta.append({"uid": uid, "id": uid, "role": sp.get("role"), "title": meta["title"] or sp.get("title") or "",
                            "layout": meta["layout"], "notes_present": meta["notes_present"],
                            "claim_ids": sp.get("claim_ids") or [], "evidence_exempt": bool(sp.get("evidence_exempt")),
                            "exemption_reason": sp.get("exemption_reason")})
    evidence_map, ev_issues, _ = build_evidence_map(state, slides_meta, mat_index)
    state["_evidence_map_cache"] = evidence_map
    state["delivery_issues"].extend(ev_issues)
    # Claim status uncertainties (auto, stable identity via auto_claim_<id> handled by remove/re-add).
    state["uncertainties"] = [u for u in state["uncertainties"] if not u.get("auto_claim")]
    for so in evidence_map["slides"]:
        uids = [so["uid"]]
    for c_obj in evidence_map["claims"]:
        if c_obj["status"] != "supported":
            linked = [s["uid"] for s in slides_meta if c_obj["id"] in (s.get("claim_ids") or [])]
            n = state["counters"]["runtime_uncertainty"] + 1
            state["counters"]["runtime_uncertainty"] = n
            state["uncertainties"].append({"id": _rid(n), "kind": "claim_%s" % c_obj["status"], "severity": "blocking", "blocks_success": True, "source": "runtime",
                                            "auto_claim": c_obj["id"], "message": "claim %s: %s" % (c_obj["id"], c_obj.get("uncertainty") or c_obj["status"]),
                                            "slide_uids": linked, "disposition": DISPOSITION.get("claim_%s" % c_obj["status"], "补充证据或作者确认。")})
    # Font availability probe (only conclusive enumeration can block).
    fonts = (inspection.get("template") or {}).get("fonts", {})
    declared_fonts = sorted(set(fonts.get("theme_fonts", [])) | set(fonts.get("explicit_fonts", [])))
    fp = probe_fonts(declared_fonts)
    state["font_probe"] = fp
    if fp.get("probe_available") and fp.get("missing"):
        u = _add_unc(state, {"kind": "missing_font", "severity": "blocking", "blocks_success": True, "message": "Locally declared template fonts not found by %s: %s" % (fp.get("probe_method"), ", ".join(fp["missing"])), "fonts": fp["missing"]}, runtime=True)
        state["delivery_issues"].append(_issue("missing_font", u["message"], uncertainty_id=u["id"]))
    if fp.get("probe_available") is False:
        state["advisories"].append({"code": "font_probe_unavailable", "message": "No local font enumerator available; font availability is unknown, to be checked by render/PDF audit."})
    # Diff against the real template bytes.
    tbytes = template_path.read_bytes()
    old_n = len(slide_refs(zip_members_safe(tbytes)))
    diff = diff_decks(tbytes, deck_bytes, ["template:%d" % (i + 1) for i in range(old_n)], built_uids)
    state["checks"] = {"template_style_parts_intact": diff["package"]["style_parts_intact"],
                       "template_slides_removed_for_new_deck": old_n, "rebuilt_deck_reopened": True,
                       "pdf_fonts_verified": False}
    write_bytes_atomic(out / "deck.pptx", deck_bytes)
    write_bytes_atomic(out / "versions_placeholder.tmp", b"") if False else None
    vid = _make_snapshot(out, state, deck_bytes, diff, kind="build", reason=reason or plan.get("reason") or "template-based new deck", label=label or plan.get("label") or plan.get("title") or plan.get("plan_id") or "build", evidence_map=evidence_map)
    state["checks"]["report"] = "inspection/inspection.json"
    ledger_rev = {"version_id": vid, "seq": state["counters"]["version"], "parent": None, "kind": "build", "created_at": now_utc(),
                  "reason": reason or plan.get("reason") or "template-based new deck", "label": label or plan.get("label"),
                  "operation_scope": "new_from_template: all slides created; template layouts/masters/themes byte-restored",
                  "base_version": None, "base_sha256": sha256_bytes(tbytes), "result_sha256": sha256_bytes(deck_bytes), "template_sha256": sha256_bytes(tbytes),
                  "template_path": str(template_path.resolve()), "plan_path": str(plan_path),
                  "ops": built["ops"], "planned_slides": [s.get("id") for s in slides], "omitted_plan_slides": [s.get("id") for s in slides if s.get("id") in omit_ids],
                  "actual_changes": diff["summary"], "diff_file": "versions/%s/diff.json" % vid, "status": "pending",
                  "slide_map": [{"index": i + 1, "uid": u, "part": b["part"], "layout": b["layout"]} for i, (u, b) in enumerate(zip(built_uids, built["slides"]))]}
    _append_ledger(out, ledger_rev, _evidence_change(None, evidence_map, [], state["uncertainties"], vid))
    r = persist_result(out, state)
    _log(out, {"event": "build", "version": vid, "exit_code": _exit_for(r["status"]), "status": r["status"],
               "elapsed_s": round(time.time() - t0, 3), "deck_sha256": sha256_bytes(deck_bytes)})
    return _exit_for(r["status"]), r


def cmd_adopt(case_arg: str | Path | None, plan_arg: str | Path, out_dir: str | Path, deck_arg: str | Path | None = None,
              label: str | None = None, reason: str | None = None) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir).expanduser().resolve()
    if (out / "workspace.json").exists():
        return 2, {"error": "workspace_exists", "message": "Workspace already exists; adopt only initializes a new workspace and never overwrites."}
    plan, plan_path = load_plan(plan_arg)
    errs = validate_plan(plan, "adopt_existing")
    plan = normalize_plan(plan) if not errs else plan
    out.mkdir(parents=True, exist_ok=True)
    (out / "logs").mkdir(exist_ok=True)
    state, case_file, materials, assets, _, bases = _prepare_common(out, plan, plan_path, case_arg, [])
    deck_path = resolve_path(str(deck_arg), bases) if deck_arg else resolve_path(plan.get("base_deck"), bases)
    if deck_path is None:
        cands = [a for a in assets if a.get("role") == "deck" and a.get("exists")]
        if len(cands) == 1:
            deck_path = Path(cands[0]["path"]).resolve()
        elif len(cands) > 1:
            errs.append("case.json contains multiple existing-deck candidates; pass --deck explicitly")
        else:
            errs.append("no existing deck .pptx found; pass --deck or set plan.base_deck")
    if deck_path is None or not deck_path.is_file():
        errs.append("base deck file not found: %r" % (str(deck_path) if deck_path else None))
    state["last_request"] = {"command": "adopt", "mode": "adopt_existing", "plan": str(plan_path), "label": label or plan.get("label"), "reason": reason or plan.get("reason")}
    state["inputs"] = [file_record(plan_path, "plan")] + ([file_record(case_file, "case")] if case_file else []) + ([file_record(deck_path, "base_deck")] if deck_path and deck_path.exists() else [])
    if not errs:
        db = deck_path.read_bytes()
        ok, why = is_valid_pptx_bytes(db)
        if not ok:
            errs.append("base deck is not a readable PPTX: %s" % why)
        else:
            try:
                actual = _deck_meta(db)
            except Exception as exc:
                errs.append("base deck cannot be opened by python-pptx: %s" % exc)
                actual = []
            if not errs and len(actual) != len(plan.get("slides") or []):
                errs.append("plan.slides has %d entries but base deck has %d slides; adopt metadata must match the existing deck" % (len(plan.get("slides") or []), len(actual)))
    if errs:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "adopt", "kind": "plan_or_input_invalid", "messages": errs, "rolled_back": True}
        r = persist_result(out, state, status_override="blocked", fatal_issues=[_issue("plan_or_input_invalid", m) for m in errs])
        _log(out, {"event": "adopt_blocked", "exit_code": 2, "reasons": errs})
        return 2, r
    inspection, _ = _write_inspection(out, materials, None, deck_path.resolve(), case_file)
    mat_index = _load_material_index(out)
    state["_material_index"] = mat_index
    state["inputs"] += [{"role": "material", "id": s["id"], "path": s["path"], "exists": s["exists"], **({"sha256": s["sha256"], "bytes": s["bytes"]} if s.get("sha256") else {})} for s in mat_index.get("sources", [])]
    state["claims"] = copy.deepcopy(plan.get("claims") or [])
    state["sources"] = copy.deepcopy(plan.get("sources") or [])
    for u in plan.get("uncertainties") or []:
        _add_unc(state, u)
        if _blocking_unc(u):
            state["delivery_issues"].append(_issue("declared_uncertainty", "declared %s uncertainty %s: %s" % (u.get("kind"), u.get("id"), u.get("message", "")), uncertainty_id=u.get("id"), kind=u.get("kind")))
    for o in plan.get("omissions") or []:
        if isinstance(o, dict):
            state["omissions"].append(copy.deepcopy(o))
            state["delivery_issues"].append(_issue("declared_omission", "declared omission: %s — %s" % (o.get("what", ""), o.get("reason", ""))))
    uids = [s["id"] for s in plan["slides"]]
    state["slide_order"] = uids
    slides_meta = []
    for s, meta in zip(plan["slides"], actual):
        slides_meta.append({"uid": s["id"], "id": s["id"], "role": s.get("role"), "title": meta["title"] or s.get("title") or "",
                            "layout": meta["layout"], "notes_present": meta["notes_present"], "claim_ids": s.get("claim_ids") or [],
                            "evidence_exempt": bool(s.get("evidence_exempt")), "exemption_reason": s.get("exemption_reason")})
        if not meta["notes_present"]:
            u = _add_unc(state, {"kind": "notes_missing", "severity": "blocking", "blocks_success": True, "message": "slide %s has no speaker notes in the existing deck" % s["id"], "slide_uid": s["id"]}, runtime=True)
            state["delivery_issues"].append(_issue("notes_missing", u["message"], uncertainty_id=u["id"], slide_uid=s["id"]))
    evidence_map, ev_issues, _ = build_evidence_map(state, slides_meta, mat_index)
    state["_evidence_map_cache"] = evidence_map
    state["delivery_issues"].extend(ev_issues)
    for c_obj in evidence_map["claims"]:
        if c_obj["status"] != "supported":
            linked = [s["uid"] for s in slides_meta if c_obj["id"] in (s.get("claim_ids") or [])]
            n = state["counters"]["runtime_uncertainty"] + 1
            state["counters"]["runtime_uncertainty"] = n
            state["uncertainties"].append({"id": _rid(n), "kind": "claim_%s" % c_obj["status"], "severity": "blocking", "blocks_success": True, "source": "runtime",
                                            "auto_claim": c_obj["id"], "message": "claim %s: %s" % (c_obj["id"], c_obj.get("uncertainty") or c_obj["status"]), "slide_uids": linked})
    diff = diff_decks(db, db, uids, uids)
    write_bytes_atomic(out / "deck.pptx", db)
    vid = _make_snapshot(out, state, db, diff, kind="adopt", reason=reason or plan.get("reason") or "adopt existing starting deck as immutable base", label=label or plan.get("label") or "adopt", evidence_map=evidence_map)
    state["checks"] = {"base_deck_bytes_preserved_as_v0001": True, "base_deck_sha256": sha256_bytes(db), "adopted_slide_count": len(uids), "pdf_fonts_verified": False}
    ledger_rev = {"version_id": vid, "seq": state["counters"]["version"], "parent": None, "kind": "adopt", "created_at": now_utc(),
                  "reason": reason or plan.get("reason") or "adopt existing starting deck", "label": label or plan.get("label"),
                  "operation_scope": "adopt_existing: deck copied byte-for-byte into v0001; no page modified", "base_version": None,
                  "base_sha256": sha256_bytes(db), "base_deck_path": str(deck_path.resolve()), "result_sha256": sha256_bytes(db),
                  "plan_path": str(plan_path), "ops": [], "actual_changes": diff["summary"], "diff_file": "versions/%s/diff.json" % vid,
                  "status": "pending", "slide_map": [{"index": i + 1, "uid": u} for i, u in enumerate(uids)]}
    _append_ledger(out, ledger_rev, _evidence_change(None, evidence_map, [], state["uncertainties"], vid))
    r = persist_result(out, state)
    _log(out, {"event": "adopt", "version": vid, "exit_code": _exit_for(r["status"]), "status": r["status"], "deck_sha256": sha256_bytes(db)})
    return _exit_for(r["status"]), r

# --------------------------------------------------------------------------- edit

def _retire_render(out: Path, state: dict[str, Any], old_version: str | None) -> None:
    """Never leave an export from an older version masquerading as current."""
    r = state.get("render") or {}
    history = state.setdefault("export_history", [])
    if r.get("pdf"):
        hist = out / "exports" / "history"
        hist.mkdir(parents=True, exist_ok=True)
        stamp = old_version or r.get("version_id") or "unknown"
        moved = {"version_id": r.get("version_id"), "retired_at": now_utc(), "reason": "current deck version changed",
                 "pdf": None, "previews_dir": None, "visual_review": None}
        pp = out / r["pdf"].get("path", "exports/deck.pdf")
        if pp.is_file():
            dst = hist / ("%s-deck.pdf" % stamp)
            try:
                shutil.copyfile(pp, dst)
                moved["pdf"] = {"path": str(dst.relative_to(out)).replace("\\", "/"), "sha256": sha_file(dst)}
            except Exception:
                pass
        prev = r.get("previews") or {}
        if prev.get("ok"):
            src = out / "exports" / "previews"
            dst = hist / ("%s-previews" % stamp)
            try:
                if dst.exists():
                    shutil.rmtree(dst)
                if src.is_dir():
                    shutil.copytree(src, dst)
                moved["previews_dir"] = str(dst.relative_to(out)).replace("\\", "/")
            except Exception:
                pass
        if r.get("visual_review"):
            src = out / "exports" / "visual_review.json"
            if src.is_file():
                dst = hist / ("%s-visual_review.json" % stamp)
                try:
                    shutil.copyfile(src, dst)
                    moved["visual_review"] = {"path": str(dst.relative_to(out)).replace("\\", "/"), "sha256": sha_file(dst)}
                except Exception:
                    pass
        history.append(moved)
        for rel in ("exports/deck.pdf", "exports/pdf_audit.json", "exports/visual_review.json"):
            try:
                (out / rel).unlink(missing_ok=True)
            except Exception:
                pass
        pdir = out / "exports" / "previews"
        if pdir.is_dir():
            for p in pdir.glob("slide-*.png"):
                try:
                    p.unlink()
                except Exception:
                    pass
    state["render"] = {"version_id": None, "pdf": None, "pdf_audit": None, "previews": None,
                       "visual_review": None, "last_attempt": r.get("last_attempt")}
    state["renderer_last_attempt"] = None


def _fail_edit(out: Path, state: dict[str, Any], kind: str, message: str, *, op: str = "edit", details: Any = None, keep_state: bool = False) -> tuple[int, dict[str, Any]]:
    _record_failed_attempt(out, state, command="edit", reason="transaction rolled back", kind=kind, message=message, details=details, rolled_back=True)
    if not keep_state:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "edit", "kind": kind, "message": message, "rolled_back": True,
                                 "current_version_unchanged": state.get("current_version")}
    _log(out, {"event": "edit_failed_rolled_back", "kind": kind, "message": message, "op": op, "current_version": state.get("current_version")})
    r = persist_result(out, state)
    return 2, r


def _recompute_claim_uncertainties(work: dict[str, Any], evidence_map: dict[str, Any]) -> None:
    work["uncertainties"] = [u for u in work.get("uncertainties", []) if not u.get("auto_claim") and u.get("source") != "claim-auto"]
    for c in evidence_map.get("claims", []):
        if c.get("status") != "supported":
            linked = [s["uid"] for s in evidence_map.get("slides", []) if c["id"] in (s.get("claim_ids") or [])]
            n = work["counters"]["runtime_uncertainty"] + 1
            work["counters"]["runtime_uncertainty"] = n
            work["uncertainties"].append({"id": _rid(n), "kind": "claim_%s" % c["status"], "severity": "blocking", "blocks_success": True,
                                          "source": "claim-auto", "auto_claim": c["id"],
                                          "message": "claim %s: %s" % (c["id"], c.get("uncertainty") or c["status"]),
                                          "slide_uids": linked, "disposition": DISPOSITION.get("claim_%s" % c["status"], "补充证据或作者确认。")})


def _unc_issues(uncertainties: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out = []
    for u in uncertainties:
        if _blocking_unc(u):
            out.append(_issue(u.get("kind", "uncertainty"), u.get("message", ""), uncertainty_id=u.get("id"), slide_id=u.get("slide_uid")))
    return out


def cmd_edit(out_dir: str | Path, plan_arg: str | Path, label: str | None = None, reason: str | None = None) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir).expanduser().resolve()
    try:
        state = _load_state(out)
    except Exception as exc:
        return 2, {"error": "workspace_missing", "message": str(exc)}
    if not state.get("current_version"):
        return 2, {"error": "no_deliverable", "message": "Workspace has no current deck; run build or adopt first."}
    try:
        plan, plan_path = load_plan(plan_arg)
    except Exception as exc:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "edit", "kind": "plan_unreadable", "message": str(exc), "rolled_back": True}
        r = persist_result(out, state)
        return 2, r
    errs = validate_plan(plan, "edit_existing")
    plan = normalize_plan(plan) if not errs else plan
    errs += validate_edit_against_base(plan, state.get("slide_order") or [])
    if errs:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "edit", "kind": "plan_invalid", "messages": errs, "rolled_back": True, "current_version_unchanged": state.get("current_version")}
        _record_failed_attempt(out, state, command="edit", reason="plan validation failed", kind="plan_invalid", message="; ".join(errs), rolled_back=True)
        r = persist_result(out, state)
        return 2, r
    cur = state["current_version"]
    vcur = next((v for v in state.get("versions", []) if v.get("id") == cur), None)
    if vcur is None:
        return 2, {"error": "state_corrupt", "message": "current version missing from versions list"}
    base_path = out / vcur["deck"]
    if not base_path.is_file():
        return _fail_edit(out, state, "base_snapshot_missing", "Immutable base deck file is missing: %s" % vcur["deck"])
    old_bytes = base_path.read_bytes()
    if sha256_bytes(old_bytes) != vcur.get("sha256"):
        return _fail_edit(out, state, "base_snapshot_hash_mismatch", "Immutable base deck hash no longer matches versions index; refusing to edit.")
    old_map = _load_current_evidence(out)
    old_unc = copy.deepcopy(state.get("uncertainties") or [])
    bases = []
    for b in [plan_path.parent, out] + [Path(x) for x in state.get("bases") or []]:
        try:
            rb = b.resolve()
        except Exception:
            rb = b
        if rb not in bases:
            bases.append(rb)
    state["bases"] = [str(b) for b in bases]
    mat_index = _load_material_index(out)
    work = copy.deepcopy(state)
    work.pop("audit", None)
    work.pop("audit_issues", None)
    # Proposed claim/source registry.
    new_claims = copy.deepcopy(work.get("claims") or [])
    for c in plan.get("claims") or []:
        if not isinstance(c, dict) or not c.get("id"):
            continue
        pos = next((i for i, x in enumerate(new_claims) if x.get("id") == c["id"]), None)
        if pos is None:
            new_claims.append(copy.deepcopy(c))
        else:
            new_claims[pos] = copy.deepcopy(c)
    removes = set(plan.get("claims_remove") or [])
    new_claims = [c for c in new_claims if c.get("id") not in removes]
    new_sources = copy.deepcopy(work.get("sources") or [])
    for s in plan.get("sources") or []:
        if not isinstance(s, dict) or not s.get("id"):
            continue
        pos = next((i for i, x in enumerate(new_sources) if x.get("id") == s["id"]), None)
        if pos is None:
            new_sources.append(copy.deepcopy(s))
        else:
            new_sources[pos] = copy.deepcopy(s)
    work["claims"], work["sources"] = new_claims, new_sources
    # Declared uncertainty additions / resolutions / omissions.
    resolve_ids = set(plan.get("uncertainties_resolve") or [])
    work["uncertainties"] = [u for u in work.get("uncertainties", []) if u.get("id") not in resolve_ids]
    for u in plan.get("uncertainties") or []:
        _add_unc(work, u)
    for o in plan.get("omissions") or []:
        if isinstance(o, dict):
            work["omissions"].append(copy.deepcopy(o))
    # Simulate slide-claim metadata on the immutable base numbering.
    old_slides = old_map.get("slides") or []
    old_by_uid = {s.get("uid"): s for s in old_slides}
    base_uids = list(state.get("slide_order") or [])
    deleted = {e["slide"] for e in plan["edits"] if e.get("op") == "delete_slide"}
    edited_claims: dict[int, list[str]] = {}
    for e in plan["edits"]:
        if e.get("op") != "insert_slide_after" and isinstance(e.get("claim_ids"), list):
            edited_claims.setdefault(e["slide"], [])
            edited_claims[e["slide"]] += [x for x in e["claim_ids"] if isinstance(x, str)]
    override = {int(k): v for k, v in (plan.get("slide_claims") or {}).items()}
    for si in list(edited_claims) + list(override):
        if si in deleted:
            state["last_attempt"] = {"attempted_at": now_utc(), "command": "edit", "kind": "plan_invalid", "messages": ["claim mapping targets deleted slide %s" % si], "rolled_back": True}
            _record_failed_attempt(out, state, command="edit", reason="invalid claim mapping", kind="plan_invalid", message="claim mapping targets deleted slide")
            r = persist_result(out, state)
            return 2, r
    # Build intermediate slide order and metadata. Uids must mirror editor.py exactly.
    meta_by_uid: dict[str, dict[str, Any]] = {}
    for i, uid in enumerate(base_uids):
        if i + 1 in deleted:
            continue
        os_ = old_by_uid.get(uid, {})
        cids = list(os_.get("claim_ids") or [])
        if i + 1 in edited_claims:
            cids += [x for x in edited_claims[i + 1] if x not in cids]
        if i + 1 in override:
            cids = list(override[i + 1])
        meta_by_uid[uid] = {"uid": uid, "id": os_.get("id", uid), "role": os_.get("role"), "title": os_.get("title", ""),
                            "layout": os_.get("layout"), "notes_present": bool(os_.get("notes_present")), "claim_ids": cids,
                            "evidence_exempt": bool(os_.get("evidence_exempt")), "exemption_reason": os_.get("exemption_reason")}
    anchor_new: dict[int, list[str]] = {}
    for ei, e in enumerate(plan["edits"]):
        if e.get("op") != "insert_slide_after":
            continue
        spec = e["slide"]
        uid = spec.get("id") if isinstance(spec.get("id"), str) and spec.get("id").strip() else "ins:%s" % e["id"]
        anchor_new.setdefault(int(e.get("after", 0)), []).append(uid)
        meta_by_uid[uid] = {"uid": uid, "id": spec.get("id") or uid, "role": spec.get("role"), "title": spec.get("title") or "",
                            "layout": None, "notes_present": bool(spec.get("notes")), "claim_ids": spec.get("claim_ids") or [],
                            "evidence_exempt": bool(spec.get("evidence_exempt")), "exemption_reason": spec.get("exemption_reason")}
    sim_order = list(anchor_new.get(0, []))
    for i, uid in enumerate(base_uids, 1):
        if i not in deleted:
            sim_order.append(uid)
        sim_order.extend(anchor_new.get(i, []))
    # Check inserted-slide claim references survive registry changes.
    sim_meta = [meta_by_uid[u] for u in sim_order]
    # First verify plan claims won't leave dangling claim ids; builder would generate a partial otherwise, but a dangling claim id is a plan typo.
    bad_refs = sorted({c for m in sim_meta for c in (m.get("claim_ids") or []) if c not in {x["id"] for x in new_claims}})
    if bad_refs:
        msg = "slide claim_ids reference undefined claims after edit: %s" % ", ".join(bad_refs)
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "edit", "kind": "plan_invalid", "messages": [msg], "rolled_back": True}
        _record_failed_attempt(out, state, command="edit", reason="invalid claim mapping", kind="plan_invalid", message=msg)
        r = persist_result(out, state)
        return 2, r
    # Execute the real atomic transaction.
    try:
        res = apply_edits(old_bytes, base_uids, plan, bases)
    except EditFailure as exc:
        return _fail_edit(out, state, exc.kind, exc.message, op=str(exc.details.get("op") or "edit"), details=exc.details)
    except Exception as exc:
        return _fail_edit(out, state, "unexpected_edit_error", "%s: %s" % (type(exc).__name__, exc))
    new_bytes, new_uids = res["bytes"], res["new_uids"]
    if len(new_uids) != len(sim_order) or new_uids != sim_order:
        return _fail_edit(out, state, "postcondition_failed", "computed slide order %s != returned order %s" % (sim_order, new_uids))
    try:
        actual = _deck_meta(new_bytes)
    except Exception as exc:
        return _fail_edit(out, state, "postcondition_failed", "edited deck cannot be reopened for metadata: %s" % exc)
    slides_meta = []
    for i, uid in enumerate(new_uids):
        m = dict(meta_by_uid[uid])
        m["title"] = actual[i]["title"] or m.get("title") or ""
        m["layout"] = actual[i]["layout"]
        m["notes_present"] = actual[i]["notes_present"]
        slides_meta.append(m)
    work["slide_order"] = new_uids
    work["_material_index"] = mat_index
    # Sync notes_missing uncertainties with actual post-edit deck.
    kept = set(new_uids)
    kept_unc = []
    for u in work.get("uncertainties", []):
        su = u.get("slide_uid")
        if su and su not in kept:
            continue
        if u.get("slide_uids"):
            u = dict(u); u["slide_uids"] = [x for x in u["slide_uids"] if x in kept]
        if u.get("kind") == "notes_missing" and u.get("slide_uid") in kept:
            note_ok = next((m["notes_present"] for m in slides_meta if m["uid"] == u["slide_uid"]), False)
            if note_ok:
                continue
        kept_unc.append(u)
    work["uncertainties"] = kept_unc
    for m in slides_meta:
        if not m["notes_present"] and not any(u.get("kind") == "notes_missing" and u.get("slide_uid") == m["uid"] for u in work["uncertainties"]):
            _add_unc(work, {"kind": "notes_missing", "severity": "blocking", "blocks_success": True, "message": "slide %s has no speaker notes after edit" % m["uid"], "slide_uid": m["uid"]}, runtime=True)
    evidence_map, ev_issues, _ = build_evidence_map(work, slides_meta, mat_index)
    _recompute_claim_uncertainties(work, evidence_map)
    work["_evidence_map_cache"] = evidence_map
    work["delivery_issues"] = _dedupe_issues(_unc_issues(work["uncertainties"]) + ev_issues)
    try:
        diff = diff_decks(old_bytes, new_bytes, base_uids, new_uids)
    except Exception as exc:
        return _fail_edit(out, state, "diff_failed", "Could not diff old/new packages: %s: %s" % (type(exc).__name__, exc))
    # Transaction boundary assertions against actual diff.
    applied = res["ops"]
    touched_existing = {r.get("uid") for r in applied if r.get("status") == "applied" and r.get("op") not in ("insert_slide_after", "delete_slide") and r.get("uid") in set(base_uids)}
    inserted_uids = {r.get("uid") for r in applied if r.get("status") == "applied" and r.get("op") == "insert_slide_after"}
    deleted_uids = {r.get("uid") for r in applied if r.get("status") == "applied" and r.get("op") == "delete_slide"}
    expected_changed = touched_existing | inserted_uids
    violations = []
    for p in diff["pages"]:
        if p["change"] == "modified" and p["uid"] not in expected_changed:
            violations.append("untouched page modified: %s" % p["uid"])
        if p["change"] == "added" and p["uid"] not in inserted_uids:
            violations.append("unexpected added page: %s" % p["uid"])
        if p["change"] == "removed" and p["uid"] not in deleted_uids:
            violations.append("unexpected removed page: %s" % p["uid"])
    if diff["package"]["style_parts_changed_or_removed"]:
        violations.append("style parts changed: %s" % diff["package"]["style_parts_changed_or_removed"])
    if violations:
        return _fail_edit(out, state, "transaction_boundary_violation", "; ".join(violations), details={"diff_summary": diff["summary"]})
    # Commit: new deck, immutable snapshot, retire stale render evidence, ledger.
    old_version = cur
    _retire_render(out, work, old_version)
    write_bytes_atomic(out / "deck.pptx", new_bytes)
    reason_final = reason or plan.get("reason") or "controlled local edit"
    label_final = label or plan.get("label") or plan.get("plan_id") or "edit"
    # _make_snapshot uses current_version as parent.
    vid = _make_snapshot(out, work, new_bytes, diff, kind="edit", reason=reason_final, label=label_final, evidence_map=evidence_map)
    work["checks"] = dict(state.get("checks") or {})
    work["checks"].update({"last_edit_boundary_ok": True, "style_parts_intact": diff["package"]["style_parts_intact"],
                           "untouched_pages_actual": diff["summary"]["untouched_pages_new_indexes"],
                           "edited_base_slides": sorted({r.get("slide") for r in applied if r.get("uid") in touched_existing}),
                           "pdf_export_retired_after_edit": old_version})
    work["checks"].pop("audit", None)
    work["last_request"] = {"command": "edit", "mode": "edit_existing", "plan": str(plan_path), "parent": old_version, "label": label_final, "reason": reason_final,
                            "declared_scope": {"touched_base_slides": sorted({int(e["slide"]) for e in plan["edits"] if e.get("op") not in ("insert_slide_after",) and isinstance(e.get("slide"), int)}),
                                               "insert_after": [{"after": e.get("after", 0), "slide_id": e["slide"].get("id"), "uid": inserted_uids} for e in plan["edits"] if e.get("op") == "insert_slide_after"],
                                               "deleted_base_slides": sorted(deleted)}}
    work["last_attempt"] = None
    # Extra source inputs in state list.
    base_inputs = [x for x in state.get("inputs") or [] if x.get("role") in ("plan", "case", "template", "base_deck")]
    new_inputs = base_inputs + [file_record(plan_path, "plan")] + [file_record(out / "versions" / old_version / "deck.pptx", "base_version_snapshot")]
    work["inputs"] = new_inputs
    for u in work["uncertainties"]:
        pass
    # Evidence changes for this transaction.
    evc = _evidence_change(old_map, evidence_map, old_unc, work["uncertainties"], vid)
    ledger_rev = {"version_id": vid, "seq": work["counters"]["version"], "parent": old_version, "kind": "edit", "created_at": now_utc(),
                  "reason": reason_final, "label": label_final,
                  "operation_scope": "atomic local edit; all addresses use 1-based numbering in the immutable base version",
                  "base_version": old_version, "base_sha256": sha256_bytes(old_bytes), "result_sha256": sha256_bytes(new_bytes),
                  "edits_plan_path": str(plan_path), "edits_plan_sha256": sha_file(plan_path),
                  "ops": applied, "actual_changes": diff["summary"], "diff_file": "versions/%s/diff.json" % vid,
                  "style_parts_intact": diff["package"]["style_parts_intact"],
                  "package_changed_members": diff["package"]["changed_members"], "package_added_members": diff["package"]["added_members"],
                  "package_removed_members": diff["package"]["removed_members"], "status": "pending",
                  "untouched_pages_new_indexes": diff["summary"]["untouched_pages_new_indexes"]}
    _append_ledger(out, ledger_rev, evc)
    r = persist_result(out, work)
    _log(out, {"event": "edit", "version": vid, "parent": old_version, "exit_code": _exit_for(r["status"]), "status": r["status"],
               "changed_pages_new": diff["summary"]["changed_pages_new_indexes"], "ops": len(applied)})
    return _exit_for(r["status"]), r


def _load_current_evidence(out: Path) -> dict[str, Any]:
    p = out / "evidence_map.json"
    if not p.is_file():
        return {"slides": [], "claims": [], "sources": []}
    try:
        return read_json(p)
    except Exception:
        return {"slides": [], "claims": [], "sources": []}


# --------------------------------------------------------------------------- rollback

def cmd_rollback(out_dir: str | Path, to_version: str, reason: str | None = None, label: str | None = None) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir).expanduser().resolve()
    try:
        state = _load_state(out)
    except Exception as exc:
        return 2, {"error": "workspace_missing", "message": str(exc)}
    cur = state.get("current_version")
    if not cur:
        return 2, {"error": "no_deliverable", "message": "Workspace has no current deck to roll back."}
    target = next((v for v in state.get("versions", []) if v.get("id") == to_version), None)
    if target is None:
        return _fail_edit(out, state, "rollback_target_missing", "No such immutable version: %s; available: %s" % (to_version, [v.get("id") for v in state.get("versions", [])]))
    if to_version == cur:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "rollback", "kind": "rollback_noop", "message": "Target equals current version; no new version created.", "rolled_back": False, "current_version_unchanged": cur}
        r = persist_result(out, state)
        return _exit_for(r["status"]), r
    sp = out / "versions" / to_version / "snapshot.json"
    dp = out / "versions" / to_version / "deck.pptx"
    if not sp.is_file() or not dp.is_file():
        return _fail_edit(out, state, "rollback_snapshot_missing", "Snapshot files missing for %s" % to_version)
    snap = read_json(sp)
    db = dp.read_bytes()
    if sha256_bytes(db) != snap.get("deck_sha256") or sha256_bytes(db) != target.get("sha256"):
        return _fail_edit(out, state, "rollback_snapshot_hash_mismatch", "Immutable snapshot %s fails hash verification; refusing rollback." % to_version)
    vcur = next((v for v in state.get("versions", []) if v.get("id") == cur), {})
    old_bytes = (out / vcur["deck"]).read_bytes() if vcur.get("deck") and (out / vcur["deck"]).is_file() else (out / "deck.pptx").read_bytes()
    old_uids = list(state.get("slide_order") or [])
    old_map = _load_current_evidence(out)
    old_unc = copy.deepcopy(state.get("uncertainties") or [])
    new_uids = list(snap.get("slide_order") or [])
    reason_final = reason or "explicit rollback to %s" % to_version
    label_final = label or "rollback to %s" % to_version
    try:
        diff = diff_decks(old_bytes, db, old_uids, new_uids)
    except Exception as exc:
        return _fail_edit(out, state, "diff_failed", "Could not diff rollback packages: %s" % exc)
    _retire_render(out, state, cur)
    write_bytes_atomic(out / "deck.pptx", db)
    # Restore current evidence/uncertainties from the immutable snapshot before persisting.
    state["claims"] = copy.deepcopy(snap.get("claims") or [])
    state["sources"] = copy.deepcopy(snap.get("sources") or [])
    state["uncertainties"] = copy.deepcopy(snap.get("uncertainties") or [])
    state["omissions"] = copy.deepcopy(snap.get("omissions") or [])
    state["delivery_issues"] = copy.deepcopy(snap.get("delivery_issues") or [])
    state["advisories"] = copy.deepcopy(snap.get("advisories") or [])
    state["checks"] = copy.deepcopy(snap.get("checks") or {})
    state["checks"]["last_rollback_restored_from"] = to_version
    state["checks"]["last_rollback_had_page_differences"] = bool(diff["summary"]["changed_pages_new_indexes"] or diff["summary"]["removed_pages_old_indexes"])
    state["slide_order"] = new_uids
    state.pop("audit", None); state.pop("audit_issues", None)
    evidence_map = copy.deepcopy(snap.get("evidence_map") or {"slides": [], "claims": [], "sources": []})
    state["_evidence_map_cache"] = evidence_map
    vid = _make_snapshot(out, state, db, diff, kind="rollback", reason=reason_final, label=label_final, evidence_map=evidence_map)
    state["last_request"] = {"command": "rollback", "parent": cur, "restored_from": to_version, "reason": reason_final, "label": label_final}
    state["last_attempt"] = None
    ledger_rev = {"version_id": vid, "seq": state["counters"]["version"], "parent": cur, "kind": "rollback", "created_at": now_utc(),
                  "reason": reason_final, "label": label_final, "operation_scope": "append-only rollback: new immutable snapshot with bytes identical to restored_from; history not rewritten",
                  "restored_from": to_version, "base_version": cur, "base_sha256": sha256_bytes(old_bytes),
                  "result_sha256": sha256_bytes(db), "target_snapshot_sha256": snap.get("deck_sha256"),
                  "ops": [], "actual_changes": diff["summary"], "diff_file": "versions/%s/diff.json" % vid,
                  "style_parts_intact": diff["package"]["style_parts_intact"], "status": "pending",
                  "rolled_back_pages_new_indexes": diff["summary"]["changed_pages_new_indexes"]}
    _append_ledger(out, ledger_rev, _evidence_change(old_map, evidence_map, old_unc, state["uncertainties"], vid))
    r = persist_result(out, state)
    _log(out, {"event": "rollback", "version": vid, "restored_from": to_version, "exit_code": _exit_for(r["status"]), "status": r["status"]})
    return _exit_for(r["status"]), r

# --------------------------------------------------------------------------- render hand-off

def _declared_fonts(deck_bytes: bytes) -> list[str]:
    f = find_theme_fonts(zip_members_safe(deck_bytes))
    return sorted(set(f.get("theme_fonts", [])) | set(f.get("explicit_fonts", [])))


def _copy_external_previews(src_dir: Path, dest_dir: Path, expected: int) -> dict[str, Any]:
    exts = {".png": ".png", ".jpg": ".jpg", ".jpeg": ".jpg"}
    files = [p for p in src_dir.iterdir() if p.is_file() and p.suffix.lower() in exts]
    def natural(p: Path):
        nums = re.findall(r"(\d+)", p.stem)
        return (int(nums[-1]) if nums else 10**9, p.name.lower())
    files.sort(key=natural)
    if len(files) != expected:
        return {"ok": False, "renderer": "agent-provided-previews", "error": "external_preview_count_mismatch:%d_expected_%d" % (len(files), expected)}
    dest_dir.mkdir(parents=True, exist_ok=True)
    for old in list(dest_dir.glob("slide-*")):
        if old.is_file():
            try:
                old.unlink()
            except OSError:
                pass
    out_files = []
    width = max(3, len(str(expected)))
    for i, src in enumerate(files, 1):
        ext = exts[src.suffix.lower()]
        dst = dest_dir / ("slide-%0*d%s" % (width, i, ext))
        if src.resolve() != dst.resolve():
            shutil.copyfile(src, dst)
        out_files.append({"page": i, "file": dst.name, "bytes": dst.stat().st_size, "sha256": sha_file(dst), "source_name": src.name})
    return {"ok": True, "renderer": "agent-provided-previews", "pages": len(out_files), "files": out_files}


def _ingest_pdf(out: Path, state: dict[str, Any], pdf_src: Path, previews_src: Path | None = None, tool: str | None = None, note: str | None = None, dpi: int = 110) -> dict[str, Any]:
    cur = state["current_version"]
    expected = len(state.get("slide_order") or [])
    deck_bytes = (out / "deck.pptx").read_bytes()
    dest = out / "exports" / "deck.pdf"
    dest.parent.mkdir(parents=True, exist_ok=True)
    if not pdf_src.is_file():
        raise ValueError("PDF export not found: %s" % pdf_src)
    if pdf_src.resolve() != dest.resolve():
        shutil.copyfile(pdf_src, dest)
    audit = audit_pdf(dest, expected, _declared_fonts(deck_bytes))
    write_json_atomic(out / "exports" / "pdf_audit.json", audit)
    prev = None
    supplied_error = None
    if previews_src is not None:
        if previews_src.is_dir():
            prev = _copy_external_previews(previews_src, out / "exports" / "previews", expected)
            if not prev.get("ok"):
                supplied_error = prev.get("error")
        else:
            supplied_error = "previews_path_not_directory"
    if prev is None or not prev.get("ok"):
        prev = rasterize_pdf(dest, out / "exports" / "previews", expected, dpi=dpi)
        if supplied_error:
            prev["supplied_previews_error"] = supplied_error
    state.pop("audit", None); state.pop("audit_issues", None)
    state["renderer_last_attempt"] = None
    state["render"] = {
        "version_id": cur, "ingested_at": now_utc(),
        "pdf": {"path": "exports/deck.pdf", "sha256": sha_file(dest), "bytes": dest.stat().st_size, "pages": audit.get("pages")},
        "pdf_audit": audit, "previews": prev,
        "visual_review": None,
        "provenance": {"provided_pdf_path": str(pdf_src), "claimed_tool": tool, "note": note,
                       "provided_by": "agent-or-local-call", "deck_sha256": sha_file(out / "deck.pptx"),
                       "deck_version": cur},
    }
    advisory = []
    for e in audit.get("errors") or []:
        advisory.append({"code": "pdf_audit_error", "message": str(e)})
    for w in audit.get("warnings") or []:
        advisory.append({"code": "pdf_audit_warning", "message": str(w)})
    if not prev.get("ok"):
        advisory.append({"code": "previews_not_available", "message": str(prev.get("error"))})
    state["advisories"] = [a for a in (state.get("advisories") or []) if not str(a.get("code", "")).startswith(("pdf_audit", "previews_not"))] + advisory
    return state


def cmd_export(out_dir: str | Path) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir).expanduser().resolve()
    try:
        state = _load_state(out)
    except Exception as exc:
        return 2, {"error": "workspace_missing", "message": str(exc)}
    if not state.get("current_version"):
        return 2, {"error": "no_deliverable", "message": "No current deck to export."}
    cur = state["current_version"]
    v = next((x for x in state.get("versions", []) if x.get("id") == cur), {})
    dp = out / "deck.pptx"
    if not dp.is_file() or sha_file(dp) != v.get("sha256"):
        _record_failed_attempt(out, state, command="export", reason="current deck missing/changed", kind="deck_hash_mismatch", message="deck.pptx missing or differs from current snapshot")
        r = persist_result(out, state)
        return 2, r
    attempt = try_local_export(dp, out / "exports" / "deck.pdf")
    attempt["version_id"] = cur
    state["renderer_last_attempt"] = attempt
    if not attempt.get("ok"):
        # A failed local attempt must not pretend a PDF exists.
        try:
            (out / "exports" / "deck.pdf").unlink(missing_ok=True)
        except Exception:
            pass
        _log(out, {"event": "local_export_blocked", "kind": attempt.get("kind"), "version": cur, "exit_code": 3})
        r = persist_result(out, state)
        return _exit_for(r["status"]), r
    try:
        state = _ingest_pdf(out, state, out / "exports" / "deck.pdf", None, "libreoffice-headless", "local export via soffice", dpi=110)
        r = persist_result(out, state)
    except Exception as exc:
        _record_failed_attempt(out, state, command="export", reason="post-export ingest failed", kind="export_postprocess_failed", message="%s: %s" % (type(exc).__name__, exc))
        r = persist_result(out, state)
        return 2, r
    _log(out, {"event": "local_export_ingested", "version": cur, "exit_code": _exit_for(r["status"]), "status": r["status"]})
    return _exit_for(r["status"]), r


def cmd_ingest_export(out_dir: str | Path, pdf_path: str | Path, previews_dir: str | Path | None = None,
                      tool: str | None = None, note: str | None = None, dpi: int = 110) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir).expanduser().resolve()
    try:
        state = _load_state(out)
    except Exception as exc:
        return 2, {"error": "workspace_missing", "message": str(exc)}
    if not state.get("current_version"):
        return 2, {"error": "no_deliverable", "message": "No current deck; run build or adopt first."}
    cur = state["current_version"]
    v = next((x for x in state.get("versions", []) if x.get("id") == cur), {})
    if not (out / "deck.pptx").is_file() or sha_file(out / "deck.pptx") != v.get("sha256"):
        _record_failed_attempt(out, state, command="ingest-export", reason="current deck missing/changed", kind="deck_hash_mismatch", message="deck.pptx missing or differs from current snapshot")
        r = persist_result(out, state)
        return 2, r
    pdf_src = Path(pdf_path).expanduser().resolve()
    prev_src = Path(previews_dir).expanduser().resolve() if previews_dir else None
    if not pdf_src.is_file():
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "ingest-export", "kind": "pdf_missing", "message": "provided PDF does not exist: %s" % pdf_src, "rolled_back": True}
        _record_failed_attempt(out, state, command="ingest-export", reason="provided PDF missing", kind="pdf_missing", message="real export PDF not found: %s" % pdf_src)
        r = persist_result(out, state)
        return 2, r
    try:
        state = _ingest_pdf(out, state, pdf_src, prev_src, tool or "agent-supplied", note, dpi=dpi)
        r = persist_result(out, state)
    except Exception as exc:
        _record_failed_attempt(out, state, command="ingest-export", reason="ingest failed", kind="export_ingest_failed", message="%s: %s" % (type(exc).__name__, exc))
        r = persist_result(out, state)
        return 2, r
    _log(out, {"event": "external_export_ingested", "version": cur, "pdf_sha256": sha_file(out / "exports" / "deck.pdf"), "exit_code": _exit_for(r["status"]), "status": r["status"]})
    return _exit_for(r["status"]), r


def cmd_record_review(out_dir: str | Path, review_file: str | Path) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir).expanduser().resolve()
    try:
        state = _load_state(out)
    except Exception as exc:
        return 2, {"error": "workspace_missing", "message": str(exc)}
    cur = state.get("current_version")
    r = state.get("render") or {}
    if not cur or r.get("version_id") != cur or not r.get("pdf"):
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "record-review", "kind": "no_current_export", "message": "Ingest a real PDF export for the current version before recording visual review.", "rolled_back": True}
        _record_failed_attempt(out, state, command="record-review", reason="no current PDF export", kind="no_current_export", message="visual review requires a current ingested PDF")
        res = persist_result(out, state)
        return 2, res
    try:
        rv = read_json(review_file)
        if not isinstance(rv, dict):
            raise ValueError("review JSON root must be an object")
    except Exception as exc:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "record-review", "kind": "review_unreadable", "message": str(exc), "rolled_back": True}
        _record_failed_attempt(out, state, command="record-review", reason="review unreadable", kind="review_unreadable", message=str(exc))
        res = persist_result(out, state)
        return 2, res
    expected = len(state.get("slide_order") or [])
    errs = []
    if rv.get("version_id") != cur:
        errs.append("review.version_id %r does not equal current version %r" % (rv.get("version_id"), cur))
    if rv.get("pdf_sha256") != r["pdf"].get("sha256"):
        errs.append("review.pdf_sha256 does not match the ingested PDF hash")
    if not isinstance(rv.get("reviewer"), str) or not rv.get("reviewer", "").strip():
        errs.append("review.reviewer must name who actually inspected the pages")
    if not isinstance(rv.get("reviewed_at"), str) or not rv.get("reviewed_at", "").strip():
        errs.append("review.reviewed_at must be an explicit ISO/date string")
    pages = rv.get("pages")
    if not isinstance(pages, list):
        errs.append("review.pages must be a list")
        pages = []
    seen = []
    for i, p in enumerate(pages):
        if not isinstance(p, dict) or isinstance(p.get("page"), bool) or not isinstance(p.get("page"), int):
            errs.append("review.pages[%d].page must be an integer" % i)
            continue
        seen.append(p["page"])
        if p.get("verdict") not in ("ok", "issue"):
            errs.append("review.pages[%d].verdict must be 'ok' or 'issue'" % i)
        if not isinstance(p.get("notes"), str) or not p.get("notes", "").strip():
            errs.append("review.pages[%d].notes must briefly state what was actually seen" % i)
    if sorted(seen) != list(range(1, expected + 1)):
        errs.append("review.pages must cover each page 1..%d exactly once; got %s" % (expected, sorted(seen)))
    if errs:
        state["last_attempt"] = {"attempted_at": now_utc(), "command": "record-review", "kind": "review_invalid", "messages": errs, "rolled_back": True}
        _record_failed_attempt(out, state, command="record-review", reason="review validation failed", kind="review_invalid", message="; ".join(errs))
        res = persist_result(out, state)
        return 2, res
    norm = {"schema": "academic-ppt.visual-review/1", "version_id": cur, "pdf_sha256": r["pdf"].get("sha256"),
            "reviewer": rv["reviewer"].strip(), "reviewed_at": rv["reviewed_at"].strip(),
            "reviewed_previews": rv.get("reviewed_previews"), "overall_note": rv.get("overall_note"),
            "pages": sorted([{"page": p["page"], "verdict": p["verdict"], "notes": p["notes"].strip()} for p in pages], key=lambda x: x["page"])}
    rp = out / "exports" / "visual_review.json"
    write_json_atomic(rp, norm)
    state.pop("audit", None); state.pop("audit_issues", None)
    state["render"]["visual_review"] = {"path": "exports/visual_review.json", "sha256": sha_file(rp), "version_id": cur,
                                         "pdf_sha256": r["pdf"].get("sha256"), "reviewer": norm["reviewer"], "reviewed_at": norm["reviewed_at"],
                                         "pages": norm["pages"], "recorded_at": now_utc()}
    state["last_attempt"] = None
    res = persist_result(out, state)
    _log(out, {"event": "visual_review_recorded", "version": cur, "reviewer": norm["reviewer"], "issues": [p["page"] for p in norm["pages"] if p["verdict"] != "ok"], "exit_code": _exit_for(res["status"]), "status": res["status"]})
    return _exit_for(res["status"]), res


# --------------------------------------------------------------------------- audit

def cmd_audit(out_dir: str | Path) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir).expanduser().resolve()
    try:
        state = _load_state(out)
    except Exception as exc:
        return 2, {"error": "workspace_missing", "message": str(exc)}
    cur = state.get("current_version")
    failures: list[dict[str, Any]] = []
    checks: dict[str, Any] = {"audited_at": now_utc(), "current_version": cur}
    versions = state.get("versions") or []
    if not cur or cur not in {v.get("id") for v in versions}:
        failures.append(_issue("audit_current_version_missing", "Current version is missing or not in versions index."))
    # All immutable snapshots must still hash correctly (history is never rewritten).
    bad_snapshots = []
    for v in versions:
        vid = v.get("id")
        vp = out / "versions" / str(vid) / "deck.pptx"
        sp = out / "versions" / str(vid) / "snapshot.json"
        ok = vp.is_file() and sp.is_file() and sha_file(vp) == v.get("sha256") and sha256_file(sp) == (v.get("snapshot_sha256") or sha256_file(sp))
        if sp.is_file():
            try:
                snap = read_json(sp)
                if snap.get("deck_sha256") != v.get("sha256"):
                    ok = False
            except Exception:
                ok = False
        if not ok:
            bad_snapshots.append(vid)
    checks["all_version_snapshots_hash_ok"] = not bad_snapshots
    checks["checked_version_count"] = len(versions)
    if bad_snapshots:
        failures.append(_issue("audit_snapshot_hash_mismatch", "Immutable snapshot verification failed for: %s" % ", ".join(bad_snapshots)))
    deck_ok = cur is not None and (out / "deck.pptx").is_file()
    checks["deck_exists"] = bool(deck_ok)
    deck_sha_ok = False
    if deck_ok:
        vcur = next((v for v in versions if v.get("id") == cur), {})
        deck_sha_ok = sha_file(out / "deck.pptx") == vcur.get("sha256")
        checks["deck_sha_matches_current_snapshot"] = deck_sha_ok
        if not deck_sha_ok:
            failures.append(_issue("audit_deck_hash_mismatch", "deck.pptx hash differs from the current immutable snapshot; rerun build/edit/rollback from a clean workspace."))
    checks["all_versions_hash_ok"] = bool(not bad_snapshots and deck_sha_ok)
    slides_n = None
    if deck_ok:
        try:
            meta = _deck_meta((out / "deck.pptx").read_bytes())
            slides_n = len(meta)
            checks["pptx_opens_python_pptx"] = True
            checks["slide_count_matches_registry"] = slides_n == len(state.get("slide_order") or [])
            if not checks["slide_count_matches_registry"]:
                failures.append(_issue("audit_slide_count_mismatch", "Reopened slide count %d != registry %d" % (slides_n, len(state.get("slide_order") or []))))
            em = _load_current_evidence(out)
            evslides = em.get("slides") or []
            checks["evidence_slide_count"] = len(evslides)
            uid_ok = [s.get("uid") for s in evslides] == list(state.get("slide_order") or [])
            checks["evidence_uid_order_matches_deck"] = uid_ok
            if not uid_ok:
                failures.append(_issue("audit_evidence_order_mismatch", "evidence_map slides/order do not match the current deck registry."))
            note_bad = []
            for s, m in zip(evslides, meta):
                if bool(s.get("notes_present")) != bool(m["notes_present"]):
                    note_bad.append(s.get("uid"))
            checks["notes_presence_matches_evidence_map"] = not note_bad
            if note_bad:
                failures.append(_issue("audit_notes_presence_mismatch", "evidence_map notes_present differs from reopened deck for: %s" % note_bad))
            # Coverage: every supported claim cited by a slide has at least one evidence item, every non-exempt slide has a claim.
            uncovered = [s.get("uid") for s in evslides if not s.get("claim_ids") and not s.get("evidence_exempt")]
            if uncovered:
                failures.append(_issue("audit_evidence_coverage_gap", "Slides without claim or declared evidence exemption: %s" % uncovered))
            bad_claims = [c.get("id") for c in em.get("claims", []) if c.get("status") == "supported" and not c.get("evidence")]
            if bad_claims:
                failures.append(_issue("audit_supported_claim_without_evidence", "Supported claims without evidence: %s" % bad_claims))
        except Exception as exc:
            checks["pptx_opens_python_pptx"] = False
            failures.append(_issue("audit_pptx_reopen_failed", "%s: %s" % (type(exc).__name__, exc)))
    ledger = _load_ledger(out)
    revs = ledger.get("revisions") or []
    checks["ledger_revision_count"] = len(revs)
    checks["ledger_matches_versions_count"] = len(revs) == len(versions)
    checks["ledger_evidence_change_count"] = len(ledger.get("evidence_changes") or [])
    if len(revs) != len(versions):
        failures.append(_issue("audit_ledger_version_count_mismatch", "Ledger revisions=%d but versions=%d" % (len(revs), len(versions))))
    if (ledger.get("evidence_changes") or []) and len(ledger["evidence_changes"]) != len(revs):
        failures.append(_issue("audit_ledger_evidence_count_mismatch", "Evidence change entries do not line up with revisions."))
    if cur and revs and revs[-1].get("version_id") != cur:
        failures.append(_issue("audit_ledger_not_at_current_version", "Last ledger revision %s is not current version %s" % (revs[-1].get("version_id"), cur)))
    # Style integrity for every edit transaction.
    edit_diffs = []
    for v in versions:
        if v.get("kind") == "edit":
            dp = out / "versions" / str(v.get("id")) / "diff.json"
            try:
                edit_diffs.append({"version_id": v.get("id"), "style_parts_intact": bool(read_json(dp)["package"]["style_parts_intact"])})
            except Exception:
                edit_diffs.append({"version_id": v.get("id"), "style_parts_intact": False})
    checks["edit_style_integrity"] = edit_diffs
    if any(not x["style_parts_intact"] for x in edit_diffs):
        failures.append(_issue("audit_style_parts_changed", "One or more historical edit diffs show changed masters/layouts/themes."))
    render_i = _render_issues(state, out) if deck_ok else []
    checks["render_issue_codes"] = [i.get("code") for i in render_i]
    checks["render_verified"] = bool(deck_ok and not render_i)
    checks["all_checks_ok"] = not failures and not render_i and deck_ok
    state["audit"] = {"schema": "academic-ppt.audit/1", "checked_at": checks["audited_at"], "structural_failures": failures,
                      "render_issues": render_i, "checks": checks}
    state["audit_issues"] = failures
    state["checks"] = dict(state.get("checks") or {})
    state["checks"]["audit"] = {"all_checks_ok": checks["all_checks_ok"], "structural_failures": len(failures), "render_issue_codes": checks["render_issue_codes"]}
    if deck_ok:
        state["checks"]["pdf_fonts_verified"] = bool((state.get("render") or {}).get("pdf_audit") and not ((state.get("render") or {}).get("pdf_audit") or {}).get("errors") and checks["render_verified"])
    res = persist_result(out, state)
    audit_obj = {"schema": "academic-ppt.audit/1", "checked_at": checks["audited_at"], "status": res["status"],
                 "status_reasons": res["status_reasons"], "structural_failures": failures, "render_issues": render_i, "checks": checks,
                 "note": "Audit covers package integrity, provenance and declared evidence. It does not certify scientific truth or aesthetic quality."}
    write_json_atomic(out / "audit.json", audit_obj)
    if res.get("audit_path") != "audit.json":
        res["audit_path"] = "audit.json"
        write_json_atomic(out / "result.json", res)
    _log(out, {"event": "audit", "exit_code": _exit_for(res["status"]), "status": res["status"], "structural_failures": len(failures), "render_issue_codes": checks["render_issue_codes"]})
    return _exit_for(res["status"]), res


def cmd_inspect(materials: list[dict[str, Any]], template: str | Path | None, deck: str | Path | None, case: str | Path | None, out: str | Path | None) -> tuple[int, dict[str, Any]]:
    from .inspect_materials import run_inspect as _ri
    mpath = []
    if case and not materials and not template and not deck:
        # Convenience: inspect a case.json using the same conservative asset discovery as build/adopt.
        for a in discover_case_assets(case):
            if not a.get("exists"):
                continue
            if a.get("role") == "template" and not template:
                template = a["path"]
            elif a.get("role") == "deck" and not deck:
                deck = a["path"]
            elif a.get("role") == "material":
                mpath.append({"path": a["path"], "role": "material", "exists": True})
    for m in materials:
        p = Path(m).expanduser().resolve()
        if p.is_dir():
            # Directory materials: index supported files in stable name order.
            for f in sorted(p.iterdir()):
                if f.is_file() and f.suffix.lower() in (".md", ".txt", ".pdf", ".csv", ".tsv", ".docx", ".xlsx", ".json", ".png", ".jpg", ".jpeg"):
                    mpath.append({"path": str(f.resolve()), "role": "material", "exists": True})
        else:
            mpath.append({"path": str(p), "role": "material", "exists": p.is_file()})
    summary, _ = _ri(mpath, template, deck, case, out)
    return 0, summary
