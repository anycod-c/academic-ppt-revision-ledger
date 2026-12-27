"""Command-line interface for the academic-ppt-revision-ledger skill."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from . import SKILL_NAME, SKILL_VERSION
from .common import write_json_atomic
from .inspect_materials import doctor_report, run_inspect
from .workflow import (
    load_plan, validate_plan, normalize_plan, validate_edit_against_base, _load_state, _load_material_index,
    _required_fields, cmd_build, cmd_adopt, cmd_edit, cmd_rollback, cmd_export, cmd_ingest_export,
    cmd_record_review, cmd_audit, cmd_inspect, _exit_for,
)


def _emit(obj: Any, path: str | None = None) -> None:
    text = json.dumps(obj, ensure_ascii=False, indent=2)
    if path:
        write_json_atomic(path, obj)
    print(text)


def _summary(command: str, code: int, result: dict[str, Any], workspace: str | None = None) -> dict[str, Any]:
    out = {"command": command, "exit_code": code, "status": result.get("status"), "case_id": result.get("case_id"),
           "workspace": workspace, "result_json": (str(Path(workspace) / "result.json") if workspace else None),
           "deck": (result.get("outputs") or {}).get("deck"), "status_reasons": result.get("status_reasons") or [],
           "uncertainties": [{"id": u.get("id"), "kind": u.get("kind"), "severity": u.get("severity"), "message": u.get("message")} for u in result.get("uncertainties") or []],
           "next_actions": result.get("next_actions") or [], "error": result.get("error"), "message": result.get("message")}
    return out


def main(argv: list[str] | None = None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="academic_ppt.py", description="Academic PPT revision-ledger + honest degradation skill (v%s)" % SKILL_VERSION)
    ap.add_argument("--version", action="version", version="%s %s" % (SKILL_NAME, SKILL_VERSION))
    sub = ap.add_subparsers(dest="command", required=True)

    p = sub.add_parser("doctor", help="report interpreter, optional modules, renderers and rasterizers")
    p.add_argument("--out")
    p.add_argument("--full", action="store_true", help="print the full doctor report (default prints full report too)")

    p = sub.add_parser("inspect", help="inspect case/template/deck and build a read-only material index")
    p.add_argument("--case")
    p.add_argument("--template")
    p.add_argument("--deck")
    p.add_argument("--material", action="append", default=[], help="material file or directory; repeatable")
    p.add_argument("--out")
    p.add_argument("--full", action="store_true")

    p = sub.add_parser("validate-plan", help="statically validate plan schema and edit targets against workspace base")
    p.add_argument("--plan", required=True)
    p.add_argument("--command", dest="plan_command", choices=["build", "adopt", "edit"], required=True)
    p.add_argument("--workspace")

    p = sub.add_parser("build", help="create a new editable deck from a real template and a plan")
    p.add_argument("--plan", required=True)
    p.add_argument("--out", required=True, help="NEW workspace/output directory (never overwrites an existing workspace)")
    p.add_argument("--case")
    p.add_argument("--template")
    p.add_argument("--label")
    p.add_argument("--reason")

    p = sub.add_parser("adopt", help="copy an existing starting deck byte-for-byte as immutable v0001 and index its claims")
    p.add_argument("--plan", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--case")
    p.add_argument("--deck")
    p.add_argument("--label")
    p.add_argument("--reason")

    p = sub.add_parser("edit", help="atomically apply a controlled local edit plan to the current version")
    p.add_argument("--workspace", required=True)
    p.add_argument("--plan", required=True)
    p.add_argument("--label")
    p.add_argument("--reason")

    p = sub.add_parser("rollback", help="append a new version whose bytes equal an earlier immutable snapshot")
    p.add_argument("--workspace", required=True)
    p.add_argument("--to", required=True, help="target version id, e.g. v0001")
    p.add_argument("--reason")
    p.add_argument("--label")

    p = sub.add_parser("export", help="try local LibreOffice headless export; honest partial if renderer missing")
    p.add_argument("--workspace", required=True)

    p = sub.add_parser("ingest-export", help="bind a real exported PDF (and optional previews) to the current version")
    p.add_argument("--workspace", required=True)
    p.add_argument("--pdf", required=True)
    p.add_argument("--previews", help="directory of real per-page PNG/JPEG previews; if omitted try local rasterizer")
    p.add_argument("--tool", help="what actually produced the PDF, e.g. document_convert or LibreOffice X")
    p.add_argument("--note")
    p.add_argument("--dpi", type=int, default=110)

    p = sub.add_parser("record-review", help="record a real page-by-page visual inspection for the current version + PDF hash")
    p.add_argument("--workspace", required=True)
    p.add_argument("--review", required=True)

    p = sub.add_parser("audit", help="reopen and re-hash artifacts, validate ledger/evidence/render, refresh result and audit")
    p.add_argument("--workspace", required=True)

    args = ap.parse_args(argv)
    cmd = args.command
    try:
        if cmd == "doctor":
            rep = doctor_report()
            if args.out:
                write_json_atomic(args.out, rep)
            _emit(rep)
            return 0
        if cmd == "inspect":
            code, obj = cmd_inspect(args.material, args.template, args.deck, args.case, args.out)
            _emit(obj)
            return code
        if cmd == "validate-plan":
            plan, pp = load_plan(args.plan)
            expected = {"build": "new_from_template", "adopt": "adopt_existing", "edit": "edit_existing"}[args.plan_command]
            errs = validate_plan(plan, expected)
            if not errs:
                plan = normalize_plan(plan)
            if args.plan_command == "edit" and args.workspace:
                try:
                    st = _load_state(Path(args.workspace).expanduser().resolve())
                    errs += validate_edit_against_base(plan, st.get("slide_order") or [])
                except Exception as exc:
                    errs.append("cannot load edit workspace: %s" % exc)
            out = {"valid": not errs, "command": args.plan_command, "plan": str(pp), "errors": errs,
                   "warnings": ["Static validation cannot prove slot availability, shape names or figure existence; build/edit check those at runtime."]}
            _emit(out)
            return 0 if not errs else 2
        if cmd == "build":
            code, result = cmd_build(args.case, args.plan, args.out, args.template, args.label, args.reason)
            _emit(_summary("build", code, result, str(Path(args.out).expanduser().resolve()) if result.get("status") else None))
            return code
        if cmd == "adopt":
            code, result = cmd_adopt(args.case, args.plan, args.out, args.deck, args.label, args.reason)
            _emit(_summary("adopt", code, result, str(Path(args.out).expanduser().resolve()) if result.get("status") else None))
            return code
        if cmd == "edit":
            code, result = cmd_edit(args.workspace, args.plan, args.label, args.reason)
            _emit(_summary("edit", code, result, args.workspace))
            return code
        if cmd == "rollback":
            code, result = cmd_rollback(args.workspace, args.to, args.reason, args.label)
            _emit(_summary("rollback", code, result, args.workspace))
            return code
        if cmd == "export":
            code, result = cmd_export(args.workspace)
            _emit(_summary("export", code, result, args.workspace))
            return code
        if cmd == "ingest-export":
            code, result = cmd_ingest_export(args.workspace, args.pdf, args.previews, args.tool, args.note, args.dpi)
            _emit(_summary("ingest-export", code, result, args.workspace))
            return code
        if cmd == "record-review":
            code, result = cmd_record_review(args.workspace, args.review)
            _emit(_summary("record-review", code, result, args.workspace))
            return code
        if cmd == "audit":
            code, result = cmd_audit(args.workspace)
            _emit(_summary("audit", code, result, args.workspace))
            return code
    except Exception as exc:
        _emit({"error": type(exc).__name__, "message": str(exc), "command": cmd})
        return 2
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
