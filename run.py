#!/usr/bin/env python3
"""Agent-assisted, evidence-gated paper-to-academic-PPT pipeline.

Prepare parses one case. The agent writes work/outline.json from real source text.
Check enforces evidence gates. Build writes editable PPTX, notes, PDF and previews.
Only the Python standard library is required for package|PPTX manipulation.
"""
import argparse
import json
import os
import shutil
import sys
import time
import traceback

from lib.caseio import (case_identifier, finalize_contract, read_json, skeleton,
                        write_json)
from lib.deck import materialize_visuals, write_page_ledgers
from lib.evidence import flatten_evidence, validate_outline
from lib.export import export_deck
from lib.ooxml import (build_from_template, create_fallback_template, inspect_template,
                       public_layout_map)
from lib.pdf_source import prepare_source, probe_environment, sha256
from lib.requirements import extract_requirements
from lib.verify import verify_deck

VERSION = "1.1.0"


def default_work(out_dir):
    if os.path.abspath(out_dir) == "/app/output":
        return "/app/work"
    return os.path.join(os.path.dirname(os.path.abspath(out_dir)), "work")


def checkpoint(out_dir, result):
    write_json(os.path.join(out_dir, "result.json"), result)


def _stage(result, name, started, extra=None):
    value = {"seconds": round(time.monotonic() - started, 3)}
    if extra:
        value.update(extra)
    result.setdefault("run", {}).setdefault("stages", {})[name] = value


def prepare(args):
    started = time.monotonic()
    os.makedirs(args.out, exist_ok=True)
    os.makedirs(args.work, exist_ok=True)
    case = read_json(args.case)
    if not isinstance(case, dict):
        raise ValueError("case.json is not a JSON object")
    result = skeleton(case, args.case, args.out)
    checkpoint(args.out, result)
    probe_environment(os.path.join(args.out, "probe.json"))
    source_started = time.monotonic()
    source_record, parse, template_path = prepare_source(args.case, args.work, args.out,
                                                        source=args.source, template=args.template)
    task_path = os.path.join(os.path.dirname(args.case), "task.md")
    source_record["requirements"] = extract_requirements(case, task_path)
    write_json(os.path.join(args.work, "source.json"), source_record)
    result["parse"] = parse
    result["run"]["source"] = {key: source_record.get(key) for key in ("source", "source_sha256", "statistics")}
    _stage(result, "source_extraction", source_started, source_record.get("extraction", {}))
    template_record = {"provided": template_path, "status": "missing", "layout_map": "layout_map.json"}
    layout_report = {"provided": template_path, "layouts": [], "status": "missing_information"}
    if template_path:
        try:
            inspected = inspect_template(template_path)
            layout_report = public_layout_map(inspected)
            layout_report["status"] = "ok"
            template_record.update(status="ok", slide_size=inspected.get("slide_size"),
                                   layouts=len(inspected.get("layouts", [])),
                                   existing_slides=len(inspected.get("existing_slides", [])),
                                   notes_master_present=bool(inspected.get("notes_master_part")))
        except (OSError, ValueError, KeyError, zipfile_error()) as exc:
            layout_report = {"provided": template_path, "status": "unreadable", "error": str(exc), "layouts": []}
            template_record.update(status="unreadable", error=str(exc))
            result["uncertainty"].append("Provided PPTX template could not be parsed: " + str(exc))
    else:
        result["uncertainty"].append("No organizer PPTX template was identified; a declared minimal fallback is required.")
        result["missing_information"].append({"field": "template", "reason": "no PPTX template found in /input"})
    write_json(os.path.join(args.out, "layout_map.json"), layout_report)
    result["template"] = template_record
    if parse.get("status") == "failed":
        result["case_status"] = "blocked"
        result["missing_information"].append({"field": "source", "reason": "paper/material could not be parsed"})
    result["case_status"] = result.get("case_status", "incomplete")
    result["change_log"].append({"file": "source.json", "change": "real source text and image candidates extracted",
                                 "reason": "provide page anchors before scientific planning"})
    _stage(result, "prepare_total", started)
    result["run"]["pipeline_version"] = VERSION
    checkpoint(args.out, result)
    print(json.dumps({"stage": "prepare", "case_id": result["case_id"], "parse": parse,
                      "source": source_record.get("source"), "template": template_record,
                      "pages": len(source_record.get("pages", [])),
                      "image_candidates": len((source_record.get("visual_candidates") or {}).get("candidates", [])),
                      "next": "Write evidence-backed outline JSON, then run check and build."}, ensure_ascii=False))
    return 0


def zipfile_error():
    import zipfile
    return zipfile.BadZipFile


def load_for_stage(args):
    case = read_json(args.case)
    source_record = read_json(os.path.join(args.work, "source.json"))
    result = read_json(os.path.join(args.out, "result.json"))
    if not isinstance(case, dict) or not isinstance(source_record, dict):
        raise ValueError("prepare must complete before this stage")
    if not isinstance(result, dict):
        result = skeleton(case, args.case, args.out)
    return case, source_record, result


def read_outline(path):
    outline = read_json(path)
    if not isinstance(outline, dict):
        raise ValueError("outline JSON is missing or invalid: " + path)
    return outline


def check(args):
    started = time.monotonic()
    _, source_record, result = load_for_stage(args)
    outline = read_outline(args.outline)
    result.setdefault("run", {})["outline_sha256"] = sha256(args.outline)
    gate = validate_outline(outline, source_record)
    write_json(os.path.join(args.out, "evidence_gate.json"), gate)
    result["slides"] = outline.get("slides", [])
    result["evidence"] = flatten_evidence(outline.get("slides", []))
    result["verification"] = gate.get("checks", [])
    result["case_status"] = "incomplete"
    result["run"]["gate"] = gate
    _stage(result, "evidence_gate", started, {"verdict": gate["verdict"]})
    checkpoint(args.out, result)
    print(json.dumps({"stage": "check", "verdict": gate["verdict"], "metrics": gate.get("metrics"),
                      "errors": gate.get("errors", [])[:20]}, ensure_ascii=False))
    return 0


def build(args):
    total_started = time.monotonic()
    case, source_record, result = load_for_stage(args)
    outline = read_outline(args.outline)
    result.setdefault("run", {})["outline_sha256"] = sha256(args.outline)
    gate = validate_outline(outline, source_record)
    write_json(os.path.join(args.out, "evidence_gate.json"), gate)
    result["slides"] = outline.get("slides", [])
    result["evidence"] = flatten_evidence(outline.get("slides", []))
    result["verification"] = gate.get("checks", [])
    result["case_status"] = "incomplete"
    result["missing_information"] = []
    if gate["verdict"] != "pass":
        result["verification"].append({"check": "build blocked until scientific evidence gates pass",
                                       "result": "fail", "detail": gate["errors"][:20]})
        checkpoint(args.out, result)
        print(json.dumps({"stage": "build", "status": "not_built", "gate_errors": gate["errors"][:20]}, ensure_ascii=False))
        return 0
    visual_started = time.monotonic()
    try:
        visual_files, visual_manifest = materialize_visuals(outline, source_record, args.work)
    except Exception as exc:
        result["case_status"] = "incomplete"
        result["uncertainty"].append(str(exc))
        result["verification"].append({"check": "source visual materialization", "result": "fail", "detail": str(exc)})
        checkpoint(args.out, result)
        print(json.dumps({"stage": "build", "status": "visual_materialization_failed", "error": str(exc)}, ensure_ascii=False))
        return 0
    _stage(result, "source_visuals", visual_started)
    write_json(os.path.join(args.out, "visual_manifest.json"), visual_manifest)
    template_path = (outline.get("meta") or {}).get("template") or source_record.get("template")
    if template_path and not os.path.isabs(template_path):
        template_path = os.path.join(os.path.dirname(os.path.abspath(args.case)), template_path)
    fallback_used = False
    if not template_path or not os.path.isfile(template_path):
        template_path = create_fallback_template(os.path.join(args.work, "fallback_template.pptx"))
        fallback_used = True
        result["uncertainty"].append("Organizer template unavailable; minimal fallback template used and no template compliance is claimed.")
    build_started = time.monotonic()
    try:
        inspected = inspect_template(template_path)
        write_json(os.path.join(args.out, "layout_map.json"), public_layout_map(inspected))
        layout_log = build_from_template(template_path, outline, visual_files,
                                         os.path.join(args.out, "deck.pptx"),
                                         os.path.join(args.out, "layout_log.json"))
    except Exception as exc:
        result["uncertainty"].append("PPTX build failed: " + str(exc))
        result["verification"].append({"check": "editable PPTX build", "result": "fail", "detail": str(exc)})
        result["run"]["build_error"] = traceback.format_exc(limit=5)[-4000:]
        checkpoint(args.out, result)
        print(json.dumps({"stage": "build", "status": "pptx_build_failed", "error": str(exc)}, ensure_ascii=False))
        return 0
    _stage(result, "pptx_build", build_started, {"writer": layout_log.get("writer")})
    result["artifact"] = {"editable_source": "deck.pptx", "exports": [],
                          "preview": None, "outline": "outline.json", "evidence_map": "evidence_map.csv"}
    result["template"] = {"provided": source_record.get("template"), "used": template_path,
                          "fallback_used": fallback_used, "layout_map": "layout_map.json",
                          "master_layout_theme_unchanged": layout_log.get("all_master_layout_theme_parts_unchanged"),
                          "font_policy": layout_log.get("font_policy")}
    result["change_log"].append({"file": "deck.pptx", "change": "editable slides and speaker notes assembled",
                                 "reason": "validated outline and actual template layouts"})
    checkpoint(args.out, result)
    export_started = time.monotonic()
    render = export_deck(os.path.join(args.out, "deck.pptx"), args.out)
    _stage(result, "render", export_started, {"status": render.get("status")})
    write_json(os.path.join(args.out, "render_record.json"), render)
    result["render"] = render
    result["artifact"]["exports"] = ([render["pdf"]] if render.get("pdf") else []) + render.get("previews", [])
    result["artifact"]["preview"] = (render.get("previews") or [render.get("pdf")])[0]
    verify_started = time.monotonic()
    deck_report = verify_deck(os.path.join(args.out, "deck.pptx"), outline, layout_log, render, args.out)
    _stage(result, "post_build_verification", verify_started, {"verdict": deck_report["verdict"]})
    write_json(os.path.join(args.out, "verification.json"), {"evidence_gate": gate, "deck": deck_report})
    ledgers = write_page_ledgers(args.out, outline)
    result["slides"] = ledgers["pages"]
    result["evidence"] = ledgers["evidence"]
    result["speaker_notes"] = ledgers["speaker_notes"]
    result["verification"] = gate.get("checks", []) + deck_report.get("checks", [])
    result["run"]["gate"] = gate
    result["run"]["post_build"] = {"verdict": deck_report["verdict"], "metrics": deck_report.get("metrics")}
    failures = [item for item in result["verification"] if item.get("result") == "fail" and item.get("critical", True)]
    eligible = not failures and not fallback_used and result.get("parse", {}).get("status") == "ok"
    result["case_status"] = "complete" if eligible else "incomplete"
    overrides = (outline.get("meta") or {}).get("contract_fields") or {}
    unresolved = finalize_contract(result, case, overrides)
    if unresolved:
        result["case_status"] = "incomplete"
        if "status" in result and isinstance(result["status"], str):
            result["status"] = "incomplete"
    result["run"]["total_seconds"] = round(time.monotonic() - total_started, 3)
    result["run"]["pipeline_version"] = VERSION
    result["gain_evidence"] = {
        "scope": "measurements from this skill run only; no surrogate baseline is asserted",
        "quality": gate.get("metrics", {}),
        "efficiency": {"pipeline_seconds": result["run"]["total_seconds"],
                       "automated_quote_checks": gate.get("metrics", {}).get("evidence_items", 0),
                       "automated_numeric_checks": gate.get("metrics", {}).get("numeric_tokens", 0),
                       "rendered_pages": len(render.get("previews", [])),
                       "manual_review_flags": len(failures) + len(result.get("uncertainty", []))},
        "external_comparison": {"status": "not_run_here",
                                "reason": "the organizer runs the same case with and without the skill; this package does not fabricate that comparison"}
    }
    result["change_log"].append({"file": "result.json", "change": "final contract, status, and uncertainty synchronized",
                                 "reason": "status is determined by executed checks"})
    checkpoint(args.out, result)
    run_record = {"pipeline_version": VERSION, "case_id": result["case_id"],
                  "commands": ["python3 run.py prepare --case /input/case.json --out /app/output",
                               "python3 run.py check --case /input/case.json --out /app/output --outline /app/work/outline.json",
                               "python3 run.py build --case /input/case.json --out /app/output --outline /app/work/outline.json"],
                  "source_sha256": source_record.get("source_sha256"),
                  "outline_sha256": result["run"].get("outline_sha256"),
                  "template_used": template_path, "environment_probe": "probe.json",
                  "stages": result["run"].get("stages"), "render_status": render.get("status")}
    write_json(os.path.join(args.out, "run_record.json"), run_record)
    print(json.dumps({"stage": "build", "case_status": result["case_status"],
                      "gate": gate["verdict"], "deck_verification": deck_report["verdict"],
                      "render": render.get("status"), "unresolved_contract_fields": unresolved,
                      "output": args.out}, ensure_ascii=False))
    return 0


def parser():
    root = argparse.ArgumentParser(description=__doc__)
    root.add_argument("mode", nargs="?", choices=("prepare", "check", "build"), default="prepare")
    root.add_argument("--case", default="/input/case.json")
    root.add_argument("--out", default="/app/output")
    root.add_argument("--work", default=None)
    root.add_argument("--outline", default=None)
    root.add_argument("--source", default=None)
    root.add_argument("--template", default=None)
    return root


def main(argv=None):
    args = parser().parse_args(argv)
    args.out = os.path.abspath(args.out)
    args.work = os.path.abspath(args.work or default_work(args.out))
    args.case = os.path.abspath(args.case)
    args.outline = os.path.abspath(args.outline or os.path.join(args.work, "outline.json"))
    try:
        if args.mode == "prepare":
            return prepare(args)
        if args.mode == "check":
            return check(args)
        return build(args)
    except Exception as exc:
        os.makedirs(args.out, exist_ok=True)
        result = read_json(os.path.join(args.out, "result.json")) or {
            "case_id": "unknown", "parse": {"status": "failed", "notes": [str(exc)]},
            "case_status": "failed", "slides": [], "evidence": [], "verification": [],
            "missing_information": [], "uncertainty": [], "change_log": []}
        result["case_status"] = "failed"
        result.setdefault("uncertainty", []).append("Pipeline exception: " + str(exc))
        result.setdefault("verification", []).append({"check": "pipeline completed without exception",
                                                       "result": "fail", "detail": str(exc)})
        result["run"] = result.get("run", {})
        result["run"]["exception"] = traceback.format_exc(limit=8)[-5000:]
        checkpoint(args.out, result)
        print(json.dumps({"status": "failed", "error": str(exc),
                          "result": os.path.join(args.out, "result.json")}, ensure_ascii=False))
        return 0


if __name__ == "__main__":
    sys.exit(main())
