#!/usr/bin/env python3
"""Case/contract I/O using only the Python standard library."""
import json
import os
import re
import tempfile

CONTRACT_NAMES = ("output_contract", "outputContract", "contract", "contracts", "spec")
META_KEYS = {"$schema", "$id", "title", "description", "type", "required", "additionalProperties"}


def read_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except (OSError, ValueError, TypeError):
        return default


def write_json(path, value):
    """Atomically persist aUTF-8 JSON checkpoint."""
    path = os.path.abspath(path)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix=".result-", suffix=".json", dir=os.path.dirname(path))
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
            json.dump(value, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def case_identifier(case, case_path=""):
    for key in ("case_id", "caseId", "id", "instance_id", "instanceId", "uuid"):
        value = case.get(key) if isinstance(case, dict) else None
        if isinstance(value, (str, int)) and str(value).strip():
            return str(value)
    parent = os.path.basename(os.path.dirname(os.path.abspath(case_path)))
    return parent or "unknown_case"


def find_contract(case):
    if not isinstance(case, dict):
        return None
    for key in CONTRACT_NAMES:
        if key in case:
            return case[key]
    for container in ("task", "output", "requirements", "evaluation"):
        nested = case.get(container)
        if isinstance(nested, dict):
            for key in CONTRACT_NAMES:
                if key in nested:
                    return nested[key]
    return None


def _field_spec(name, value):
    if isinstance(value, dict):
        return {"name": name, **value}
    return {"name": name, "description": "" if value is None else str(value)}


def contract_fields(contract):
    """Return name -> schema/description without inventing contract field names."""
    if contract is None:
        return {}
    if isinstance(contract, list):
        fields = {}
        for index, item in enumerate(contract):
            if isinstance(item, str):
                fields[item] = {"name": item}
            elif isinstance(item, dict):
                name = next((item.get(k) for k in ("name", "key", "field", "id") if item.get(k)), None)
                if name:
                    fields[str(name)] = _field_spec(str(name), item)
                else:
                    fields[str(index)] = _field_spec(str(index), item)
        return fields
    if not isinstance(contract, dict):
        return {}
    for key in ("properties", "fields", "outputs", "artifacts"):
        value = contract.get(key)
        if isinstance(value, dict):
            return {str(name): _field_spec(str(name), spec) for name, spec in value.items()}
        if isinstance(value, list):
            return contract_fields(value)
    return {str(name): _field_spec(str(name), spec)
            for name, spec in contract.items() if name not in META_KEYS}


def expected_type(spec):
    value = spec.get("type") if isinstance(spec, dict) else None
    if isinstance(value, list):
        value = next((item for item in value if item != "null"), None)
    if value:
        return str(value)
    if isinstance(spec, dict):
        if "items" in spec:
            return "array"
        if "properties" in spec:
            return "object"
        description = str(spec.get("description", "")).lower()
        if any(word in description for word in ("array", "list", "列表", "数组")):
            return "array"
        if any(word in description for word in ("object", "对象", "映射")):
            return "object"
    return "string"


def skeleton(case, case_path, out_dir):
    fields = contract_fields(find_contract(case))
    missing = [{"field": name, "reason": "pipeline has not generated this field yet"}
               for name in fields]
    result = {
        "case_id": case_identifier(case, case_path),
        "parse": {"status": "partial", "notes": ["case loaded; source parsing pending"]},
        "case_status": "incomplete",
        "artifact": {"editable_source": "deck.pptx", "exports": [], "preview": None},
        "slides": [],
        "evidence": [],
        "verification": [],
        "change_log": [{"file": "result.json", "change": "contract skeleton created",
                        "reason": "save an honest partial deliverable before processing"}],
        "missing_information": missing,
        "uncertainty": [],
        "run": {"output_dir": os.path.abspath(out_dir), "stages": {}}
    }
    for name in fields:
        if name == "case_id":
            result[name] = result["case_id"]
        else:
            result[name] = {"status": "pending", "reason": "not generated yet"}
    return result


def _coerce(value, spec):
    kind = expected_type(spec)
    if kind == "array" and not isinstance(value, list):
        return [value]
    if kind == "object" and not isinstance(value, dict):
        return {"value": value}
    if kind in ("number", "integer") and isinstance(value, str):
        try:
            return int(value) if kind == "integer" else float(value)
        except ValueError:
            return value
    if kind == "boolean" and not isinstance(value, bool):
        return str(value).lower() in ("true", "yes", "1", "complete", "pass")
    return value


def _pending(value):
    return isinstance(value, dict) and value.get("status") == "pending" and value.get("reason") == "not generated yet"


def contract_value(name, spec, canonical):
    """Resolve common result/file semantics without treating skeleton placeholders as answers."""
    compact = re.sub(r"[^a-z0-9]", "", name.lower())
    description = str((spec or {}).get("description", "")).lower()
    wants_path = any(token in description for token in ("path", "filename", "file name", "file path", "路径", "文件名"))
    if compact in ("caseid", "instanceid"):
        return canonical.get("case_id")
    if compact in ("status", "casestatus", "completionstatus", "runstatus"):
        return canonical.get("case_status")
    if compact in ("deck", "finaldeck", "outputdeck", "slidedeck", "presentationdeck",
                   "ppt", "pptx", "presentation", "editablepptx", "editablesource",
                   "editablefile", "pptxpath", "pptxfile", "presentationfile", "deckpath",
                   "deckfile", "slidefile", "outputpptx"):
        return canonical.get("editable_source")
    if compact in ("pdf", "deckpdf", "renderedpdf", "exportedpdf", "outputpdf", "presentationpdf",
                   "pdfpath", "pdffile", "pdfexport"):
        return canonical.get("pdf")
    if compact in ("outputfiles", "resultfiles", "renderedfiles", "exports", "deliverables"):
        return canonical.get("output_files")
    if compact in ("artifact", "mainresult", "deliverable"):
        return canonical.get("artifact")
    if compact in ("preview", "thumbnail"):
        previews = canonical.get("previews") or []
        return previews if expected_type(spec) == "array" else (previews[0] if previews else canonical.get("pdf"))
    if compact in ("previews", "previewfiles", "pngpreviews"):
        return canonical.get("previews")
    rules = [
        (("evidencemap", "evidencemapping", "sourcemapping", "citations"), "evidence"),
        (("slideplan", "pageplan", "slidespec", "slideoutline", "deckoutline"), "outline"),
        (("verificationreport", "validationreport", "checks"), "verification"),
        (("changelog", "changes"), "change_log"),
        (("missinginformation", "missingfields"), "missing_information"),
        (("uncertainties", "limitations"), "uncertainty"),
        (("renderreport", "renderrecord"), "render"),
        (("templatereport", "layoutmap"), "template"),
        (("speakernotes", "notesmapping"), "speaker_notes"),
        (("pagegold", "pagegoldstandard", "slidereviewstandard"), "page_gold"),
        (("runrecord", "reproductionrecord"), "run_record"),
    ]
    for aliases, target in rules:
        if compact in aliases:
            return canonical.get(target)
    if wants_path:
        if "pptx" in compact or "presentation" in compact or "deck" in compact or "editable" in compact:
            return canonical.get("editable_source")
        if "pdf" in compact:
            return canonical.get("pdf")
        if "evidence" in compact or "citation" in compact:
            return canonical.get("evidence_map")
        if "note" in compact:
            return canonical.get("speaker_notes_path")
        if "verif" in compact or "validat" in compact or "check" in compact:
            return canonical.get("verification_report")
        if "render" in compact or "export" in compact:
            return canonical.get("render_record")
        if "template" in compact or "layout" in compact:
            return canonical.get("layout_map")
        if "outline" in compact:
            return canonical.get("outline_path")
        if "page" in compact or "slide" in compact:
            return canonical.get("pages_path")
    if "pptx" in compact or ("editable" in compact and "source" in compact):
        return canonical.get("editable_source")
    if "pdf" in compact:
        return canonical.get("pdf")
    if "preview" in compact or "png" in compact:
        return canonical.get("previews")
    if "evidence" in compact or "citation" in compact:
        return canonical.get("evidence")
    if "outline" in compact or "slide" in compact or "page" in compact:
        return canonical.get("outline")
    if "note" in compact:
        return canonical.get("speaker_notes")
    if "verif" in compact or "validat" in compact or "check" in compact:
        return canonical.get("verification")
    if "change" in compact or "revision" in compact:
        return canonical.get("change_log")
    if "uncertain" in compact:
        return canonical.get("uncertainty")
    if "missing" in compact:
        return canonical.get("missing_information")
    if "render" in compact or "export" in compact:
        return canonical.get("render")
    if "template" in compact or "layout" in compact:
        return canonical.get("template")
    if "gain" in compact or "efficiency" in compact or "comparison" in compact:
        return {"quality": (canonical.get("run", {}).get("gate") or {}).get("metrics", {}),
                "stages": canonical.get("run", {}).get("stages", {}),
                "external_comparison": "organizer_controlled_not_run_in_this_script"}
    if name in canonical and not _pending(canonical[name]):
        return canonical[name]
    return None


def finalize_contract(result, case, overrides=None):
    """Mirror every output_contract root key and report genuinely unknown fields."""
    overrides = overrides or {}
    artifact = result.get("artifact", {})
    output_files = ([artifact.get("editable_source")] if artifact.get("editable_source") else []) + list(artifact.get("exports") or [])
    output_files += [name for name in ("outline.json", "pages.json", "speaker_notes.json", "evidence_map.csv",
                                      "page_gold.json", "layout_map.json", "layout_log.json", "visual_manifest.json",
                                      "evidence_gate.json", "verification.json", "render_record.json")
                     if os.path.isfile(os.path.join(result.get("run", {}).get("output_dir", ""), name))]
    canonical = dict(result)
    canonical.update({
        "editable_source": artifact.get("editable_source"),
        "artifact": artifact,
        "output_files": output_files,
        "outline": result.get("slides", []),
        "pdf": result.get("render", {}).get("pdf"),
        "previews": result.get("render", {}).get("previews", []),
        "speaker_notes": result.get("speaker_notes", {}),
        "speaker_notes_path": "speaker_notes.json" if result.get("speaker_notes") else None,
        "evidence_map": "evidence_map.csv" if result.get("evidence") else None,
        "page_gold": "page_gold.json" if result.get("slides") else None,
        "verification_report": "verification.json",
        "render_record": "render_record.json",
        "run_record": "run_record.json",
        "layout_map": "layout_map.json",
        "outline_path": "outline.json",
        "pages_path": "pages.json",
        "render": result.get("render", {}),
        "template": result.get("template", {}),
    })
    unresolved = []
    for name, spec in contract_fields(find_contract(case)).items():
        value = overrides.get(name) if name in overrides else contract_value(name, spec, canonical)
        if value is None or value == "" or value == [] or value == {}:
            unresolved.append({"field": name, "reason": "no verified value matches this contract field",
                               "schema": spec})
            result[name] = {"missing_information": True,
                            "reason": "no verified value matches this contract field"}
        else:
            result[name] = _coerce(value, spec)
    existing = [item for item in result.get("missing_information", [])
                if item.get("reason") != "pipeline has not generated this field yet"]
    known = {(item.get("field"), item.get("reason")) for item in existing}
    for item in unresolved:
        marker = (item["field"], item["reason"])
        if marker not in known:
            existing.append(item)
    result["missing_information"] = existing
    return unresolved


def dump_public(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True)
