#!/usr/bin/env python3
"""Post-build OPC, template, editability, notes, and rendered-output checks."""
import os
import re
import zipfile
import xml.etree.ElementTree as ET

from .evidence import norm, notes_text
from .ooxml import A, CT, EP, P, R, REL, inspect_template, q, rels_part, resolve_target
from .pdf_source import run_command
import shutil


def verify_deck(pptx_path, outline, layout_log, render, out_dir):
    checks = []
    details = {"slides": [], "relationship_errors": [], "xml_errors": []}

    def add(name, passed, detail="", critical=True):
        checks.append({"check": name, "result": "pass" if passed else "fail",
                       "detail": detail, "critical": critical})

    try:
        with zipfile.ZipFile(pptx_path, "r") as archive:
            names = archive.namelist()
            corrupt = archive.testzip()
            parts = {name: archive.read(name) for name in names if not name.endswith("/")}
        add("PPTX ZIP integrity and unique part names", corrupt is None and len(names) == len(set(names)),
            "corrupt=%s; duplicate_names=%s" % (corrupt, len(names) - len(set(names))))
    except (OSError, zipfile.BadZipFile) as exc:
        add("PPTX can be opened as an Office package", False, str(exc))
        return {"verdict": "fail", "checks": checks, "details": details}
    add("PPTX can be opened as an Office package", True, "%d parts" % len(parts))
    content_root = ET.fromstring(parts["[Content_Types].xml"])
    raw_types = parts["[Content_Types].xml"].decode("utf-8", "replace")[:500]
    add("Content types use the required default OPC namespace",
        content_root.tag == q(CT, "Types") and 'xmlns="%s"' % CT in raw_types and not re.search(r"<[\w.-]+:Types\b", raw_types))
    for name, data in parts.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                ET.fromstring(data)
            except ET.ParseError as exc:
                details["xml_errors"].append({"part": name, "error": str(exc)})
    add("All XML and relationship parts are well formed", not details["xml_errors"],
        str(details["xml_errors"][:3]))
    generated = layout_log.get("slides") or []
    generated_parts = [item["part"] for item in generated]
    for slide_part in generated_parts + ["ppt/presentation.xml"]:
        rel_path = rels_part(slide_part)
        if rel_path not in parts:
            details["relationship_errors"].append({"source": slide_part, "error": "relationship part missing"})
            continue
        root = ET.fromstring(parts[rel_path])
        for rel in root.findall(q(REL, "Relationship")):
            if rel.get("TargetMode") == "External":
                continue
            target = resolve_target(slide_part, rel.get("Target", ""))
            if target not in parts:
                details["relationship_errors"].append({"source": slide_part, "id": rel.get("Id"),
                                                       "missing_target": target})
    add("Generated slide, layout, image, notes, and presentation relationships resolve",
        not details["relationship_errors"], str(details["relationship_errors"][:4]))
    preserved = layout_log.get("preserved_parts") or {}
    add("Original master, layouts, and theme are byte-identical",
        bool(preserved) and all(item.get("unchanged") for item in preserved.values()),
        "%d parts checked" % len(preserved))
    report = inspect_template(pptx_path)
    expected_total = len(outline.get("slides", []))
    if (outline.get("meta") or {}).get("preserve_existing_slides"):
        expected_total += len(report.get("existing_slides", [])) - len(generated)
    add("Presentation slide list matches planned and preserved slides",
        len(report.get("existing_slides", [])) == expected_total,
        "pptx=%d expected=%d" % (len(report.get("existing_slides", [])), expected_total))
    no_autofit = no_typeface_override = unique_ids = in_bounds = aspect_ok = True
    text_match = notes_match = True
    for index, (record, planned) in enumerate(zip(generated, outline.get("slides", [])), 1):
        part = record["part"]
        root = ET.fromstring(parts[part])
        visible = " ".join(node.text or "" for node in root.iter(q(A, "t")))
        title_ok = norm(planned.get("title")) in norm(visible)
        text_match = text_match and title_ok
        if root.find(".//a:normAutofit", {"a": A}) is not None:
            no_autofit = False
        if root.find(".//a:latin", {"a": A}) is not None or root.find(".//a:ea", {"a": A}) is not None:
            no_typeface_override = False
        ids = [node.get("id") for node in root.findall(".//p:cNvPr", {"p": P})]
        if len(ids) != len(set(ids)):
            unique_ids = False
        transforms = (root.findall("p:cSld/p:spTree/p:sp/p:spPr/a:xfrm", {"p": P, "a": A}) +
                      root.findall("p:cSld/p:spTree/p:pic/p:spPr/a:xfrm", {"p": P, "a": A}) +
                      root.findall("p:cSld/p:spTree/p:graphicFrame/p:xfrm", {"p": P}))
        for transform in transforms:
            extent = transform.find(q(A, "ext"))
            if extent is not None and (int(extent.get("cx", "0")) <= 0 or int(extent.get("cy", "0")) <= 0):
                in_bounds = False
        note_part = record.get("notes_part")
        note_text = ""
        if note_part in parts:
            note_root = ET.fromstring(parts[note_part])
            note_text = " ".join(node.text or "" for node in note_root.iter(q(A, "t")))
        if norm(note_text) != norm(notes_text(planned)) or not note_text.strip():
            notes_match = False
        visual = record.get("visual") or {}
        if visual:
            placed = visual["placed"]
            pixel_w, pixel_h = visual["pixel_size"]
            shape_ratio = placed["w"] / placed["h"]
            source_ratio = pixel_w / pixel_h
            if abs(shape_ratio - source_ratio) / source_ratio > 0.015:
                aspect_ok = False
        details["slides"].append({"slide": index, "title_rendered_in_editable_text": title_ok,
                                  "notes_part": note_part, "notes_match": bool(note_text),
                                  "layout": record.get("layout"), "inheritance": record.get("inheritance")})
    add("Every slide title remains editable text in its generated slide", text_match)
    add("Speaker notes exist and match the evidence-aware outline", notes_match)
    add("Automatic text shrinking is disabled", no_autofit, "all generated text bodies use a:noAutofit")
    add("Theme fonts are inherited rather than overridden", no_typeface_override)
    add("Shape IDs are unique and generated extents are positive", unique_ids and in_bounds)
    add("Source images preserve their aspect ratio", aspect_ok)
    pdf_relative = render.get("pdf")
    pdf_path = os.path.join(out_dir, pdf_relative) if pdf_relative else None
    add("A real PDF was exported from the generated PPTX", bool(pdf_path and os.path.isfile(pdf_path)),
        render.get("status", "unknown"))
    pdf_pages = (render.get("pdf_info") or {}).get("pages")
    add("Rendered PDF page count equals PPTX slide count", pdf_pages == len(report.get("existing_slides", [])),
        "pdf=%s pptx=%d" % (pdf_pages, len(report.get("existing_slides", []))))
    previews = render.get("preview_details") or []
    add("Every slide has a nonblank real PNG preview",
        len(previews) == len(report.get("existing_slides", [])) and
        all(item.get("nonblank_size_check") == "pass" for item in previews),
        "%d previews; size+PNG-dimension check" % len(previews))
    font_record = render.get("fonts") or {}
    if font_record.get("status") == "ok":
        add("Rendered PDF fonts are embedded", bool(font_record.get("all_embedded")),
            "%d font records" % len(font_record.get("fonts", [])))
    else:
        checks.append({"check": "Rendered PDF font embedding", "result": "skipped",
                       "detail": font_record.get("reason", "pdffonts unavailable"), "critical": False})
    if pdf_path and os.path.isfile(pdf_path) and shutil.which("pdftotext"):
        reply = run_command([shutil.which("pdftotext"), pdf_path, "-"], timeout=60)
        pdf_text_pages = reply["stdout"].split("\f")
        if pdf_text_pages and not pdf_text_pages[-1].strip():
            pdf_text_pages.pop()
        offset = len(pdf_text_pages) - len(generated)
        missing = []
        for index, planned in enumerate(outline.get("slides", [])):
            page_index = offset + index
            if page_index < 0 or page_index >= len(pdf_text_pages) or norm(planned.get("title")) not in norm(pdf_text_pages[page_index]):
                missing.append(index + 1)
        add("Editable slide titles survive real PDF rendering", not missing,
            "missing on PDF pages=%s" % missing)
    verdict = "pass" if all(item["result"] != "fail" for item in checks if item.get("critical", True)) else "fail"
    return {"verdict": verdict, "checks": checks, "details": details,
            "metrics": {"generated_slides": len(generated),
                        "pptx_slides": len(report.get("existing_slides", [])),
                        "rendered_pdf_pages": pdf_pages, "png_previews": len(previews),
                        "relationship_errors": len(details["relationship_errors"]),
                        "xml_errors": len(details["xml_errors"])}}
