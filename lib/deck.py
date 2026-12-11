#!/usr/bin/env python3
"""Materialize source visuals and create reproducible page/evidence ledgers."""
import csv
import json
import math
import os
import re
import shutil

from .caseio import write_json
from .evidence import flatten_evidence, notes_text
from .pdf_source import run_command, sha256


def _page_size(pdf_path, page):
    command = shutil.which("pdfinfo")
    if not command:
        return None
    reply = run_command([command, "-f", str(page), "-l", str(page), pdf_path], timeout=30)
    match = re.search(r"^Page\s+%d\s+size:\s+([\d.]+)\s+x\s+([\d.]+)" % page,
                      reply["stdout"], re.M)
    if not match:
        match = re.search(r"^Page size:\s+([\d.]+)\s+x\s+([\d.]+)", reply["stdout"], re.M)
    return (float(match.group(1)), float(match.group(2))) if match else None


def materialize_visuals(outline, source_record, work):
    directory = os.path.join(work, "visuals")
    os.makedirs(directory, exist_ok=True)
    files, records = {}, []
    source_path = source_record.get("source")
    for index, slide in enumerate(outline.get("slides", []), 1):
        visual = slide.get("visual") or {"kind": "none"}
        kind = visual.get("kind", "none")
        if kind in ("none", "table"):
            continue
        page = int(visual["page"])
        entry = {"slide": index, "kind": kind, "source": source_path, "source_page": page,
                 "source_sha256": source_record.get("source_sha256"),
                 "label": visual.get("label") or visual.get("caption")}
        if kind == "image":
            path = os.path.abspath(visual["path"])
            entry.update(path=path, extracted_by="pdftohtml", sha256=sha256(path))
            files[str(index)] = path
            records.append(entry)
            continue
        if not source_path or not source_path.lower().endswith(".pdf"):
            raise ValueError("slide %d requests a PDF visual but the primary source is not PDF" % index)
        rasterizer = shutil.which("pdftoppm")
        if not rasterizer:
            raise ValueError("pdftoppm unavailable; cannot materialize slide %d source visual" % index)
        dpi = 160 if kind == "crop" else 120
        prefix = os.path.join(directory, "slide-%02d-source-p%04d" % (index, page))
        command = [rasterizer, "-f", str(page), "-l", str(page), "-singlefile", "-r", str(dpi), "-png"]
        if kind == "crop":
            size = _page_size(source_path, page)
            if not size:
                raise ValueError("cannot read page geometry for slide %d source crop" % index)
            page_width, page_height = size
            pixel_width, pixel_height = page_width * dpi / 72.0, page_height * dpi / 72.0
            x_norm, y_norm, w_norm, h_norm = [float(value) for value in visual["crop"]]
            x = max(0, int(round(x_norm * pixel_width)))
            y = max(0, int(round(y_norm * pixel_height)))
            width = max(1, min(int(round(w_norm * pixel_width)), int(math.floor(pixel_width)) - x))
            height = max(1, min(int(round(h_norm * pixel_height)), int(math.floor(pixel_height)) - y))
            command += ["-x", str(x), "-y", str(y), "-W", str(width), "-H", str(height)]
            entry["crop_normalized"] = [x_norm, y_norm, w_norm, h_norm]
            entry["crop_pixels"] = [x, y, width, height]
        command += [source_path, prefix]
        reply = run_command(command, timeout=100)
        path = prefix + ".png"
        if reply["returncode"] != 0 or not os.path.isfile(path) or os.path.getsize(path) < 1024:
            raise ValueError("source visual rendering failed for slide %d: %s" % (index, reply["stderr"]))
        entry.update(path=path, extracted_by="pdftoppm", dpi=dpi, sha256=sha256(path))
        files[str(index)] = path
        records.append(entry)
    write_json(os.path.join(work, "visual_manifest.json"), {"visuals": records})
    return files, {"visuals": records}


def write_page_ledgers(out_dir, outline):
    slides = outline.get("slides", [])
    write_json(os.path.join(out_dir, "outline.json"), outline)
    pages = []
    gold = []
    notes = {}
    for slide in slides:
        number = slide["no"]
        note = notes_text(slide)
        notes[str(number)] = {"seconds": (slide.get("notes") or {}).get("seconds") if isinstance(slide.get("notes"), dict) else None,
                              "text": note}
        pages.append({"no": number, "role": slide.get("role"), "title": slide.get("title"),
                      "claim": slide.get("claim") or slide.get("title"),
                      "bullets": slide.get("bullets") or [],
                      "bullet_evidence": slide.get("bullet_evidence"), "notes": note,
                      "evidence": slide.get("evidence") or [], "visual": slide.get("visual") or {"kind": "none"},
                      "visual_omission_reason": slide.get("visual_omission_reason")})
        gold.append({"slide": number, "must_include": [slide.get("title")] + list(slide.get("bullets") or []),
                     "bullet_evidence": slide.get("bullet_evidence"),
                     "visual_omission_reason": slide.get("visual_omission_reason"),
                     "source_locators": [{"page": item.get("page"), "kind": item.get("kind"),
                                          "locator": item.get("locator"), "quote": item.get("quote")}
                                         for item in slide.get("evidence") or []],
                     "speaker_note_requirements": ["transition", "emphasis", "qa"],
                     "forbidden_inferences": "No additional numeric values, causal claims, method names, rankings, or conclusions beyond the attached source evidence."})
    write_json(os.path.join(out_dir, "pages.json"), {"slides": pages})
    write_json(os.path.join(out_dir, "page_gold.json"), {"synthetic_gold_standard": False,
               "derived_from_current_source_and_outline": True, "slides": gold})
    rows = flatten_evidence(slides)
    with open(os.path.join(out_dir, "evidence_map.csv"), "w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=["slide_no", "evidence_no", "claim", "source", "page",
                                                    "kind", "locator", "quote"])
        writer.writeheader()
        writer.writerows(rows)
    return {"pages": pages, "evidence": rows, "speaker_notes": notes}
