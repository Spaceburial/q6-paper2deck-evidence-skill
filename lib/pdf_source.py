#!/usr/bin/env python3
"""Input discovery, real PDF text extraction, and source-image candidates."""
import hashlib
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import time
import xml.etree.ElementTree as ET

CAPTION_RE = re.compile(r"^\s*(?:figure|fig\.?|table|图|表)\s*[S]?\d+", re.I)
PAGE_MARK_RE = re.compile(r"^\s*=+\s*PAGE\s+(\d+)\s*=+\s*$", re.M | re.I)


def run_command(command, timeout=120, cwd=None):
    started = time.monotonic()
    try:
        proc = subprocess.run(command, cwd=cwd, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE, timeout=timeout, check=False)
        return {"command": command, "returncode": proc.returncode,
                "stdout": proc.stdout.decode("utf-8", "replace"),
                "stderr": proc.stderr.decode("utf-8", "replace")[-3000:],
                "seconds": round(time.monotonic() - started, 3)}
    except (OSError, subprocess.TimeoutExpired) as exc:
        return {"command": command, "returncode": None,
                "stdout": "", "stderr": str(exc),
                "seconds": round(time.monotonic() - started, 3)}


def sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def probe_environment(out_path=None):
    commands = {}
    for name in ("pdftotext", "pdfinfo", "pdftoppm", "pdftohtml", "pdffonts",
                 "libreoffice", "soffice", "fc-list", "tesseract", "ocrmypdf"):
        commands[name] = shutil.which(name)
    modules = {name: importlib.util.find_spec(name) is not None
               for name in ("pptx", "fitz", "PIL", "fontTools", "cairosvg")}
    versions = {}
    for name, arguments in (("pdftotext", ["-v"]), ("pdfinfo", ["-v"]), ("pdftoppm", ["-v"]),
                            ("pdftohtml", ["-v"]), ("pdffonts", ["-v"]),
                            ("libreoffice", ["--version"]), ("fc-list", ["--version"])):
        if commands.get(name):
            reply = run_command([commands[name]] + arguments, timeout=8)
            output = (reply["stdout"] + "\n" + reply["stderr"]).strip()
            versions[name] = output.splitlines()[0] if output else "unknown"
    fonts = []
    if commands["fc-list"]:
        reply = run_command([commands["fc-list"], ":lang=zh", "family", "file"], timeout=10)
        fonts = sorted(set(line.strip() for line in reply["stdout"].splitlines() if line.strip()))[:40]
    probe = {"python": sys.version.split()[0], "commands": commands, "versions": versions,
             "optional_modules": modules, "chinese_fonts": fonts,
             "runtime_policy": "required implementation uses Python standard library and external PDF/Office commands only"}
    if out_path:
        from .caseio import write_json
        write_json(out_path, probe)
    return probe


def discover_inputs(case_path):
    root = os.path.dirname(os.path.abspath(case_path))
    files = []
    for base, dirs, names in os.walk(root):
        dirs[:] = [d for d in dirs if not d.startswith(".") and d != "__pycache__"]
        for name in names:
            path = os.path.join(base, name)
            if not os.path.isfile(path):
                continue
            try:
                size = os.path.getsize(path)
            except OSError:
                continue
            files.append({"path": path, "name": name, "extension": os.path.splitext(name)[1].lower(),
                          "bytes": size})
    return sorted(files, key=lambda item: item["path"])


def choose_input(candidates, extension, explicit=None, kind="source"):
    if explicit:
        path = os.path.abspath(explicit)
        return path if os.path.isfile(path) else None
    ranked = []
    for item in candidates:
        if item["extension"] != extension:
            continue
        name = item["name"].lower()
        score = item["bytes"] / 1000000.0
        if kind == "source":
            score += 12 * any(token in name for token in ("paper", "article", "manuscript", "source", "论文", "main"))
            score -= 8 * any(token in name for token in ("supp", "appendix", "si_", "supporting"))
        else:
            score += 12 * any(token in name for token in ("template", "master", "starting", "start", "deck", "模板", "母版"))
        ranked.append((score, item["path"]))
    return max(ranked)[1] if ranked else None


def _captions(text):
    return [line.strip() for line in text.splitlines()
            if CAPTION_RE.match(line) and len(line.strip()) >= 5]


def _save_pages(work, pages):
    pages_dir = os.path.join(work, "pages")
    os.makedirs(pages_dir, exist_ok=True)
    page_records = []
    combined = []
    for number, text in enumerate(pages, 1):
        text = text.replace("\r\n", "\n").replace("\r", "\n").strip("\n\f")
        relative = os.path.join("pages", "page-%04d.txt" % number)
        absolute = os.path.join(work, relative)
        with open(absolute, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(text + "\n")
        combined.append("===== PAGE %d =====\n%s" % (number, text))
        page_records.append({"page": number, "path": absolute, "characters": len(text.strip()),
                             "captions": _captions(text)})
    with open(os.path.join(work, "paper_text.txt"), "w", encoding="utf-8", newline="\n") as handle:
        handle.write("\n\n".join(combined) + "\n")
    return page_records


def _pdf_page_count(path):
    info = shutil.which("pdfinfo")
    if not info:
        return None
    reply = run_command([info, path], timeout=30)
    match = re.search(r"^Pages:\s+(\d+)", reply["stdout"], re.M)
    return int(match.group(1)) if match else None


def _extract_pdf(path, work):
    extractor = shutil.which("pdftotext")
    expected_pages = _pdf_page_count(path)
    if not extractor:
        return [], {"status": "failed", "reason": "pdftotext unavailable",
                    "expected_pages": expected_pages}
    reply = run_command([extractor, "-layout", "-enc", "UTF-8", path, "-"], timeout=150)
    if reply["returncode"] != 0:
        return [], {"status": "failed", "reason": "pdftotext failed",
                    "detail": reply["stderr"], "expected_pages": expected_pages}
    pages = reply["stdout"].replace("\r\n", "\n").split("\f")
    if pages and not pages[-1].strip():
        pages.pop()
    if expected_pages and len(pages) < expected_pages:
        pages.extend([""] * (expected_pages - len(pages)))
    if expected_pages and len(pages) > expected_pages:
        pages = pages[:expected_pages]
    meta = {"status": "ok" if any(page.strip() for page in pages) else "partial",
            "tool": "pdftotext -layout", "expected_pages": expected_pages,
            "extracted_pages": len(pages), "command_seconds": reply["seconds"]}
    if not any(page.strip() for page in pages):
        meta["reason"] = "no text layer; OCR or page-level evidence is required"
    return pages, meta


def _extract_text(path):
    with open(path, "r", encoding="utf-8", errors="replace") as handle:
        content = handle.read().replace("\r\n", "\n").replace("\r", "\n")
    marks = list(PAGE_MARK_RE.finditer(content))
    if marks:
        pages = []
        for index, match in enumerate(marks):
            end = marks[index + 1].start() if index + 1 < len(marks) else len(content)
            pages.append((int(match.group(1)), content[match.end():end].strip("\n")))
        maximum = max(number for number, _ in pages)
        by_number = dict(pages)
        return [by_number.get(number, "") for number in range(1, maximum + 1)]
    if "\f" in content:
        parts = content.split("\f")
        return parts[:-1] if parts and not parts[-1].strip() else parts
    return [content]


def extract_visual_candidates(pdf_path, work, page_records):
    """Use pdftohtml's real XML/image output; never synthesize scientific graphics."""
    command = shutil.which("pdftohtml")
    if not command or not pdf_path:
        return {"status": "skipped", "reason": "pdftohtml unavailable or source not PDF",
                "candidates": []}
    directory = os.path.join(work, "pdfxml")
    os.makedirs(directory, exist_ok=True)
    target = os.path.join(directory, "source.xml")
    reply = run_command([command, "-q", "-xml", "-hidden", "-nodrm", pdf_path, target],
                        timeout=150, cwd=directory)
    xml_path = target if os.path.isfile(target) else os.path.join(directory, "source.xml.xml")
    if not os.path.isfile(xml_path):
        return {"status": "partial", "reason": "pdftohtml XML not created",
                "detail": reply["stderr"], "candidates": []}
    try:
        root = ET.parse(xml_path).getroot()
    except (ET.ParseError, OSError) as exc:
        return {"status": "partial", "reason": str(exc), "candidates": []}
    captions = {item["page"]: item["captions"] for item in page_records}
    candidates = []
    for page in root.iter("page"):
        try:
            number = int(page.get("number"))
            page_width, page_height = float(page.get("width")), float(page.get("height"))
        except (TypeError, ValueError):
            continue
        images = []
        for image in page.iter("image"):
            try:
                top, left = float(image.get("top")), float(image.get("left"))
                width, height = float(image.get("width")), float(image.get("height"))
            except (TypeError, ValueError):
                continue
            if width < 40 or height < 40:
                continue
            src = image.get("src")
            if not src:
                continue
            image_path = src if os.path.isabs(src) else os.path.join(directory, src)
            if not os.path.isfile(image_path):
                continue
            images.append({"page": number, "path": image_path,
                           "width": width, "height": height,
                           "area": width * height,
                           "crop": [round(left / page_width, 5), round(top / page_height, 5),
                                    round(width / page_width, 5), round(height / page_height, 5)],
                           "captions_on_page": captions.get(number, [])})
        images.sort(key=lambda item: item["area"], reverse=True)
        candidates.extend(images[:8])
    return {"status": "ok", "tool": "pdftohtml -xml", "xml": xml_path,
            "candidates": candidates}


def prepare_source(case_path, work, out_dir, source=None, template=None):
    candidates = discover_inputs(case_path)
    source_path = choose_input(candidates, ".pdf", source, "source")
    if source is None and source_path is None:
        text_candidates = [item for item in candidates if item["extension"] in (".txt", ".md")
                           and item["name"] not in ("task.md", "README.md")]
        if text_candidates:
            source_path = max(text_candidates, key=lambda item: item["bytes"])["path"]
    template_path = choose_input(candidates, ".pptx", template, "template")
    os.makedirs(work, exist_ok=True)
    parse = {"status": "partial", "notes": []}
    if not source_path:
        parse.update(status="failed", notes=["no supported paper/material source found"])
        record = {"source": None, "template": template_path, "pages": [],
                  "paper_text": None, "visual_candidates": {}, "inventory": candidates,
                  "extraction": {"status": "failed", "reason": "source_missing"}}
        return record, parse, template_path
    if source_path.lower().endswith(".pdf"):
        pages, extraction = _extract_pdf(source_path, work)
    else:
        try:
            pages = _extract_text(source_path)
            extraction = {"status": "ok", "tool": "UTF-8 text reader", "extracted_pages": len(pages)}
        except OSError as exc:
            pages, extraction = [], {"status": "failed", "reason": str(exc)}
    page_records = _save_pages(work, pages)
    characters = sum(item["characters"] for item in page_records)
    likely_scanned = bool(page_records) and characters < max(400, 80 * len(page_records))
    if extraction.get("status") == "failed":
        parse["status"] = "failed"
        parse["notes"].append(extraction.get("reason", "source extraction failed"))
    elif likely_scanned:
        extraction["status"] = "partial"
        extraction["scanned_suspected"] = True
        parse["status"] = "partial"
        parse["notes"].append("source has little/no text layer; OCR uncertainty must be recorded")
    elif extraction.get("status") == "ok":
        parse["status"] = "ok"
    else:
        parse["status"] = "partial"
        parse["notes"].append(extraction.get("reason", "source extraction incomplete"))
    visuals = extract_visual_candidates(source_path if source_path.lower().endswith(".pdf") else None,
                                        work, page_records)
    record = {
        "source": source_path,
        "source_sha256": sha256(source_path),
        "template": template_path,
        "paper_text": os.path.join(work, "paper_text.txt"),
        "pages": page_records,
        "extraction": extraction,
        "visual_candidates": visuals,
        "inventory": candidates,
        "statistics": {"pages": len(page_records), "text_characters": characters,
                       "image_candidates": len(visuals.get("candidates", []))}
    }
    return record, parse, template_path
