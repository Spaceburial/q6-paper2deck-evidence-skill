#!/usr/bin/env python3
"""Real LibreOffice PDF export and per-page Poppler preview rendering."""
import glob
import os
import re
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

from .pdf_source import run_command
from .ooxml import image_size


def pdf_info(path):
    command = shutil.which("pdfinfo")
    if not command:
        return {"status": "skipped", "reason": "pdfinfo unavailable"}
    reply = run_command([command, path], timeout=30)
    match = re.search(r"^Pages:\s+(\d+)", reply["stdout"], re.M)
    size = re.search(r"^Page size:\s+(.+)$", reply["stdout"], re.M)
    return {"status": "ok" if reply["returncode"] == 0 else "fail",
            "pages": int(match.group(1)) if match else None,
            "page_size": size.group(1).strip() if size else None,
            "stderr": reply["stderr"]}


def pdf_fonts(path):
    command = shutil.which("pdffonts")
    if not command:
        return {"status": "skipped", "reason": "pdffonts unavailable", "fonts": []}
    reply = run_command([command, path], timeout=30)
    fonts = []
    for line in reply["stdout"].splitlines()[2:]:
        match = re.search(r"\s+(yes|no)\s+(yes|no)\s+(yes|no)\s+\d+\s+\d+\s*$", line)
        if not match:
            continue
        fonts.append({"record": line.strip(), "embedded": match.group(1) == "yes",
                      "subset": match.group(2) == "yes", "unicode": match.group(3) == "yes"})
    return {"status": "ok" if reply["returncode"] == 0 else "fail", "fonts": fonts,
            "all_embedded": bool(fonts) and all(font["embedded"] for font in fonts),
            "stderr": reply["stderr"]}


def export_deck(pptx_path, out_dir):
    started = time.monotonic()
    record = {"status": "no_renderer", "pptx": os.path.basename(pptx_path),
              "pdf": None, "previews": [], "renderer": None, "degrade_chain": []}
    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        record["degrade_chain"].append({"stage": "pdf_export", "reason": "LibreOffice/soffice unavailable",
                                        "fallback": "editable PPTX retained; no preview claimed"})
        return record
    record["renderer"] = office
    with tempfile.TemporaryDirectory(prefix="paper2deck-lo-") as profile:
        command = [office, "--headless", "--nologo", "--nolockcheck", "--nodefault", "--nofirststartwizard",
                   "-env:UserInstallation=" + Path(profile).as_uri(),
                   "--convert-to", "pdf", "--outdir", out_dir, pptx_path]
        reply = run_command(command, timeout=190)
    expected = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
    if reply["returncode"] != 0 or not os.path.isfile(expected) or os.path.getsize(expected) < 100:
        record["status"] = "pptx_only"
        record["degrade_chain"].append({"stage": "pdf_export", "reason": "LibreOffice conversion failed",
                                        "detail": reply["stderr"], "fallback": "editable PPTX retained"})
        return record
    record.update(status="pdf_only", pdf=os.path.basename(expected), export_log={"returncode": reply["returncode"],
                  "seconds": reply["seconds"], "stderr": reply["stderr"]})
    record["pdf_info"] = pdf_info(expected)
    record["fonts"] = pdf_fonts(expected)
    rasterizer = shutil.which("pdftoppm")
    if not rasterizer:
        record["degrade_chain"].append({"stage": "png_preview", "reason": "pdftoppm unavailable",
                                        "fallback": "real rendered PDF retained"})
        record["seconds"] = round(time.monotonic() - started, 3)
        return record
    previews = os.path.join(out_dir, "previews")
    os.makedirs(previews, exist_ok=True)
    for stale in glob.glob(os.path.join(previews, "page-*.png")):
        if os.path.isfile(stale):
            os.unlink(stale)
    reply = run_command([rasterizer, "-png", "-r", "100", expected, os.path.join(previews, "page")], timeout=180)
    generated = glob.glob(os.path.join(previews, "page-*.png"))
    generated.sort(key=lambda path: int(re.search(r"-(\d+)\.png$", path).group(1)) if re.search(r"-(\d+)\.png$", path) else 0)
    final_paths = []
    for index, path in enumerate(generated, 1):
        target = os.path.join(previews, "page-%02d.png" % index)
        if os.path.abspath(path) != os.path.abspath(target):
            os.replace(path, target)
        final_paths.append(target)
    if reply["returncode"] != 0 or not final_paths:
        record["degrade_chain"].append({"stage": "png_preview", "reason": "pdftoppm failed",
                                        "detail": reply["stderr"], "fallback": "real rendered PDF retained"})
        record["seconds"] = round(time.monotonic() - started, 3)
        return record
    preview_records = []
    for path in final_paths:
        with open(path, "rb") as handle:
            data = handle.read(32)
        try:
            width, height, _ = image_size(data)
        except ValueError:
            width = height = None
        size = os.path.getsize(path)
        preview_records.append({"file": os.path.relpath(path, out_dir), "bytes": size,
                                "width": width, "height": height,
                                "nonblank_size_check": "pass" if size > 1024 and width and height else "fail"})
    record.update(status="ok", previews=[item["file"] for item in preview_records],
                  preview_details=preview_records, rasterizer="pdftoppm@100dpi")
    record["seconds"] = round(time.monotonic() - started, 3)
    return record
