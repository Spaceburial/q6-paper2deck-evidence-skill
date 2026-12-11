#!/usr/bin/env python3
"""Page-level evidence, numeric provenance, and narrative-speech validation."""
import difflib
import json
import math
import os
import re
import unicodedata

ROLES = {"title", "problem", "background", "method", "result", "discussion",
         "limitation", "conclusion", "references"}
VISUAL_KINDS = {"none", "image", "crop", "page", "table"}
IDENTIFIER_PATTERNS = {
    "figure": (re.compile(r"\bfig(?:ure)?\.?\s*(s?\d+[a-z]?)\b", re.I), re.compile(r"图\s*(s?\d+[a-z]?)", re.I)),
    "table": (re.compile(r"\btable\s*(s?\d+[a-z]?)\b", re.I), re.compile(r"表\s*(s?\d+[a-z]?)", re.I)),
}


def identifiers(kind, text):
    return {match.upper() for pattern in IDENTIFIER_PATTERNS.get(kind, ())
            for match in pattern.findall(str(text or ""))}


def identifier_on_page(kind, identifier, page_text):
    number = re.escape(identifier)
    if kind == "figure":
        pattern = r"(?:\bfig(?:ure)?\.?\s*%s\b|图\s*%s(?![a-zA-Z0-9]))" % (number, number)
    else:
        pattern = r"(?:\btable\s*%s\b|表\s*%s(?![a-zA-Z0-9]))" % (number, number)
    return bool(re.search(pattern, str(page_text or ""), re.I))
NUMBER_RE = re.compile(r"(?<![\w.])\d[\d,]*(?:\.\d+)?(?:[eE][+-]?\d+)?%?")


def norm(value):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", str(value or ""))).strip()


def compact(value):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(value or "")))


def notes_text(slide):
    notes = slide.get("notes") or {}
    if isinstance(notes, str):
        return notes.strip()
    parts = []
    for key, label in (("transition", "Transition"), ("emphasis", "Emphasis"),
                       ("qa", "Q&A / scope"), ("detail", "Additional context")):
        value = str(notes.get(key, "")).strip()
        if value:
            parts.append("%s: %s" % (label, value))
    return "\n".join(parts)


def slide_claim(slide):
    return str(slide.get("claim") or slide.get("title") or "").strip()


def flatten_evidence(slides):
    rows = []
    for slide in slides:
        number = slide.get("no")
        for index, item in enumerate(slide.get("evidence") or [], 1):
            rows.append({"slide_no": number, "evidence_no": index,
                         "claim": item.get("claim") or slide_claim(slide),
                         "source": item.get("source") or "primary_source",
                         "page": item.get("page"), "kind": item.get("kind", "section"),
                         "locator": item.get("locator", ""),
                         "quote": item.get("quote", "")})
    return rows


def source_footer(slide):
    locators = []
    for item in slide.get("evidence") or []:
        page = item.get("page")
        locator = str(item.get("locator") or item.get("kind") or "source").strip()
        text = "p. %s, %s" % (page, locator) if page else locator
        if text not in locators:
            locators.append(text)
    return "Sources: " + "; ".join(locators[:3])


def _numeric_tokens(text):
    tokens = []
    for token in NUMBER_RE.findall(text):
        token = token.rstrip(",")
        if token and token not in tokens:
            tokens.append(token)
    return tokens


def _page_texts(source_record):
    pages = {}
    for record in source_record.get("pages", []):
        try:
            with open(record["path"], "r", encoding="utf-8", errors="replace") as handle:
                pages[int(record["page"])] = handle.read()
        except (OSError, KeyError, TypeError, ValueError):
            continue
    return pages


def validate_outline(outline, source_record):
    errors, warnings = [], []
    slides = outline.get("slides") if isinstance(outline, dict) else None
    if not isinstance(slides, list) or not slides:
        return {"verdict": "fail", "errors": [{"code": "slides_missing"}],
                "warnings": [], "checks": [], "metrics": {}}
    meta = outline.get("meta") or {}
    if meta.get("paper_type") is not None and meta.get("paper_type") not in {"experimental", "review", "theory", "mixed"}:
        errors.append({"code": "paper_type_invalid", "detail": str(meta.get("paper_type"))})
    pages = _page_texts(source_record)
    candidates = {os.path.abspath(item.get("path", ""))
                  for item in (source_record.get("visual_candidates", {}) or {}).get("candidates", [])}
    quote_total = quote_verified = numeric_total = numeric_verified = 0
    note_numeric_total = note_numeric_verified = result_visual_pages = 0
    per_slide = []

    def error(code, number=None, detail=""):
        item = {"code": code, "detail": detail}
        if number is not None:
            item["slide"] = number
        errors.append(item)

    expected_count = meta.get("slide_count")
    requirements = source_record.get("requirements") or {}
    required_count = requirements.get("required_slide_count")
    maximum_count = requirements.get("max_slides")
    if required_count is not None and len(slides) != int(required_count):
        error("task_required_slide_count_mismatch", detail="task requires %s; actual=%s" % (required_count, len(slides)))
    if maximum_count is not None and len(slides) > int(maximum_count):
        error("task_slide_limit_exceeded", detail="task maximum=%s; actual=%s" % (maximum_count, len(slides)))
    if expected_count is not None:
        try:
            if int(expected_count) != len(slides):
                error("slide_count_mismatch", detail="meta.slide_count=%s; actual=%s" % (expected_count, len(slides)))
        except (TypeError, ValueError):
            error("slide_count_invalid", detail=str(expected_count))
    duration = requirements.get("required_duration_seconds", meta.get("duration_seconds"))
    if requirements.get("required_duration_seconds") is not None and meta.get("duration_seconds") is not None:
        try:
            if int(meta["duration_seconds"]) != int(requirements["required_duration_seconds"]):
                error("task_duration_metadata_mismatch", detail="outline and task durations differ")
        except (TypeError, ValueError):
            error("duration_invalid", detail=str(meta.get("duration_seconds")))
    seconds = []
    for position, slide in enumerate(slides, 1):
        number = slide.get("no", position)
        slide_errors_before = len(errors)
        visual_for_text = slide.get("visual") or {}
        subtitles = slide.get("subtitle") or []
        if isinstance(subtitles, str):
            subtitles = [subtitles]
        table_rows = (slide.get("table") or {}).get("rows") or []
        visible = " ".join([str(slide.get("title", "")), slide_claim(slide)] +
                           [str(item) for item in slide.get("bullets") or []] +
                           [str(item) for item in subtitles] +
                           [str(visual_for_text.get("caption") or "")] +
                           [str(cell) for row in table_rows for cell in row])
        if number != position:
            error("slide_number_not_sequential", number, "expected %s" % position)
        if slide.get("role") not in ROLES:
            error("role_invalid", number, str(slide.get("role")))
        if not norm(slide.get("title")) or not norm(slide_claim(slide)):
            error("claim_or_title_missing", number)
        bullets = slide.get("bullets") or []
        if not isinstance(bullets, list) or len(bullets) > 5:
            error("bullet_count_invalid", number, "0–5 bullets allowed")
        if len(visible) > 1200:
            error("slide_text_too_dense", number, "%d characters" % len(visible))
        evidence = slide.get("evidence") or []
        if not evidence:
            error("evidence_missing", number)
        bullet_evidence = slide.get("bullet_evidence")
        if bullet_evidence is not None:
            if not isinstance(bullet_evidence, list) or len(bullet_evidence) != len(bullets):
                error("bullet_evidence_length_mismatch", number)
            else:
                for bullet_index, links in enumerate(bullet_evidence):
                    if not isinstance(links, list) or not links:
                        error("bullet_evidence_missing", number, "bullet %d" % (bullet_index + 1))
                    elif any(not isinstance(link, int) or link < 0 or link >= len(evidence) for link in links):
                        error("bullet_evidence_index_invalid", number, "bullet %d" % (bullet_index + 1))
        page_quotes = []
        for item in evidence:
            quote = str(item.get("quote") or "")
            page = item.get("page")
            quote_total += 1
            if not norm(item.get("locator")):
                error("evidence_locator_missing", number)
            if len(norm(quote)) < 8:
                error("evidence_quote_too_short", number)
                continue
            try:
                page = int(page)
            except (TypeError, ValueError):
                error("evidence_page_invalid", number, str(page))
                continue
            if page not in pages:
                error("evidence_page_out_of_range", number, str(page))
                continue
            evidence_kind = item.get("kind", "section")
            if evidence_kind in ("figure", "table"):
                locator_ids = identifiers(evidence_kind, item.get("locator"))
                if not locator_ids:
                    error("evidence_identifier_missing", number, str(item.get("locator")))
                for identifier in sorted(locator_ids):
                    if not identifier_on_page(evidence_kind, identifier, pages[page]):
                        error("evidence_identifier_not_on_page", number,
                              "%s %s is absent from p.%s" % (evidence_kind, identifier, page))
            if norm(quote) not in norm(pages[page]):
                error("quote_not_verbatim_on_page", number,
                      "p.%s %s: %s" % (page, item.get("locator", ""), norm(quote)[:180]))
            else:
                quote_verified += 1
                page_quotes.append(quote)
            source_name = os.path.basename(str(item.get("source") or ""))
            expected_source = os.path.basename(str(source_record.get("source") or ""))
            if source_name and expected_source and source_name != expected_source:
                error("evidence_source_mismatch", number,
                      "%s != %s" % (source_name, expected_source))
        visible_numbers = _numeric_tokens(visible)
        quote_text = norm(" ".join(page_quotes))
        missing_numbers = [token for token in visible_numbers if norm(token) not in quote_text]
        numeric_total += len(visible_numbers)
        numeric_verified += len(visible_numbers) - len(missing_numbers)
        if missing_numbers:
            error("numeric_unbacked", number, ", ".join(missing_numbers))
        notes = slide.get("notes") or {}
        note = notes_text(slide)
        note_numbers = _numeric_tokens(note)
        note_missing_numbers = [token for token in note_numbers if norm(token) not in quote_text]
        note_numeric_total += len(note_numbers)
        note_numeric_verified += len(note_numbers) - len(note_missing_numbers)
        if note_missing_numbers:
            error("notes_numeric_unbacked", number, ", ".join(note_missing_numbers))
        if len(note) < 40:
            error("notes_missing_or_too_short", number)
        if isinstance(notes, dict):
            for field in ("transition", "emphasis", "qa"):
                if not norm(notes.get(field)):
                    error("notes_%s_missing" % field, number)
            seconds.append(notes.get("seconds"))
        else:
            seconds.append(None)
        if note and norm(note) in norm(visible):
            error("notes_repeat_slide_text", number)
        elif note and visible:
            ratio = difflib.SequenceMatcher(None, compact(note), compact(visible)).ratio()
            if ratio > 0.72:
                warnings.append({"code": "notes_high_similarity", "slide": number,
                                 "similarity": round(ratio, 3)})
        visual = slide.get("visual") or {"kind": "none"}
        kind = visual.get("kind", "none")
        if slide.get("role") == "result" and kind == "none" and any(item.get("kind") in ("figure", "table") for item in evidence):
            omission_reason = str(slide.get("visual_omission_reason") or "").strip()
            if omission_reason:
                warnings.append({"code": "result_visual_explicitly_omitted", "slide": number,
                                 "reason": omission_reason})
            else:
                error("result_visual_missing", number,
                      "figure/table-backed result needs a source visual, editable table, or visual_omission_reason")
        if slide.get("role") == "result" and kind in ("image", "crop", "page", "table"):
            result_visual_pages += 1
        if kind not in VISUAL_KINDS:
            error("visual_kind_invalid", number, str(kind))
        elif kind != "none":
            try:
                visual_page = int(visual.get("page"))
            except (TypeError, ValueError):
                visual_page = None
                error("visual_page_invalid", number, str(visual.get("page")))
            if visual_page and visual_page not in pages:
                error("visual_page_out_of_range", number, str(visual_page))
            if visual_page and not any(int(item.get("page", -1)) == visual_page
                                       for item in evidence if str(item.get("page", "")).lstrip("-").isdigit()):
                error("visual_without_same_page_evidence", number, str(visual_page))
            caption_text = visual.get("caption") or visual.get("label") or ""
            same_page_locators = " ".join(str(item.get("locator") or "") for item in evidence
                                          if str(item.get("page", "")) == str(visual_page))
            for identifier_kind in ("figure", "table"):
                for identifier in sorted(identifiers(identifier_kind, caption_text)):
                    if identifier not in identifiers(identifier_kind, same_page_locators):
                        error("visual_identifier_mismatch", number,
                              "%s %s is not linked by same-page evidence" % (identifier_kind, identifier))
            if kind == "image":
                image_path = os.path.abspath(str(visual.get("path") or ""))
                if image_path not in candidates or not os.path.isfile(image_path):
                    error("visual_not_extracted_source_image", number, image_path)
            if kind == "crop":
                crop = visual.get("crop")
                valid = isinstance(crop, list) and len(crop) == 4
                if valid:
                    try:
                        x, y, width, height = [float(value) for value in crop]
                        valid = (0 <= x < 1 and 0 <= y < 1 and 0 < width <= 1 and 0 < height <= 1
                                 and x + width <= 1.002 and y + height <= 1.002)
                    except (TypeError, ValueError):
                        valid = False
                if not valid:
                    error("visual_crop_invalid", number, str(crop))
            if kind == "table" and not (slide.get("table") or {}).get("rows"):
                error("editable_table_rows_missing", number)
        per_slide.append({"slide": number, "evidence_items": len(evidence),
                          "numeric_tokens": visible_numbers,
                          "unbacked_numeric_tokens": missing_numbers,
                          "notes_unbacked_numeric_tokens": note_missing_numbers,
                          "visual_kind": kind,
                          "visual_omission_reason": slide.get("visual_omission_reason"),
                          "errors_before_final_checks": len(errors) - slide_errors_before})
    if duration is not None:
        try:
            target = int(duration)
            if any(value is None for value in seconds):
                error("notes_seconds_missing")
            elif sum(int(value) for value in seconds) != target:
                error("duration_mismatch", detail="notes total=%s; required=%s" %
                      (sum(int(value) for value in seconds), target))
        except (TypeError, ValueError):
            error("duration_invalid", detail=str(duration))
    if len(slides) >= 6:
        roles = {slide.get("role") for slide in slides}
        for required in ("title", "problem", "method", "result", "limitation", "conclusion"):
            if required not in roles:
                error("required_role_missing", detail=required)
        result_count = sum(slide.get("role") == "result" for slide in slides)
        if result_count < max(1, math.ceil(len(slides) * 0.25)):
            error("insufficient_result_emphasis", detail="%d/%d result slides" % (result_count, len(slides)))
    metrics = {
        "slides": len(slides),
        "slides_with_evidence": sum(bool(slide.get("evidence")) for slide in slides),
        "evidence_items": quote_total,
        "verbatim_quotes_verified": quote_verified,
        "quote_verification_rate": round(quote_verified / quote_total, 4) if quote_total else 0,
        "numeric_tokens": numeric_total,
        "numeric_tokens_backed": numeric_verified,
        "numeric_backing_rate": round(numeric_verified / numeric_total, 4) if numeric_total else 1,
        "notes_numeric_tokens": note_numeric_total,
        "notes_numeric_tokens_backed": note_numeric_verified,
        "result_visual_pages": result_visual_pages,
        "notes_seconds_total": sum(int(value) for value in seconds if str(value).lstrip("-").isdigit()),
    }
    checks = [
        {"check": "every slide has page-level evidence", "result": "pass" if quote_total and metrics["slides_with_evidence"] == len(slides) else "fail"},
        {"check": "every quote occurs verbatim on its stated source page after NFKC/whitespace normalization",
         "result": "pass" if quote_total == quote_verified else "fail"},
        {"check": "every displayed number occurs in the same slide's verified quotes",
         "result": "pass" if numeric_total == numeric_verified else "fail"},
        {"check": "figure/table identifiers exist on their cited page and match source visuals",
         "result": "fail" if any(item["code"] in ("evidence_identifier_missing", "evidence_identifier_not_on_page", "visual_identifier_mismatch") for item in errors) else "pass"},
        {"check": "figure/table-backed results include a source visual, editable table, or explicit omission reason",
         "result": "fail" if any(item["code"] == "result_visual_missing" for item in errors) else "pass"},
        {"check": "speaker notes contain transition, emphasis, and Q&A/scope guidance",
         "result": "fail" if any(item["code"].startswith("notes_") for item in errors) else "pass"},
    ]
    return {"verdict": "pass" if not errors else "fail", "errors": errors,
            "warnings": warnings, "checks": checks, "metrics": metrics, "slides": per_slide}
