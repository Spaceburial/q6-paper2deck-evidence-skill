#!/usr/bin/env python3
"""Conservative extraction of explicit slide/time constraints from case and task."""
import json
import os
import re

EXACT_SLIDE_KEYS = {"slidecount", "slidescount", "numberofslides", "numslides", "nslides",
                    "targetslides", "pagecount", "requiredslides"}
MAX_SLIDE_KEYS = {"maxslides", "slidelimit", "maxslidecount", "slideslimit", "maximumslides"}
DURATION_SECOND_KEYS = {"durationseconds", "presentationseconds", "talkdurationseconds", "talktimeseconds"}
DURATION_MINUTE_KEYS = {"durationminutes", "presentationminutes", "talkminutes", "talkdurationminutes",
                        "talktimeminutes", "presentationtimeminutes"}
SKIP_PATH = ("output_contract", "contract", "runtime", "budget", "execution", "evaluator", "harbor")


def _integer(value):
    try:
        if isinstance(value, bool):
            return None
        number = float(value)
        return int(number) if number > 0 and number == int(number) else None
    except (TypeError, ValueError):
        return None


def extract_requirements(case, task_path=None):
    found = {"required_slide_count": None, "max_slides": None,
             "required_duration_seconds": None, "sources": []}

    def put(key, value, path):
        number = _integer(value)
        if number is not None and found.get(key) is None:
            found[key] = number
            found["sources"].append({"field": key, "value": number, "locator": path})

    def walk(value, path):
        if any(part.lower() in SKIP_PATH for part in path):
            return
        if isinstance(value, dict):
            for key, child in value.items():
                walk(child, path + [str(key)])
        elif isinstance(value, list):
            for index, child in enumerate(value):
                walk(child, path + [str(index)])
        else:
            if not path:
                return
            normalized = re.sub(r"[^a-z0-9]", "", path[-1].lower())
            locator = "case.json:" + ".".join(path)
            if normalized in EXACT_SLIDE_KEYS:
                put("required_slide_count", value, locator)
            elif normalized in MAX_SLIDE_KEYS:
                put("max_slides", value, locator)
            elif normalized in DURATION_SECOND_KEYS:
                put("required_duration_seconds", value, locator)
            elif normalized in DURATION_MINUTE_KEYS:
                minutes = _integer(value)
                if minutes is not None:
                    put("required_duration_seconds", minutes * 60, locator)
    walk(case, [])
    text = ""
    if task_path and os.path.isfile(task_path):
        with open(task_path, "r", encoding="utf-8", errors="replace") as handle:
            text = handle.read()
    if found["required_slide_count"] is None:
        patterns = [
            r"\bexactly\s+(\d+)\s+slides?\b", r"\b(?:a|an)\s+(\d+)[ -]slide\s+(?:presentation|talk|deck)\b",
            r"\bslide\s*count\s*:\s*(\d+)\b", r"(?:固定|共| exactly )\s*(\d+)\s*(?:页|张)(?:幻灯片|PPT)?"
        ]
        for pattern in patterns:
            match = re.search(pattern, text, re.I)
            if match:
                put("required_slide_count", match.group(1), "task.md:" + match.group(0))
                break
    if found["max_slides"] is None:
        patterns = [r"\b(?:up to|at most|no more than|maximum of)\s+(\d+)\s+slides?\b",
                    r"(?:不超过|至多|页数上限为?)\s*(\d+)\s*(?:页|张)"]
        for pattern in patterns:
            match = re.search(pattern, text, re.I)
            if match:
                put("max_slides", match.group(1), "task.md:" + match.group(0))
                break
    if found["required_duration_seconds"] is None:
        for match in re.finditer(r"(\d+)[ -]*(?:minutes?|mins?|分钟)", text, re.I):
            context = text[max(0, match.start() - 50):match.end() + 30]
            if re.search(r"presentation|talk|report|duration|汇报|报告|演讲|时长", context, re.I):
                put("required_duration_seconds", int(match.group(1)) * 60, "task.md:" + context.strip())
                break
    found["task_path"] = task_path
    return found
