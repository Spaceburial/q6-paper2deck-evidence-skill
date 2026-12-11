#!/usr/bin/env python3
"""Read-only submission-package preflight; stdlib only."""
import argparse
import json
import os
import re
import stat
import sys

ALLOWED = {"md", "json", "csv", "txt", "py", "sh"}
SKIP_DIRS = {".git", "__pycache__", ".venv", "venv", "node_modules"}


def inspect(root):
    failures, metrics = [], {"files": 0, "total_bytes": 0, "largest_file_bytes": 0,
                              "crlf_files": 0, "extensions": []}
    files = []
    for base, dirs, names in os.walk(root):
        dirs[:] = [name for name in dirs if name not in SKIP_DIRS]
        for name in names:
            path = os.path.join(base, name)
            relative = os.path.relpath(path, root)
            if os.path.islink(path):
                failures.append({"check": "no_symlinks", "file": relative})
                continue
            if not os.path.isfile(path):
                continue
            files.append((path, relative))
    for path, relative in sorted(files):
        data = open(path, "rb").read()
        size = len(data)
        metrics["files"] += 1
        metrics["total_bytes"] += size
        metrics["largest_file_bytes"] = max(metrics["largest_file_bytes"], size)
        extension = os.path.splitext(relative)[1].lower().lstrip(".")
        if extension not in ALLOWED:
            failures.append({"check": "extension_whitelist", "file": relative, "extension": extension})
        else:
            metrics["extensions"].append(extension)
        if size > 500 * 1024:
            failures.append({"check": "single_file_limit", "file": relative, "bytes": size})
        if data.startswith(b"\xef\xbb\xbf"):
            failures.append({"check": "no_utf8_bom", "file": relative})
        if b"\r\n" in data or b"\r" in data:
            metrics["crlf_files"] += 1
            failures.append({"check": "LF_only", "file": relative})
        try:
            text = data.decode("utf-8")
        except UnicodeDecodeError as exc:
            failures.append({"check": "utf8_text", "file": relative, "error": str(exc)})
            continue
        if re.search(r"(?:asp_[0-9a-f]{24,}|github_pat_[A-Za-z0-9_]{30,}|gh[pousr]_[A-Za-z0-9]{30,})", text):
            failures.append({"check": "no_embedded_credentials", "file": relative})
    if metrics["files"] > 50:
        failures.append({"check": "file_count", "value": metrics["files"]})
    if metrics["total_bytes"] > 2 * 1024 * 1024:
        failures.append({"check": "total_size", "value": metrics["total_bytes"]})
    skill_path = os.path.join(root, "SKILL.md")
    if not os.path.isfile(skill_path):
        failures.append({"check": "root_SKILL_md"})
    else:
        text = open(skill_path, "r", encoding="utf-8").read()
        lines = text.splitlines()
        if len(lines) > 60:
            failures.append({"check": "SKILL_line_count", "value": len(lines)})
        if not lines or lines[0].strip() != "---" or "---" not in lines[1:]:
            failures.append({"check": "frontmatter_delimiters"})
        else:
            end = lines[1:].index("---") + 1
            frontmatter = "\n".join(lines[1:end])
            if not re.search(r"^name:\s*\S+", frontmatter, re.M):
                failures.append({"check": "frontmatter_name"})
            if not re.search(r"^description:\s*\S+", frontmatter, re.M):
                failures.append({"check": "frontmatter_description"})
        metrics["skill_lines"] = len(lines)
    for required in ("run.py", "SUBMISSION.md", "GITHUB_URL.txt", "README.md"):
        if not os.path.isfile(os.path.join(root, required)):
            failures.append({"check": "required_file", "file": required})
    submission_path = os.path.join(root, "SUBMISSION.md")
    if os.path.isfile(submission_path):
        submission = open(submission_path, "r", encoding="utf-8").read()
        for section in ("好任务", "好作品", "好效果"):
            if section not in submission:
                failures.append({"check": "SUBMISSION_section", "section": section})
    run_path = os.path.join(root, "run.py")
    if os.path.isfile(run_path) and not (os.stat(run_path).st_mode & stat.S_IXUSR):
        failures.append({"check": "run_py_executable"})
    metrics["extensions"] = sorted(set(metrics["extensions"]))
    return {"root": os.path.abspath(root), "verdict": "pass" if not failures else "fail",
            "metrics": metrics, "failures": failures}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("root", nargs="?", default=os.path.dirname(os.path.abspath(__file__)))
    args = parser.parse_args()
    report = inspect(args.root)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["verdict"] == "pass" else 1


if __name__ == "__main__":
    sys.exit(main())
