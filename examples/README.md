# Minimal invocation (synthetic example)

This is a **synthetic interface example, not an official case or a scientific result**. The text includes page anchors so the same evidence gate can be exercised without bundling a PDF/PPTX binary in the submission.

```bash
mkdir -p /tmp/paper2deck-example/input
cp examples/case.json examples/paper.txt /tmp/paper2deck-example/input/
python3 run.py prepare --case /tmp/paper2deck-example/input/case.json --out /tmp/paper2deck-example/output
cp examples/outline.json /tmp/paper2deck-example/work/outline.json
python3 run.py check --case /tmp/paper2deck-example/input/case.json --out /tmp/paper2deck-example/output
python3 run.py build --case /tmp/paper2deck-example/input/case.json --out /tmp/paper2deck-example/output
```

Expected illustrative interface: `deck.pptx`, `deck.pdf`, `previews/page-01.png` through `page-07.png`, `outline.json`, `speaker_notes.json`, `evidence_map.csv`, `page_gold.json`, `layout_log.json`, `verification.json`, and `result.json`. Because this example deliberately has no organizer template, `case_status` remains `incomplete` even if all artifact checks pass; it must not claim template compliance.

For a real case, read `/input/task.md` before writing the outline. Set the exact source and template paths, fixed slide count, audience, and time budget from that task and `/input/case.json`; do not copy the synthetic values.
