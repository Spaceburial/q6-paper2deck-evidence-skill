---
name: paper2deck-evidence
description: "Use when converting a research paper or scientific material into an editable academic PPT/deck (论文转学术汇报/PPT), especially with a required template, slide/time limit, page-level evidence, speaker notes, and rendered verification."
---
# Paper2Deck: evidence before layout

Read the actual paper and task; one case per run. Do not infer content from labels, invent missing results, or submit a prepared answer.

## Workflow
1. Read `/input/case.json`, `/input/task.md`, and input filenames. Copy every `output_contract` root key and the case_id; record exact audience, duration, slide count, template, and starting-deck instructions. Keep `/app/work` separate from `/app/output`.
2. Immediately run `python3 /skills/weekly-skill/run.py prepare --case /input/case.json --out /app/output`. This writes an honest early `result.json`, environment probe, page texts, real image candidates, and layout map. Check `probe.json`; no pip or network is needed.
3. Read `/app/work/source.json`, `/app/output/layout_map.json`, and relevant `/app/work/pages/page-*.txt`. Inspect the paper's own contribution claims, methods, figures/tables, results, and stated limitations; inspect starting-slide text when present. Use OCR only if available and mark recognition uncertainty.
4. Write `/app/work/outline.json` exactly following `/skills/weekly-skill/schema/outline.schema.json`, including `meta.paper_type`. Reorganize around problem → method → contribution-specific results → limitations → conclusion, not section order. Experimental papers emphasize baselines, conditions, quantitative results and ablation/robustness; reviews emphasize scope, selection, taxonomy, synthesis and disagreements (reviewed findings are not new experiments); theory papers separate assumptions, theorem conditions, proof mechanism and numerical validation. Use one claim per page, at most 5 short bullets, and sufficient result pages. Meet exact slide/time limits; allocate every note's seconds and make the total exact.
5. Every slide (including title) needs `evidence[{page,kind,locator,quote}]`: use contiguous verbatim text copied from its stated extracted page. Every displayed or spoken number, method name, comparison, and causal claim must be supported. Keep theorem/related-work claims distinct from this paper's results. With multiple bullets/evidence items, add zero-based `bullet_evidence` indices so each bullet points to its own source. Figure/table locators must contain the true identifier present on that page. If evidence cannot support a page, rewrite or remove that claim.
6. Notes must add `transition`, `emphasis`, and `qa` (scope, conditions, or backup evidence), not repeat visible bullets. Include limitations explicitly stated in the source; if absent, scope the conclusion and record uncertainty rather than inventing a limitation.
7. Use only real source visuals. Every figure/table-backed key-result page must include a source `image`, PDF `crop`/`page`, or editable `table.rows` with matching figure/table identifiers; if genuinely impossible, write a specific `visual_omission_reason` and uncertainty. Use image paths from `source.json` candidates or normalized `[x,y,width,height]` PDF crops; preserve original numbers, units, conditions and captions. Crops need same-page evidence. Never synthesize scientific visuals or treat a schematic as measured data.
8. Run `python3 /skills/weekly-skill/run.py check --case /input/case.json --out /app/output --outline /app/work/outline.json`. If any gate fails, repair the outline; never alter a source quote to fit the slide.
9. Run the same command with `build` instead of `check`. If an `output_contract` field remains unresolved, inspect its exact type/description and supply only a truthful `meta.contract_fields` mapping; do not guess semantics. Rebuild after corrections.
10. Read `result.json`, `verification.json`, `render_record.json`, and inspect rendered pages. Fix overflow, wrong figures, missing notes, or font/layout damage, then rerun check/build. Finish with a parseable result and honest status even when partial.

## Validation
- Root contains case_id and every contract field; `parse.status` reports reading while `case_status` reports task completion. Empty answers cannot be `complete`.
- Quote-on-page, same-slide and speaker-note numeric backing, bullet evidence indices, figure/table identifiers, key-result visuals, role coverage and timing all pass before assembly.
- Master/layout/theme bytes stay unchanged; slide/layout/notes/image relationships resolve; theme fonts are inherited, text boxes use `noAutofit`, and source visuals retain aspect ratio.
- PPTX remains editable; rendered PDF page count and slide titles match; every page has a real nonblank PNG preview and font checks are recorded.
- `result.json` embeds all page claims, bullets, notes and quotes; `page_gold.json`, source/template hashes, layout log, visual manifest, and change log permit independent review.

## Failure modes
| Symptom | Required action |
|---|---|
| Missing/unreadable source or contract | Keep parse and case states separate; record `missing_information`, use `blocked` when work cannot proceed. |
| Scanned/encrypted PDF or failed figure extraction | Use available OCR or source-page rendering with uncertainty; never fabricate text/images. |
| Missing/broken template or insufficient placeholders | Declare fallback in layout/result records; incomplete template compliance is not success. |
| Quote/numeric/identifier/result-visual gate fails | Correct the claim, citation or source visual and rerun; do not mark complete. |
| Text still overflows after ≤4 pt reduction | Shorten/redistribute evidence-backed content; never force auto-fit below the floor. |
| Renderer unavailable/fails | Retain editable PPTX and partial result; explicitly state that PDF/PNG verification was not performed. |

## Budget and outputs
900 seconds and 64 model requests per case. Aim for preparation <180 s and 1–2 outline-planning responses; stop new work by 700 s or 48 requests and save verified partial outputs. Deliver `deck.pptx`, `deck.pdf`, `previews/page-*.png`, `outline.json`, `pages.json`, `evidence_map.csv`, `page_gold.json`, `verification.json`, `layout_log.json`, `run_record.json`, and `result.json`. Minimal synthetic invocation: `/skills/weekly-skill/examples/README.md`.
