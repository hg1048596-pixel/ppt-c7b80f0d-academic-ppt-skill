---
name: paper-to-academic-ppt
description: >-
  Convert academic papers and scientific materials (PDF, LaTeX, Markdown, CSV,
  plain text) into verifiable, editable, presentation-ready PowerPoint (.pptx)
  decks—or adapt an existing starting deck—using Assertion-Evidence planning,
  strict figure/table/unit provenance, schematic-vs-data separation,
  master/footer-preserving layout fitting, separated 4-slot speaker notes,
  pre-render validation, and PDF/PNG preview auditing. Built for Harbor runtime
  (/skills/weekly-skill, /input/case.json, /app/work, /app/output) and local
  execution within the 64-request / 900s / 16384-token budget.
---

# Paper-to-Academic-PPT Skill

Transform real scientific sources into a speakable, auditable, editable slide deck while preserving exact numeric/unit fidelity, template masters/footers, and honest uncertainty reporting.

## Core Scientific & Operational Rules

1. **Read real files; never fabricate**: Always inspect actual `/input/case.json`, `task.md`, extracted `paper_evidence.json`, and `template_spec.json`. Never infer scientific claims from filenames, domain labels, or priors.
2. **Schematic-vs-Data discipline**: Never cite a `schematic_diagram` (`figure_kind == "schematic_diagram"`, e.g., architecture/pipeline overview) with `usage: "quantitative_result"` or as sole proof on a `results` slide.
3. **Exact provenance & units**: Every content slide must cite verified `section`, `page`, and canonical `fig:N` / `table:N` / `numeric_claims` (preserving exact numbers and units) from `paper_evidence.json`.
4. **Honest degradation**: Never fabricate missing renderers (`soffice`, `pdftoppm`), OCR output, hidden formulas, or unreadable encrypted/scanned PDF content. Record limits transparently in `uncertainty` and `change_records`.
5. **Budget discipline**: Operating budget is **64 requests / 900 seconds / 16384 tokens**. Write an honest partial `/app/output/result.json` early (Stage 1), cap validation repair loops at **2 retries** (Stage 4), and always preserve a valid deliverable under `/app/output/`.

## Skill Root & Directory Layout

Resolve `SKILL_DIR` at runtime before invoking scripts:

```bash
if [ -d "/skills/weekly-skill/scripts" ]; then
  SKILL_DIR="/skills/weekly-skill"
else
  SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" && pwd)"
fi
```

Key skill resources inside `$SKILL_DIR`:
- `scripts/_common.py`: Shared path, JSON, capability probe, ref normalization, overlap/NLP, and uncertainty/change-record helpers.
- `scripts/preflight_env.py`: Stage 1 input, contract, file fingerprint, and tool/font probe.
- `scripts/parse_paper.py`: Stage 2a multi-format paper & material parser with column-aware extraction, figure cropping, table parsing, and OCR fallback.
- `scripts/inspect_template.py`: Stage 2b PPTX master/layout/placeholder/theme/existing-slide inspector (with stdlib XML fallback).
- `scripts/validate_plan.py`: Stage 4 pre-render schema, pacing, headline, density, provenance, schematic-vs-data, and notes-separation gate.
- `scripts/build_deck.py`: Stage 5 deterministic `.pptx` creator and starting-deck adapter (`keep`/`edit`/`reorder`/`delete`/`insert`).
- `scripts/audit_and_export.py`: Stage 1 `--init-partial` checkpoint and Stage 6 PPTX round-trip, geometry/collision audit, PDF/PNG export, and `result.json` assembly.
- `references/deck_plan_schema.json`: JSON Schema for `/app/work/deck_plan.json`.
- `references/result_contract_schema.json`: JSON Schema for `/app/output/result.json`.
- `references/slide_archetypes.md`: Assertion-Evidence rules, talk-duration pacing table, multi-figure/large-table rules, and 4-slot speaker-notes template.
- `references/error_taxonomy_and_fallbacks.md`: Recovery playbooks for encrypted/scanned PDFs, image-only formulas, missing fonts/renderers, and sparse templates.
- `examples/minimal_example.md`, `examples/sample_case.json`, `examples/sample_deck_plan.json`, `examples/sample_result.json`: Illustrative synthetic interface walkthrough.

---

## Six-Stage Execution Protocol

### Stage 1 — Preflight, Contract Lock & Early Partial Checkpoint (1–2 turns)

1. Run Stage 1 preflight to normalize inputs, `output_contract`, constraints, and environment capabilities:
   ```bash
   python3 "$SKILL_DIR/scripts/preflight_env.py" \
     --case /input/case.json \
     --task /input/task.md \
     --resources environment/resources.yaml \
     --input-dir /input \
     --out /app/work/preflight_report.json
   ```
   *(Local runs can override `--case`, `--task`, `--resources`, `--input-dir`, and `--out`.)*
2. **Directly read** `/app/work/preflight_report.json` (`raw_case_json`, `output_contract_meta`, `constraints`, `inputs`, `missing_capabilities`) and `task.md` (check `/input/task.md` or `./task.md`). Lock:
   - `case_id` and `output_contract_meta` (`required_keys`, `default_values`, `expected_artifact_paths`)
   - `constraints.mode` (`create_from_template`, `adapt_starting_deck`, or `unspecified`)
   - `constraints.output_format` (`pptx` default; see Beamer/HTML branch note below)
   - `constraints.audience`, `duration_minutes`, `min_slides`, `max_slides`, `language`
3. Immediately write the early partial checkpoint so `/app/output/result.json` exists even if budget or time expires later:
   ```bash
   python3 "$SKILL_DIR/scripts/audit_and_export.py" \
     --init-partial \
     --preflight /app/work/preflight_report.json \
     --output-dir /app/output \
     --out-result /app/output/result.json
   ```

### Stage 2 — Dual Source Extraction (1–2 turns)

1. **Parse all PDFs and non-PDF scientific materials** (`.tex`, `.md`, `.txt`, `.csv`, `.json`, `.bib`):
   ```bash
   python3 "$SKILL_DIR/scripts/parse_paper.py" \
     --preflight /app/work/preflight_report.json \
     --work-dir /app/work \
     --out /app/work/paper_evidence.json \
     --crop-figures \
     --ocr-auto
   ```
   *(Add `--pdf <path>` or `--material <path>` explicitly if any source sits outside `/input`, and add `--render-pages` only if page images are needed for visual inspection of complex layouts or image-only equations.)*
2. **Inspect template or starting deck**:
   ```bash
   python3 "$SKILL_DIR/scripts/inspect_template.py" \
     --preflight /app/work/preflight_report.json \
     --out /app/work/template_spec.json
   ```
   *(Or pass `--template <path.pptx>` and/or `--starting-deck <path.pptx>` explicitly.)*
3. **Directly inspect** `/app/work/paper_evidence.json` and `/app/work/template_spec.json`:
   - Verify document `status` (`ok`, `partial`, `encrypted`, `error`). If encrypted or scanned without OCR, consult `references/error_taxonomy_and_fallbacks.md` and rely only on verified unencrypted/OCR text.
   - Record every figure's canonical `figure_id` (`fig:1`, `fig:2`, ...), `figure_kind`, `asset_path`, and `page`, plus every `table_id` (`table:1`, ...), `headers`/`rows`, and `numeric_claims` with exact `unit`s.
   - Note `layout_recommendations`, placeholder `estimated_max_chars`, `existing_slides` (for `adapt_starting_deck`), and any `insufficient_placeholders` warning.
4. **Non-PPTX Output Branch (`beamer` or `html`)**:
   - **Only** take a non-PPTX branch if `constraints.output_format` is explicitly `"beamer"` or `"html"` as mandated by `case.json` or `task.md`.
   - Even in that branch, still synthesize `/app/work/deck_plan.json` (Stage 3), run `validate_plan.py` (Stage 4), compile/emit the requested `.tex`/`.pdf` or `.html` deliverable under `/app/output/`, and preserve `/app/output/result.json` with all `output_contract` fields, `evidence_map`, `speaker_notes_summary`, `change_records`, and `uncertainty`.

### Stage 3 — Assertion-Evidence Deck Planning (1–2 turns)

Synthesize `/app/work/deck_plan.json` strictly conforming to `references/deck_plan_schema.json` and `references/slide_archetypes.md`:

1. **Pacing & Slide Budget**:
   - Fit within `[min_slides, max_slides]` and `duration_minutes` (`sum(slide.duration_sec)` within `±15%` of `duration_minutes * 60`).
   - Standard decks (`max_slides > 5` and `mode != "adapt_starting_deck"`) must cover `title -> problem -> method -> results -> conclusion` in logical order. Short decks (`max_slides <= 5`) or `adapt_starting_deck` require `title` + `>= 2` substantive roles.
2. **1-Claim Assertion Headlines & Body Density**:
   - Every content slide `assertion_headline` must state a concrete declarative takeaway (`<= 14` words / within title placeholder `estimated_max_chars`), never a bare section label (`"Introduction"`, `"Method"`, `"Results"`, `"引言"`, `"方法"`, `"实验结果"`).
   - Keep `3–5` concise bullets (`<= 7` hard max), within body placeholder capacity.
   - For large tables (`rows > 8` or `cols > 6`), slice to the proposed method + top 2–3 baselines and 3–5 primary metrics, note the slice in `table.note`, and place full details in `speaker_notes.qa_backup`.
3. **Strict Provenance & Schematic-vs-Data Guard**:
   - Populate `evidence[]` on every content slide with verified `section`, `page`, canonical `figure_id` (`fig:N`) / `table_id` (`table:N`), `usage`, and `numeric_claims` (`value_text` + exact `unit`).
   - Set `usage: "context_diagram"` when citing any `schematic_diagram` figure; reserve `usage: "quantitative_result"` for `experimental_data` figures and `tables`.
4. **Separated 4-Slot Speaker Notes**:
   - Populate `speaker_notes` on every slide with `transition`, `talking_points`, `emphasis_or_conditions`, and optional `qa_backup`.
   - Write conversational spoken explanations rather than copying visible slide text (`jaccard_similarity <= 0.55` and `4gram_overlap <= 0.40`).
5. **Starting-Deck Adaptation (`mode == "adapt_starting_deck"`)**:
   - Reference existing slides via `target_slide_index` / `target_slide_id` using `keep`, `edit`, `reorder`, `delete`, or `insert`, and target specific existing text shapes via `shape_edits` (`shape_id`, `shape_name`, or `ph_idx`) while never modifying footer/slide-number/date metadata.

### Stage 4 — Pre-Render Validation Gate (Max 2 Repair Cycles)

Run strict validation:

```bash
python3 "$SKILL_DIR/scripts/validate_plan.py" \
  --plan /app/work/deck_plan.json \
  --template-spec /app/work/template_spec.json \
  --paper-evidence /app/work/paper_evidence.json \
  --preflight /app/work/preflight_report.json \
  --out /app/work/plan_validation.json \
  --strict
```

- If exit code is `0`, proceed immediately to Stage 5.
- If exit code is `2`, inspect `/app/work/plan_validation.json` (`errors[]`, `warnings[]`, `per_slide_metrics[]`) and fix failures (`GENERIC_HEADLINE`, `MISSING_EVIDENCE`, `HALLUCINATED_REF`, `UNGROUNDED_NUMBER`, `SCHEMATIC_AS_DATA`, `OVERFLOW`, `NOTES_PARROTING_SLIDE`, `DURATION_BUDGET_MISMATCH`) consulting `references/error_taxonomy_and_fallbacks.md`.
- **Hard cap**: Perform at most **2 repair cycles** with `--strict`. If residual errors remain after 2 repairs, re-run without `--strict` or proceed to Stage 5 so residual issues are captured honestly in `uncertainty` within the 900s / 64-request budget.

### Stage 5 — Deterministic Deck Build (1 turn)

Determine the target `.pptx` path from `preflight_report.json` `output_contract_meta.expected_artifact_paths` (default `/app/output/presentation.pptx`) and run:

```bash
python3 "$SKILL_DIR/scripts/build_deck.py" \
  --plan /app/work/deck_plan.json \
  --template-spec /app/work/template_spec.json \
  --paper-assets /app/work/paper_assets \
  --preflight /app/work/preflight_report.json \
  --out /app/output/presentation.pptx \
  --report /app/work/build_report.json
```

*(Pass `--template <path.pptx>` or `--starting-deck <path.pptx>` explicitly if overriding auto-resolution from `preflight_report.json`.)*

Verify `/app/work/build_report.json` (`status`, `slide_count`, `font_audit`, `change_records`, `uncertainty`).

### Stage 6 — Audit, Render Export & Contract-Preserving Assembly (1–3 turns)

1. Run Stage 6 round-trip audit, geometric collision check, PDF/PNG export, and `result.json` assembly:
   ```bash
   python3 "$SKILL_DIR/scripts/audit_and_export.py" \
     --pptx /app/output/presentation.pptx \
     --plan /app/work/deck_plan.json \
     --plan-validation /app/work/plan_validation.json \
     --paper-evidence /app/work/paper_evidence.json \
     --preflight /app/work/preflight_report.json \
     --build-report /app/work/build_report.json \
     --output-dir /app/output \
     --out-result /app/output/result.json
   ```
2. **Inspect visual previews & audit metrics**:
   - Read `/app/output/result.json` and check `audit_metrics` (`pptx_valid_archive`, `slide_count`, `overflow_count`, `collision_count`, `render_status`) and `rendered_previews` (`pdf_path`, `slide_images`, `blank_slides`, `clipped_slides`).
   - When `rendered_previews.slide_images` are produced (`soffice` + `pdftoppm`/`fitz`), visually inspect the rendered PNGs (prioritizing title, figure, table, and any flagged `clipped_slides`). If clipping or overlap is detected and request/time budget allows, adjust `/app/work/deck_plan.json` and re-run Stages 5–6.
   - If `soffice` or `pdftoppm` is absent (`render_status == "partial_missing_renderer"`), do not fabricate PDF/PNG previews; retain the honest `uncertainty` entry.
3. **Final contract check**: Confirm `/app/output/result.json` preserves `case_id`, all original `output_contract` fields, accurate `deliverables`, `sources`, `evidence_map`, `speaker_notes_summary`, `validation_summary`, `audit_metrics`, `change_records`, and `uncertainty`, matching `references/result_contract_schema.json`.
