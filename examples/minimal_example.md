# Illustrative Minimal Walkthrough (`is_illustrative_example: true`)

> **Notice**: All files under `examples/` (`sample_case.json`, `sample_deck_plan.json`, `sample_result.json`) are **synthetic illustrative examples** demonstrating the interface and data contracts. They are **not** formal test outputs or pre-built case answers.

---

## Scenario Summary

- **Case input** (`examples/sample_case.json`): A synthetic 5-minute conference talk (`max_slides = 6`, `mode = "create_from_template"`) built from `sample_paper.pdf` and `institutional_template.pptx`, returning `/app/output/presentation.pptx` and `/app/output/result.json`.
- **Skill root**: `SKILL_DIR=/skills/weekly-skill` inside Harbor (or the directory containing `SKILL.md` when run locally).

---

## Step-by-Step Invocation

### Stage 1 — Preflight & Early Partial Checkpoint

```bash
SKILL_DIR=/skills/weekly-skill

python3 "$SKILL_DIR/scripts/preflight_env.py" \
  --case examples/sample_case.json \
  --input-dir inputs \
  --out /app/work/preflight_report.json

python3 "$SKILL_DIR/scripts/audit_and_export.py" \
  --init-partial \
  --preflight /app/work/preflight_report.json \
  --output-dir /app/output \
  --out-result /app/output/result.json
```

This creates `/app/output/result.json` immediately with `status: "partial"`, preserving `case_id` and `output_contract` keys before heavy processing.

### Stage 2 — Paper & Template Extraction

```bash
python3 "$SKILL_DIR/scripts/parse_paper.py" \
  --preflight /app/work/preflight_report.json \
  --work-dir /app/work \
  --out /app/work/paper_evidence.json \
  --crop-figures \
  --ocr-auto

python3 "$SKILL_DIR/scripts/inspect_template.py" \
  --preflight /app/work/preflight_report.json \
  --out /app/work/template_spec.json
```

Inspect `/app/work/paper_evidence.json` to verify canonical `figure_id` (`fig:1`), `table_id` (`table:1`), `figure_kind` (`"schematic_diagram"` vs `"experimental_data"`), numeric claims with units, and `/app/work/template_spec.json` for `layout_recommendations` and placeholder capacities.

### Stage 3 & Stage 4 — Assertion-Evidence Plan & Strict Pre-Render Gate

Write `/app/work/deck_plan.json` following `references/deck_plan_schema.json` and `references/slide_archetypes.md` (see `examples/sample_deck_plan.json` for an illustrative 5-slide structure). Then run:

```bash
python3 "$SKILL_DIR/scripts/validate_plan.py" \
  --plan /app/work/deck_plan.json \
  --template-spec /app/work/template_spec.json \
  --paper-evidence /app/work/paper_evidence.json \
  --preflight /app/work/preflight_report.json \
  --out /app/work/plan_validation.json \
  --strict
```

If exit code is `2`, fix the reported issues (e.g., `SCHEMATIC_AS_DATA`, `HALLUCINATED_REF`, `OVERFLOW`, `NOTES_PARROTING_SLIDE`) up to at most 2 repair cycles.

### Stage 5 & Stage 6 — Deterministic Build & Audit/Export

```bash
python3 "$SKILL_DIR/scripts/build_deck.py" \
  --plan /app/work/deck_plan.json \
  --template-spec /app/work/template_spec.json \
  --paper-assets /app/work/paper_assets \
  --preflight /app/work/preflight_report.json \
  --out /app/output/presentation.pptx \
  --report /app/work/build_report.json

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

See `examples/sample_result.json` for the resulting illustrative `result.json` structure preserving `case_id`, `deliverables`, `sources`, `evidence_map`, `speaker_notes_summary`, `validation_summary`, `audit_metrics`, `rendered_previews`, `change_records`, and `uncertainty`.
