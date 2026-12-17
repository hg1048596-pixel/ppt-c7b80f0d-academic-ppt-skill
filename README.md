# Paper-to-Academic-PPT Skill (`paper-to-academic-ppt`)

An agent-ready, reproducible Skill for converting academic papers and scientific materials (`.pdf`, `.tex`, `.md`, `.txt`, `.csv`, `.json`) into verifiable, editable, presentation-ready PowerPoint (`.pptx`) decks—or adapting existing starting decks—while preserving template masters/footers, strict figure/table/unit provenance, schematic-vs-data boundaries, non-redundant speaker notes, and honest uncertainty reporting.

---

## 1. Directory Structure

```text
submission/
├── SKILL.md                               # Skill entrypoint (YAML frontmatter + 6-stage Harbor/local protocol)
├── SUBMISSION.md                          # Challenge summary: 「好任务」「好作品」「好效果」
├── GITHUB_URL.txt                         # Public repository URL
├── README.md                              # Ecosystem guide (this document)
├── scripts/
│   ├── _common.py                         # Pure-stdlib shared helpers, ref normalization, overlap & schema utilities
│   ├── preflight_env.py                   # Stage 1: input/contract normalization, SHA-256 fingerprints, capability probe
│   ├── parse_paper.py                     # Stage 2a: multi-format paper parser, 5-level PDF cascade, figure crop & OCR
│   ├── inspect_template.py                # Stage 2b: PPTX master/layout/placeholder/existing-slide inspector (+XML fallback)
│   ├── validate_plan.py                   # Stage 4: pre-render schema, density, provenance, schematic-guard & notes gate
│   ├── build_deck.py                      # Stage 5: deterministic PPTX builder & starting-deck adapter
│   └── audit_and_export.py                # Stage 1 (--init-partial) & Stage 6: XML/geometry audit, PDF/PNG export, result.json
├── references/
│   ├── deck_plan_schema.json              # Draft-07 JSON Schema for deck_plan.json
│   ├── result_contract_schema.json        # Draft-07 JSON Schema for /app/output/result.json
│   ├── slide_archetypes.md                # Assertion-Evidence patterns, 3/5/10/15m pacing, table/figure & notes rules
│   └── error_taxonomy_and_fallbacks.md    # Deterministic recovery playbooks for degraded PDFs, templates & tools
└── examples/
    ├── minimal_example.md                 # Illustrative CLI walkthrough (synthetic example)
    ├── sample_case.json                   # Illustrative case input (is_illustrative_example: true)
    ├── sample_deck_plan.json              # Illustrative validated deck plan (is_illustrative_example: true)
    └── sample_result.json                 # Illustrative result.json output (is_illustrative_example: true)
```

---

## 2. Requirements & Dependencies

### Runtime Baseline
- **Python 3.9+** (`from __future__ import annotations` throughout; no Python 3.10+ union syntax at runtime).
- All scripts work with **pure Python stdlib fallbacks** for preflight, YAML parsing (`resources.yaml`), PPTX template inspection (`zipfile` + XML), and best-effort PDF stream scanning (`zlib`), emitting structured `uncertainty` records whenever optional dependencies are absent.

### Recommended Python Packages
Install inside a virtual environment for full extraction, building, and validation fidelity:
```bash
pip install python-pptx PyMuPDF pdfplumber pypdf Pillow lxml PyYAML jsonschema pytesseract
```

### Optional System Binaries (for Rendering, OCR & Font Auditing)
- `soffice` / `libreoffice`: Headless `.pptx` -> `.pdf` export in `audit_and_export.py`.
- `pdftoppm` (Poppler) or `PyMuPDF` (`fitz`): PDF -> per-slide PNG preview rendering.
- `tesseract`: OCR fallback for scanned / image-only PDFs (`< 80` extracted chars/page) when `--ocr-auto` is enabled.
- `pdftotext` (Poppler): Secondary CLI text extraction fallback.
- `fc-list` (Fontconfig): System font family enumeration for `font_audit`.

---

## 3. Usage: Harbor Runtime vs. Local Execution

### A. Harbor Container Runtime
Harbor mounts this directory at `/skills/weekly-skill`, provides inputs under `/input/` (`/input/case.json`, optional `task.md`, `environment/resources.yaml`, PDFs, templates), uses `/app/work` for intermediate JSON/assets, and collects deliverables from `/app/output/` (`/app/output/presentation.pptx`, `/app/output/preview/`, `/app/output/result.json`).

Follow the 6-stage commands in `SKILL.md` using `SKILL_DIR=/skills/weekly-skill` within the **64-request / 900s / 16384-token** budget.

### B. Local Execution
Run directly from the directory containing `SKILL.md`, overriding `--case`, `--input-dir`, `--work-dir`, `--output-dir`, and `--out-result`:

```bash
SKILL_DIR="$(pwd)"
WORK_DIR="./work"
OUT_DIR="./output"

python3 "$SKILL_DIR/scripts/preflight_env.py" \
  --case examples/sample_case.json \
  --input-dir examples \
  --out "$WORK_DIR/preflight_report.json"

python3 "$SKILL_DIR/scripts/audit_and_export.py" \
  --init-partial \
  --preflight "$WORK_DIR/preflight_report.json" \
  --output-dir "$OUT_DIR" \
  --out-result "$OUT_DIR/result.json"
```

See `examples/minimal_example.md` for the full end-to-end command sequence.

---

## 4. Reusable Ecosystem Assets

1. **JSON Schemas** (`references/deck_plan_schema.json`, `references/result_contract_schema.json`):
   - Standalone Draft-07 schemas usable in external slide-planning agents or CI validators.
   - `result_contract_schema.json` uses `additionalProperties: true` so custom upstream `output_contract` keys pass through alongside standardized `evidence_map`, `speaker_notes_summary`, `validation_summary`, `audit_metrics`, `rendered_previews`, `change_records`, and `uncertainty`.
2. **Assertion-Evidence Playbook** (`references/slide_archetypes.md`):
   - Talk-duration pacing matrix (`3 min` = 4–6 slides, `5 min` = 6–8 slides, `10 min` = 10–13 slides, `15 min` = 14–18 slides).
   - Multi-figure 2-up / main+ablation layouts, large-table Top-K slicing rules, and the 4-slot speaker-notes structure (`transition`, `talking_points`, `emphasis_or_conditions`, `qa_backup`).
3. **Failure Taxonomy** (`references/error_taxonomy_and_fallbacks.md`):
   - Explicit detection signals, recovery steps, and `uncertainty` codes for encrypted PDFs, scanned PDFs, image-only formulas, missing `fitz` / `python-pptx` / `soffice` / `pdftoppm` / `fc-list`, sparse templates, and overflow conditions.

---

## 5. Error Handling & Known Limitations

- **Encrypted PDFs**: Detected via `/Encrypt` header scan and PyMuPDF/`pypdf`; never crashes and never fabricates content. Falls back to unencrypted `.tex`/`.md`/`.txt` materials if present, or produces an honest `partial` report.
- **Scanned PDFs & Image-Only Equations**: Low-text PDFs (`< 80` chars/page) trigger OCR when `--ocr-auto` and `tesseract` are available; garbled glyphs (`\ufffd`, `(cid:...)`) near equations trigger `IMAGE_ONLY_FORMULA` warnings so the planner avoids guessing symbols.
- **Missing Renderers (`soffice` / `pdftoppm`)**: `audit_and_export.py` still runs full OOXML archive integrity, editability, bounds, and shape-collision audits, setting `render_status: "partial_missing_renderer"` without fabricating PDF/PNG files.
- **Schematic Classification Heuristics**: `parse_paper.py` distinguishes `experimental_data` vs `schematic_diagram` vs `qualitative_visual` using caption cues with `classification_confidence` (`high`/`medium`/`low`). Ambiguous captions should be verified directly against cropped figure assets in Stage 2.
- **Font Substitution**: When template fonts (e.g., proprietary Windows/macOS fonts) are absent from Linux `fc-list`, `build_deck.py` preserves original XML font names for PowerPoint fidelity and logs expected LibreOffice substitutions in `font_audit`.
- **Non-PPTX Branches (`beamer` / `html`)**: Supported when explicitly mandated by `case.json` or `task.md`; `build_deck.py` specifically targets `.pptx` deliverables.

---

## 6. Self-Check Instructions

Before packaging or submitting changes, verify Python syntax, JSON schemas, and script CLI health without writing `.pyc` files into `submission/`:

```bash
PYTHONDONTWRITEBYTECODE=1 python3 - <<'PY'
import json, pathlib, py_compile

root = pathlib.Path(".")
for pyf in sorted((root / "scripts").glob("*.py")):
    py_compile.compile(str(pyf), doraise=True)

for jf in list((root / "references").glob("*.json")) + list((root / "examples").glob("*.json")):
    json.loads(jf.read_text(encoding="utf-8"))

print("Syntax and JSON checks passed.")
PY

PYTHONDONTWRITEBYTECODE=1 python3 scripts/preflight_env.py --help
PYTHONDONTWRITEBYTECODE=1 python3 scripts/validate_plan.py --help
```

If `jsonschema` is installed, validate `examples/sample_deck_plan.json` against `references/deck_plan_schema.json` and `examples/sample_result.json` against `references/result_contract_schema.json`.

---

## 7. Maintenance Notes

- Keep all files under `submission/` strictly UTF-8 text (`.md`, `.py`, `.json`, `.yaml`, `.txt`, `.sh`), `<= 50` files total, `<= 500 KB` per file, and `<= 2 MB` total.
- Never place `.pdf`, `.pptx`, `.png`, `__pycache__/`, `.venv/`, symlinks, hardcoded local home paths, or API credentials inside `submission/`.
- Keep `SKILL.md` path references synchronized with actual files under `scripts/`, `references/`, and `examples/`.
