# Error Taxonomy & Deterministic Fallbacks

This playbook defines exact detection signals, recovery steps, `uncertainty` codes, and honest partial-deliverable behavior across Stages 1–6.

---

## 1. Encrypted / Password-Protected PDF

- **Detection**:
  - Stage 1 (`preflight_env.py`): `/Encrypt` marker detected in PDF header/trailer (`is_encrypted_pdf: true`, code `ENCRYPTED_PDF_DETECTED`).
  - Stage 2 (`parse_paper.py`): PyMuPDF `doc.is_encrypted` or `pypdf.PdfReader.is_encrypted` returns `True` and empty password fails.
- **Fallback**:
  - Mark document `status: "encrypted"` in `paper_evidence.json` without crashing.
  - Check `inputs.materials` (`.tex`, `.md`, `.txt`, `.csv`) for parallel unencrypted source material.
  - If no unencrypted source material exists, do NOT fabricate scientific claims from the filename; emit an honest partial deck/report stating that the source PDF is encrypted and unverifiable, and exit cleanly with `status: "partial"` in `result.json`.

---

## 2. Scanned / Image-Only PDF

- **Detection**:
  - Extracted mean character count across pages `< 80` chars/page while `page_count > 0` and PDF is not encrypted.
- **Fallback**:
  - If `--ocr-auto` is enabled and `tesseract`/`pytesseract` + `pdftoppm` or `fitz` pixmap are available, render pages and run OCR per page, setting `ocr_used: true` and recording `OCR_EXTRACTED_TEXT` (`severity: "info"`) in `uncertainty`.
  - If OCR engine or page renderer is unavailable, record `SCANNED_PDF_OCR_UNAVAILABLE` (`severity: "warning"`), retain any page-level image crops if `fitz`/`PIL` exist, and mark unverified text claims explicitly in `uncertainty`.

---

## 3. Image-Only or Garbled Formulas

- **Detection**:
  - Extracted equation regions contain Unicode replacement characters (`\ufffd`), `(cid:...)` glyph codes, or isolated raster/vector equation blocks near `Eq.` / `Equation` / `式` with missing ASCII math text.
- **Fallback**:
  - Record equation entry in `paper_evidence.json` with `is_image_only: true`.
  - Emit `IMAGE_ONLY_FORMULA` (`severity: "warning"`) in `uncertainty`.
  - In `deck_plan.json` and `build_deck.py`, either crop/embed the verified equation image snippet (if `asset_path` was extracted) or summarize the role of the equation qualitatively in plain words without guessing corrupted symbols or coefficients.

---

## 4. Missing Figure Extraction / Missing `fitz` (`PyMuPDF`)

- **Detection**:
  - `capabilities.python.fitz.available == false` or `PIL` unavailable, or PDF vector figure lacks embedded raster XObject.
- **Fallback**:
  - **Vector figure with `fitz` + `PIL` present**: `parse_paper.py` automatically falls back to `vector_region_render`, cropping the page region above bottom-captioned figures (or below top-captioned figures/tables) into `paper_assets/<norm_id>.png`.
  - **`fitz` or `PIL` absent**: Use secondary text/caption extractors (`pdfplumber` -> `pypdf` -> `pdftotext` -> stdlib `zlib` stream scan) so `figures[]` and `tables[]` inventories still record `figure_id`, `page`, and `caption`. Emit `FIGURE_ASSET_UNEXTRACTED` in `uncertainty`; in `build_deck.py`, render a clean structured callout/summary card quoting the verified caption and page reference (`Fig. N (asset unavailable) | Source: p. X`) rather than fabricating an image.

---

## 5. Missing `fc-list` / Missing Template Fonts

- **Detection**:
  - `capabilities.binaries["fc-list"] is None`, OR template `major_font` / `minor_font` / placeholder `font_name` is absent from `capabilities.fonts.families`.
- **Fallback**:
  - Never overwrite the template's original font name in the `.pptx` XML blindly unless substitution is explicitly required; preserve template theme/placeholder font definitions so PowerPoint on the evaluator/user machine renders faithfully.
  - Log missing or unverified fonts in `build_report.json` (`font_audit`) and `change_records` (`kind: "font_audit"`), noting probable LibreOffice headless substitution (e.g., `Calibri` -> `Carlito` / `Liberation Sans`, `SimSun`/`Microsoft YaHei` -> `Noto Sans CJK SC`), and inspect rendered PNGs (if `soffice` + `pdftoppm` exist) for line-wrap overflow.

---

## 6. Insufficient Template Placeholders (`insufficient_placeholders`)

- **Detection**:
  - `inspect_template.py` detects minimal layouts (e.g., only `Title Slide` + `Blank`, or missing `Picture` / `Two Content` placeholders) and emits `insufficient_placeholders` in `template_spec.json.warnings`.
- **Fallback**:
  - Fall back to `Title Only` or `Blank` layout (`layout_recommendations["blank_for_custom_figure"]` / `title_only`), compute safe geometry strictly inside `[margin_left, slide_width - margin_right]` and `[title_bottom + gap, footer_top - gap]` so footer/slide-number placeholders are never covered.
  - Record `make_change_record(kind="layout_fallback", ...)` and note placeholder synthesis in `uncertainty`.

---

## 7. Slide Count / Duration Budget Exceeded & Density Overflow

- **Detection**:
  - `validate_plan.py` raises `SLIDE_COUNT_OUT_OF_RANGE`, `DURATION_BUDGET_MISMATCH`, `OVERFLOW`, or `NOTES_PARROTING_SLIDE`.
- **Fallback**:
  - **Stage 4 repair loop (max 2 `--strict` retries)**:
    1. Merge low-priority sub-slides or move secondary ablations/full tables to `qa_backup` notes to meet `max_slides` and `duration_minutes ± 15%`.
    2. Condense verbose bullets (`<= 5` per zone) or split dense slides when within `max_slides`.
    3. Rewrite `speaker_notes` to remove copied phrases (`jaccard <= 0.55`, `4gram_overlap <= 0.40`).
  - If `--strict` still reports warnings/errors after 2 retries, proceed to Stage 5 (`build_deck.py`) with conservative font scaling (floor `11pt` body / `18pt` title) and record residual issues in `uncertainty` so the 64-request / 900s budget produces a complete deliverable.

---

## 8. Missing LibreOffice (`soffice`) / Poppler (`pdftoppm`) / `python-pptx`

- **Detection**:
  - `capabilities.binaries.soffice is None and capabilities.binaries.libreoffice is None`, OR `pdftoppm is None` (and `fitz` unavailable), OR `capabilities.python.pptx.available == false`.
- **Fallback**:
  - **Missing `soffice` or `pdftoppm`**: `audit_and_export.py` still executes full `python-pptx` / `zipfile` XML round-trip, editability, negative-coordinate, out-of-bounds, and bounding-box collision checks; skips PDF/PNG export without fabricating binary files; sets `render_status: "partial_missing_renderer"` and logs `MISSING_RENDERER` in `uncertainty`.
  - **Missing `python-pptx`**: `inspect_template.py` runs via pure-stdlib `zipfile` + `xml.etree.ElementTree`; `build_deck.py` writes an honest `build_report.json` (`status: "partial"`, `missing_dependency: "python-pptx"`); `audit_and_export.py` emits a valid partial `result.json` preserving `output_contract`.

---

## 9. Missing or Invalid `case.json` / Budget Exhaustion Protection

- **Detection**:
  - `preflight_env.py` exits `1` with `MISSING_CASE_JSON` / `INVALID_CASE_JSON` written to `preflight_report.json`.
  - Mid-run budget or timeout pressure before Stage 5 completes.
- **Fallback**:
  - Run `audit_and_export.py --init-partial` immediately after Stage 1 so `/app/output/result.json` exists with `status: "partial"`, `case_id`, all `output_contract` fields, and `sources` before heavy extraction/generation begins.
