# Slide Archetypes, Pacing, and Assertion-Evidence Patterns

This reference governs Stage 3 (`deck_plan.json` synthesis) and Stage 4 (`validate_plan.py`) for converting research papers into verifiable, speakable academic presentations.

---

## 1. Core Assertion-Evidence (AE) Rules

1. **Assertion Headline (`assertion_headline`)**:
   - Every content slide headline MUST be a complete declarative takeaway (1 concise sentence or claim clause, typically `<= 14 words` / `<= 80 chars` or within `layout.title_placeholder.estimated_max_chars`), **not** a bare generic section label.
   - **Disallowed bare labels**: `"Introduction"`, `"Background"`, `"Method"`, `"Methodology"`, `"Approach"`, `"Results"`, `"Experiments"`, `"Discussion"`, `"Conclusion"`, `"Overview"`, `"Limitations"`, `"引言"`, `"背景"`, `"方法"`, `"实验结果"`, `"讨论"`, `"结论"`, `"局限性"`.
   - **Permitted prefixed claim**: `"Method: Sparse attention cuts O(N²) memory by 42%"` or `"实验结果：SparseAttn 在长序列基准上准确率提升 3.4%"`.
2. **Structured Visual/Bullet Proof (Body Zone)**:
   - Target `3–5` bullets per body zone (hard cap `<= 7`). Each bullet should express 1 concrete fact, mechanism step, or experimental condition (`<= 18 words` preferred).
   - Never copy raw multi-sentence paper paragraphs verbatim into slide text boxes.
   - Keep numeric values and units exact (e.g., `85.4%`, `12.4 ms`, `± 0.3`). Never alter precision or fabricate missing units.
3. **Strict Evidence Provenance (`evidence[]`)**:
   - Every non-title slide MUST cite at least one verified `section`, `page`, and—where applicable—canonical `figure_id` (`"fig:1"`), `table_id` (`"table:1"`), or `numeric_claims[]` present in `paper_evidence.json`.
   - **Schematic-vs-Data Guard**: Check `figure_kind` in `paper_evidence.json`. A `"schematic_diagram"` (pipeline/architecture diagram) MUST ONLY be cited with `usage: "context_diagram"`, NEVER as `usage: "quantitative_result"` or as sole proof on a `results` slide.

---

## 2. Duration & Slide-Count Pacing Table

When `case.json` specifies `duration_minutes` or `min_slides`/`max_slides`, plan within these targets (`sum(slide.duration_sec)` within `±15%` of `duration_minutes * 60`):

| Talk Duration | Target Slide Count | Suggested Allocation |
|---|---|---|
| **3 min** (Lightning / Flash) | **4–6 slides** | Title (1), Problem+Gap (1), Core Method (1), Key Result (1–2), Takeaway/Limits (1) |
| **5 min** (Spotlight) | **6–8 slides** | Title (1), Motivation (1), Method Overview (1–2), Main Results (2), Limitations & Conclusion (1) |
| **10 min** (Conference Short) | **10–13 slides** | Title (1), Problem & Prior Gap (1–2), Method Mechanics (2–3), Main Benchmark & Ablations (3–4), Limitations/Discussion (1), Conclusion (1) |
| **15 min** (Full Conference) | **14–18 slides** | Title (1), Problem & Context (2), Method Architecture + Details (3–4), Datasets/Setup (1), Main Results + Ablations + Qualitative (4–5), Limitations & Future Work (1–2), Conclusion (1) + optional Backup |

*Short-deck / `adapt_starting_deck` rule*: When `max_slides <= 5` or `mode == "adapt_starting_deck"`, require `title` + at least `2` substantive narrative roles rather than forcing all 5 standard sections.

---

## 3. Canonical Slide Archetypes & Template Layout Mapping

| Role | Recommended Layout Role | Body Structure | Visual / Table Rule |
|---|---|---|---|
| `title` | `title_slide` | Paper title as headline; authors/venue/date in subtitle | Optional clean institutional/conference branding from master; zero data claims required |
| `problem` / `background` | `single_content` or `two_content` | 3–4 bullets: status quo, concrete bottleneck with baseline metric, research gap | Optional `context_diagram` or motivating failure example |
| `method` | `content_with_caption` or `two_content` | Left/top: 3–4 step mechanism summary; Right: architecture figure | Cite `figure_id` with `usage: "context_diagram"`; preserve exact module/hyperparameter names |
| `results` (chart) | `content_with_caption` or `two_content` | 2–3 quantitative takeaway bullets (metric, delta, dataset, condition) | Cite `figure_id` (`figure_kind == "experimental_data"`) with `usage: "quantitative_result"`; caption shows `Fig. N \| Source: p. X` |
| `results` (table) | `single_content` or `title_only` | 1–2 headline insight bullets above or beside compact table | Native editable PowerPoint table (`<= 8` rows, `<= 6` cols); bold best-performing model/row |
| `limitations` / `discussion` | `single_content` | 3–4 explicit boundary conditions, failure modes, compute/scope caveats | Grounded in paper's Limitations/Discussion section (never invent unverified limitations) |
| `conclusion` | `single_content` | 3 synthesis bullets tying Problem -> Method -> Verified Gain + take-home message | Re-anchor key quantitative result with exact source ref |

---

## 4. Multi-Figure & Large-Table Adaptation Rules

1. **Multi-Figure Slide (`>= 2` visuals on one slide)**:
   - **2-Up Side-by-Side Comparison**: Place 2 related figures (e.g., `Fig. 2a` vs `Fig. 2b` or Method vs Baseline) in `left` and `right` non-overlapping bounding boxes below the headline, each with its own concise caption (`Fig. 2a: ... | p. 5`). Limit accompanying text to the assertion headline or a 1-line bottom synthesis bar.
   - **Main + Ablation Inset**: If `max_slides` is tight, dedicate 70% width to the primary experimental curve and 28% width to a compact key-ablation callout box/sub-chart, OR split into two slides if density exceeds placeholder `estimated_max_chars`.
2. **Large-Table Adaptation (`rows > 8` or `cols > 6`)**:
   - Never dump a 20-row, 10-column appendix matrix onto a presentation slide at 7pt font.
   - **Top-K / Focused Slice Rule**: Retain the paper's proposed method row, strongest 2–3 baselines, and 3–5 primary metrics (`rows <= 8, cols <= 6`), bolding the best result per column.
   - Record the reduction explicitly in `table.note` (e.g., `"Showing top-4 baselines on main split; full 12-row matrix in Table 2 (p. 7)"`), put the remaining details in `speaker_notes.qa_backup`, and log a `make_change_record` entry.

---

## 5. Non-Redundant 4-Slot Speaker Notes Template

Every slide MUST include structured `speaker_notes` that **expands** on the slide rather than parroting visible bullet text (`jaccard_similarity <= 0.55` and `4gram_overlap <= 0.40`):

1. **`transition`**: 1 sentence linking the previous slide's takeaway to this slide's claim (or opening hook on slide 0).
2. **`talking_points`**: 2–4 conversational explanations explaining *why* the mechanism works or *how* to read the axes/comparison—using plain spoken phrasing rather than copying slide fragments verbatim.
3. **`emphasis_or_conditions`**: Exact experimental setup, dataset split, hyperparameter/hardware condition, or statistical caveat (`p`-value, seed count, scope boundary) not fully spelled out on the slide.
4. **`qa_backup`** *(optional)*: Anticipated reviewer question + exact numeric/section reference from the paper for Q&A defense.

---

## 6. Non-PPTX Output Format Note

Default deliverable format is editable `.pptx`. Only emit `beamer` (`.tex`) or `html` if explicitly mandated by `case.json` (`output_format`) or `task.md`. Even in non-PPTX branches, preserve the exact `deck_plan.json` assertion-evidence structure, `evidence_map`, `speaker_notes`, and `result.json` contract.
