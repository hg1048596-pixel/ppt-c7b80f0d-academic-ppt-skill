#!/usr/bin/env python3
"""Stage 4: Pre-Render Deck Plan Validation Gate.

Validates deck_plan.json against deck_plan_schema.json, slide count & duration
pacing, storyline completeness, assertion-headline quality, placeholder capacity,
strict evidence provenance (canonical figure/table IDs and normalized numbers),
schematic-vs-experimental integrity, and speaker-notes non-redundancy.

Pure Python 3.9+ compatible; uses jsonschema when installed with a deterministic
built-in validator fallback.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _common import (  # noqa: E402
    SKILL_ROOT,
    jaccard_similarity,
    make_uncertainty,
    ngram_overlap_ratio,
    normalize_ref_id,
    read_json,
    write_json,
)

try:
    import jsonschema  # type: ignore
except ImportError:
    jsonschema = None  # type: ignore

_GENERIC_HEADLINE_RE = re.compile(
    r"^(?:introduction|background|method|methodology|approach|results|experiments|"
    r"discussion|conclusion|overview|limitations|references|"
    r"引言|背景|方法|实验结果|讨论|结论|局限性)\s*[:\-–—]?$",
    re.IGNORECASE,
)

_CORE_STORYLINE_ORDER: Tuple[str, ...] = (
    "title",
    "problem",
    "method",
    "results",
    "conclusion",
)

_SUBSTANTIVE_ROLES: Set[str] = {
    "problem",
    "background",
    "method",
    "results",
    "discussion",
    "limitations",
    "conclusion",
}

_VALID_ACTIONS: Set[str] = {"create", "keep", "edit", "insert", "delete", "reorder"}
_VALID_ROLES: Set[str] = {
    "title",
    "problem",
    "background",
    "method",
    "results",
    "discussion",
    "limitations",
    "conclusion",
    "backup",
    "section",
    "other",
}
_VALID_MODES: Set[str] = {"create_from_template", "adapt_starting_deck", "unspecified"}

_NUM_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_])([+-]?\d[\d,]*(?:\.\d+)?(?:[eE][+-]?\d+)?)\s*(%|k|K|m|M|b|B|x)?(?![A-Za-z])"
)


def _make_issue(
    code: str,
    message: str,
    severity: str = "error",
    slide_index: Optional[int] = None,
    field: Optional[str] = None,
) -> Dict[str, Any]:
    return {
        "code": str(code),
        "message": str(message),
        "severity": str(severity),
        "slide_index": slide_index,
        "field": field,
    }


def _safe_read_optional_json(
    path_str: Optional[str], label: str, warnings: List[Dict[str, Any]]
) -> Dict[str, Any]:
    if not path_str:
        return {}
    path = Path(path_str)
    if not path.is_file():
        warnings.append(
            _make_issue(
                f"MISSING_{label.upper()}_FILE",
                f"Optional input {label} not found at: {path}",
                severity="warning",
            )
        )
        return {}
    try:
        data = read_json(path)
        return data if isinstance(data, dict) else {}
    except Exception as exc:
        warnings.append(
            _make_issue(
                f"INVALID_{label.upper()}_JSON",
                f"Failed to parse {label} ({path}): {type(exc).__name__}: {exc}",
                severity="warning",
            )
        )
        return {}


def _normalize_plan_for_schema(plan: Dict[str, Any]) -> Dict[str, Any]:
    """Normalize harmless string entries in global_uncertainty before strict schema check."""
    copied = dict(plan)
    gu = copied.get("global_uncertainty")
    if isinstance(gu, list):
        norm_gu: List[Any] = []
        for item in gu:
            if isinstance(item, str) and item.strip():
                norm_gu.append(
                    make_uncertainty(
                        "PLAN_UNCERTAINTY",
                        item.strip(),
                        severity="warning",
                        scope="global",
                    )
                )
            else:
                norm_gu.append(item)
        copied["global_uncertainty"] = norm_gu
    return copied


def _builtin_schema_check(plan: Any) -> List[Dict[str, Any]]:
    """Deterministic Python 3.9+ schema validator fallback when jsonschema is absent."""
    issues: List[Dict[str, Any]] = []
    if not isinstance(plan, dict):
        issues.append(_make_issue("SCHEMA_VIOLATION", "Root deck_plan must be a JSON object."))
        return issues

    deck_meta = plan.get("deck_meta")
    if not isinstance(deck_meta, dict):
        issues.append(_make_issue("SCHEMA_VIOLATION", "Missing or invalid 'deck_meta' object.", field="deck_meta"))
    else:
        for req in ("case_id", "title", "mode"):
            val = deck_meta.get(req)
            if not isinstance(val, str) or not val.strip():
                issues.append(
                    _make_issue(
                        "SCHEMA_VIOLATION",
                        f"deck_meta.{req} must be a non-empty string.",
                        field=f"deck_meta.{req}",
                    )
                )
        mode_val = deck_meta.get("mode")
        if isinstance(mode_val, str) and mode_val not in _VALID_MODES:
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    f"deck_meta.mode '{mode_val}' must be one of {sorted(_VALID_MODES)}.",
                    field="deck_meta.mode",
                )
            )
        dur = deck_meta.get("duration_minutes")
        if dur is not None and (isinstance(dur, bool) or not isinstance(dur, (int, float)) or dur < 0):
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    "deck_meta.duration_minutes must be a non-negative number or null.",
                    field="deck_meta.duration_minutes",
                )
            )

    slides = plan.get("slides")
    if not isinstance(slides, list) or len(slides) == 0:
        issues.append(_make_issue("SCHEMA_VIOLATION", "'slides' must be a non-empty array.", field="slides"))
        return issues

    for idx, slide in enumerate(slides):
        if not isinstance(slide, dict):
            issues.append(
                _make_issue("SCHEMA_VIOLATION", f"slides[{idx}] must be an object.", slide_index=idx)
            )
            continue
        s_idx = slide.get("slide_index")
        if isinstance(s_idx, bool) or not isinstance(s_idx, int) or s_idx < 0:
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    f"slides[{idx}].slide_index must be a non-negative integer.",
                    slide_index=idx,
                    field="slide_index",
                )
            )
            s_idx_label: Optional[int] = idx
        else:
            s_idx_label = s_idx

        action = slide.get("action")
        if not isinstance(action, str) or action not in _VALID_ACTIONS:
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    f"slides[{idx}].action '{action}' invalid.",
                    slide_index=s_idx_label,
                    field="action",
                )
            )
        role = slide.get("role")
        if not isinstance(role, str) or role not in _VALID_ROLES:
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    f"slides[{idx}].role '{role}' invalid.",
                    slide_index=s_idx_label,
                    field="role",
                )
            )
        if not isinstance(slide.get("assertion_headline"), str):
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    f"slides[{idx}].assertion_headline must be a string.",
                    slide_index=s_idx_label,
                    field="assertion_headline",
                )
            )
        notes = slide.get("speaker_notes")
        if not isinstance(notes, dict):
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    f"slides[{idx}].speaker_notes must be an object.",
                    slide_index=s_idx_label,
                    field="speaker_notes",
                )
            )
        else:
            for req in ("transition", "talking_points", "emphasis_or_conditions"):
                if req not in notes:
                    issues.append(
                        _make_issue(
                            "SCHEMA_VIOLATION",
                            f"slides[{idx}].speaker_notes missing '{req}'.",
                            slide_index=s_idx_label,
                            field=f"speaker_notes.{req}",
                        )
                    )
        bullets = slide.get("bullets")
        if bullets is not None and not isinstance(bullets, list):
            issues.append(
                _make_issue(
                    "SCHEMA_VIOLATION",
                    f"slides[{idx}].bullets must be an array.",
                    slide_index=s_idx_label,
                    field="bullets",
                )
            )
    return issues


def _validate_against_schema(plan: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], str]:
    schema_path = SKILL_ROOT / "references" / "deck_plan_schema.json"
    normalized = _normalize_plan_for_schema(plan)
    issues = _builtin_schema_check(normalized)

    engine = "builtin"
    if jsonschema is not None and schema_path.is_file():
        try:
            schema = read_json(schema_path)
            validator = jsonschema.Draft7Validator(schema)
            schema_errs = sorted(validator.iter_errors(normalized), key=lambda e: list(e.path))
            engine = "jsonschema+builtin"
            seen_msgs = {i["message"] for i in issues}
            for err in schema_errs:
                loc = ".".join(str(p) for p in err.path) or "<root>"
                msg = f"Schema error at {loc}: {err.message}"
                if msg not in seen_msgs:
                    s_idx: Optional[int] = None
                    if len(err.path) >= 2 and err.path[0] == "slides" and isinstance(err.path[1], int):
                        s_idx = err.path[1]
                    issues.append(_make_issue("SCHEMA_VIOLATION", msg, severity="error", slide_index=s_idx, field=loc))
                    seen_msgs.add(msg)
        except Exception:
            pass
    return issues, engine


def _parse_numeric_candidates(
    value_text: str, explicit_numeric: Optional[float] = None, unit: Optional[str] = None
) -> Set[float]:
    """Expand a numeric expression into canonical float equivalents (e.g., 85.4% <-> 0.854, 12.4K <-> 12400)."""
    candidates: Set[float] = set()
    if explicit_numeric is not None and not isinstance(explicit_numeric, bool):
        try:
            candidates.add(float(explicit_numeric))
        except (TypeError, ValueError):
            pass

    text = str(value_text or "").strip()
    if not text:
        return candidates

    for m in _NUM_TOKEN_RE.finditer(text):
        raw_num = m.group(1).replace(",", "")
        suffix = (m.group(2) or "").strip()
        try:
            val = float(raw_num)
        except ValueError:
            continue
        candidates.add(val)

        eff_suffix = suffix
        if not eff_suffix and unit:
            u_clean = str(unit).strip()
            if u_clean in ("%", "k", "K", "m", "M", "b", "B"):
                eff_suffix = u_clean

        low_suf = eff_suffix.lower()
        if eff_suffix == "%":
            candidates.add(val / 100.0)
        elif low_suf == "k":
            candidates.add(val * 1000.0)
        elif low_suf == "m":
            candidates.add(val * 1000000.0)
        elif low_suf == "b":
            candidates.add(val * 1000000000.0)

        if not eff_suffix and 0.0 < abs(val) < 1.0:
            candidates.add(val * 100.0)

    return candidates


def _extract_numbers_from_text(text: str) -> Set[float]:
    out: Set[float] = set()
    if not text:
        return out
    for m in _NUM_TOKEN_RE.finditer(text):
        out.update(_parse_numeric_candidates(m.group(0), None, m.group(2) or None))
    return out


def _build_evidence_index(paper_evidence: Dict[str, Any]) -> Dict[str, Any]:
    figures_by_id: Dict[str, Dict[str, Any]] = {}
    for fig in paper_evidence.get("figures", []) or []:
        if not isinstance(fig, dict):
            continue
        for raw_key in (fig.get("figure_id"), fig.get("display_label")):
            if raw_key:
                norm = normalize_ref_id(str(raw_key))
                if norm:
                    figures_by_id[norm] = fig

    tables_by_id: Dict[str, Dict[str, Any]] = {}
    for tbl in paper_evidence.get("tables", []) or []:
        if not isinstance(tbl, dict):
            continue
        for raw_key in (tbl.get("table_id"), tbl.get("display_label")):
            if raw_key:
                norm = normalize_ref_id(str(raw_key))
                if norm:
                    tables_by_id[norm] = tbl

    eqs_by_id: Dict[str, Dict[str, Any]] = {}
    for eq in paper_evidence.get("equations", []) or []:
        if not isinstance(eq, dict):
            continue
        raw_key = eq.get("eq_id")
        if raw_key:
            norm = normalize_ref_id(str(raw_key))
            if norm:
                eqs_by_id[norm] = eq

    source_numbers: Set[float] = set()
    claim_units_by_val: List[Tuple[Set[float], str]] = []

    for claim in paper_evidence.get("numeric_claims", []) or []:
        if not isinstance(claim, dict):
            continue
        vtext = str(claim.get("value_text") or "")
        nval = claim.get("numeric_value")
        unit = str(claim.get("unit") or "").strip()
        cands = _parse_numeric_candidates(
            vtext,
            float(nval) if isinstance(nval, (int, float)) and not isinstance(nval, bool) else None,
            unit or None,
        )
        source_numbers.update(cands)
        if cands and unit:
            claim_units_by_val.append((cands, unit))

    for tbl in paper_evidence.get("tables", []) or []:
        if not isinstance(tbl, dict):
            continue
        source_numbers.update(_extract_numbers_from_text(str(tbl.get("caption") or "")))
        for h in tbl.get("headers", []) or []:
            source_numbers.update(_extract_numbers_from_text(str(h)))
        for row in tbl.get("rows", []) or []:
            if isinstance(row, list):
                for cell in row:
                    source_numbers.update(_extract_numbers_from_text(str(cell)))

    for fig in paper_evidence.get("figures", []) or []:
        if isinstance(fig, dict):
            source_numbers.update(_extract_numbers_from_text(str(fig.get("caption") or "")))

    for sec in paper_evidence.get("sections", []) or []:
        if isinstance(sec, dict):
            source_numbers.update(_extract_numbers_from_text(str(sec.get("summary_excerpt") or "")))
            source_numbers.update(_extract_numbers_from_text(str(sec.get("title") or "")))

    for eq in paper_evidence.get("equations", []) or []:
        if isinstance(eq, dict):
            source_numbers.update(_extract_numbers_from_text(str(eq.get("text") or "")))

    docs = paper_evidence.get("documents", []) or []
    non_encrypted_docs = [
        d for d in docs if isinstance(d, dict) and d.get("status") not in ("encrypted", "error", "missing")
    ]
    has_readable_evidence = bool(
        non_encrypted_docs
        and (
            figures_by_id
            or tables_by_id
            or source_numbers
            or any((s.get("char_count") or 0) > 0 for s in (paper_evidence.get("sections") or []) if isinstance(s, dict))
        )
    )

    return {
        "figures_by_id": figures_by_id,
        "tables_by_id": tables_by_id,
        "eqs_by_id": eqs_by_id,
        "source_numbers": source_numbers,
        "claim_units_by_val": claim_units_by_val,
        "has_readable_evidence": has_readable_evidence,
    }


def _numbers_match(cands: Set[float], source_numbers: Set[float]) -> bool:
    for c in cands:
        for s in source_numbers:
            tol = max(1e-6, 1e-3 * max(abs(c), abs(s), 1.0))
            if abs(c - s) <= tol:
                return True
    return False


def _resolve_layout_record(
    slide: Dict[str, Any], template_spec: Dict[str, Any]
) -> Tuple[Optional[Dict[str, Any]], bool]:
    layouts = template_spec.get("layouts", []) or []
    if not layouts:
        return None, True

    by_idx: Dict[int, Dict[str, Any]] = {}
    by_name: Dict[str, Dict[str, Any]] = {}
    for lay in layouts:
        if not isinstance(lay, dict):
            continue
        if isinstance(lay.get("layout_index"), int):
            by_idx[lay["layout_index"]] = lay
        if isinstance(lay.get("layout_name"), str):
            by_name[lay["layout_name"].strip().lower()] = lay

    req_idx = slide.get("layout_index")
    req_name = slide.get("layout_name")

    if req_idx is not None:
        if req_idx in by_idx:
            return by_idx[req_idx], True
        return None, False

    if isinstance(req_name, str) and req_name.strip():
        found = by_name.get(req_name.strip().lower())
        if found is not None:
            return found, True
        return None, False

    # Fallback recommendation by role
    recs = template_spec.get("layout_recommendations", {}) or {}
    role = str(slide.get("role") or "")
    rec_key = "title_slide" if role == "title" else "single_content"
    rec = recs.get(rec_key)
    if isinstance(rec, dict) and isinstance(rec.get("layout_index"), int) and rec["layout_index"] in by_idx:
        return by_idx[rec["layout_index"]], True
    return layouts[0], True


def _extract_placeholder_capacities(
    layout_rec: Optional[Dict[str, Any]], slide: Dict[str, Any]
) -> Tuple[int, int]:
    """Return (title_max_chars, body_max_chars) from layout placeholders or sensible geometry defaults."""
    default_title_chars = 95
    has_visual_or_table = bool(slide.get("visuals")) or bool(slide.get("tables"))
    default_body_chars = 360 if has_visual_or_table else 550

    if not layout_rec:
        return default_title_chars, default_body_chars

    placeholders = layout_rec.get("placeholders", []) or []
    title_caps: List[int] = []
    body_caps: List[int] = []

    for ph in placeholders:
        if not isinstance(ph, dict) or ph.get("is_footer_or_meta"):
            continue
        ph_type = str(ph.get("ph_type") or "").upper()
        ph_idx = ph.get("ph_idx")
        est = ph.get("estimated_max_chars")
        if not isinstance(est, int) or est <= 0:
            continue
        if "TITLE" in ph_type or ph_idx == 0:
            if "SUBTITLE" not in ph_type:
                title_caps.append(est)
        elif ph_type in ("BODY", "OBJECT", "TEXT", "CONTENT", "") or (isinstance(ph_idx, int) and ph_idx > 0):
            if "PICTURE" not in ph_type and "CHART" not in ph_type and "TABLE" not in ph_type:
                body_caps.append(est)

    title_cap = max(title_caps) if title_caps else default_title_chars
    body_cap = max(body_caps) if body_caps else default_body_chars
    return title_cap, body_cap


def _bullet_to_text(bullet: Any) -> str:
    if isinstance(bullet, str):
        return bullet.strip()
    if isinstance(bullet, dict):
        prefix = str(bullet.get("bold_prefix") or "").strip()
        txt = str(bullet.get("text") or "").strip()
        return f"{prefix} {txt}".strip() if prefix else txt
    return str(bullet or "").strip()


def _speaker_notes_to_text(notes: Any) -> Tuple[str, List[str]]:
    """Flatten structured speaker_notes dict into combined text and missing-slot list."""
    if not isinstance(notes, dict):
        return "", ["transition", "talking_points", "emphasis_or_conditions"]

    missing: List[str] = []
    parts: List[str] = []

    transition = str(notes.get("transition") or "").strip()
    if not transition:
        missing.append("transition")
    else:
        parts.append(transition)

    tp = notes.get("talking_points")
    tp_texts: List[str] = []
    if isinstance(tp, list):
        tp_texts = [str(x).strip() for x in tp if str(x or "").strip()]
    elif isinstance(tp, str) and tp.strip():
        tp_texts = [tp.strip()]
    if not tp_texts:
        missing.append("talking_points")
    else:
        parts.extend(tp_texts)

    emphasis = str(notes.get("emphasis_or_conditions") or "").strip()
    if not emphasis:
        missing.append("emphasis_or_conditions")
    else:
        parts.append(emphasis)

    qa = str(notes.get("qa_backup") or "").strip()
    if qa:
        parts.append(qa)

    return " ".join(parts).strip(), missing


def validate_plan(
    plan: Dict[str, Any],
    template_spec: Dict[str, Any],
    paper_evidence: Dict[str, Any],
    preflight: Dict[str, Any],
    strict: bool = False,
) -> Dict[str, Any]:
    """Run all Stage 4 pre-render validation gates and return plan_validation dict."""
    errors: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []
    infos: List[Dict[str, Any]] = []

    schema_issues, schema_engine = _validate_against_schema(plan)
    errors.extend(schema_issues)

    deck_meta = plan.get("deck_meta") if isinstance(plan.get("deck_meta"), dict) else {}
    slides = plan.get("slides") if isinstance(plan.get("slides"), list) else []
    constraints = preflight.get("constraints") if isinstance(preflight.get("constraints"), dict) else {}

    effective_mode = str(deck_meta.get("mode") or constraints.get("mode") or "unspecified")
    min_slides = constraints.get("min_slides")
    max_slides = constraints.get("max_slides")
    duration_minutes = constraints.get("duration_minutes")
    if duration_minutes is None:
        duration_minutes = deck_meta.get("duration_minutes")

    active_slides = [s for s in slides if isinstance(s, dict) and s.get("action") != "delete"]
    sorted_active = sorted(
        active_slides,
        key=lambda s: s.get("slide_index") if isinstance(s.get("slide_index"), int) else 0,
    )

    # 1. Slide Count Check
    n_active = len(active_slides)
    if isinstance(min_slides, int) and n_active < min_slides:
        errors.append(
            _make_issue(
                "SLIDE_COUNT_OUT_OF_RANGE",
                f"Active slide count {n_active} is below minimum {min_slides}.",
                severity="error",
                field="slides",
            )
        )
    if isinstance(max_slides, int) and n_active > max_slides:
        errors.append(
            _make_issue(
                "SLIDE_COUNT_OUT_OF_RANGE",
                f"Active slide count {n_active} exceeds maximum {max_slides}.",
                severity="error",
                field="slides",
            )
        )

    # 2. Duration Pacing Check (±15%)
    dur_values = [
        float(s["duration_sec"])
        for s in active_slides
        if isinstance(s.get("duration_sec"), (int, float)) and not isinstance(s.get("duration_sec"), bool)
    ]
    total_duration_sec = sum(dur_values) if dur_values else 0.0
    if isinstance(duration_minutes, (int, float)) and not isinstance(duration_minutes, bool) and duration_minutes > 0:
        target_sec = float(duration_minutes) * 60.0
        if not dur_values:
            warnings.append(
                _make_issue(
                    "DURATION_ALLOCATION_MISSING",
                    f"Talk duration is {duration_minutes} min ({target_sec:.0f}s) but slides omit duration_sec.",
                    severity="warning",
                )
            )
        elif total_duration_sec < target_sec * 0.85 or total_duration_sec > target_sec * 1.15:
            errors.append(
                _make_issue(
                    "DURATION_BUDGET_MISMATCH",
                    (
                        f"Total planned duration {total_duration_sec:.0f}s falls outside ±15% of "
                        f"target {target_sec:.0f}s ({target_sec * 0.85:.0f}s–{target_sec * 1.15:.0f}s)."
                    ),
                    severity="error",
                    field="duration_sec",
                )
            )

    # 3. Storyline Completeness Check
    roles_in_order = [str(s.get("role") or "") for s in sorted_active]
    if (max_slides is None or (isinstance(max_slides, int) and max_slides > 5)) and effective_mode != "adapt_starting_deck":
        missing_roles = [r for r in _CORE_STORYLINE_ORDER if r not in roles_in_order]
        if missing_roles:
            errors.append(
                _make_issue(
                    "STORYLINE_INCOMPLETE",
                    f"Standard deck missing required narrative role(s): {', '.join(missing_roles)}.",
                    severity="error",
                    field="slides",
                )
            )
        # Logical order check among present core roles
        first_pos: List[Tuple[str, int]] = []
        for req_role in _CORE_STORYLINE_ORDER:
            if req_role in roles_in_order:
                first_pos.append((req_role, roles_in_order.index(req_role)))
        for i in range(len(first_pos) - 1):
            r_cur, p_cur = first_pos[i]
            r_nxt, p_nxt = first_pos[i + 1]
            if p_cur > p_nxt:
                errors.append(
                    _make_issue(
                        "STORYLINE_ORDER",
                        f"Narrative role '{r_cur}' (pos {p_cur}) appears after '{r_nxt}' (pos {p_nxt}).",
                        severity="error",
                        field="slides",
                    )
                )
    else:
        distinct_substantive = {r for r in roles_in_order if r in _SUBSTANTIVE_ROLES}
        if effective_mode == "adapt_starting_deck":
            req_substantive = min(2, max(1, n_active - (1 if "title" in roles_in_order else 0)))
            if n_active >= 2 and len(distinct_substantive) < min(2, n_active):
                errors.append(
                    _make_issue(
                        "STORYLINE_INCOMPLETE",
                        f"Adapted deck covers too few substantive roles ({sorted(distinct_substantive)}).",
                        severity="error",
                        field="slides",
                    )
                )
            if "title" not in roles_in_order and n_active >= 3:
                warnings.append(
                    _make_issue(
                        "STORYLINE_NO_TITLE",
                        "Adapted deck plan does not include a 'title' role entry (may be preserved outside plan).",
                        severity="warning",
                    )
                )
            _ = req_substantive
        else:
            if "title" not in roles_in_order or len(distinct_substantive) < min(2, max(0, n_active - 1)):
                errors.append(
                    _make_issue(
                        "STORYLINE_INCOMPLETE",
                        (
                            f"Short deck (max_slides={max_slides}) requires 'title' + >=2 substantive roles; "
                            f"found roles={roles_in_order}."
                        ),
                        severity="error",
                        field="slides",
                    )
                )

    ev_index = _build_evidence_index(paper_evidence)
    figures_by_id: Dict[str, Dict[str, Any]] = ev_index["figures_by_id"]
    tables_by_id: Dict[str, Dict[str, Any]] = ev_index["tables_by_id"]
    source_numbers: Set[float] = ev_index["source_numbers"]
    claim_units_by_val: List[Tuple[Set[float], str]] = ev_index["claim_units_by_val"]
    has_readable_evidence: bool = ev_index["has_readable_evidence"]

    per_slide_metrics: List[Dict[str, Any]] = []

    # 4–8. Per-Slide Checks
    for idx, slide in enumerate(slides):
        if not isinstance(slide, dict):
            continue
        s_idx = slide.get("slide_index")
        slide_id_num = s_idx if isinstance(s_idx, int) else idx
        action = str(slide.get("action") or "create")
        role = str(slide.get("role") or "other")

        if action == "delete":
            per_slide_metrics.append(
                {
                    "slide_index": slide_id_num,
                    "action": action,
                    "role": role,
                    "skipped_content_checks": True,
                }
            )
            continue

        headline = str(slide.get("assertion_headline") or "").strip()
        subtitle = str(slide.get("subtitle") or "").strip()
        bullets_raw = slide.get("bullets") if isinstance(slide.get("bullets"), list) else []
        bullet_texts = [_bullet_to_text(b) for b in bullets_raw if _bullet_to_text(b)]

        # Layout & Capacity
        layout_rec, layout_found = _resolve_layout_record(slide, template_spec)
        if action in ("create", "insert") and template_spec.get("layouts") and not layout_found:
            errors.append(
                _make_issue(
                    "INVALID_LAYOUT",
                    f"Slide {slide_id_num} references unknown layout_index={slide.get('layout_index')} / layout_name={slide.get('layout_name')}.",
                    severity="error",
                    slide_index=slide_id_num,
                    field="layout_index",
                )
            )
        title_cap, body_cap = _extract_placeholder_capacities(layout_rec, slide)

        # Headline assertions
        if not headline:
            errors.append(
                _make_issue(
                    "EMPTY_HEADLINE",
                    f"Slide {slide_id_num} has an empty assertion_headline.",
                    severity="error",
                    slide_index=slide_id_num,
                    field="assertion_headline",
                )
            )
        elif role not in ("title", "section", "backup") and _GENERIC_HEADLINE_RE.match(headline):
            errors.append(
                _make_issue(
                    "GENERIC_HEADLINE",
                    f"Slide {slide_id_num} uses bare generic headline '{headline}'; convert to a declarative assertion.",
                    severity="error",
                    slide_index=slide_id_num,
                    field="assertion_headline",
                )
            )

        if headline:
            if len(headline) > 1.2 * title_cap:
                errors.append(
                    _make_issue(
                        "OVERFLOW",
                        f"Slide {slide_id_num} headline length ({len(headline)} chars) exceeds 1.2x title capacity ({title_cap}).",
                        severity="error",
                        slide_index=slide_id_num,
                        field="assertion_headline",
                    )
                )
            elif len(headline) > title_cap:
                warnings.append(
                    _make_issue(
                        "OVERFLOW_WARNING",
                        f"Slide {slide_id_num} headline length ({len(headline)} chars) exceeds title capacity ({title_cap}); controlled shrink needed.",
                        severity="warning",
                        slide_index=slide_id_num,
                        field="assertion_headline",
                    )
                )

        # Body bullet density
        body_chars = sum(len(t) for t in bullet_texts)
        if len(bullet_texts) > 7:
            errors.append(
                _make_issue(
                    "OVERFLOW",
                    f"Slide {slide_id_num} has {len(bullet_texts)} bullets (hard limit <= 7).",
                    severity="error",
                    slide_index=slide_id_num,
                    field="bullets",
                )
            )
        elif len(bullet_texts) > 5:
            warnings.append(
                _make_issue(
                    "DENSITY_WARNING",
                    f"Slide {slide_id_num} has {len(bullet_texts)} bullets (recommended <= 5).",
                    severity="warning",
                    slide_index=slide_id_num,
                    field="bullets",
                )
            )

        for b_i, b_txt in enumerate(bullet_texts):
            if len(b_txt) > 180 or len(b_txt.split()) > 28:
                warnings.append(
                    _make_issue(
                        "VERBOSE_BULLET",
                        f"Slide {slide_id_num} bullet[{b_i}] is verbose ({len(b_txt)} chars / {len(b_txt.split())} words).",
                        severity="warning",
                        slide_index=slide_id_num,
                        field=f"bullets[{b_i}]",
                    )
                )

        if body_chars > 1.15 * body_cap:
            errors.append(
                _make_issue(
                    "OVERFLOW",
                    f"Slide {slide_id_num} body text ({body_chars} chars) exceeds 1.15x placeholder capacity ({body_cap}).",
                    severity="error",
                    slide_index=slide_id_num,
                    field="bullets",
                )
            )
        elif body_chars > body_cap:
            warnings.append(
                _make_issue(
                    "OVERFLOW_WARNING",
                    f"Slide {slide_id_num} body text ({body_chars} chars) is 1.0x–1.15x placeholder capacity ({body_cap}); apply conservative font scale.",
                    severity="warning",
                    slide_index=slide_id_num,
                    field="bullets",
                )
            )

        # Table dimensions
        tables_list = slide.get("tables") if isinstance(slide.get("tables"), list) else []
        for t_i, tbl in enumerate(tables_list):
            if not isinstance(tbl, dict):
                continue
            headers = tbl.get("headers") if isinstance(tbl.get("headers"), list) else []
            rows = tbl.get("rows") if isinstance(tbl.get("rows"), list) else []
            n_cols = max([len(headers)] + [len(r) for r in rows if isinstance(r, list)] + [0])
            n_rows = len(rows) + (1 if headers else 0)
            if n_rows > 8 or n_cols > 6:
                warnings.append(
                    _make_issue(
                        "OVERSIZED_TABLE",
                        f"Slide {slide_id_num} table[{t_i}] has {n_rows}x{n_cols} cells (recommended <= 8x6); summarize top rows/metrics.",
                        severity="warning",
                        slide_index=slide_id_num,
                        field=f"tables[{t_i}]",
                    )
                )

        # Strict Evidence Provenance & Schematic-vs-Data Guard
        evidence_list = slide.get("evidence") if isinstance(slide.get("evidence"), list) else []
        visuals_list = slide.get("visuals") if isinstance(slide.get("visuals"), list) else []

        if role not in ("title", "section") and len(evidence_list) == 0:
            errors.append(
                _make_issue(
                    "MISSING_EVIDENCE",
                    f"Content slide {slide_id_num} (role='{role}') must include non-empty evidence[].",
                    severity="error",
                    slide_index=slide_id_num,
                    field="evidence",
                )
            )

        cited_figs: List[Tuple[str, Optional[str], str]] = []
        cited_tables: List[str] = []

        for e_i, ev in enumerate(evidence_list):
            if not isinstance(ev, dict):
                continue
            has_anchor = any(
                bool(ev.get(k))
                for k in ("section", "page", "figure_id", "table_id", "eq_id", "quote", "numeric_claims")
            )
            if not has_anchor:
                errors.append(
                    _make_issue(
                        "MISSING_EVIDENCE",
                        f"Slide {slide_id_num} evidence[{e_i}] contains no section, page, ref, quote, or numeric_claims.",
                        severity="error",
                        slide_index=slide_id_num,
                        field=f"evidence[{e_i}]",
                    )
                )

            raw_fig = ev.get("figure_id")
            if raw_fig:
                nfid = normalize_ref_id(str(raw_fig))
                if figures_by_id and nfid not in figures_by_id:
                    errors.append(
                        _make_issue(
                            "HALLUCINATED_REF",
                            f"Slide {slide_id_num} cites unknown figure '{raw_fig}' (normalized '{nfid}').",
                            severity="error",
                            slide_index=slide_id_num,
                            field=f"evidence[{e_i}].figure_id",
                        )
                    )
                elif not figures_by_id and paper_evidence:
                    errors.append(
                        _make_issue(
                            "HALLUCINATED_REF",
                            f"Slide {slide_id_num} cites figure '{raw_fig}' but paper_evidence.json contains no figures.",
                            severity="error",
                            slide_index=slide_id_num,
                            field=f"evidence[{e_i}].figure_id",
                        )
                    )
                cited_figs.append((nfid, ev.get("usage"), f"evidence[{e_i}]"))

            raw_tbl = ev.get("table_id")
            if raw_tbl:
                ntid = normalize_ref_id(str(raw_tbl))
                if tables_by_id and ntid not in tables_by_id:
                    errors.append(
                        _make_issue(
                            "HALLUCINATED_REF",
                            f"Slide {slide_id_num} cites unknown table '{raw_tbl}' (normalized '{ntid}').",
                            severity="error",
                            slide_index=slide_id_num,
                            field=f"evidence[{e_i}].table_id",
                        )
                    )
                elif not tables_by_id and paper_evidence:
                    errors.append(
                        _make_issue(
                            "HALLUCINATED_REF",
                            f"Slide {slide_id_num} cites table '{raw_tbl}' but paper_evidence.json contains no tables.",
                            severity="error",
                            slide_index=slide_id_num,
                            field=f"evidence[{e_i}].table_id",
                        )
                    )
                cited_tables.append(ntid)

            # Numeric claims provenance
            num_claims = ev.get("numeric_claims") if isinstance(ev.get("numeric_claims"), list) else []
            for c_i, nc in enumerate(num_claims):
                if not isinstance(nc, dict):
                    continue
                vtext = str(nc.get("value_text") or "").strip()
                nval = nc.get("numeric_value")
                unit = str(nc.get("unit") or "").strip()
                cands = _parse_numeric_candidates(
                    vtext,
                    float(nval) if isinstance(nval, (int, float)) and not isinstance(nval, bool) else None,
                    unit or None,
                )
                if not cands:
                    continue
                if has_readable_evidence:
                    if not _numbers_match(cands, source_numbers):
                        errors.append(
                            _make_issue(
                                "UNGROUNDED_NUMBER",
                                f"Slide {slide_id_num} numeric claim '{vtext}' does not match any verified value in paper_evidence.json.",
                                severity="error",
                                slide_index=slide_id_num,
                                field=f"evidence[{e_i}].numeric_claims[{c_i}]",
                            )
                        )
                    elif not unit:
                        for src_cands, src_unit in claim_units_by_val:
                            if _numbers_match(cands, src_cands):
                                warnings.append(
                                    _make_issue(
                                        "MISSING_UNIT",
                                        f"Slide {slide_id_num} numeric claim '{vtext}' omits source unit '{src_unit}'.",
                                        severity="warning",
                                        slide_index=slide_id_num,
                                        field=f"evidence[{e_i}].numeric_claims[{c_i}]",
                                    )
                                )
                                break
                elif paper_evidence:
                    warnings.append(
                        _make_issue(
                            "UNGROUNDED_NUMBER",
                            f"Slide {slide_id_num} numeric claim '{vtext}' could not be cross-checked (paper evidence unreadable/empty).",
                            severity="warning",
                            slide_index=slide_id_num,
                            field=f"evidence[{e_i}].numeric_claims[{c_i}]",
                        )
                    )

        for v_i, vis in enumerate(visuals_list):
            if not isinstance(vis, dict):
                continue
            raw_vfig = vis.get("figure_id")
            if raw_vfig:
                nfid = normalize_ref_id(str(raw_vfig))
                if paper_evidence and nfid not in figures_by_id:
                    errors.append(
                        _make_issue(
                            "HALLUCINATED_REF",
                            f"Slide {slide_id_num} visual[{v_i}] references unknown figure '{raw_vfig}'.",
                            severity="error",
                            slide_index=slide_id_num,
                            field=f"visuals[{v_i}].figure_id",
                        )
                    )
                cited_figs.append((nfid, vis.get("usage"), f"visuals[{v_i}]"))

        for t_i, tbl in enumerate(tables_list):
            if not isinstance(tbl, dict):
                continue
            raw_tid = tbl.get("table_id")
            if raw_tid:
                ntid = normalize_ref_id(str(raw_tid))
                if paper_evidence and ntid not in tables_by_id:
                    errors.append(
                        _make_issue(
                            "HALLUCINATED_REF",
                            f"Slide {slide_id_num} table[{t_i}] references unknown table '{raw_tid}'.",
                            severity="error",
                            slide_index=slide_id_num,
                            field=f"tables[{t_i}].table_id",
                        )
                    )
                cited_tables.append(ntid)

        # SCHEMATIC_AS_DATA guard
        has_supporting_exp_or_table = any(
            figures_by_id.get(fid, {}).get("figure_kind") == "experimental_data"
            for fid, _, _ in cited_figs
        ) or any(tid in tables_by_id for tid in cited_tables)

        for nfid, usage, src_field in cited_figs:
            fig_rec = figures_by_id.get(nfid)
            if not fig_rec:
                continue
            if fig_rec.get("figure_kind") == "schematic_diagram":
                if usage == "quantitative_result" or (
                    role == "results" and not has_supporting_exp_or_table and usage != "context_diagram"
                ):
                    errors.append(
                        _make_issue(
                            "SCHEMATIC_AS_DATA",
                            (
                                f"Slide {slide_id_num} ({src_field}) misuses schematic diagram '{nfid}' "
                                f"as quantitative experimental evidence (usage={usage!r}, role={role!r})."
                            ),
                            severity="error",
                            slide_index=slide_id_num,
                            field=src_field,
                        )
                    )

        # Speaker Notes Separation & Quality
        notes_text, missing_slots = _speaker_notes_to_text(slide.get("speaker_notes"))
        if missing_slots or not notes_text:
            errors.append(
                _make_issue(
                    "MISSING_SPEAKER_NOTES",
                    f"Slide {slide_id_num} speaker_notes missing required non-empty slot(s): {', '.join(missing_slots) or 'all'}.",
                    severity="error",
                    slide_index=slide_id_num,
                    field="speaker_notes",
                )
            )
            jac = 0.0
            ng4 = 0.0
        else:
            visible_parts = [headline]
            if subtitle:
                visible_parts.append(subtitle)
            visible_parts.extend(bullet_texts)
            slide_visible_text = " ".join(visible_parts).strip()

            jac = jaccard_similarity(slide_visible_text, notes_text)
            ng4 = ngram_overlap_ratio(slide_visible_text, notes_text, n=4)
            if jac > 0.55 or ng4 > 0.40:
                errors.append(
                    _make_issue(
                        "NOTES_PARROTING_SLIDE",
                        (
                            f"Slide {slide_id_num} speaker_notes closely parrot visible slide text "
                            f"(jaccard={jac:.3f} > 0.55 or 4gram_overlap={ng4:.3f} > 0.40)."
                        ),
                        severity="error",
                        slide_index=slide_id_num,
                        field="speaker_notes",
                    )
                )

        per_slide_metrics.append(
            {
                "slide_index": slide_id_num,
                "action": action,
                "role": role,
                "headline_chars": len(headline),
                "title_max_chars": title_cap,
                "bullet_count": len(bullet_texts),
                "body_chars": body_chars,
                "body_max_chars": body_cap,
                "jaccard_with_slide": round(jac, 4),
                "ngram4_overlap_with_slide": round(ng4, 4),
            }
        )

    valid = len(errors) == 0
    all_issues = errors + warnings + infos
    uncertainty: List[Dict[str, Any]] = []
    for err in errors:
        uncertainty.append(
            make_uncertainty(
                err["code"],
                err["message"],
                severity="error",
                scope="slide" if err.get("slide_index") is not None else "global",
                slide_index=err.get("slide_index"),
            )
        )
    for warn in warnings:
        uncertainty.append(
            make_uncertainty(
                warn["code"],
                warn["message"],
                severity="warning",
                scope="slide" if warn.get("slide_index") is not None else "global",
                slide_index=warn.get("slide_index"),
            )
        )

    return {
        "schema_version": "1.0.0",
        "valid": valid,
        "strict_mode": bool(strict),
        "schema_engine": schema_engine,
        "summary": {
            "slide_count": len(slides),
            "active_slide_count": n_active,
            "error_count": len(errors),
            "warning_count": len(warnings),
            "info_count": len(infos),
            "total_duration_sec": round(total_duration_sec, 2),
        },
        "errors": errors,
        "warnings": warnings,
        "issues": all_issues,
        "per_slide_metrics": per_slide_metrics,
        "uncertainty": uncertainty,
    }


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Stage 4 pre-render validator for deck_plan.json."
    )
    parser.add_argument(
        "--plan",
        required=True,
        help="Path to deck_plan.json",
    )
    parser.add_argument(
        "--template-spec",
        default=None,
        help="Path to template_spec.json",
    )
    parser.add_argument(
        "--paper-evidence",
        default=None,
        help="Path to paper_evidence.json",
    )
    parser.add_argument(
        "--preflight",
        default=None,
        help="Path to preflight_report.json",
    )
    parser.add_argument(
        "--out",
        default="/app/work/plan_validation.json",
        help="Output path for plan_validation.json",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Exit with code 2 when validation fails (error_count > 0).",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    plan_path = Path(args.plan)
    out_path = Path(args.out)

    if not plan_path.is_file():
        err_report = {
            "schema_version": "1.0.0",
            "valid": False,
            "strict_mode": bool(args.strict),
            "schema_engine": "none",
            "summary": {
                "slide_count": 0,
                "active_slide_count": 0,
                "error_count": 1,
                "warning_count": 0,
                "info_count": 0,
                "total_duration_sec": 0.0,
            },
            "errors": [_make_issue("MISSING_PLAN_FILE", f"Plan file not found: {plan_path}")],
            "warnings": [],
            "issues": [_make_issue("MISSING_PLAN_FILE", f"Plan file not found: {plan_path}")],
            "per_slide_metrics": [],
            "uncertainty": [make_uncertainty("MISSING_PLAN_FILE", f"Plan file not found: {plan_path}", severity="error")],
        }
        write_json(out_path, err_report)
        return 2 if args.strict else 0

    try:
        plan_data = read_json(plan_path)
    except Exception as exc:
        err_msg = f"Invalid JSON in {plan_path}: {type(exc).__name__}: {exc}"
        err_report = {
            "schema_version": "1.0.0",
            "valid": False,
            "strict_mode": bool(args.strict),
            "schema_engine": "none",
            "summary": {
                "slide_count": 0,
                "active_slide_count": 0,
                "error_count": 1,
                "warning_count": 0,
                "info_count": 0,
                "total_duration_sec": 0.0,
            },
            "errors": [_make_issue("INVALID_PLAN_JSON", err_msg)],
            "warnings": [],
            "issues": [_make_issue("INVALID_PLAN_JSON", err_msg)],
            "per_slide_metrics": [],
            "uncertainty": [make_uncertainty("INVALID_PLAN_JSON", err_msg, severity="error")],
        }
        write_json(out_path, err_report)
        return 2 if args.strict else 0

    load_warnings: List[Dict[str, Any]] = []
    template_spec = _safe_read_optional_json(args.template_spec, "template_spec", load_warnings)
    paper_evidence = _safe_read_optional_json(args.paper_evidence, "paper_evidence", load_warnings)
    preflight = _safe_read_optional_json(args.preflight, "preflight", load_warnings)

    if not isinstance(plan_data, dict):
        plan_data = {"_raw": plan_data}

    report = validate_plan(
        plan=plan_data,
        template_spec=template_spec,
        paper_evidence=paper_evidence,
        preflight=preflight,
        strict=bool(args.strict),
    )
    if load_warnings:
        report["warnings"].extend(load_warnings)
        report["issues"].extend(load_warnings)
        report["summary"]["warning_count"] = len(report["warnings"])

    write_json(out_path, report)
    if args.strict and not report["valid"]:
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
