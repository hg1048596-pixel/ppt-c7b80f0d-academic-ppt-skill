#!/usr/bin/env python3
"""Stage 6: PPTX Round-Trip Audit, Geometric Collision Check, PDF/PNG Export & Result Assembly.

Supports:
  1. --init-partial: Immediate early checkpoint creating a valid partial result.json
     preserving case_id and output_contract_meta before heavy work begins.
  2. Full mode: Round-trip archive & editability check, geometric overflow/collision
     scan, LibreOffice -> pdftoppm/PyMuPDF -> PIL visual audit cascade (with honest
     partial_missing_renderer status when tools are absent), and contract-preserving
     result.json assembly validated against result_contract_schema.json.

Python 3.9+ compatible.
"""

from __future__ import annotations

import argparse
import math
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _common import (  # noqa: E402
    SKILL_ROOT,
    jaccard_similarity,
    make_change_record,
    make_uncertainty,
    ngram_overlap_ratio,
    normalize_ref_id,
    read_json,
    write_json,
)

try:
    from pptx import Presentation  # type: ignore

    PPTX_AVAILABLE = True
except ImportError:
    Presentation = None  # type: ignore
    PPTX_AVAILABLE = False

try:
    import fitz  # type: ignore
except ImportError:
    fitz = None  # type: ignore

try:
    from PIL import Image as PILImage  # type: ignore
except ImportError:
    PILImage = None  # type: ignore

try:
    import jsonschema  # type: ignore
except ImportError:
    jsonschema = None  # type: ignore

_SCHEMA_META_KEYS: Set[str] = {
    "$schema",
    "$id",
    "type",
    "properties",
    "required",
    "additionalProperties",
    "definitions",
    "title",
    "description",
}


def _safe_read_optional(path_str: Optional[str]) -> Dict[str, Any]:
    if not path_str:
        return {}
    p = Path(path_str)
    if not p.is_file():
        return {}
    try:
        data = read_json(p)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _build_sources(preflight: Dict[str, Any], paper_evidence: Dict[str, Any]) -> List[Dict[str, Any]]:
    docs = paper_evidence.get("documents", []) if isinstance(paper_evidence.get("documents"), list) else []
    inputs = preflight.get("inputs", {}) if isinstance(preflight.get("inputs"), dict) else {}

    fp_by_path: Dict[str, Dict[str, Any]] = {}
    fp_by_name: Dict[str, Dict[str, Any]] = {}
    all_fps: List[Dict[str, Any]] = []
    for bucket in ("pdfs", "materials"):
        for item in inputs.get(bucket, []) or []:
            if isinstance(item, dict) and item.get("path"):
                all_fps.append(item)
                fp_by_path[str(Path(item["path"]))] = item
                fp_by_name[Path(item["path"]).name] = item

    sources: List[Dict[str, Any]] = []
    seen_paths: Set[str] = set()

    for idx, doc in enumerate(docs):
        if not isinstance(doc, dict):
            continue
        raw_p = str(doc.get("path") or "")
        fp = fp_by_path.get(raw_p) or fp_by_name.get(Path(raw_p).name if raw_p else "")
        sources.append(
            {
                "doc_id": str(doc.get("doc_id") or f"doc_{idx}"),
                "path": raw_p or (str(fp.get("path")) if fp else ""),
                "format": str(doc.get("format") or (Path(raw_p).suffix.lstrip(".") if raw_p else "unknown")),
                "sha256": fp.get("sha256") if fp else None,
                "status": str(doc.get("status") or "ok"),
                "extractor_used": doc.get("extractor_used"),
            }
        )
        if raw_p:
            seen_paths.add(raw_p)

    for idx, fp in enumerate(all_fps):
        p = str(fp.get("path") or "")
        if p in seen_paths:
            continue
        ext = str(fp.get("extension") or Path(p).suffix).lstrip(".") or "unknown"
        status = "missing" if not fp.get("exists", True) else (
            "encrypted" if fp.get("is_encrypted_pdf") else "discovered"
        )
        sources.append(
            {
                "doc_id": f"input_{idx}",
                "path": p,
                "format": ext,
                "sha256": fp.get("sha256"),
                "status": status,
                "extractor_used": None,
            }
        )
    return sources


def _is_pptx_ref(key: str, val: Any) -> bool:
    low_k = key.lower()
    low_v = val.strip().lower() if isinstance(val, str) else ""
    return "pptx" in low_k or low_v.endswith(".pptx")


def _is_pdf_ref(key: str, val: Any) -> bool:
    low_k = key.lower()
    low_v = val.strip().lower() if isinstance(val, str) else ""
    return ("pdf" in low_k and "pptx" not in low_k) or low_v.endswith(".pdf")


def _set_nested_value(target: Dict[str, Any], dotted_key: str, value: Any) -> None:
    parts = [p for p in dotted_key.split(".") if p]
    if not parts:
        return
    cur: Dict[str, Any] = target
    for part in parts[:-1]:
        if part in _SCHEMA_META_KEYS:
            return
        nxt = cur.get(part)
        if not isinstance(nxt, dict):
            nxt = {}
            cur[part] = nxt
        cur = nxt
    leaf = parts[-1]
    if leaf not in _SCHEMA_META_KEYS:
        cur[leaf] = value


def _merge_contract_defaults(
    target: Dict[str, Any],
    defaults: Dict[str, Any],
    pptx_path_str: Optional[str],
    pdf_path_str: Optional[str],
    prefix: str = "",
) -> None:
    for k, v in defaults.items():
        if k in _SCHEMA_META_KEYS:
            continue
        dotted = f"{prefix}.{k}" if prefix else str(k)
        if isinstance(v, dict):
            if k not in target or not isinstance(target[k], dict):
                target[k] = {}
            _merge_contract_defaults(target[k], v, pptx_path_str, pdf_path_str, prefix=dotted)
        elif _is_pptx_ref(dotted, v):
            target[k] = pptx_path_str
        elif _is_pdf_ref(dotted, v):
            target[k] = pdf_path_str
        elif k not in target or target[k] is None:
            target[k] = v


def _apply_output_contract_meta(
    result: Dict[str, Any],
    preflight: Dict[str, Any],
    pptx_path_str: Optional[str],
    pdf_path_str: Optional[str],
) -> None:
    meta = preflight.get("output_contract_meta")
    if not isinstance(meta, dict):
        return

    default_vals = meta.get("default_values")
    if isinstance(default_vals, dict):
        _merge_contract_defaults(result, default_vals, pptx_path_str, pdf_path_str)

    exp_paths = meta.get("expected_artifact_paths")
    if isinstance(exp_paths, dict):
        for dotted_key, exp_val in exp_paths.items():
            if not isinstance(dotted_key, str) or not dotted_key:
                continue
            if _is_pptx_ref(dotted_key, exp_val):
                _set_nested_value(result, dotted_key, pptx_path_str)
            elif _is_pdf_ref(dotted_key, exp_val):
                _set_nested_value(result, dotted_key, pdf_path_str)

    req_keys = meta.get("required_keys")
    if isinstance(req_keys, list):
        for key in req_keys:
            if not isinstance(key, str) or not key or key in _SCHEMA_META_KEYS:
                continue
            if key not in result:
                low = key.lower()
                if "pptx" in low:
                    result[key] = pptx_path_str
                elif "pdf" in low:
                    result[key] = pdf_path_str
                elif low.endswith(("list", "items", "images", "records", "map", "sources")):
                    result[key] = []
                else:
                    result[key] = None

    # Ensure pptx_path reflects real built path (or None when not yet built)
    result["pptx_path"] = pptx_path_str
    if isinstance(req_keys, list):
        for key in req_keys:
            if isinstance(key, str) and "pptx" in key.lower() and key not in _SCHEMA_META_KEYS:
                result[key] = pptx_path_str


def _dedupe_uncertainties(items: Sequence[Any]) -> List[Any]:
    out: List[Any] = []
    seen: Set[str] = set()
    for item in items:
        if isinstance(item, dict):
            sig = f"{item.get('code','')}|{item.get('slide_index','')}|{item.get('message','')}"
        else:
            sig = str(item)
        if sig not in seen:
            seen.add(sig)
            out.append(item)
    return out


def _validate_result_contract(result: Dict[str, Any]) -> List[str]:
    errors: List[str] = []
    for req in ("case_id", "status", "sources", "evidence_map", "uncertainty", "change_records"):
        if req not in result:
            errors.append(f"Missing required result key: {req}")
    schema_path = SKILL_ROOT / "references" / "result_contract_schema.json"
    if jsonschema is not None and schema_path.is_file():
        try:
            schema = read_json(schema_path)
            v = jsonschema.Draft7Validator(schema)
            for err in v.iter_errors(result):
                loc = ".".join(str(p) for p in err.path) or "<root>"
                errors.append(f"{loc}: {err.message}")
        except Exception:
            pass
    return errors


def _ph_type_name(shape: Any) -> str:
    try:
        if not shape.is_placeholder:
            return ""
        pt = shape.placeholder_format.type
        return str(getattr(pt, "name", pt)).upper()
    except Exception:
        return ""


def _is_footer_or_meta_shape(shape: Any) -> bool:
    if not getattr(shape, "is_placeholder", False):
        return False
    pt = _ph_type_name(shape)
    if any(tok in pt for tok in ("FOOTER", "SLIDE_NUMBER", "DATE", "HEADER")):
        return True
    name = str(getattr(shape, "name", "") or "").lower()
    return any(tok in name for tok in ("footer", "slide number", "date placeholder"))


def _audit_pptx_geometry(pptx_path: Path) -> Dict[str, Any]:
    """Round-trip archive, editability, bounds, and collision scan."""
    metrics: Dict[str, Any] = {
        "pptx_valid_archive": False,
        "slide_count": 0,
        "file_size_bytes": 0,
        "editable_text_frames": 0,
        "tables_count": 0,
        "pictures_count": 0,
        "notes_slides_count": 0,
        "overflow_count": 0,
        "collision_count": 0,
        "findings": [],
    }

    if not pptx_path.is_file():
        metrics["findings"].append({"code": "PPTX_NOT_FOUND", "message": f"File not found: {pptx_path}"})
        return metrics

    fsize = pptx_path.stat().st_size
    metrics["file_size_bytes"] = int(fsize)
    if fsize <= 0:
        metrics["findings"].append({"code": "PPTX_EMPTY_FILE", "message": "PPTX file is 0 bytes."})
        return metrics

    # 1. ZIP & XML sanity check
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                metrics["findings"].append({"code": "CORRUPT_ZIP_ENTRY", "message": f"Corrupt zip entry: {bad}"})
                return metrics
            raw_names = zf.namelist()
            if len(raw_names) != len(set(raw_names)):
                metrics["findings"].append(
                    {
                        "code": "DUPLICATE_ZIP_ENTRIES",
                        "message": "PPTX archive contains duplicate zip member names.",
                    }
                )
                return metrics
            names = set(raw_names)
            if "[Content_Types].xml" not in names or "ppt/presentation.xml" not in names:
                metrics["findings"].append({"code": "INVALID_PPTX_PACKAGE", "message": "Missing core OOXML parts."})
                return metrics
            if "ppt/_rels/presentation.xml.rels" in names:
                pres_rels = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
                slide_targets = [
                    el.attrib.get("Target", "").lstrip("/")
                    for el in pres_rels
                    if el.attrib.get("Type", "").endswith("/slide")
                ]
                if len(slide_targets) != len(set(slide_targets)):
                    metrics["findings"].append(
                        {
                            "code": "DUPLICATE_SLIDE_RELS",
                            "message": f"Duplicate slide relationship targets detected in presentation.xml.rels: {slide_targets}",
                        }
                    )
                    return metrics
            slide_xmls = [n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
            # Parse presentation.xml to verify valid XML
            ET.fromstring(zf.read("ppt/presentation.xml"))
            metrics["pptx_valid_archive"] = True
            metrics["slide_count"] = len(slide_xmls)
    except Exception as exc:
        metrics["findings"].append({"code": "ZIP_READ_ERROR", "message": f"{type(exc).__name__}: {exc}"})
        return metrics

    if not PPTX_AVAILABLE:
        return metrics

    # 2. python-pptx editability + geometry/collision audit
    try:
        prs = Presentation(str(pptx_path))
        slide_w = int(prs.slide_width)
        slide_h = int(prs.slide_height)
        slide_area = max(1.0, float(slide_w) * float(slide_h))
        tol_emu = 12700  # 1 pt tolerance

        metrics["slide_count"] = len(prs.slides)
        text_frames = 0
        tables_count = 0
        pictures_count = 0
        notes_count = 0
        overflow_count = 0
        collision_count = 0

        for s_idx, slide in enumerate(prs.slides):
            try:
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
                    notes_count += 1
            except Exception:
                pass

            boxes: List[Tuple[str, int, int, int, int, bool]] = []
            footer_boxes: List[Tuple[str, int, int, int, int]] = []

            for sh in slide.shapes:
                if getattr(sh, "has_text_frame", False):
                    text_frames += 1
                if getattr(sh, "has_table", False):
                    tables_count += 1
                if getattr(sh, "shape_type", None) == 13:  # PICTURE
                    pictures_count += 1

                left = int(getattr(sh, "left", 0) or 0)
                top = int(getattr(sh, "top", 0) or 0)
                width = int(getattr(sh, "width", 0) or 0)
                height = int(getattr(sh, "height", 0) or 0)
                if width <= 0 or height <= 0:
                    continue

                right = left + width
                bottom = top + height
                area = float(width) * float(height)
                sname = str(getattr(sh, "name", f"shape_{getattr(sh, 'shape_id', '')}"))
                is_footer = _is_footer_or_meta_shape(sh)

                if left < -tol_emu or top < -tol_emu or right > slide_w + tol_emu or bottom > slide_h + tol_emu:
                    overflow_count += 1
                    metrics["findings"].append(
                        {
                            "code": "SHAPE_OUT_OF_BOUNDS",
                            "slide_index": s_idx,
                            "shape": sname,
                            "message": f"Slide {s_idx} shape '{sname}' extends outside slide bounds.",
                        }
                    )

                # Ignore full-bleed background rectangles (>= 85% of slide area) for collision scan
                if area / slide_area >= 0.85:
                    continue

                # Ignore completely empty unpopulated placeholders in collision scan
                is_empty_ph = False
                if getattr(sh, "is_placeholder", False) and not is_footer:
                    has_txt = bool(getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip())
                    if not has_txt and not getattr(sh, "has_table", False) and getattr(sh, "shape_type", None) != 13:
                        is_empty_ph = True

                if is_footer:
                    footer_boxes.append((sname, left, top, right, bottom))
                elif not is_empty_ph:
                    boxes.append((sname, left, top, right, bottom, False))

            # Pairwise inter-shape overlap
            for i in range(len(boxes)):
                n1, l1, t1, r1, b1, _ = boxes[i]
                a1 = float(max(1, (r1 - l1) * (b1 - t1)))
                for j in range(i + 1, len(boxes)):
                    n2, l2, t2, r2, b2, _ = boxes[j]
                    a2 = float(max(1, (r2 - l2) * (b2 - t2)))
                    iw = min(r1, r2) - max(l1, l2)
                    ih = min(b1, b2) - max(t1, t2)
                    if iw > 0 and ih > 0:
                        inter = float(iw * ih)
                        union = a1 + a2 - inter
                        if inter / min(a1, a2) > 0.05 and (inter / max(1.0, union)) > 0.02:
                            collision_count += 1
                            metrics["findings"].append(
                                {
                                    "code": "SHAPE_OVERLAP",
                                    "slide_index": s_idx,
                                    "message": f"Slide {s_idx}: shapes '{n1}' and '{n2}' overlap.",
                                }
                            )

            # Footer collision check
            for fn, fl, ft, fr, fb in footer_boxes:
                fa = float(max(1, (fr - fl) * (fb - ft)))
                for bn, bl, bt, br, bb, _ in boxes:
                    iw = min(fr, br) - max(fl, bl)
                    ih = min(fb, bb) - max(ft, bt)
                    if iw > 0 and ih > 0:
                        inter = float(iw * ih)
                        if inter / fa > 0.05:
                            collision_count += 1
                            metrics["findings"].append(
                                {
                                    "code": "FOOTER_COLLISION",
                                    "slide_index": s_idx,
                                    "message": f"Slide {s_idx}: shape '{bn}' overlaps protected footer '{fn}'.",
                                }
                            )

        metrics["editable_text_frames"] = text_frames
        metrics["tables_count"] = tables_count
        metrics["pictures_count"] = pictures_count
        metrics["notes_slides_count"] = notes_count
        metrics["overflow_count"] = overflow_count
        metrics["collision_count"] = collision_count
    except Exception as exc:
        metrics["findings"].append(
            {"code": "PPTX_AUDIT_ERROR", "message": f"{type(exc).__name__}: {exc}"}
        )

    return metrics


def _inspect_png_previews(png_paths: Sequence[Path]) -> Tuple[List[int], List[int]]:
    """Inspect rendered slide PNGs via PIL for blank slides and outer-border clipping."""
    blank_slides: List[int] = []
    clipped_slides: List[int] = []
    if PILImage is None:
        return blank_slides, clipped_slides

    for idx, p in enumerate(png_paths):
        try:
            with PILImage.open(p) as im:
                gray = im.convert("L")
                w, h = gray.size
                if w < 10 or h < 10:
                    continue
                hist = gray.histogram()
                total = float(w * h)
                mean = sum(i * c for i, c in enumerate(hist)) / total
                var = sum(((i - mean) ** 2) * c for i, c in enumerate(hist)) / total
                stddev = math.sqrt(max(0.0, var))
                if stddev < 2.0:
                    blank_slides.append(idx)
                    continue

                # Check extreme 2px outer border for sudden non-background edge clipping
                px = gray.load()
                corners = [px[0, 0], px[w - 1, 0], px[0, h - 1], px[w - 1, h - 1]]
                bg = sorted(corners)[1]
                edge_hits = 0
                edge_total = 0
                for x in range(0, w, 2):
                    for y in (0, 1, h - 2, h - 1):
                        edge_total += 1
                        if abs(int(px[x, y]) - int(bg)) > 35:
                            edge_hits += 1
                for y in range(0, h, 2):
                    for x in (0, 1, w - 2, w - 1):
                        edge_total += 1
                        if abs(int(px[x, y]) - int(bg)) > 35:
                            edge_hits += 1
                if edge_total > 0 and (edge_hits / float(edge_total)) > 0.12:
                    clipped_slides.append(idx)
        except Exception:
            continue
    return blank_slides, clipped_slides


def _run_export_cascade(
    pptx_path: Path,
    preview_dir: Path,
    uncertainties: List[Dict[str, Any]],
    change_records: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Run soffice -> pdftoppm/fitz -> PIL cascade honestly without fabricating missing outputs."""
    soffice_bin = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm_bin = shutil.which("pdftoppm")

    if not soffice_bin:
        uncertainties.append(
            make_uncertainty(
                "MISSING_RENDERER",
                "LibreOffice (soffice/libreoffice) is unavailable; skipped PDF/PNG preview rendering without fabricating outputs.",
                severity="info",
                scope="export",
            )
        )
        return {
            "render_status": "partial_missing_renderer",
            "pdf_path": None,
            "slide_images": [],
            "blank_slides": [],
            "clipped_slides": [],
        }

    preview_dir.mkdir(parents=True, exist_ok=True)
    try:
        proc = subprocess.run(
            [soffice_bin, "--headless", "--convert-to", "pdf", "--outdir", str(preview_dir), str(pptx_path)],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
        combined_log = (proc.stdout or "") + "\n" + (proc.stderr or "")
        for line in combined_log.splitlines():
            low = line.lower()
            if "font" in low or "substitut" in low:
                change_records.append(
                    make_change_record(
                        "renderer_font_log",
                        "libreoffice",
                        line.strip()[:200],
                        "Captured LibreOffice font log during PDF export",
                    )
                )
    except Exception as exc:
        uncertainties.append(
            make_uncertainty(
                "RENDERER_EXEC_FAILED",
                f"LibreOffice conversion failed: {type(exc).__name__}: {exc}",
                severity="warning",
                scope="export",
            )
        )
        return {
            "render_status": "partial_render_failed",
            "pdf_path": None,
            "slide_images": [],
            "blank_slides": [],
            "clipped_slides": [],
        }

    pdf_candidate = preview_dir / f"{pptx_path.stem}.pdf"
    if not pdf_candidate.is_file():
        pdfs = sorted(preview_dir.glob("*.pdf"))
        pdf_candidate = pdfs[0] if pdfs else pdf_candidate

    if not pdf_candidate.is_file():
        uncertainties.append(
            make_uncertainty(
                "PDF_EXPORT_MISSING",
                "LibreOffice completed without producing a PDF file.",
                severity="warning",
                scope="export",
            )
        )
        return {
            "render_status": "partial_render_failed",
            "pdf_path": None,
            "slide_images": [],
            "blank_slides": [],
            "clipped_slides": [],
        }

    png_paths: List[Path] = []
    if pdftoppm_bin:
        try:
            prefix = preview_dir / "raw_slide"
            subprocess.run(
                [pdftoppm_bin, "-png", "-r", "150", str(pdf_candidate), str(prefix)],
                capture_output=True,
                text=True,
                timeout=120,
                check=False,
            )
            raw_pngs = sorted(preview_dir.glob("raw_slide-*.png"))
            for idx, rp in enumerate(raw_pngs, start=1):
                norm_p = preview_dir / f"slide_{idx:02d}.png"
                rp.replace(norm_p)
                png_paths.append(norm_p)
        except Exception as exc:
            uncertainties.append(
                make_uncertainty(
                    "PNG_EXPORT_FAILED",
                    f"pdftoppm failed: {type(exc).__name__}: {exc}",
                    severity="warning",
                    scope="export",
                )
            )
    elif fitz is not None:
        try:
            doc = fitz.open(str(pdf_candidate))
            mat = fitz.Matrix(150.0 / 72.0, 150.0 / 72.0)
            for idx, page in enumerate(doc, start=1):
                pix = page.get_pixmap(matrix=mat)
                out_png = preview_dir / f"slide_{idx:02d}.png"
                pix.save(str(out_png))
                png_paths.append(out_png)
            doc.close()
        except Exception as exc:
            uncertainties.append(
                make_uncertainty(
                    "PNG_EXPORT_FAILED",
                    f"PyMuPDF PNG render failed: {type(exc).__name__}: {exc}",
                    severity="warning",
                    scope="export",
                )
            )
    else:
        uncertainties.append(
            make_uncertainty(
                "MISSING_RENDERER",
                "PDF exported, but neither pdftoppm nor PyMuPDF (fitz) is available for PNG slide previews.",
                severity="info",
                scope="export",
            )
        )
        return {
            "render_status": "partial_missing_renderer",
            "pdf_path": str(pdf_candidate),
            "slide_images": [],
            "blank_slides": [],
            "clipped_slides": [],
        }

    blank_slides, clipped_slides = _inspect_png_previews(png_paths)
    if blank_slides:
        uncertainties.append(
            make_uncertainty(
                "BLANK_RENDERED_SLIDES",
                f"Detected low-variance/blank rendered slide indices: {blank_slides}",
                severity="warning",
                scope="export",
            )
        )
    if clipped_slides:
        uncertainties.append(
            make_uncertainty(
                "EDGE_CLIPPING_SUSPECTED",
                f"Detected non-background pixels touching outer 2px border on slides: {clipped_slides}",
                severity="warning",
                scope="export",
            )
        )

    return {
        "render_status": "rendered" if png_paths else "partial_missing_renderer",
        "pdf_path": str(pdf_candidate),
        "slide_images": [str(p) for p in png_paths],
        "blank_slides": blank_slides,
        "clipped_slides": clipped_slides,
    }


def _build_evidence_and_notes_summary(
    plan: Dict[str, Any],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    evidence_map: List[Dict[str, Any]] = []
    notes_summary: List[Dict[str, Any]] = []

    slides = plan.get("slides", []) if isinstance(plan.get("slides"), list) else []
    for idx, slide in enumerate(slides):
        if not isinstance(slide, dict) or slide.get("action") == "delete":
            continue
        s_idx = slide.get("slide_index") if isinstance(slide.get("slide_index"), int) else idx
        role = str(slide.get("role") or "other")
        headline = str(slide.get("assertion_headline") or "")
        ev_list = slide.get("evidence") if isinstance(slide.get("evidence"), list) else []

        cited_figs: List[str] = []
        cited_tbls: List[str] = []
        for ev in ev_list:
            if isinstance(ev, dict):
                if ev.get("figure_id"):
                    nf = normalize_ref_id(str(ev["figure_id"]))
                    if nf and nf not in cited_figs:
                        cited_figs.append(nf)
                if ev.get("table_id"):
                    nt = normalize_ref_id(str(ev["table_id"]))
                    if nt and nt not in cited_tbls:
                        cited_tbls.append(nt)
        for vis in slide.get("visuals", []) or []:
            if isinstance(vis, dict) and vis.get("figure_id"):
                nf = normalize_ref_id(str(vis["figure_id"]))
                if nf and nf not in cited_figs:
                    cited_figs.append(nf)
        for tbl in slide.get("tables", []) or []:
            if isinstance(tbl, dict) and tbl.get("table_id"):
                nt = normalize_ref_id(str(tbl["table_id"]))
                if nt and nt not in cited_tbls:
                    cited_tbls.append(nt)

        evidence_map.append(
            {
                "slide_index": s_idx,
                "role": role,
                "assertion_headline": headline,
                "evidence": ev_list,
                "cited_figures": cited_figs,
                "cited_tables": cited_tbls,
            }
        )

        # Notes summary
        bullets_txt: List[str] = []
        for b in slide.get("bullets", []) or []:
            if isinstance(b, str):
                bullets_txt.append(b)
            elif isinstance(b, dict):
                bullets_txt.append(f"{b.get('bold_prefix') or ''} {b.get('text') or ''}".strip())
        visible = " ".join([headline, str(slide.get("subtitle") or ""), *bullets_txt]).strip()

        notes = slide.get("speaker_notes")
        notes_parts: List[str] = []
        if isinstance(notes, dict):
            for k in ("transition", "emphasis_or_conditions", "qa_backup"):
                if notes.get(k):
                    notes_parts.append(str(notes[k]))
            tp = notes.get("talking_points")
            if isinstance(tp, list):
                notes_parts.extend(str(x) for x in tp if x)
            elif isinstance(tp, str) and tp:
                notes_parts.append(tp)
        notes_txt = " ".join(notes_parts).strip()

        has_notes = bool(notes_txt)
        jac = round(jaccard_similarity(visible, notes_txt), 4) if has_notes else None
        ng4 = round(ngram_overlap_ratio(visible, notes_txt, n=4), 4) if has_notes else None

        notes_summary.append(
            {
                "slide_index": s_idx,
                "has_notes": has_notes,
                "jaccard_with_slide": jac,
                "ngram4_overlap_with_slide": ng4,
            }
        )

    return evidence_map, notes_summary


def run_init_partial(
    preflight_path: Optional[str],
    paper_evidence_path: Optional[str],
    output_dir: Path,
    out_result: Path,
) -> int:
    output_dir.mkdir(parents=True, exist_ok=True)
    preflight = _safe_read_optional(preflight_path)
    paper_evidence = _safe_read_optional(paper_evidence_path)

    case_id = str(preflight.get("case_id") or "unknown_case")
    sources = _build_sources(preflight, paper_evidence)

    uncertainties: List[Any] = []
    for src_u in preflight.get("uncertainty", []) or []:
        uncertainties.append(src_u)
    for src_u in paper_evidence.get("uncertainty", []) or []:
        uncertainties.append(src_u)
    uncertainties.append(
        make_uncertainty(
            "INITIAL_CHECKPOINT",
            "initial_checkpoint_before_deck_generation",
            severity="info",
            scope="global",
        )
    )

    result: Dict[str, Any] = {
        "schema_version": "1.0.0",
        "case_id": case_id,
        "status": "partial",
        "pptx_path": None,
        "deliverables": {
            "pptx_path": None,
            "pdf_path": None,
            "slide_images": [],
        },
        "sources": sources,
        "evidence_map": [],
        "speaker_notes_summary": [],
        "validation_summary": {
            "valid": False,
            "error_count": 0,
            "warning_count": 0,
            "issues": [],
        },
        "audit_metrics": {
            "pptx_valid_archive": False,
            "slide_count": 0,
            "file_size_bytes": 0,
            "overflow_count": 0,
            "collision_count": 0,
            "render_status": "not_started",
        },
        "rendered_previews": {
            "render_status": "not_started",
            "pdf_path": None,
            "slide_images": [],
            "blank_slides": [],
            "clipped_slides": [],
        },
        "change_records": [],
        "uncertainty": _dedupe_uncertainties(uncertainties),
    }

    _apply_output_contract_meta(result, preflight, None, None)
    write_json(out_result, result)
    return 0


def run_full_audit(
    pptx_arg: Optional[str],
    plan_arg: Optional[str],
    plan_val_arg: Optional[str],
    paper_ev_arg: Optional[str],
    preflight_arg: Optional[str],
    build_rep_arg: Optional[str],
    output_dir: Path,
    out_result: Path,
) -> int:
    output_dir.mkdir(parents=True, exist_ok=True)
    preflight = _safe_read_optional(preflight_arg)
    paper_evidence = _safe_read_optional(paper_ev_arg)
    plan = _safe_read_optional(plan_arg)
    plan_val = _safe_read_optional(plan_val_arg)
    build_report = _safe_read_optional(build_rep_arg)

    case_id = str(
        preflight.get("case_id")
        or (plan.get("deck_meta") or {}).get("case_id")
        or "unknown_case"
    )
    sources = _build_sources(preflight, paper_evidence)
    evidence_map, notes_summary = _build_evidence_and_notes_summary(plan)

    change_records: List[Dict[str, Any]] = []
    for rec in build_report.get("change_records", []) or []:
        if isinstance(rec, dict):
            change_records.append(rec)

    merged_unc: List[Any] = []
    for src in (preflight, paper_evidence, plan_val, build_report):
        for u in src.get("uncertainty", []) or []:
            merged_unc.append(u)
    for gu in plan.get("global_uncertainty", []) or []:
        if isinstance(gu, str) and gu.strip():
            merged_unc.append(make_uncertainty("PLAN_UNCERTAINTY", gu.strip(), severity="warning"))
        elif isinstance(gu, dict):
            merged_unc.append(gu)

    raw_pptx_path = pptx_arg or build_report.get("pptx_path")
    pptx_path = Path(raw_pptx_path) if raw_pptx_path else (output_dir / "presentation.pptx")

    audit_metrics = _audit_pptx_geometry(pptx_path)
    if audit_metrics["pptx_valid_archive"]:
        rendered = _run_export_cascade(
            pptx_path=pptx_path,
            preview_dir=output_dir / "preview",
            uncertainties=merged_unc,
            change_records=change_records,
        )
    else:
        rendered = {
            "render_status": "skipped_no_pptx",
            "pdf_path": None,
            "slide_images": [],
            "blank_slides": [],
            "clipped_slides": [],
        }

    audit_metrics["render_status"] = rendered["render_status"]
    if audit_metrics["overflow_count"] > 0:
        merged_unc.append(
            make_uncertainty(
                "PPTX_GEOMETRIC_OVERFLOW",
                f"Audit detected {audit_metrics['overflow_count']} out-of-bounds shape(s).",
                severity="warning",
                scope="audit",
            )
        )
    if audit_metrics["collision_count"] > 0:
        merged_unc.append(
            make_uncertainty(
                "PPTX_SHAPE_COLLISION",
                f"Audit detected {audit_metrics['collision_count']} inter-shape/footer collision(s).",
                severity="warning",
                scope="audit",
            )
        )

    # Validation summary
    val_sum_raw = plan_val.get("summary") if isinstance(plan_val.get("summary"), dict) else {}
    validation_summary = {
        "valid": bool(plan_val.get("valid", True)) if plan_val else False,
        "error_count": int(val_sum_raw.get("error_count", 0)),
        "warning_count": int(val_sum_raw.get("warning_count", 0)),
        "issues": plan_val.get("issues", []) if isinstance(plan_val.get("issues"), list) else [],
    }

    # Determine honest overall status
    build_partial = build_report.get("status") == "partial"
    docs = paper_evidence.get("documents", []) if isinstance(paper_evidence.get("documents"), list) else []
    no_readable_docs = bool(docs) and not any(
        isinstance(d, dict) and d.get("status") in ("ok", "parsed", "success") for d in docs
    )

    if build_partial:
        status = "partial"
    elif not audit_metrics["pptx_valid_archive"]:
        status = "failed"
    elif no_readable_docs:
        status = "partial"
    else:
        status = "completed"

    actual_pptx_str = str(pptx_path) if audit_metrics["pptx_valid_archive"] else None
    actual_pdf_str = rendered.get("pdf_path")

    result: Dict[str, Any] = {
        "schema_version": "1.0.0",
        "case_id": case_id,
        "status": status,
        "pptx_path": actual_pptx_str,
        "deliverables": {
            "pptx_path": actual_pptx_str,
            "pdf_path": actual_pdf_str,
            "slide_images": rendered.get("slide_images", []),
        },
        "sources": sources,
        "evidence_map": evidence_map,
        "speaker_notes_summary": notes_summary,
        "validation_summary": validation_summary,
        "audit_metrics": audit_metrics,
        "rendered_previews": rendered,
        "change_records": change_records,
        "uncertainty": _dedupe_uncertainties(merged_unc),
    }

    _apply_output_contract_meta(result, preflight, actual_pptx_str, actual_pdf_str)

    contract_errs = _validate_result_contract(result)
    if contract_errs:
        result["uncertainty"].append(
            make_uncertainty(
                "RESULT_CONTRACT_WARNING",
                "; ".join(contract_errs),
                severity="warning",
                scope="global",
            )
        )

    write_json(out_result, result)
    return 0


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Stage 6 PPTX audit, PDF/PNG preview export, and contract-preserving result.json assembly."
    )
    parser.add_argument(
        "--init-partial",
        action="store_true",
        help="Write an immediate partial result.json checkpoint before deck generation.",
    )
    parser.add_argument("--pptx", default=None, help="Path to built .pptx presentation")
    parser.add_argument("--plan", default=None, help="Path to deck_plan.json")
    parser.add_argument("--plan-validation", default=None, help="Path to plan_validation.json")
    parser.add_argument("--paper-evidence", default=None, help="Path to paper_evidence.json")
    parser.add_argument("--preflight", default=None, help="Path to preflight_report.json")
    parser.add_argument("--build-report", default=None, help="Path to build_report.json")
    parser.add_argument("--output-dir", default="/app/output", help="Output directory")
    parser.add_argument("--out-result", default="/app/output/result.json", help="Path to result.json")
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)
    output_dir = Path(args.output_dir)
    out_result = Path(args.out_result)

    if args.init_partial:
        return run_init_partial(
            preflight_path=args.preflight,
            paper_evidence_path=args.paper_evidence,
            output_dir=output_dir,
            out_result=out_result,
        )

    return run_full_audit(
        pptx_arg=args.pptx,
        plan_arg=args.plan,
        plan_val_arg=args.plan_validation,
        paper_ev_arg=args.paper_evidence,
        preflight_arg=args.preflight,
        build_rep_arg=args.build_report,
        output_dir=output_dir,
        out_result=out_result,
    )


if __name__ == "__main__":
    raise SystemExit(main())
