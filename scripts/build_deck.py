#!/usr/bin/env python3
"""Stage 5: Deterministic PPTX Deck Builder & Starting-Deck Adapter.

Creates or adapts editable .pptx presentations from deck_plan.json and
template_spec.json while preserving slide masters, theme colors, footers,
and native PowerPoint tables/notes. Degrades gracefully when python-pptx
is unavailable by writing an honest partial build_report.json.

Python 3.9+ compatible.
"""

from __future__ import annotations

import argparse
import math
import struct
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _common import (  # noqa: E402
    make_change_record,
    make_uncertainty,
    normalize_ref_id,
    read_json,
    write_json,
)

try:
    from pptx import Presentation  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # type: ignore
    from pptx.util import Emu, Inches, Pt  # type: ignore

    PPTX_AVAILABLE = True
except ImportError:
    Presentation = None  # type: ignore
    RGBColor = None  # type: ignore
    MSO_ANCHOR = None  # type: ignore
    PP_ALIGN = None  # type: ignore
    Emu = None  # type: ignore
    Inches = None  # type: ignore
    Pt = None  # type: ignore
    PPTX_AVAILABLE = False

try:
    from PIL import Image as PILImage  # type: ignore
except ImportError:
    PILImage = None  # type: ignore

_LIBREOFFICE_FONT_SUBS: Dict[str, str] = {
    "calibri": "Carlito / Liberation Sans",
    "cambria": "Caladea / Liberation Serif",
    "arial": "Liberation Sans",
    "helvetica": "Liberation Sans",
    "times new roman": "Liberation Serif",
    "georgia": "DejaVu Serif",
    "consolas": "DejaVu Sans Mono",
    "courier new": "Liberation Mono",
    "simsun": "Noto Sans CJK SC",
    "microsoft yahei": "Noto Sans CJK SC",
    "pingfang sc": "Noto Sans CJK SC",
    "dengxian": "Noto Sans CJK SC",
}

_PROTECTED_PH_TYPES: Set[str] = {"FOOTER", "SLIDE_NUMBER", "DATE", "HEADER"}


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


def _parse_hex_rgb(hex_str: Optional[str], default: Tuple[int, int, int]) -> Any:
    if RGBColor is None:
        return default
    raw = str(hex_str or "").strip().lstrip("#")
    if len(raw) == 6:
        try:
            r = int(raw[0:2], 16)
            g = int(raw[2:4], 16)
            b = int(raw[4:6], 16)
            return RGBColor(r, g, b)
        except ValueError:
            pass
    return RGBColor(*default)


def _get_image_dimensions(path: Path) -> Optional[Tuple[int, int]]:
    """Read pixel (width, height) using PIL or pure-stdlib PNG/JPEG header parser."""
    if PILImage is not None:
        try:
            with PILImage.open(path) as im:
                return int(im.width), int(im.height)
        except Exception:
            pass
    try:
        data = path.read_bytes()
        # PNG IHDR
        if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", data[16:24])
            if w > 0 and h > 0:
                return int(w), int(h)
        # JPEG SOF0/SOF2
        if len(data) >= 4 and data[:2] == b"\xff\xd8":
            idx = 2
            while idx + 9 < len(data):
                if data[idx] != 0xFF:
                    idx += 1
                    continue
                marker = data[idx + 1]
                idx += 2
                if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
                    continue
                if idx + 2 > len(data):
                    break
                seg_len = struct.unpack(">H", data[idx : idx + 2])[0]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3) and idx + 7 <= len(data):
                    h, w = struct.unpack(">HH", data[idx + 3 : idx + 7])
                    if w > 0 and h > 0:
                        return int(w), int(h)
                idx += seg_len
    except OSError:
        pass
    return None


def _ph_type_name(shape: Any) -> str:
    try:
        if not shape.is_placeholder:
            return ""
        pt = shape.placeholder_format.type
        name = getattr(pt, "name", None)
        if name:
            return str(name).upper()
        return str(pt).upper()
    except Exception:
        return ""


def _is_protected_meta_shape(shape: Any) -> bool:
    if not getattr(shape, "is_placeholder", False):
        return False
    pt_name = _ph_type_name(shape)
    if any(tok in pt_name for tok in _PROTECTED_PH_TYPES):
        return True
    sname = str(getattr(shape, "name", "") or "").lower()
    if any(tok in sname for tok in ("footer", "slide number", "date placeholder")):
        return True
    return False


def _is_title_shape(shape: Any) -> bool:
    if _is_protected_meta_shape(shape):
        return False
    if getattr(shape, "is_placeholder", False):
        pt = _ph_type_name(shape)
        if "TITLE" in pt and "SUBTITLE" not in pt:
            return True
        try:
            if shape.placeholder_format.idx == 0:
                return True
        except Exception:
            pass
    return False


def _is_subtitle_shape(shape: Any) -> bool:
    if _is_protected_meta_shape(shape):
        return False
    if getattr(shape, "is_placeholder", False):
        return "SUBTITLE" in _ph_type_name(shape)
    return False


def _extract_theme_palette(template_spec: Dict[str, Any]) -> Dict[str, Any]:
    theme = template_spec.get("theme") if isinstance(template_spec.get("theme"), dict) else {}
    colors = theme.get("colors") if isinstance(theme.get("colors"), dict) else {}
    return {
        "accent1": _parse_hex_rgb(colors.get("accent1"), (31, 78, 121)),
        "accent2": _parse_hex_rgb(colors.get("accent2"), (47, 117, 181)),
        "dk1": _parse_hex_rgb(colors.get("dk1"), (30, 41, 59)),
        "lt1": _parse_hex_rgb(colors.get("lt1"), (255, 255, 255)),
        "muted": _parse_hex_rgb(colors.get("dk2"), (71, 85, 105)),
        "major_font": theme.get("major_font"),
        "minor_font": theme.get("minor_font"),
    }


def _audit_fonts(
    template_spec: Dict[str, Any],
    preflight: Dict[str, Any],
    change_records: List[Dict[str, Any]],
) -> Dict[str, Any]:
    fonts_used: Set[str] = set()
    theme = template_spec.get("theme") if isinstance(template_spec.get("theme"), dict) else {}
    for k in ("major_font", "minor_font"):
        val = theme.get(k)
        if isinstance(val, str) and val.strip():
            fonts_used.add(val.strip())
    for lay in template_spec.get("layouts", []) or []:
        if not isinstance(lay, dict):
            continue
        for ph in lay.get("placeholders", []) or []:
            if isinstance(ph, dict):
                fn = ph.get("font_name")
                if isinstance(fn, str) and fn.strip():
                    fonts_used.add(fn.strip())

    font_caps = (
        preflight.get("capabilities", {}).get("fonts", {})
        if isinstance(preflight.get("capabilities"), dict)
        else {}
    )
    fc_available = bool(font_caps.get("available"))
    installed_lower = {str(f).strip().lower() for f in (font_caps.get("families") or []) if f}

    missing_fonts: List[str] = []
    substitutions: List[Dict[str, str]] = []

    for font in sorted(fonts_used):
        low = font.lower()
        if fc_available and low not in installed_lower:
            missing_fonts.append(font)
            sub = _LIBREOFFICE_FONT_SUBS.get(low, "Liberation Sans / system sans fallback")
            substitutions.append({"template_font": font, "anticipated_substitution": sub})
            change_records.append(
                make_change_record(
                    "font_audit",
                    font,
                    f"Font '{font}' not found via fc-list; anticipated LibreOffice substitution: {sub}",
                    "Preserve template XML font while logging cross-platform render substitution risk",
                )
            )
        elif not fc_available:
            sub = _LIBREOFFICE_FONT_SUBS.get(low)
            if sub:
                substitutions.append({"template_font": font, "anticipated_substitution": sub})

    if not fc_available and fonts_used:
        change_records.append(
            make_change_record(
                "font_audit",
                ",".join(sorted(fonts_used)),
                "fc-list unavailable; template fonts preserved without system verification",
                "System font probe unavailable",
            )
        )

    return {
        "fc_list_available": fc_available,
        "template_fonts": sorted(fonts_used),
        "missing_fonts": missing_fonts,
        "anticipated_substitutions": substitutions,
    }


def _resolve_input_deck_paths(
    plan: Dict[str, Any],
    template_spec: Dict[str, Any],
    preflight: Dict[str, Any],
    cli_template: Optional[str],
    cli_starting: Optional[str],
) -> Tuple[str, Optional[Path], Optional[Path]]:
    deck_meta = plan.get("deck_meta") if isinstance(plan.get("deck_meta"), dict) else {}
    constraints = preflight.get("constraints") if isinstance(preflight.get("constraints"), dict) else {}
    mode = str(deck_meta.get("mode") or constraints.get("mode") or "unspecified")

    inputs = preflight.get("inputs") if isinstance(preflight.get("inputs"), dict) else {}

    starting_path: Optional[Path] = None
    if cli_starting and Path(cli_starting).is_file():
        starting_path = Path(cli_starting)
    else:
        for item in inputs.get("starting_decks", []) or []:
            if isinstance(item, dict) and item.get("exists") and item.get("path"):
                p = Path(item["path"])
                if p.is_file():
                    starting_path = p
                    break
        if starting_path is None and mode == "adapt_starting_deck":
            src = template_spec.get("source_path")
            if isinstance(src, str) and Path(src).is_file():
                starting_path = Path(src)

    template_path: Optional[Path] = None
    if cli_template and Path(cli_template).is_file():
        template_path = Path(cli_template)
    else:
        for item in inputs.get("templates", []) or []:
            if isinstance(item, dict) and item.get("exists") and item.get("path"):
                p = Path(item["path"])
                if p.is_file():
                    template_path = p
                    break
        if template_path is None and mode != "adapt_starting_deck":
            src = template_spec.get("source_path")
            if isinstance(src, str) and Path(src).is_file():
                template_path = Path(src)

    return mode, template_path, starting_path


def _delete_slide_by_id(prs: Any, slide_id: int) -> bool:
    sldIdLst = prs.slides._sldIdLst
    for el in list(sldIdLst):
        if getattr(el, "id", None) == slide_id:
            rId = el.rId
            sldIdLst.remove(el)
            prs.part.drop_rel(rId)
            return True
    return False


def _add_slide_safe(prs: Any, layout: Any) -> Any:
    """Add a slide guaranteeing no /ppt/slides/slideN.xml partname collision.

    python-pptx's PresentationPart._next_slide_partname uses len(sldIdLst) + 1,
    which collides with surviving higher-numbered slide parts if slides were
    previously deleted or non-contiguously numbered.
    """
    from pptx.opc.packuri import PackURI  # type: ignore

    existing_partnames: Set[str] = set()
    used_nums: Set[int] = set()
    for part in prs.part.package.iter_parts():
        pname = str(part.partname)
        existing_partnames.add(pname)
        if pname.startswith("/ppt/slides/slide") and pname.endswith(".xml"):
            stem = pname[len("/ppt/slides/slide") : -len(".xml")]
            if stem.isdigit():
                used_nums.add(int(stem))

    new_sl = prs.slides.add_slide(layout)
    cur_pname = str(new_sl.part.partname)
    if cur_pname in existing_partnames:
        next_num = 1
        while next_num in used_nums:
            next_num += 1
        new_sl.part.partname = PackURI(f"/ppt/slides/slide{next_num}.xml")
    return new_sl


def _move_last_slide_to_index(prs: Any, target_pos: int) -> None:
    sldIdLst = prs.slides._sldIdLst
    children = list(sldIdLst)
    if len(children) <= 1:
        return
    last_el = children[-1]
    clamped = max(0, min(target_pos, len(children) - 1))
    if clamped == len(children) - 1:
        return
    sldIdLst.remove(last_el)
    remaining = list(sldIdLst)
    remaining.insert(clamped, last_el)
    for ch in list(sldIdLst):
        sldIdLst.remove(ch)
    for ch in remaining:
        sldIdLst.append(ch)


def _select_layout(prs: Any, slide_spec: Dict[str, Any], template_spec: Dict[str, Any]) -> Any:
    layouts = list(prs.slide_layouts)
    if not layouts:
        raise RuntimeError("Presentation has no slide layouts.")

    req_idx = slide_spec.get("layout_index")
    if isinstance(req_idx, int) and 0 <= req_idx < len(layouts):
        return layouts[req_idx]

    req_name = slide_spec.get("layout_name")
    if isinstance(req_name, str) and req_name.strip():
        low = req_name.strip().lower()
        for lay in layouts:
            if str(getattr(lay, "name", "") or "").strip().lower() == low:
                return lay

    role = str(slide_spec.get("role") or "other")
    recs = template_spec.get("layout_recommendations", {}) if isinstance(template_spec, dict) else {}
    rec_key = "title_slide" if role == "title" else (
        "two_content" if (slide_spec.get("visuals") and slide_spec.get("bullets")) else "single_content"
    )
    rec = recs.get(rec_key) if isinstance(recs, dict) else None
    if isinstance(rec, dict) and isinstance(rec.get("layout_index"), int):
        ridx = rec["layout_index"]
        if 0 <= ridx < len(layouts):
            return layouts[ridx]

    # Heuristic fallback
    if role == "title":
        return layouts[0]
    for lay in layouts:
        lname = str(getattr(lay, "name", "") or "").lower()
        if "content" in lname or "title and" in lname:
            return lay
    return layouts[1] if len(layouts) > 1 else layouts[0]


def _get_existing_font_props(shape: Any) -> Tuple[Optional[str], Optional[float], Any]:
    """Inspect existing font name, size_pt, and color from a text frame without mutating."""
    try:
        tf = shape.text_frame
        for p in tf.paragraphs:
            for r in p.runs:
                fname = r.font.name
                fsize = r.font.size.pt if r.font.size else None
                fcolor = None
                try:
                    if r.font.color and r.font.color.rgb:
                        fcolor = r.font.color.rgb
                except Exception:
                    pass
                if fname or fsize or fcolor:
                    return fname, fsize, fcolor
            if p.font.name or p.font.size:
                return p.font.name, (p.font.size.pt if p.font.size else None), None
    except Exception:
        pass
    return None, None, None


def _estimate_fit_font_size(
    lines: Sequence[str],
    width_emu: int,
    height_emu: int,
    initial_pt: float,
    min_pt: float,
) -> float:
    width_pt = max(60.0, float(width_emu) / 12700.0)
    height_pt = max(24.0, float(height_emu) / 12700.0)
    pt = float(initial_pt)
    while pt > min_pt:
        cpl = max(8, int(width_pt / (pt * 0.56)))
        needed_lines = 0
        for line in lines:
            txt = line.strip()
            needed_lines += max(1, int(math.ceil(len(txt) / float(cpl)))) if txt else 1
        max_lines = max(1, int(height_pt / (pt * 1.32)))
        if needed_lines <= max_lines:
            break
        pt = max(min_pt, pt - 1.0)
    return pt


def _set_title_text(
    shape: Any,
    text: str,
    is_title_slide: bool,
    palette: Dict[str, Any],
    change_records: List[Dict[str, Any]],
    slide_label: str,
) -> None:
    tf = shape.text_frame
    tf.word_wrap = True
    orig_name, orig_pt, orig_rgb = _get_existing_font_props(shape)
    base_pt = orig_pt if (orig_pt and orig_pt >= 18.0) else (32.0 if is_title_slide else 24.0)
    fitted_pt = _estimate_fit_font_size([text], int(shape.width), int(shape.height), base_pt, 18.0)

    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    font_name = orig_name or palette.get("major_font")
    if font_name:
        run.font.name = font_name
    run.font.size = Pt(fitted_pt)
    run.font.bold = True
    if orig_rgb is not None:
        run.font.color.rgb = orig_rgb
    elif not getattr(shape, "is_placeholder", False):
        run.font.color.rgb = palette["dk1"]

    if fitted_pt < base_pt:
        change_records.append(
            make_change_record(
                "font_scale",
                slide_label,
                f"Scaled title font from {base_pt:.1f}pt to {fitted_pt:.1f}pt (floor 18pt)",
                "Prevent headline overflow",
            )
        )


def _set_bullets_text(
    shape: Any,
    bullets: Sequence[Any],
    palette: Dict[str, Any],
    change_records: List[Dict[str, Any]],
    slide_label: str,
) -> None:
    tf = shape.text_frame
    tf.word_wrap = True
    orig_name, orig_pt, orig_rgb = _get_existing_font_props(shape)
    base_pt = orig_pt if (orig_pt and orig_pt >= 11.0) else 15.0

    parsed_bullets: List[Tuple[int, str, str]] = []
    plain_lines: List[str] = []
    for b in bullets:
        if isinstance(b, dict):
            lvl = int(b.get("level") or 0)
            lvl = max(0, min(3, lvl))
            prefix = str(b.get("bold_prefix") or "").strip()
            body_txt = str(b.get("text") or "").strip()
            parsed_bullets.append((lvl, prefix, body_txt))
            plain_lines.append(f"• {prefix} {body_txt}".strip())
        else:
            txt = str(b or "").strip()
            if txt:
                parsed_bullets.append((0, "", txt))
                plain_lines.append(f"• {txt}")

    fitted_pt = _estimate_fit_font_size(plain_lines, int(shape.width), int(shape.height), base_pt, 11.0)

    tf.clear()
    font_name = orig_name or palette.get("minor_font")
    for idx, (lvl, prefix, body_txt) in enumerate(parsed_bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.level = lvl
        p.space_after = Pt(6)
        if prefix:
            r_pre = p.add_run()
            r_pre.text = prefix + (" " if body_txt else "")
            r_pre.font.bold = True
            r_pre.font.size = Pt(fitted_pt)
            if font_name:
                r_pre.font.name = font_name
            if orig_rgb is not None:
                r_pre.font.color.rgb = orig_rgb
            elif not getattr(shape, "is_placeholder", False):
                r_pre.font.color.rgb = palette["dk1"]

        r_body = p.add_run()
        r_body.text = (f"• {body_txt}" if not getattr(shape, "is_placeholder", False) and not prefix else body_txt)
        r_body.font.size = Pt(fitted_pt)
        if font_name:
            r_body.font.name = font_name
        if orig_rgb is not None:
            r_body.font.color.rgb = orig_rgb
        elif not getattr(shape, "is_placeholder", False):
            r_body.font.color.rgb = palette["dk1"]

    if fitted_pt < base_pt:
        change_records.append(
            make_change_record(
                "font_scale",
                slide_label,
                f"Scaled body font from {base_pt:.1f}pt to {fitted_pt:.1f}pt (floor 11pt)",
                "Fit body bullets within placeholder height",
            )
        )


def _set_plain_text(shape: Any, text: str, palette: Dict[str, Any], default_pt: float = 14.0) -> None:
    tf = shape.text_frame
    tf.word_wrap = True
    orig_name, orig_pt, orig_rgb = _get_existing_font_props(shape)
    pt = max(11.0, orig_pt if orig_pt else default_pt)
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    font_name = orig_name or palette.get("minor_font")
    if font_name:
        run.font.name = font_name
    run.font.size = Pt(pt)
    if orig_rgb is not None:
        run.font.color.rgb = orig_rgb
    elif not getattr(shape, "is_placeholder", False):
        run.font.color.rgb = palette["dk1"]


def _format_speaker_notes(notes_obj: Any) -> str:
    if not isinstance(notes_obj, dict):
        return str(notes_obj or "").strip()
    lines: List[str] = []
    tr = str(notes_obj.get("transition") or "").strip()
    if tr:
        lines.append(f"[Transition] {tr}")
    tp = notes_obj.get("talking_points")
    if isinstance(tp, list):
        tp_text = " ".join(str(x).strip() for x in tp if str(x or "").strip())
    else:
        tp_text = str(tp or "").strip()
    if tp_text:
        lines.append(f"[Core Explanation] {tp_text}")
    emp = str(notes_obj.get("emphasis_or_conditions") or "").strip()
    if emp:
        lines.append(f"[Conditions & Caveats] {emp}")
    qa = str(notes_obj.get("qa_backup") or "").strip()
    if qa:
        lines.append(f"[Q&A Backup] {qa}")
    return "\n".join(lines).strip()


def _write_speaker_notes(slide: Any, notes_obj: Any) -> None:
    formatted = _format_speaker_notes(notes_obj)
    if not formatted:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = formatted


def _resolve_asset_path(vis: Dict[str, Any], paper_assets_dir: Optional[Path]) -> Optional[Path]:
    raw = vis.get("asset_path")
    if isinstance(raw, str) and raw.strip():
        p = Path(raw.strip())
        if p.is_file():
            return p
        if paper_assets_dir is not None:
            cand = paper_assets_dir / p.name
            if cand.is_file():
                return cand
    fig_id = vis.get("figure_id")
    if fig_id and paper_assets_dir is not None and paper_assets_dir.is_dir():
        norm = normalize_ref_id(str(fig_id)).replace(":", "_")
        for ext in (".png", ".jpg", ".jpeg"):
            cand = paper_assets_dir / f"{norm}{ext}"
            if cand.is_file():
                return cand
        for f in sorted(paper_assets_dir.iterdir()):
            if f.is_file() and norm in f.stem.lower():
                return f
    return None


def _compute_safe_content_rect(prs: Any, slide: Any) -> Tuple[int, int, int, int]:
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    margin_x = int(slide_w * 0.055)

    title_bottom = int(slide_h * 0.19)
    footer_top = int(slide_h * 0.915)

    for sh in slide.shapes:
        if _is_protected_meta_shape(sh):
            if int(sh.top) > int(slide_h * 0.5):
                footer_top = min(footer_top, int(sh.top))
        elif _is_title_shape(sh):
            title_bottom = max(title_bottom, int(sh.top) + int(sh.height))

    safe_left = margin_x
    safe_right = slide_w - margin_x
    safe_top = max(title_bottom + int(slide_h * 0.02), int(slide_h * 0.21))
    safe_bottom = min(footer_top - int(slide_h * 0.02), int(slide_h * 0.895))

    return (
        safe_left,
        safe_top,
        max(int(Inches(2.0)), safe_right - safe_left),
        max(int(Inches(1.5)), safe_bottom - safe_top),
    )


def _embed_visuals_in_rect(
    slide: Any,
    visuals: Sequence[Dict[str, Any]],
    rect: Tuple[int, int, int, int],
    paper_assets_dir: Optional[Path],
    palette: Dict[str, Any],
    uncertainties: List[Dict[str, Any]],
    slide_index: int,
) -> None:
    if not visuals:
        return
    r_left, r_top, r_w, r_h = rect
    n_vis = len(visuals)
    gutter = int(Inches(0.18))
    slot_w = max(int(Inches(1.5)), (r_w - gutter * max(0, n_vis - 1)) // n_vis)
    caption_h = min(int(Inches(0.45)), max(int(Inches(0.32)), int(r_h * 0.14)))
    gap = int(Inches(0.06))
    img_area_h = max(int(Inches(0.8)), r_h - caption_h - gap)

    for idx, vis in enumerate(visuals):
        if not isinstance(vis, dict):
            continue
        s_left = r_left + idx * (slot_w + gutter)
        asset = _resolve_asset_path(vis, paper_assets_dir)
        fig_label = str(vis.get("figure_id") or f"Figure {idx + 1}")
        cap_raw = str(vis.get("caption") or "").strip()
        src_page = vis.get("source_page")
        if cap_raw:
            cap_text = cap_raw
            if src_page is not None and f"p. {src_page}" not in cap_text and f"p.{src_page}" not in cap_text:
                cap_text = f"{cap_text} | Source: p. {src_page}"
        else:
            cap_text = f"{fig_label}" + (f" | Source: p. {src_page}" if src_page is not None else "")

        if len(cap_text) > 140:
            cap_text = cap_text[:137] + "..."

        draw_top = r_top
        draw_h = img_area_h

        if asset is not None:
            dims = _get_image_dimensions(asset)
            if dims and dims[0] > 0 and dims[1] > 0:
                iw, ih = dims
                scale = min(float(slot_w) / float(iw), float(img_area_h) / float(ih))
                draw_w = max(int(Inches(0.5)), int(iw * scale))
                draw_h = max(int(Inches(0.5)), int(ih * scale))
                draw_left = s_left + max(0, (slot_w - draw_w) // 2)
                draw_top = r_top + max(0, (img_area_h - draw_h) // 2)
                slide.shapes.add_picture(str(asset), draw_left, draw_top, width=draw_w, height=draw_h)
            else:
                slide.shapes.add_picture(str(asset), s_left, r_top, width=slot_w)
                draw_h = img_area_h
        else:
            uncertainties.append(
                make_uncertainty(
                    "FIGURE_ASSET_MISSING",
                    f"Slide {slide_index}: image asset for '{fig_label}' not found; rendered caption callout.",
                    severity="warning",
                    scope="slide",
                    slide_index=slide_index,
                )
            )
            box = slide.shapes.add_textbox(s_left, r_top, slot_w, img_area_h)
            box.text_frame.word_wrap = True
            p = box.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = f"[{fig_label} asset unavailable]\n{cap_text}"
            r.font.size = Pt(12)
            r.font.color.rgb = palette["muted"]

        cap_top = min(r_top + r_h - caption_h, draw_top + draw_h + gap)
        cap_box = slide.shapes.add_textbox(s_left, cap_top, slot_w, caption_h)
        cap_box.text_frame.word_wrap = True
        cp = cap_box.text_frame.paragraphs[0]
        cr = cp.add_run()
        cr.text = cap_text
        cr.font.size = Pt(11)
        cr.font.italic = True
        cr.font.color.rgb = palette["muted"]
        if palette.get("minor_font"):
            cr.font.name = palette["minor_font"]


def _embed_tables_in_rect(
    slide: Any,
    tables: Sequence[Dict[str, Any]],
    rect: Tuple[int, int, int, int],
    palette: Dict[str, Any],
    change_records: List[Dict[str, Any]],
    slide_index: int,
) -> None:
    if not tables:
        return
    tbl_spec = tables[0]
    if not isinstance(tbl_spec, dict):
        return

    headers = [str(h) for h in (tbl_spec.get("headers") or [])]
    rows = [[str(c) for c in r] for r in (tbl_spec.get("rows") or []) if isinstance(r, list)]
    highlight_rows = set(tbl_spec.get("highlight_rows") or [])
    note_txt = str(tbl_spec.get("note") or "").strip()

    n_cols = max([len(headers)] + [len(r) for r in rows] + [1])
    total_rows = len(rows) + (1 if headers else 0)
    if total_rows == 0:
        return

    r_left, r_top, r_w, r_h = rect
    note_h = int(Inches(0.35)) if note_txt else 0
    gap = int(Inches(0.06)) if note_txt else 0
    avail_h = max(int(Inches(1.0)), r_h - note_h - gap)
    desired_row_h = int(Inches(0.42))
    tbl_h = min(avail_h, max(int(Inches(0.9)), total_rows * desired_row_h))

    table_shape = slide.shapes.add_table(total_rows, n_cols, r_left, r_top, r_w, tbl_h)
    table = table_shape.table

    col_w = max(int(Inches(0.6)), r_w // n_cols)
    for c_i in range(n_cols):
        table.columns[c_i].width = col_w

    even_fill = _parse_hex_rgb("F4F6F9", (244, 246, 249))
    hl_fill = _parse_hex_rgb("E6F0FA", (230, 240, 250))

    row_cursor = 0
    if headers:
        for c_i in range(n_cols):
            cell = table.cell(0, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = palette["accent1"]
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_i > 0 else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = headers[c_i] if c_i < len(headers) else ""
            run.font.bold = True
            run.font.size = Pt(11.5)
            run.font.color.rgb = palette["lt1"]
            if palette.get("minor_font"):
                run.font.name = palette["minor_font"]
        row_cursor = 1

    for r_idx, row_vals in enumerate(rows):
        t_row = row_cursor + r_idx
        is_hl = r_idx in highlight_rows
        for c_i in range(n_cols):
            cell = table.cell(t_row, c_i)
            cell.fill.solid()
            if is_hl:
                cell.fill.fore_color.rgb = hl_fill
            elif r_idx % 2 == 1:
                cell.fill.fore_color.rgb = even_fill
            else:
                cell.fill.fore_color.rgb = palette["lt1"]
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_i > 0 else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = row_vals[c_i] if c_i < len(row_vals) else ""
            run.font.bold = is_hl
            run.font.size = Pt(11.0)
            run.font.color.rgb = palette["dk1"]
            if palette.get("minor_font"):
                run.font.name = palette["minor_font"]

    if note_txt:
        if len(note_txt) > 150:
            note_txt = note_txt[:147] + "..."
            change_records.append(
                make_change_record(
                    "table_note_truncate",
                    f"slide:{slide_index}",
                    "Truncated long table note to fit safe footer margin",
                    "Prevent footer overlap",
                )
            )
        nbox = slide.shapes.add_textbox(r_left, r_top + tbl_h + gap, r_w, note_h)
        nbox.text_frame.word_wrap = True
        np = nbox.text_frame.paragraphs[0]
        nr = np.add_run()
        nr.text = note_txt
        nr.font.size = Pt(11)
        nr.font.italic = True
        nr.font.color.rgb = palette["muted"]


def _remove_shape_element(shape: Any) -> None:
    try:
        el = shape._element
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
    except Exception:
        pass


def _populate_slide(
    prs: Any,
    slide: Any,
    slide_spec: Dict[str, Any],
    paper_assets_dir: Optional[Path],
    palette: Dict[str, Any],
    change_records: List[Dict[str, Any]],
    uncertainties: List[Dict[str, Any]],
    preserve_unused_placeholders: bool = False,
) -> None:
    slide_idx = slide_spec.get("slide_index", 0)
    slide_label = f"slide:{slide_idx}"
    role = str(slide_spec.get("role") or "other")
    headline = str(slide_spec.get("assertion_headline") or "").strip()
    subtitle = str(slide_spec.get("subtitle") or "").strip()
    bullets = slide_spec.get("bullets") if isinstance(slide_spec.get("bullets"), list) else []
    visuals = slide_spec.get("visuals") if isinstance(slide_spec.get("visuals"), list) else []
    tables = slide_spec.get("tables") if isinstance(slide_spec.get("tables"), list) else []

    is_title_slide = role == "title"

    # 1. Locate placeholders on slide
    title_shape = None
    subtitle_shape = None
    body_placeholders: List[Any] = []
    pic_placeholders: List[Any] = []

    for sh in list(slide.shapes):
        if _is_protected_meta_shape(sh):
            continue
        if _is_title_shape(sh) and title_shape is None:
            title_shape = sh
        elif _is_subtitle_shape(sh) and subtitle_shape is None:
            subtitle_shape = sh
        elif getattr(sh, "is_placeholder", False):
            pt = _ph_type_name(sh)
            if "PICTURE" in pt:
                pic_placeholders.append(sh)
            elif getattr(sh, "has_text_frame", False):
                body_placeholders.append(sh)

    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    margin_x = int(slide_w * 0.055)

    # 2. Title (ALWAYS first created textbox if layout is Blank so shapes[0].has_text_frame holds)
    if title_shape is not None and getattr(title_shape, "has_text_frame", False):
        if headline:
            _set_title_text(title_shape, headline, is_title_slide, palette, change_records, slide_label)
    elif headline:
        t_top = int(slide_h * 0.25) if is_title_slide else int(slide_h * 0.05)
        t_h = int(slide_h * 0.18) if is_title_slide else int(slide_h * 0.13)
        t_box = slide.shapes.add_textbox(margin_x, t_top, slide_w - 2 * margin_x, t_h)
        _set_title_text(t_box, headline, is_title_slide, palette, change_records, slide_label)

    # 3. Title slide subtitle
    if is_title_slide:
        if subtitle:
            if subtitle_shape is not None and getattr(subtitle_shape, "has_text_frame", False):
                _set_plain_text(subtitle_shape, subtitle, palette, default_pt=18.0)
            elif body_placeholders:
                _set_plain_text(body_placeholders[0], subtitle, palette, default_pt=18.0)
            else:
                sbox = slide.shapes.add_textbox(
                    margin_x, int(slide_h * 0.46), slide_w - 2 * margin_x, int(slide_h * 0.16)
                )
                _set_plain_text(sbox, subtitle, palette, default_pt=18.0)
        _write_speaker_notes(slide, slide_spec.get("speaker_notes"))
        return

    # 4. Content slide geometry & partitioning
    safe_left, safe_top, safe_w, safe_h = _compute_safe_content_rect(prs, slide)
    has_bullets = len(bullets) > 0
    has_media = len(visuals) > 0 or len(tables) > 0

    body_placeholders.sort(key=lambda s: int(s.left))

    if has_bullets and has_media:
        # Partition horizontally or vertically depending on media type
        if tables and not visuals and len(bullets) <= 3:
            # Top bullets (32%), bottom table (64%)
            b_h = int(safe_h * 0.30)
            gap = int(Inches(0.14))
            m_top = safe_top + b_h + gap
            m_h = max(int(Inches(1.5)), safe_h - b_h - gap)
            body_rect = (safe_left, safe_top, safe_w, b_h)
            media_rect = (safe_left, m_top, safe_w, m_h)
        else:
            # Left bullets (46%), right media (50%)
            b_w = int(safe_w * 0.46)
            gap = int(safe_w * 0.04)
            m_w = max(int(Inches(2.0)), safe_w - b_w - gap)
            body_rect = (safe_left, safe_top, b_w, safe_h)
            media_rect = (safe_left + b_w + gap, safe_top, m_w, safe_h)

        if body_placeholders:
            target_bp = body_placeholders[0]
            target_bp.left, target_bp.top, target_bp.width, target_bp.height = body_rect
            _set_bullets_text(target_bp, bullets, palette, change_records, slide_label)
            if len(body_placeholders) > 1 and not preserve_unused_placeholders:
                for extra_bp in body_placeholders[1:]:
                    _remove_shape_element(extra_bp)
        else:
            bbox = slide.shapes.add_textbox(*body_rect)
            _set_bullets_text(bbox, bullets, palette, change_records, slide_label)

        if pic_placeholders and visuals and len(visuals) == 1 and not tables:
            pph = pic_placeholders[0]
            media_rect = (int(pph.left), int(pph.top), int(pph.width), int(pph.height))
            if not preserve_unused_placeholders:
                _remove_shape_element(pph)
        elif pic_placeholders and not preserve_unused_placeholders:
            for pph in pic_placeholders:
                _remove_shape_element(pph)

        if visuals and tables:
            v_h = int(media_rect[3] * 0.54)
            gap = int(Inches(0.12))
            _embed_visuals_in_rect(
                slide,
                visuals,
                (media_rect[0], media_rect[1], media_rect[2], v_h),
                paper_assets_dir,
                palette,
                uncertainties,
                int(slide_idx),
            )
            _embed_tables_in_rect(
                slide,
                tables,
                (media_rect[0], media_rect[1] + v_h + gap, media_rect[2], max(int(Inches(1.0)), media_rect[3] - v_h - gap)),
                palette,
                change_records,
                int(slide_idx),
            )
        elif visuals:
            _embed_visuals_in_rect(
                slide, visuals, media_rect, paper_assets_dir, palette, uncertainties, int(slide_idx)
            )
        elif tables:
            _embed_tables_in_rect(
                slide, tables, media_rect, palette, change_records, int(slide_idx)
            )

    elif has_bullets:
        if body_placeholders:
            target_bp = body_placeholders[0]
            _set_bullets_text(target_bp, bullets, palette, change_records, slide_label)
            if not preserve_unused_placeholders:
                for extra_bp in body_placeholders[1:]:
                    _remove_shape_element(extra_bp)
        else:
            bbox = slide.shapes.add_textbox(safe_left, safe_top, safe_w, safe_h)
            _set_bullets_text(bbox, bullets, palette, change_records, slide_label)
        if not preserve_unused_placeholders:
            for pph in pic_placeholders:
                _remove_shape_element(pph)

    elif has_media:
        if not preserve_unused_placeholders:
            for bp in body_placeholders:
                _remove_shape_element(bp)
            for pph in pic_placeholders:
                _remove_shape_element(pph)
        media_rect = (safe_left, safe_top, safe_w, safe_h)
        if visuals and tables:
            v_w = int(safe_w * 0.48)
            gap = int(safe_w * 0.04)
            _embed_visuals_in_rect(
                slide, visuals, (safe_left, safe_top, v_w, safe_h), paper_assets_dir, palette, uncertainties, int(slide_idx)
            )
            _embed_tables_in_rect(
                slide, tables, (safe_left + v_w + gap, safe_top, safe_w - v_w - gap, safe_h), palette, change_records, int(slide_idx)
            )
        elif visuals:
            _embed_visuals_in_rect(
                slide, visuals, media_rect, paper_assets_dir, palette, uncertainties, int(slide_idx)
            )
        elif tables:
            _embed_tables_in_rect(
                slide, tables, media_rect, palette, change_records, int(slide_idx)
            )

    _write_speaker_notes(slide, slide_spec.get("speaker_notes"))


def _apply_shape_edits(
    slide: Any,
    shape_edits: Sequence[Dict[str, Any]],
    palette: Dict[str, Any],
    change_records: List[Dict[str, Any]],
    slide_label: str,
) -> Set[int]:
    """Match shapes by shape_id, shape_name, or ph_idx (supporting non-placeholder text frames)."""
    edited_shape_ids: Set[int] = set()
    for edit in shape_edits:
        if not isinstance(edit, dict):
            continue
        req_id = edit.get("shape_id")
        req_name = edit.get("shape_name")
        req_ph_idx = edit.get("ph_idx")

        target_shape = None
        for sh in slide.shapes:
            if req_id is not None and getattr(sh, "shape_id", None) == req_id:
                target_shape = sh
                break
        if target_shape is None and isinstance(req_name, str) and req_name.strip():
            for sh in slide.shapes:
                if str(getattr(sh, "name", "") or "").strip() == req_name.strip():
                    target_shape = sh
                    break
        if target_shape is None and req_ph_idx is not None:
            for sh in slide.shapes:
                if getattr(sh, "is_placeholder", False):
                    try:
                        if sh.placeholder_format.idx == int(req_ph_idx):
                            target_shape = sh
                            break
                    except Exception:
                        pass

        if target_shape is None or not getattr(target_shape, "has_text_frame", False):
            change_records.append(
                make_change_record(
                    "shape_edit_missed",
                    slide_label,
                    f"Could not match editable text shape (id={req_id}, name={req_name}, ph_idx={req_ph_idx})",
                    "Target shape absent or lacks text_frame",
                )
            )
            continue

        if _is_protected_meta_shape(target_shape) and req_id is None:
            change_records.append(
                make_change_record(
                    "shape_edit_skipped_protected",
                    slide_label,
                    f"Protected footer/meta shape '{getattr(target_shape, 'name', '')}' preserved",
                    "Footer/meta preservation rule",
                )
            )
            continue

        edited_shape_ids.add(int(target_shape.shape_id))
        if edit.get("new_text") is not None:
            _set_plain_text(target_shape, str(edit["new_text"]), palette)
        elif isinstance(edit.get("bullets"), list):
            _set_bullets_text(target_shape, edit["bullets"], palette, change_records, slide_label)

        change_records.append(
            make_change_record(
                "edit_shape",
                f"{slide_label}:{getattr(target_shape, 'name', target_shape.shape_id)}",
                f"Updated shape text via shape_edits",
                "Apply plan shape_edits",
            )
        )
    return edited_shape_ids


def _edit_existing_slide(
    prs: Any,
    slide: Any,
    slide_spec: Dict[str, Any],
    paper_assets_dir: Optional[Path],
    palette: Dict[str, Any],
    change_records: List[Dict[str, Any]],
    uncertainties: List[Dict[str, Any]],
) -> None:
    slide_idx = slide_spec.get("slide_index", 0)
    slide_label = f"slide:{slide_idx}"
    edited_ids: Set[int] = set()

    shape_edits = slide_spec.get("shape_edits")
    if isinstance(shape_edits, list) and shape_edits:
        edited_ids = _apply_shape_edits(slide, shape_edits, palette, change_records, slide_label)

    headline = str(slide_spec.get("assertion_headline") or "").strip()
    subtitle = str(slide_spec.get("subtitle") or "").strip()
    bullets = slide_spec.get("bullets") if isinstance(slide_spec.get("bullets"), list) else []
    visuals = slide_spec.get("visuals") if isinstance(slide_spec.get("visuals"), list) else []
    tables = slide_spec.get("tables") if isinstance(slide_spec.get("tables"), list) else []
    role = str(slide_spec.get("role") or "other")

    # Find title shape (placeholder or topmost non-protected text frame not in edited_ids)
    title_shape = None
    for sh in slide.shapes:
        if _is_title_shape(sh) and getattr(sh, "has_text_frame", False):
            title_shape = sh
            break
    if title_shape is None:
        text_shapes = [
            sh for sh in slide.shapes
            if getattr(sh, "has_text_frame", False)
            and not _is_protected_meta_shape(sh)
            and int(sh.shape_id) not in edited_ids
        ]
        if text_shapes:
            text_shapes.sort(key=lambda s: int(s.top))
            title_shape = text_shapes[0]

    if headline and title_shape is not None and int(title_shape.shape_id) not in edited_ids:
        _set_title_text(title_shape, headline, role == "title", palette, change_records, slide_label)
        edited_ids.add(int(title_shape.shape_id))

    if subtitle:
        sub_shape = None
        for sh in slide.shapes:
            if _is_subtitle_shape(sh) and getattr(sh, "has_text_frame", False):
                sub_shape = sh
                break
        if sub_shape is not None and int(sub_shape.shape_id) not in edited_ids:
            _set_plain_text(sub_shape, subtitle, palette, default_pt=18.0)
            edited_ids.add(int(sub_shape.shape_id))

    if bullets:
        body_candidates = [
            sh for sh in slide.shapes
            if getattr(sh, "has_text_frame", False)
            and not _is_protected_meta_shape(sh)
            and int(sh.shape_id) not in edited_ids
        ]
        if body_candidates:
            # Prefer body/object placeholder, else largest text box
            body_candidates.sort(
                key=lambda s: (
                    0 if getattr(s, "is_placeholder", False) else 1,
                    -(int(s.width) * int(s.height)),
                )
            )
            _set_bullets_text(body_candidates[0], bullets, palette, change_records, slide_label)
            edited_ids.add(int(body_candidates[0].shape_id))

    if visuals or tables:
        safe_left, safe_top, safe_w, safe_h = _compute_safe_content_rect(prs, slide)
        # Place media in right half if text shapes already occupy left half
        media_rect = (safe_left + int(safe_w * 0.50), safe_top, int(safe_w * 0.50), safe_h) if bullets else (safe_left, safe_top, safe_w, safe_h)
        if visuals:
            _embed_visuals_in_rect(
                slide, visuals, media_rect, paper_assets_dir, palette, uncertainties, int(slide_idx)
            )
        if tables:
            _embed_tables_in_rect(
                slide, tables, media_rect, palette, change_records, int(slide_idx)
            )

    _write_speaker_notes(slide, slide_spec.get("speaker_notes"))
    change_records.append(
        make_change_record(
            "edit_slide",
            slide_label,
            f"Edited existing slide (id={slide.slide_id})",
            "Apply plan edit specification",
        )
    )


def build_deck(
    plan: Dict[str, Any],
    template_spec: Dict[str, Any],
    preflight: Dict[str, Any],
    out_pptx: Path,
    report_path: Path,
    cli_template: Optional[str] = None,
    cli_starting: Optional[str] = None,
    paper_assets_dir: Optional[Path] = None,
) -> int:
    change_records: List[Dict[str, Any]] = []
    uncertainties: List[Dict[str, Any]] = []

    font_audit = _audit_fonts(template_spec, preflight, change_records)

    if not PPTX_AVAILABLE:
        uncertainties.append(
            make_uncertainty(
                "MISSING_PYTHON_PPTX",
                "python-pptx library is unavailable; cannot build .pptx deliverable.",
                severity="warning",
                scope="global",
            )
        )
        partial_report = {
            "schema_version": "1.0.0",
            "status": "partial",
            "missing_dependency": "python-pptx",
            "pptx_path": None,
            "slide_count": 0,
            "mode": str((plan.get("deck_meta") or {}).get("mode") or "unspecified"),
            "font_audit": font_audit,
            "change_records": change_records,
            "uncertainty": uncertainties,
        }
        write_json(report_path, partial_report)
        return 0

    mode, template_path, starting_path = _resolve_input_deck_paths(
        plan, template_spec, preflight, cli_template, cli_starting
    )

    source_used: Optional[str] = None
    if mode == "adapt_starting_deck" and starting_path is not None:
        prs = Presentation(str(starting_path))
        source_used = str(starting_path)
        change_records.append(
            make_change_record(
                "deck_load",
                str(starting_path),
                f"Loaded starting deck with {len(prs.slides)} slide(s)",
                "adapt_starting_deck mode",
            )
        )
    elif template_path is not None:
        prs = Presentation(str(template_path))
        source_used = str(template_path)
        change_records.append(
            make_change_record(
                "deck_load",
                str(template_path),
                f"Loaded template with {len(prs.slide_layouts)} layout(s)",
                f"{mode} mode",
            )
        )
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        change_records.append(
            make_change_record(
                "deck_init",
                "presentation",
                "Initialized clean 16:9 presentation without external template",
                "No template or starting deck provided",
            )
        )

    palette = _extract_theme_palette(template_spec)
    slides_plan = [s for s in (plan.get("slides") or []) if isinstance(s, dict)]

    # Warn if template_spec flagged insufficient_placeholders
    for w in template_spec.get("warnings", []) or []:
        if "insufficient" in str(w).lower():
            uncertainties.append(
                make_uncertainty(
                    "INSUFFICIENT_TEMPLATE_PLACEHOLDERS",
                    str(w),
                    severity="warning",
                    scope="global",
                )
            )

    if mode == "adapt_starting_deck" and starting_path is not None:
        # Immutable snapshot of original slides
        orig_slides = list(prs.slides)
        orig_by_idx = {i: sl for i, sl in enumerate(orig_slides)}
        orig_by_id = {sl.slide_id: sl for sl in orig_slides}

        def _resolve_orig(spec: Dict[str, Any]) -> Tuple[Optional[Any], Optional[int]]:
            tid = spec.get("target_slide_id")
            if tid is not None:
                try:
                    tid_int = int(tid)
                    if tid_int in orig_by_id:
                        sl = orig_by_id[tid_int]
                        return sl, orig_slides.index(sl)
                except (TypeError, ValueError):
                    pass
            tidx = spec.get("target_slide_index")
            if isinstance(tidx, int) and tidx in orig_by_idx:
                return orig_by_idx[tidx], tidx
            sidx = spec.get("slide_index")
            if isinstance(sidx, int) and sidx in orig_by_idx:
                return orig_by_idx[sidx], sidx
            return None, None

        # 1) EDIT & KEEP (operating on immutable original slide references)
        delete_ids: Set[int] = set()
        plan_slots: List[Tuple[str, Any]] = []

        sorted_plan = sorted(
            slides_plan,
            key=lambda s: s.get("slide_index") if isinstance(s.get("slide_index"), int) else 0,
        )

        for spec in sorted_plan:
            action = str(spec.get("action") or "create")
            if action in ("insert", "create"):
                plan_slots.append(("insert", spec))
                continue

            orig_sl, orig_idx = _resolve_orig(spec)
            if orig_sl is None:
                uncertainties.append(
                    make_uncertainty(
                        "ADAPT_TARGET_NOT_FOUND",
                        f"Could not resolve original slide for action='{action}' (slide_index={spec.get('slide_index')}, target_slide_index={spec.get('target_slide_index')}).",
                        severity="warning",
                        scope="slide",
                        slide_index=spec.get("slide_index"),
                    )
                )
                continue

            sid = int(orig_sl.slide_id)
            if action == "delete":
                delete_ids.add(sid)
            elif action == "keep":
                plan_slots.append(("orig", sid))
                if spec.get("speaker_notes"):
                    _write_speaker_notes(orig_sl, spec.get("speaker_notes"))
                change_records.append(
                    make_change_record(
                        "keep_slide",
                        f"slide:{spec.get('slide_index')}",
                        f"Preserved original slide {orig_idx} (id={sid})",
                        "Plan action=keep",
                    )
                )
            elif action in ("edit", "reorder"):
                plan_slots.append(("orig", sid))
                if action == "edit":
                    _edit_existing_slide(
                        prs, orig_sl, spec, paper_assets_dir, palette, change_records, uncertainties
                    )

        # 2) INSERT new slides BEFORE deleting old slides (plus safe partname allocation)
        #    so python-pptx never reuses a surviving slide partname.
        final_ordered_ids: List[int] = []
        seen_ids: Set[int] = set()
        for slot_kind, payload in plan_slots:
            if slot_kind == "orig":
                sid = int(payload)
                if sid not in delete_ids and sid not in seen_ids:
                    final_ordered_ids.append(sid)
                    seen_ids.add(sid)
            else:
                spec = payload
                layout = _select_layout(prs, spec, template_spec)
                new_sl = _add_slide_safe(prs, layout)
                _populate_slide(
                    prs,
                    new_sl,
                    spec,
                    paper_assets_dir,
                    palette,
                    change_records,
                    uncertainties,
                    preserve_unused_placeholders=False,
                )
                new_sid = int(new_sl.slide_id)
                final_ordered_ids.append(new_sid)
                seen_ids.add(new_sid)
                change_records.append(
                    make_change_record(
                        "insert_slide",
                        f"slide:{spec.get('slide_index')}",
                        f"Inserted new slide (id={new_sid}) using layout '{getattr(layout, 'name', '')}'",
                        "Plan action=insert",
                    )
                )

        # Preserve any unmentioned surviving original slides after planned slots
        sldIdLst = prs.slides._sldIdLst
        for el in list(sldIdLst):
            if el.id not in delete_ids and el.id not in seen_ids:
                final_ordered_ids.append(el.id)
                seen_ids.add(el.id)

        # 3) REORDER surviving + inserted slides via _sldIdLst (keeping delete_ids at tail before deletion)
        current_els = {el.id: el for el in list(sldIdLst)}
        target_els_order = [sid for sid in final_ordered_ids if sid in current_els] + [
            el.id for el in list(sldIdLst) if el.id in delete_ids
        ]
        old_order = [el.id for el in list(sldIdLst)]
        if target_els_order != old_order:
            for ch in list(sldIdLst):
                sldIdLst.remove(ch)
            for sid in target_els_order:
                sldIdLst.append(current_els[sid])
            change_records.append(
                make_change_record(
                    "reorder_slides",
                    "presentation",
                    f"Reordered slides to {final_ordered_ids}",
                    "Plan slide_index ordering",
                )
            )

        # 4) DELETE dropped slides cleanly (XML + drop_rel)
        for sid in sorted(delete_ids):
            if _delete_slide_by_id(prs, sid):
                change_records.append(
                    make_change_record(
                        "delete_slide",
                        f"slide_id:{sid}",
                        f"Removed slide_id={sid} and dropped relationship",
                        "Plan action=delete",
                    )
                )
    else:
        # create_from_template / unspecified: remove pre-existing demo slides if any
        if len(prs.slides) > 0:
            existing_ids = [el.id for el in list(prs.slides._sldIdLst)]
            for sid in existing_ids:
                _delete_slide_by_id(prs, sid)
            change_records.append(
                make_change_record(
                    "clear_template_sample_slides",
                    "presentation",
                    f"Cleared {len(existing_ids)} pre-existing template slide(s)",
                    "Build clean deck from template masters/layouts",
                )
            )

        sorted_plan = sorted(
            [s for s in slides_plan if s.get("action") != "delete"],
            key=lambda s: s.get("slide_index") if isinstance(s.get("slide_index"), int) else 0,
        )
        for spec in sorted_plan:
            layout = _select_layout(prs, spec, template_spec)
            new_sl = _add_slide_safe(prs, layout)
            _populate_slide(
                prs,
                new_sl,
                spec,
                paper_assets_dir,
                palette,
                change_records,
                uncertainties,
                preserve_unused_placeholders=False,
            )
            change_records.append(
                make_change_record(
                    "create_slide",
                    f"slide:{spec.get('slide_index')}",
                    f"Created slide ({spec.get('role')}) using layout '{getattr(layout, 'name', '')}'",
                    "Build from deck_plan.json",
                )
            )

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    report = {
        "schema_version": "1.0.0",
        "status": "ok",
        "missing_dependency": None,
        "mode": mode,
        "source_deck_used": source_used,
        "pptx_path": str(out_pptx),
        "slide_count": len(prs.slides),
        "font_audit": font_audit,
        "change_records": change_records,
        "uncertainty": uncertainties,
    }
    write_json(report_path, report)
    return 0


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Stage 5 deterministic PPTX builder & starting-deck adapter."
    )
    parser.add_argument("--plan", required=True, help="Path to deck_plan.json")
    parser.add_argument("--template-spec", default=None, help="Path to template_spec.json")
    parser.add_argument("--template", default=None, help="Optional template .pptx path")
    parser.add_argument("--starting-deck", default=None, help="Optional starting deck .pptx path")
    parser.add_argument("--paper-assets", default=None, help="Directory containing cropped figure assets")
    parser.add_argument("--preflight", default=None, help="Path to preflight_report.json")
    parser.add_argument(
        "--out",
        default="/app/output/presentation.pptx",
        help="Output .pptx path",
    )
    parser.add_argument(
        "--report",
        default="/app/work/build_report.json",
        help="Output build_report.json path",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    plan = read_json(args.plan)
    if not isinstance(plan, dict):
        plan = {}
    template_spec = _safe_read_optional(args.template_spec)
    preflight = _safe_read_optional(args.preflight)
    paper_assets_dir = Path(args.paper_assets) if args.paper_assets else None

    return build_deck(
        plan=plan,
        template_spec=template_spec,
        preflight=preflight,
        out_pptx=Path(args.out),
        report_path=Path(args.report),
        cli_template=args.template,
        cli_starting=args.starting_deck,
        paper_assets_dir=paper_assets_dir,
    )


if __name__ == "__main__":
    raise SystemExit(main())
