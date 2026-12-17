#!/usr/bin/env python3
"""Stage 2b: PPTX Template & Starting-Deck Inspector.

Extracts slide geometry, theme palette & fonts, masters, layouts, placeholders
(with character capacity estimates), existing slides (including non-placeholder
text shapes and protected footer/page-number metadata), semantic layout
recommendations, and insufficient_placeholders warnings into template_spec.json.

Dual engine: uses python-pptx when available, with a full pure-stdlib
zipfile + xml.etree.ElementTree fallback. Python 3.9+ compatible.
"""

from __future__ import annotations

import argparse
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _common import (  # noqa: E402
    make_layout_record,
    make_placeholder_record,
    probe_python_modules,
    read_json,
    write_json,
)

# OOXML Namespaces
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

NS = {"p": NS_P, "a": NS_A, "r": NS_R, "rel": NS_REL}

DEFAULT_SLIDE_WIDTH_EMU = 12192000   # 13.333 in (16:9)
DEFAULT_SLIDE_HEIGHT_EMU = 6858000   # 7.500 in (16:9)

_PH_TYPE_MAP: Dict[str, str] = {
    "title": "TITLE",
    "ctrTitle": "CENTER_TITLE",
    "subTitle": "SUBTITLE",
    "body": "BODY",
    "obj": "OBJECT",
    "pic": "PICTURE",
    "tbl": "TABLE",
    "chart": "CHART",
    "dgm": "ORG_CHART",
    "media": "MEDIA_CLIP",
    "clipArt": "BITMAP",
    "ftr": "FOOTER",
    "sldNum": "SLIDE_NUMBER",
    "dt": "DATE",
    "hdr": "HEADER",
    "sldImg": "SLIDE_IMAGE",
}

_META_PH_TYPES = {"FOOTER", "SLIDE_NUMBER", "DATE", "HEADER"}
_TITLE_PH_TYPES = {"TITLE", "CENTER_TITLE"}
_CONTENT_PH_TYPES = {"BODY", "OBJECT", "PICTURE", "TABLE", "CHART"}


def _normalize_ph_type(raw_type: Optional[str]) -> str:
    if not raw_type:
        return "OBJECT"
    key = str(raw_type).strip()
    if key in _PH_TYPE_MAP:
        return _PH_TYPE_MAP[key]
    upper = key.upper()
    if "CENTER_TITLE" in upper or upper == "CTRTITLE":
        return "CENTER_TITLE"
    if "SUBTITLE" in upper:
        return "SUBTITLE"
    if "TITLE" in upper:
        return "TITLE"
    if "SLIDE_NUMBER" in upper or upper == "SLDNUM":
        return "SLIDE_NUMBER"
    if "FOOTER" in upper or upper == "FTR":
        return "FOOTER"
    if "DATE" in upper or upper == "DT":
        return "DATE"
    if "PICTURE" in upper or upper == "PIC":
        return "PICTURE"
    if "TABLE" in upper or upper == "TBL":
        return "TABLE"
    if "BODY" in upper:
        return "BODY"
    if "OBJECT" in upper or upper == "OBJ":
        return "OBJECT"
    if "CHART" in upper:
        return "CHART"
    return upper


def _compute_aspect_ratio(width_emu: int, height_emu: int) -> str:
    if width_emu <= 0 or height_emu <= 0:
        return "16:9"
    ratio = width_emu / float(height_emu)
    if abs(ratio - (16.0 / 9.0)) < 0.04:
        return "16:9"
    if abs(ratio - (4.0 / 3.0)) < 0.04:
        return "4:3"
    if abs(ratio - (16.0 / 10.0)) < 0.04:
        return "16:10"
    g = math.gcd(width_emu, height_emu)
    if g > 0:
        w = width_emu // g
        h = height_emu // g
        if w <= 32 and h <= 32:
            return f"{w}:{h}"
    return f"{ratio:.2f}:1"


def _is_protected_meta_shape(
    is_placeholder: bool,
    ph_type: Optional[str],
    ph_idx: Optional[int],
    shape_name: str,
    bbox_emu: Optional[Sequence[int]],
    slide_height_emu: int,
) -> bool:
    if is_placeholder:
        if ph_type and ph_type in _META_PH_TYPES:
            return True
        if ph_idx in (10, 11, 12) and (ph_type not in _TITLE_PH_TYPES):
            return True
    low_name = (shape_name or "").lower()
    if any(
        tok in low_name
        for tok in ("footer", "slide number", "date placeholder", "页脚", "页码", "日期占位符")
    ):
        if bbox_emu and len(bbox_emu) >= 2 and slide_height_emu > 0:
            if bbox_emu[1] >= slide_height_emu * 0.78 or bbox_emu[1] <= slide_height_emu * 0.12:
                return True
        elif is_placeholder:
            return True
    return False


# ---------------------------------------------------------------------------
# Theme XML Parsing (Shared by both python-pptx and stdlib engines)
# ---------------------------------------------------------------------------


def _parse_theme_xml_bytes(xml_bytes: bytes) -> Dict[str, Any]:
    colors: Dict[str, str] = {}
    major_font: Optional[str] = None
    minor_font: Optional[str] = None

    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return {"colors": colors, "major_font": major_font, "minor_font": minor_font}

    clr_scheme = root.find(".//a:clrScheme", NS)
    if clr_scheme is not None:
        for child in list(clr_scheme):
            tag = child.tag.split("}")[-1]
            srgb = child.find("a:srgbClr", NS)
            sys_clr = child.find("a:sysClr", NS)
            if srgb is not None and srgb.attrib.get("val"):
                colors[tag] = "#" + srgb.attrib["val"].upper()
            elif sys_clr is not None and sys_clr.attrib.get("lastClr"):
                colors[tag] = "#" + sys_clr.attrib["lastClr"].upper()

    font_scheme = root.find(".//a:fontScheme", NS)
    if font_scheme is not None:
        maj_latin = font_scheme.find("a:majorFont/a:latin", NS)
        maj_ea = font_scheme.find("a:majorFont/a:ea", NS)
        if maj_latin is not None and maj_latin.attrib.get("typeface"):
            major_font = maj_latin.attrib["typeface"]
        elif maj_ea is not None and maj_ea.attrib.get("typeface"):
            major_font = maj_ea.attrib["typeface"]

        min_latin = font_scheme.find("a:minorFont/a:latin", NS)
        min_ea = font_scheme.find("a:minorFont/a:ea", NS)
        if min_latin is not None and min_latin.attrib.get("typeface"):
            minor_font = min_latin.attrib["typeface"]
        elif min_ea is not None and min_ea.attrib.get("typeface"):
            minor_font = min_ea.attrib["typeface"]

    return {
        "colors": colors,
        "major_font": major_font,
        "minor_font": minor_font,
    }


def _resolve_theme_font_alias(
    typeface: Optional[str], theme: Dict[str, Any]
) -> Optional[str]:
    if not typeface:
        return None
    if typeface.startswith("+mj"):
        return theme.get("major_font") or typeface
    if typeface.startswith("+mn"):
        return theme.get("minor_font") or typeface
    return typeface


def _default_font_size_for_ph(ph_type: str) -> float:
    if ph_type == "CENTER_TITLE":
        return 44.0
    if ph_type == "TITLE":
        return 28.0
    if ph_type == "SUBTITLE":
        return 20.0
    if ph_type in _META_PH_TYPES:
        return 12.0
    return 18.0


# ---------------------------------------------------------------------------
# Pure-Stdlib ZIP + XML Inspection Engine
# ---------------------------------------------------------------------------


def _resolve_zip_target(base_part: str, target: str) -> str:
    """Resolve OOXML relative relationship target inside a ZIP archive."""
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = Path(base_part).parent
    joined = (base_dir / target).as_posix()
    # Normalize '..' segments manually on POSIX path
    parts: List[str] = []
    for seg in joined.split("/"):
        if not seg or seg == ".":
            continue
        if seg == "..":
            if parts:
                parts.pop()
        else:
            parts.append(seg)
    return "/".join(parts)


def _read_rels(zf: zipfile.ZipFile, part_path: str) -> Dict[str, Tuple[str, str]]:
    """Return {rId: (rel_type, resolved_target_path)} for a part's .rels file."""
    p = Path(part_path)
    rels_path = f"{p.parent.as_posix()}/_rels/{p.name}.rels"
    if rels_path.startswith("./"):
        rels_path = rels_path[2:]
    if rels_path not in zf.namelist():
        return {}
    out: Dict[str, Tuple[str, str]] = {}
    root = ET.fromstring(zf.read(rels_path))
    for rel in root.findall("rel:Relationship", NS):
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        if rid and target:
            out[rid] = (rtype, _resolve_zip_target(part_path, target))
    return out


def _extract_xfrm(sp_elem: ET.Element) -> Optional[Tuple[int, int, int, int]]:
    xfrm = sp_elem.find("p:spPr/a:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        x = int(off.attrib.get("x", "0"))
        y = int(off.attrib.get("y", "0"))
        cx = int(ext.attrib.get("cx", "0"))
        cy = int(ext.attrib.get("cy", "0"))
        return x, y, cx, cy
    except ValueError:
        return None


def _extract_font_from_txbody(
    sp_elem: ET.Element, theme: Dict[str, Any]
) -> Tuple[Optional[str], Optional[float]]:
    font_name: Optional[str] = None
    font_size_pt: Optional[float] = None

    # Candidate rPr elements ordered by specificity
    rpr_candidates = [
        sp_elem.find("p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr", NS),
        sp_elem.find("p:txBody/a:p/a:pPr/a:defRPr", NS),
        sp_elem.find("p:txBody/a:p/a:r/a:rPr", NS),
    ]
    for rpr in rpr_candidates:
        if rpr is None:
            continue
        if font_size_pt is None and "sz" in rpr.attrib:
            try:
                font_size_pt = round(int(rpr.attrib["sz"]) / 100.0, 2)
            except ValueError:
                pass
        if font_name is None:
            latin = rpr.find("a:latin", NS)
            ea = rpr.find("a:ea", NS)
            if latin is not None and latin.attrib.get("typeface"):
                font_name = _resolve_theme_font_alias(latin.attrib["typeface"], theme)
            elif ea is not None and ea.attrib.get("typeface"):
                font_name = _resolve_theme_font_alias(ea.attrib["typeface"], theme)
        if font_name is not None and font_size_pt is not None:
            break
    return font_name, font_size_pt


def _extract_master_txstyle(
    master_root: ET.Element, ph_type: str, theme: Dict[str, Any]
) -> Tuple[Optional[str], Optional[float]]:
    if ph_type in _TITLE_PH_TYPES:
        style_tag = "p:txStyles/p:titleStyle"
    elif ph_type in _META_PH_TYPES:
        style_tag = "p:txStyles/p:otherStyle"
    else:
        style_tag = "p:txStyles/p:bodyStyle"
    rpr = master_root.find(f"{style_tag}/a:lvl1pPr/a:defRPr", NS)
    if rpr is None:
        return None, None
    sz: Optional[float] = None
    fname: Optional[str] = None
    if "sz" in rpr.attrib:
        try:
            sz = round(int(rpr.attrib["sz"]) / 100.0, 2)
        except ValueError:
            pass
    latin = rpr.find("a:latin", NS)
    if latin is not None and latin.attrib.get("typeface"):
        fname = _resolve_theme_font_alias(latin.attrib["typeface"], theme)
    return fname, sz


def _extract_sp_text(elem: ET.Element) -> str:
    paras: List[str] = []
    for p_el in elem.findall(".//a:p", NS):
        runs = [t.text for t in p_el.findall(".//a:t", NS) if t.text]
        if runs:
            paras.append("".join(runs))
    return "\n".join(paras).strip()


def _inspect_with_stdlib_xml(
    pptx_path: Path,
    starting_deck_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """Pure-stdlib zipfile + ElementTree inspection of PPTX."""
    with zipfile.ZipFile(str(pptx_path), "r") as zf:
        names = set(zf.namelist())
        if "ppt/presentation.xml" not in names:
            raise ValueError(f"Invalid PPTX archive (missing ppt/presentation.xml): {pptx_path}")

        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _read_rels(zf, "ppt/presentation.xml")

        sld_sz = pres_root.find("p:sldSz", NS)
        slide_width_emu = (
            int(sld_sz.attrib.get("cx", DEFAULT_SLIDE_WIDTH_EMU))
            if sld_sz is not None
            else DEFAULT_SLIDE_WIDTH_EMU
        )
        slide_height_emu = (
            int(sld_sz.attrib.get("cy", DEFAULT_SLIDE_HEIGHT_EMU))
            if sld_sz is not None
            else DEFAULT_SLIDE_HEIGHT_EMU
        )

        # Theme (prefer theme1.xml or master's linked theme)
        theme: Dict[str, Any] = {"colors": {}, "major_font": None, "minor_font": None}
        theme_candidates = sorted(n for n in names if re.match(r"ppt/theme/theme\d+\.xml$", n))
        if theme_candidates:
            theme = _parse_theme_xml_bytes(zf.read(theme_candidates[0]))

        # Discover slide masters in presentation order
        master_paths: List[str] = []
        for m_id in pres_root.findall("p:sldMasterIdLst/p:sldMasterId", NS):
            rid = m_id.attrib.get(f"{{{NS_R}}}id")
            if rid and rid in pres_rels:
                master_paths.append(pres_rels[rid][1])
        if not master_paths:
            master_paths = sorted(n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))

        # Parse masters & layouts
        layouts: List[Dict[str, Any]] = []
        layout_by_part_path: Dict[str, Dict[str, Any]] = {}
        layout_global_idx = 0

        for m_idx, m_path in enumerate(master_paths):
            if m_path not in names:
                continue
            m_root = ET.fromstring(zf.read(m_path))
            m_rels = _read_rels(zf, m_path)

            # Check master-specific theme if root theme was empty
            if not theme["colors"] and not theme["major_font"]:
                for _, (rtype, target) in m_rels.items():
                    if rtype.endswith("/theme") and target in names:
                        theme = _parse_theme_xml_bytes(zf.read(target))
                        break

            # Master placeholder inheritance lookup
            master_phs_by_idx: Dict[int, Dict[str, Any]] = {}
            master_phs_by_type: Dict[str, Dict[str, Any]] = {}
            for sp in m_root.findall("p:cSld/p:spTree/p:sp", NS):
                ph_el = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                if ph_el is None:
                    continue
                ph_type = _normalize_ph_type(ph_el.attrib.get("type"))
                ph_idx = int(ph_el.attrib.get("idx", "0"))
                xf = _extract_xfrm(sp)
                fn, fsz = _extract_font_from_txbody(sp, theme)
                info = {"xfrm": xf, "font_name": fn, "font_size_pt": fsz, "ph_type": ph_type}
                master_phs_by_idx[ph_idx] = info
                master_phs_by_type.setdefault(ph_type, info)

            # Layouts referenced by this master in order
            layout_paths: List[str] = []
            for l_id in m_root.findall("p:sldLayoutIdLst/p:sldLayoutId", NS):
                rid = l_id.attrib.get(f"{{{NS_R}}}id")
                if rid and rid in m_rels:
                    layout_paths.append(m_rels[rid][1])
            if not layout_paths and m_idx == 0:
                layout_paths = sorted(n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n))

            for l_path in layout_paths:
                if l_path not in names:
                    continue
                l_root = ET.fromstring(zf.read(l_path))
                csld = l_root.find("p:cSld", NS)
                layout_name = (
                    csld.attrib.get("name")
                    if csld is not None and csld.attrib.get("name")
                    else Path(l_path).stem
                )
                phs: List[Dict[str, Any]] = []
                for sp in l_root.findall("p:cSld/p:spTree/p:sp", NS):
                    ph_el = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                    if ph_el is None:
                        continue
                    cnvpr = sp.find("p:nvSpPr/p:cNvPr", NS)
                    sp_name = cnvpr.attrib.get("name", "") if cnvpr is not None else ""
                    ph_type = _normalize_ph_type(ph_el.attrib.get("type"))
                    ph_idx = int(ph_el.attrib.get("idx", "0"))

                    xf = _extract_xfrm(sp)
                    inherited = master_phs_by_idx.get(ph_idx) or master_phs_by_type.get(ph_type)
                    if xf is None and inherited and inherited.get("xfrm"):
                        xf = inherited["xfrm"]
                    if xf is None:
                        # Fallback to sensible default box if neither layout nor master defines xfrm
                        if ph_type in _TITLE_PH_TYPES:
                            xf = (int(slide_width_emu * 0.06), int(slide_height_emu * 0.05), int(slide_width_emu * 0.88), int(slide_height_emu * 0.14))
                        elif ph_type in _META_PH_TYPES:
                            xf = (int(slide_width_emu * 0.06), int(slide_height_emu * 0.90), int(slide_width_emu * 0.40), int(slide_height_emu * 0.06))
                        else:
                            xf = (int(slide_width_emu * 0.06), int(slide_height_emu * 0.22), int(slide_width_emu * 0.88), int(slide_height_emu * 0.65))

                    fn, fsz = _extract_font_from_txbody(sp, theme)
                    if inherited:
                        fn = fn or inherited.get("font_name")
                        fsz = fsz or inherited.get("font_size_pt")
                    m_fn, m_sz = _extract_master_txstyle(m_root, ph_type, theme)
                    fn = fn or m_fn or (theme.get("major_font") if ph_type in _TITLE_PH_TYPES else theme.get("minor_font"))
                    fsz = fsz or m_sz or _default_font_size_for_ph(ph_type)

                    is_meta = _is_protected_meta_shape(
                        is_placeholder=True,
                        ph_type=ph_type,
                        ph_idx=ph_idx,
                        shape_name=sp_name,
                        bbox_emu=xf,
                        slide_height_emu=slide_height_emu,
                    )
                    phs.append(
                        make_placeholder_record(
                            ph_idx=ph_idx,
                            ph_type=ph_type,
                            name=sp_name or f"Placeholder {ph_idx}",
                            left_emu=xf[0],
                            top_emu=xf[1],
                            width_emu=xf[2],
                            height_emu=xf[3],
                            font_name=fn,
                            font_size_pt=fsz,
                            is_footer_or_meta=is_meta,
                        )
                    )

                rec = make_layout_record(
                    layout_index=layout_global_idx,
                    layout_name=layout_name,
                    master_index=m_idx,
                    placeholders=phs,
                )
                layouts.append(rec)
                layout_by_part_path[l_path] = rec
                layout_global_idx += 1

        # Parse existing slides (from starting_deck_path if separate, else current pptx)
        existing_slides: List[Dict[str, Any]] = []
        if starting_deck_path is not None and starting_deck_path.resolve() != pptx_path.resolve():
            deck_spec = _inspect_with_stdlib_xml(starting_deck_path, starting_deck_path=None)
            existing_slides = deck_spec["existing_slides"]
        else:
            existing_slides = _parse_slides_stdlib_xml(
                zf=zf,
                names=names,
                pres_root=pres_root,
                pres_rels=pres_rels,
                layout_by_part_path=layout_by_part_path,
                slide_height_emu=slide_height_emu,
            )

    return _assemble_template_spec(
        source_path=str(pptx_path),
        starting_deck_path=str(starting_deck_path) if starting_deck_path else None,
        inspector_engine="stdlib_xml",
        slide_width_emu=slide_width_emu,
        slide_height_emu=slide_height_emu,
        theme=theme,
        layouts=layouts,
        existing_slides=existing_slides,
    )


def _parse_slides_stdlib_xml(
    zf: zipfile.ZipFile,
    names: set,
    pres_root: ET.Element,
    pres_rels: Dict[str, Tuple[str, str]],
    layout_by_part_path: Dict[str, Dict[str, Any]],
    slide_height_emu: int,
) -> List[Dict[str, Any]]:
    slides_out: List[Dict[str, Any]] = []
    sld_ids = pres_root.findall("p:sldIdLst/p:sldId", NS)
    for s_idx, sld_id_el in enumerate(sld_ids):
        slide_id = int(sld_id_el.attrib.get("id", str(256 + s_idx)))
        rid = sld_id_el.attrib.get(f"{{{NS_R}}}id", "")
        if rid not in pres_rels:
            continue
        s_path = pres_rels[rid][1]
        if s_path not in names:
            continue
        s_root = ET.fromstring(zf.read(s_path))
        s_rels = _read_rels(zf, s_path)

        layout_name = "Unknown"
        layout_rec: Optional[Dict[str, Any]] = None
        notes_path: Optional[str] = None
        for _, (rtype, target) in s_rels.items():
            if rtype.endswith("/slideLayout") and target in names:
                layout_rec = layout_by_part_path.get(target)
                if layout_rec:
                    layout_name = layout_rec["layout_name"]
                else:
                    l_root = ET.fromstring(zf.read(target))
                    csld = l_root.find("p:cSld", NS)
                    if csld is not None and csld.attrib.get("name"):
                        layout_name = csld.attrib["name"]
            elif rtype.endswith("/notesSlide") and target in names:
                notes_path = target

        layout_ph_by_idx: Dict[int, Dict[str, Any]] = {}
        if layout_rec:
            for ph in layout_rec.get("placeholders") or []:
                layout_ph_by_idx[int(ph["ph_idx"])] = ph

        shapes_out: List[Dict[str, Any]] = []
        title_text = ""

        sp_tree = s_root.find("p:cSld/p:spTree", NS)
        if sp_tree is not None:
            for child in list(sp_tree):
                tag_local = child.tag.split("}")[-1]
                if tag_local not in ("sp", "pic", "graphicFrame"):
                    continue

                if tag_local == "sp":
                    cnvpr = child.find("p:nvSpPr/p:cNvPr", NS)
                    ph_el = child.find("p:nvSpPr/p:nvPr/p:ph", NS)
                    has_tf = child.find("p:txBody", NS) is not None
                    has_tbl = False
                    is_pic = False
                    xf = _extract_xfrm(child)
                    text_val = _extract_sp_text(child) if has_tf else ""
                elif tag_local == "pic":
                    cnvpr = child.find("p:nvPicPr/p:cNvPr", NS)
                    ph_el = child.find("p:nvPicPr/p:nvPr/p:ph", NS)
                    has_tf = False
                    has_tbl = False
                    is_pic = True
                    xf = _extract_xfrm(child)
                    text_val = ""
                else:  # graphicFrame (table/chart)
                    cnvpr = child.find("p:nvGraphicFramePr/p:cNvPr", NS)
                    ph_el = child.find("p:nvGraphicFramePr/p:nvPr/p:ph", NS)
                    has_tf = False
                    has_tbl = child.find(".//a:tbl", NS) is not None
                    is_pic = False
                    xfrm_gf = child.find("p:xfrm", NS)
                    if xfrm_gf is not None:
                        off = xfrm_gf.find("a:off", NS)
                        ext = xfrm_gf.find("a:ext", NS)
                        if off is not None and ext is not None:
                            xf = (
                                int(off.attrib.get("x", "0")),
                                int(off.attrib.get("y", "0")),
                                int(ext.attrib.get("cx", "0")),
                                int(ext.attrib.get("cy", "0")),
                            )
                        else:
                            xf = None
                    else:
                        xf = None
                    text_val = _extract_sp_text(child) if has_tbl else ""

                shape_id = int(cnvpr.attrib.get("id", "0")) if cnvpr is not None else 0
                shape_name = cnvpr.attrib.get("name", "") if cnvpr is not None else ""
                is_ph = ph_el is not None
                ph_idx: Optional[int] = int(ph_el.attrib.get("idx", "0")) if ph_el is not None else None
                ph_type: Optional[str] = None
                if ph_el is not None:
                    raw_t = ph_el.attrib.get("type")
                    if raw_t:
                        ph_type = _normalize_ph_type(raw_t)
                    elif ph_idx is not None and ph_idx in layout_ph_by_idx:
                        ph_type = layout_ph_by_idx[ph_idx]["ph_type"]
                    elif ph_idx == 0:
                        ph_type = "TITLE"
                    else:
                        ph_type = "OBJECT"

                if xf is None and ph_idx is not None and ph_idx in layout_ph_by_idx:
                    lph = layout_ph_by_idx[ph_idx]
                    xf = (lph["left_emu"], lph["top_emu"], lph["width_emu"], lph["height_emu"])

                bbox_emu = [int(xf[0]), int(xf[1]), int(xf[2]), int(xf[3])] if xf is not None else None
                is_prot = _is_protected_meta_shape(
                    is_placeholder=is_ph,
                    ph_type=ph_type,
                    ph_idx=ph_idx,
                    shape_name=shape_name,
                    bbox_emu=bbox_emu,
                    slide_height_emu=slide_height_emu,
                )

                if not title_text and text_val and (
                    (ph_type in _TITLE_PH_TYPES) or ph_idx == 0 or "title" in shape_name.lower()
                ):
                    title_text = text_val.splitlines()[0].strip()

                shapes_out.append(
                    {
                        "shape_id": shape_id,
                        "shape_name": shape_name,
                        "ph_idx": ph_idx,
                        "is_placeholder": is_ph,
                        "has_text_frame": has_tf,
                        "has_table": has_tbl,
                        "is_picture": is_pic,
                        "is_protected_meta": is_prot,
                        "text_preview": text_val[:200],
                        "bbox_emu": bbox_emu,
                    }
                )

        # Notes text
        notes_text = ""
        if notes_path and notes_path in names:
            n_root = ET.fromstring(zf.read(notes_path))
            note_chunks: List[str] = []
            for sp in n_root.findall("p:cSld/p:spTree/p:sp", NS):
                ph_el = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                ph_t = ph_el.attrib.get("type", "") if ph_el is not None else ""
                if ph_t in ("sldImg", "sldNum", "ftr", "dt", "hdr"):
                    continue
                txt = _extract_sp_text(sp)
                if txt:
                    note_chunks.append(txt)
            notes_text = "\n".join(note_chunks).strip()

        slides_out.append(
            {
                "slide_index": s_idx,
                "slide_id": slide_id,
                "layout_name": layout_name,
                "title_text": title_text,
                "shapes": shapes_out,
                "notes_text": notes_text,
            }
        )
    return slides_out


# ---------------------------------------------------------------------------
# python-pptx Inspection Engine
# ---------------------------------------------------------------------------


def _extract_theme_via_pptx(prs: Any) -> Dict[str, Any]:
    theme: Dict[str, Any] = {"colors": {}, "major_font": None, "minor_font": None}
    try:
        for master in prs.slide_masters:
            for rel in master.part.rels.values():
                if "theme" in str(rel.reltype).lower():
                    blob = rel.target_part.blob
                    return _parse_theme_xml_bytes(blob)
    except Exception:
        pass
    return theme


def _extract_font_from_pptx_shape(
    shape: Any, ph_type: str, master_elem: Optional[Any], theme: Dict[str, Any]
) -> Tuple[Optional[str], Optional[float]]:
    font_name: Optional[str] = None
    font_size_pt: Optional[float] = None

    try:
        if getattr(shape, "has_text_frame", False):
            # Check lstStyle defRPr in XML first
            sp_el = getattr(shape, "_element", None)
            if sp_el is not None:
                fn_xml, fsz_xml = _extract_font_from_txbody(sp_el, theme)
                font_name = fn_xml
                font_size_pt = fsz_xml
            for para in shape.text_frame.paragraphs:
                if font_name is None and getattr(para.font, "name", None):
                    font_name = _resolve_theme_font_alias(para.font.name, theme)
                if font_size_pt is None and getattr(para.font, "size", None):
                    font_size_pt = round(float(para.font.size.pt), 2)
                for run in para.runs:
                    if font_name is None and getattr(run.font, "name", None):
                        font_name = _resolve_theme_font_alias(run.font.name, theme)
                    if font_size_pt is None and getattr(run.font, "size", None):
                        font_size_pt = round(float(run.font.size.pt), 2)
                if font_name and font_size_pt:
                    break
    except Exception:
        pass

    if master_elem is not None and (font_name is None or font_size_pt is None):
        m_fn, m_sz = _extract_master_txstyle(master_elem, ph_type, theme)
        font_name = font_name or m_fn
        font_size_pt = font_size_pt or m_sz

    font_name = font_name or (
        theme.get("major_font") if ph_type in _TITLE_PH_TYPES else theme.get("minor_font")
    )
    font_size_pt = font_size_pt or _default_font_size_for_ph(ph_type)
    return font_name, font_size_pt


def _inspect_with_python_pptx(
    pptx_path: Path,
    starting_deck_path: Optional[Path] = None,
) -> Dict[str, Any]:
    from pptx import Presentation  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore

    prs = Presentation(str(pptx_path))
    slide_width_emu = int(prs.slide_width or DEFAULT_SLIDE_WIDTH_EMU)
    slide_height_emu = int(prs.slide_height or DEFAULT_SLIDE_HEIGHT_EMU)
    theme = _extract_theme_via_pptx(prs)

    # Build ordered list matching prs.slide_layouts indexing
    master_index_by_part: Dict[Any, int] = {}
    master_elem_by_idx: Dict[int, Any] = {}
    for m_idx, master in enumerate(prs.slide_masters):
        master_index_by_part[master.part] = m_idx
        master_elem_by_idx[m_idx] = getattr(master, "_element", None)

    layouts: List[Dict[str, Any]] = []
    for l_idx, layout in enumerate(prs.slide_layouts):
        m_idx = master_index_by_part.get(layout.slide_master.part, 0)
        m_elem = master_elem_by_idx.get(m_idx)
        phs: List[Dict[str, Any]] = []
        for ph in layout.placeholders:
            pf = ph.placeholder_format
            ph_idx = int(pf.idx)
            raw_type_name = getattr(pf.type, "name", str(pf.type))
            ph_type = _normalize_ph_type(raw_type_name)
            left = int(ph.left or 0)
            top = int(ph.top or 0)
            width = int(ph.width or 0)
            height = int(ph.height or 0)
            fn, fsz = _extract_font_from_pptx_shape(ph, ph_type, m_elem, theme)
            is_meta = _is_protected_meta_shape(
                is_placeholder=True,
                ph_type=ph_type,
                ph_idx=ph_idx,
                shape_name=ph.name or "",
                bbox_emu=(left, top, width, height),
                slide_height_emu=slide_height_emu,
            )
            phs.append(
                make_placeholder_record(
                    ph_idx=ph_idx,
                    ph_type=ph_type,
                    name=ph.name or f"Placeholder {ph_idx}",
                    left_emu=left,
                    top_emu=top,
                    width_emu=width,
                    height_emu=height,
                    font_name=fn,
                    font_size_pt=fsz,
                    is_footer_or_meta=is_meta,
                )
            )
        layouts.append(
            make_layout_record(
                layout_index=l_idx,
                layout_name=layout.name or f"Layout {l_idx}",
                master_index=m_idx,
                placeholders=phs,
            )
        )

    deck_prs = prs
    if starting_deck_path is not None and starting_deck_path.resolve() != pptx_path.resolve():
        deck_prs = Presentation(str(starting_deck_path))
    deck_slide_height = int(deck_prs.slide_height or slide_height_emu)

    existing_slides: List[Dict[str, Any]] = []
    for s_idx, slide in enumerate(deck_prs.slides):
        shapes_out: List[Dict[str, Any]] = []
        title_text = ""
        for shp in slide.shapes:
            is_ph = bool(getattr(shp, "is_placeholder", False))
            ph_idx: Optional[int] = None
            ph_type: Optional[str] = None
            if is_ph:
                pf = shp.placeholder_format
                ph_idx = int(pf.idx)
                ph_type = _normalize_ph_type(getattr(pf.type, "name", str(pf.type)))
            has_tf = bool(getattr(shp, "has_text_frame", False))
            has_tbl = bool(getattr(shp, "has_table", False))
            is_pic = getattr(shp, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE
            bbox_emu = [
                int(shp.left or 0),
                int(shp.top or 0),
                int(shp.width or 0),
                int(shp.height or 0),
            ]
            text_val = ""
            if has_tf:
                try:
                    text_val = shp.text_frame.text.strip()
                except Exception:
                    text_val = ""
            elif has_tbl:
                try:
                    cells = [c.text.strip() for row in shp.table.rows for c in row.cells if c.text.strip()]
                    text_val = " | ".join(cells)
                except Exception:
                    text_val = ""

            is_prot = _is_protected_meta_shape(
                is_placeholder=is_ph,
                ph_type=ph_type,
                ph_idx=ph_idx,
                shape_name=shp.name or "",
                bbox_emu=bbox_emu,
                slide_height_emu=deck_slide_height,
            )

            if not title_text and text_val and (
                (ph_type in _TITLE_PH_TYPES)
                or ph_idx == 0
                or "title" in (shp.name or "").lower()
            ):
                title_text = text_val.splitlines()[0].strip()

            shapes_out.append(
                {
                    "shape_id": int(shp.shape_id),
                    "shape_name": shp.name or "",
                    "ph_idx": ph_idx,
                    "is_placeholder": is_ph,
                    "has_text_frame": has_tf,
                    "has_table": has_tbl,
                    "is_picture": bool(is_pic),
                    "is_protected_meta": is_prot,
                    "text_preview": text_val[:200],
                    "bbox_emu": bbox_emu,
                }
            )

        notes_text = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                notes_text = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            notes_text = ""

        existing_slides.append(
            {
                "slide_index": s_idx,
                "slide_id": int(slide.slide_id),
                "layout_name": slide.slide_layout.name if slide.slide_layout else "Unknown",
                "title_text": title_text,
                "shapes": shapes_out,
                "notes_text": notes_text,
            }
        )

    return _assemble_template_spec(
        source_path=str(pptx_path),
        starting_deck_path=str(starting_deck_path) if starting_deck_path else None,
        inspector_engine="python-pptx",
        slide_width_emu=slide_width_emu,
        slide_height_emu=slide_height_emu,
        theme=theme,
        layouts=layouts,
        existing_slides=existing_slides,
    )


# ---------------------------------------------------------------------------
# Semantic Layout Recommendations & Insufficient Placeholders Warnings
# ---------------------------------------------------------------------------


def _score_layout_for_role(layout: Dict[str, Any], role: str) -> float:
    name = (layout.get("layout_name") or "").lower()
    phs = [p for p in (layout.get("placeholders") or []) if not p.get("is_footer_or_meta")]
    titles = [p for p in phs if p.get("ph_type") in _TITLE_PH_TYPES]
    subtitles = [p for p in phs if p.get("ph_type") == "SUBTITLE"]
    bodies = [p for p in phs if p.get("ph_type") in ("BODY", "OBJECT")]
    pics = [p for p in phs if p.get("ph_type") == "PICTURE"]
    contents = [p for p in phs if p.get("ph_type") in _CONTENT_PH_TYPES]

    score = 0.0
    if role == "title_slide":
        if "title slide" in name or "cover" in name:
            score += 50.0
        if any(p.get("ph_type") == "CENTER_TITLE" for p in titles):
            score += 30.0
        if titles and subtitles:
            score += 25.0
        if not contents:
            score += 5.0
    elif role == "section_header":
        if "section" in name or "divider" in name:
            score += 60.0
        if titles and (subtitles or len(bodies) == 1) and "title slide" not in name:
            score += 15.0
        if len(contents) <= 1:
            score += 5.0
    elif role == "single_content":
        if "title and content" in name or name in ("content", "title + content"):
            score += 55.0
        if titles and len(contents) == 1:
            score += 35.0
        elif titles and len(contents) >= 1:
            score += 15.0
        if "two" in name or "comparison" in name:
            score -= 15.0
    elif role == "two_content":
        if "two content" in name or "comparison" in name or "two-content" in name or "2 content" in name:
            score += 60.0
        if titles and len(contents) >= 2:
            score += 35.0
        elif len(contents) >= 2:
            score += 20.0
    elif role == "content_with_caption":
        if "caption" in name:
            score += 60.0
        if titles and pics and bodies:
            score += 40.0
        elif titles and len(contents) >= 2:
            score += 20.0
        elif titles and pics:
            score += 15.0
    elif role == "blank_for_custom_figure":
        if "blank" in name:
            score += 60.0
        if len(phs) == 0:
            score += 45.0
        elif not contents and not titles:
            score += 25.0
        else:
            score -= len(phs) * 5.0
    elif role == "title_only":
        if "title only" in name:
            score += 60.0
        if titles and len(contents) == 0 and not subtitles:
            score += 40.0
        elif titles and len(contents) == 0:
            score += 15.0
    return score


def _recommend_layouts_and_warnings(
    layouts: Sequence[Dict[str, Any]],
) -> Tuple[Dict[str, Optional[Dict[str, Any]]], List[str]]:
    roles = (
        "title_slide",
        "section_header",
        "single_content",
        "two_content",
        "content_with_caption",
        "blank_for_custom_figure",
        "title_only",
    )
    recs: Dict[str, Optional[Dict[str, Any]]] = {}
    warnings: List[str] = []

    if not layouts:
        for role in roles:
            recs[role] = None
        warnings.append(
            "insufficient_placeholders: template contains 0 slide layouts; build_deck will rely on blank geometry."
        )
        return recs, warnings

    for role in roles:
        best_layout = max(layouts, key=lambda lay: _score_layout_for_role(lay, role))
        recs[role] = {
            "layout_index": int(best_layout["layout_index"]),
            "layout_name": str(best_layout["layout_name"]),
        }

    # Evaluate placeholder richness
    layouts_with_content = 0
    layouts_with_two_content = 0
    layouts_with_picture = 0
    for lay in layouts:
        non_meta = [p for p in (lay.get("placeholders") or []) if not p.get("is_footer_or_meta")]
        content_phs = [p for p in non_meta if p.get("ph_type") in _CONTENT_PH_TYPES]
        pic_phs = [p for p in non_meta if p.get("ph_type") == "PICTURE"]
        if len(content_phs) >= 1:
            layouts_with_content += 1
        if len(content_phs) >= 2:
            layouts_with_two_content += 1
        if pic_phs:
            layouts_with_picture += 1

    if layouts_with_content == 0:
        warnings.append(
            "insufficient_placeholders: no layout contains a body/object/picture content placeholder (e.g., Title/Blank only); build_deck must compute safe custom shapes inside margins."
        )
    elif len(layouts) <= 2:
        warnings.append(
            f"insufficient_placeholders: template provides only {len(layouts)} layout(s); custom bounding boxes may be needed for multi-figure or comparison slides."
        )
    else:
        if layouts_with_two_content == 0:
            warnings.append(
                "missing_two_content_layout: no layout has >=2 content placeholders; two_content falls back to single_content or custom geometry."
            )
        if layouts_with_picture == 0 and "caption" not in (recs["content_with_caption"]["layout_name"] or "").lower():
            warnings.append(
                "missing_picture_caption_layout: no dedicated picture/caption placeholder layout found."
            )

    return recs, warnings


def _assemble_template_spec(
    source_path: Optional[str],
    starting_deck_path: Optional[str],
    inspector_engine: str,
    slide_width_emu: int,
    slide_height_emu: int,
    theme: Dict[str, Any],
    layouts: List[Dict[str, Any]],
    existing_slides: List[Dict[str, Any]],
    extra_warnings: Optional[Sequence[str]] = None,
) -> Dict[str, Any]:
    recs, warnings = _recommend_layouts_and_warnings(layouts)
    if extra_warnings:
        for w in extra_warnings:
            if w not in warnings:
                warnings.append(w)

    spec: Dict[str, Any] = {
        "schema_version": "1.0.0",
        "source_path": source_path,
        "starting_deck_path": starting_deck_path,
        "inspector_engine": inspector_engine,
        "slide_width_emu": int(slide_width_emu),
        "slide_height_emu": int(slide_height_emu),
        "aspect_ratio": _compute_aspect_ratio(slide_width_emu, slide_height_emu),
        "theme": {
            "colors": theme.get("colors") or {},
            "major_font": theme.get("major_font"),
            "minor_font": theme.get("minor_font"),
        },
        "layouts": layouts,
        "existing_slides": existing_slides,
        "layout_recommendations": recs,
        "warnings": warnings,
    }
    return spec


# ---------------------------------------------------------------------------
# Entrypoint & CLI
# ---------------------------------------------------------------------------


def inspect_template(
    template_path: Optional[Path],
    starting_deck_path: Optional[Path],
    out_path: Path,
    preflight_path: Optional[Path] = None,
    engine: str = "auto",
) -> Dict[str, Any]:
    """Inspect template and/or starting deck PPTX and write template_spec.json."""
    if template_path is None and starting_deck_path is None and preflight_path and preflight_path.exists():
        try:
            pf = read_json(preflight_path)
            inputs = pf.get("inputs") or {}
            t_list = [i["path"] for i in (inputs.get("templates") or []) if isinstance(i, dict) and i.get("path")]
            s_list = [i["path"] for i in (inputs.get("starting_decks") or []) if isinstance(i, dict) and i.get("path")]
            if t_list:
                template_path = Path(t_list[0])
            if s_list:
                starting_deck_path = Path(s_list[0])
        except Exception:
            pass

    primary_path = template_path or starting_deck_path
    if primary_path is None or not primary_path.exists():
        msg = (
            "no_template_or_starting_deck_provided"
            if primary_path is None
            else f"missing_template_file: {primary_path}"
        )
        spec = _assemble_template_spec(
            source_path=str(primary_path) if primary_path else None,
            starting_deck_path=str(starting_deck_path) if starting_deck_path else None,
            inspector_engine="default_16_9",
            slide_width_emu=DEFAULT_SLIDE_WIDTH_EMU,
            slide_height_emu=DEFAULT_SLIDE_HEIGHT_EMU,
            theme={"colors": {}, "major_font": None, "minor_font": None},
            layouts=[],
            existing_slides=[],
            extra_warnings=[msg],
        )
        write_json(out_path, spec)
        return spec

    if starting_deck_path is not None and not starting_deck_path.exists():
        starting_deck_path = None

    use_pptx = False
    if engine == "pptx":
        use_pptx = True
    elif engine == "auto":
        caps = probe_python_modules(["pptx"])
        use_pptx = bool(caps.get("pptx", {}).get("available"))

    spec: Optional[Dict[str, Any]] = None
    fallback_warnings: List[str] = []

    if use_pptx:
        try:
            spec = _inspect_with_python_pptx(primary_path, starting_deck_path=starting_deck_path)
        except Exception as exc:
            if engine == "pptx":
                raise
            fallback_warnings.append(f"python_pptx_failed_fallback_to_stdlib: {exc}")
            spec = None

    if spec is None:
        spec = _inspect_with_stdlib_xml(primary_path, starting_deck_path=starting_deck_path)
        for w in fallback_warnings:
            if w not in spec["warnings"]:
                spec["warnings"].append(w)

    write_json(out_path, spec)
    return spec


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Stage 2b: Inspect PPTX template / starting deck into canonical template_spec.json."
    )
    parser.add_argument(
        "--template",
        default=None,
        help="Path to template .pptx file.",
    )
    parser.add_argument(
        "--starting-deck",
        default=None,
        help="Path to existing starting deck .pptx file.",
    )
    parser.add_argument(
        "--preflight",
        default=None,
        help="Optional preflight_report.json to auto-resolve template/starting_deck paths.",
    )
    parser.add_argument(
        "--out",
        default="/app/work/template_spec.json",
        help="Output path for template_spec.json (default: /app/work/template_spec.json).",
    )
    parser.add_argument(
        "--engine",
        choices=("auto", "pptx", "stdlib"),
        default="auto",
        help="Inspection engine: auto (prefer python-pptx, fallback stdlib XML), pptx, or stdlib.",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)
    inspect_template(
        template_path=Path(args.template) if args.template else None,
        starting_deck_path=Path(args.starting_deck) if args.starting_deck else None,
        out_path=Path(args.out),
        preflight_path=Path(args.preflight) if args.preflight else None,
        engine=args.engine,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
