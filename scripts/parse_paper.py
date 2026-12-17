#!/usr/bin/env python3
"""Stage 2a: Multi-format Scientific Paper & Material Parser.

Extracts structured text, reading-order-aware pages, sections, figures (with
heuristic schematic-vs-experimental classification and optional raster/vector
cropping), tables, numeric claims with units, and equation/OCR diagnostics into
canonical paper_evidence.json.

Supports Python 3.9+ and degrades gracefully across:
  fitz (PyMuPDF) -> pdfplumber -> pypdf -> pdftotext -> pure-stdlib zlib stream scan.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _common import (  # noqa: E402
    is_pdf_encrypted_header,
    make_figure_record,
    make_table_record,
    make_uncertainty,
    normalize_ref_id,
    probe_binaries,
    probe_python_modules,
    read_json,
    write_json,
)

# ---------------------------------------------------------------------------
# Constants & Regex Patterns
# ---------------------------------------------------------------------------

LOW_TEXT_CHARS_PER_PAGE_THRESHOLD = 80.0

EXP_DATA_CUES: Tuple[str, ...] = (
    "accuracy",
    "ablation",
    "curve",
    "comparison",
    "loss",
    "score",
    "throughput",
    "latency",
    "error",
    "benchmark",
    "p <",
    "%",
    "rmse",
    "f1",
    "auc",
    "实验结果",
    "对比",
    "消融",
)

EXP_SECONDARY_CUES: Tuple[str, ...] = (
    "precision",
    "recall",
    "bleu",
    "rouge",
    "speedup",
    "epoch",
    "bar chart",
    "plot",
    "roc",
    "mrr",
    "ndcg",
    "map",
    "perplexity",
    "ppl",
    "准确率",
    "召回率",
    "损失",
    "延迟",
    "吞吐",
)

SCHEMATIC_CUES: Tuple[str, ...] = (
    "overview",
    "architecture",
    "pipeline",
    "framework",
    "workflow",
    "schematic",
    "diagram",
    "illustration",
    "框架",
    "流程",
    "示意",
    "结构图",
    "架构",
)

QUALITATIVE_CUES: Tuple[str, ...] = (
    "qualitative",
    "visualization",
    "case study",
    "example",
    "sample",
    "visual",
    "案例",
    "可视化",
    "示例",
)

_FIGURE_CAPTION_RE = re.compile(
    r"^\s*(?P<label>(?:Supplementary\s+|Extended\s+Data\s+|Appendix\s+)?"
    r"(?:Figures?|Figs?|附图|图)\s*[.:_\-#]*\s*[sSaAbB]?\d+(?:[.\-]\d+)?(?:\s*[\(\[（]?[a-zA-Z][\]\)）]?)?)"
    r"\s*(?:[:.．\-–—]|(?=\s+[A-Z\u4e00-\u9fff]))\s*(?P<caption>.*)$",
    re.IGNORECASE,
)

_TABLE_CAPTION_RE = re.compile(
    r"^\s*(?P<label>(?:Supplementary\s+|Extended\s+Data\s+|Appendix\s+)?"
    r"(?:Tables?|Tabs?|附表|表)\s*[.:_\-#]*\s*[sSaAbB]?\d+(?:[.\-]\d+)?(?:\s*[\(\[（]?[a-zA-Z][\]\)）]?)?)"
    r"\s*(?:[:.．\-–—]|(?=\s+[A-Z\u4e00-\u9fff]))\s*(?P<caption>.*)$",
    re.IGNORECASE,
)

_NUMBERED_HEADING_RE = re.compile(
    r"^\s*(?P<num>(?:\d+(?:\.\d+){0,2}|[IVX]{1,5}))\.?\s+(?P<title>[A-Z\u4e00-\u9fff][^\n]{2,80})\s*$"
)

_KNOWN_HEADING_RE = re.compile(
    r"^\s*(?P<title>"
    r"Abstract|Introduction|Related\s+Work|Background|Preliminaries|"
    r"Method(?:ology)?|Approach|Proposed\s+Method|Model|System\s+Design|"
    r"Experiments?|Experimental\s+(?:Setup|Results)|Evaluation|Results(?:\s+and\s+Discussion)?|"
    r"Ablation\s+Study|Discussion|Limitations|Conclusion(?:s)?|Future\s+Work|"
    r"Acknowledgments?|References|Appendix|"
    r"摘要|引言|相关工作|研究背景|背景|方法|模型|实验|实验设置|实验结果|结果与分析|消融实验|讨论|局限性|结论|展望|致谢|参考文献|附录"
    r")\s*[:：]?\s*$",
    re.IGNORECASE,
)

_NUMERIC_CLAIM_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"(?P<val>[+-]?\d[\d,]*(?:\.\d+)?)"
    r"(?:\s*±\s*(?P<err>\d+(?:\.\d+)?))?"
    r"\s*(?P<unit>%|TFLOPs|FLOPs|tokens|kHz|MHz|GHz|Hz|GB|MB|KB|TB|ms|min|nm|um|μm|mm|cm|kg|mg|mol|eV|dB|°C|s|h|g|k|m|b|K|M|B|x|×)"
    r"(?![A-Za-z0-9_])"
)

_EQ_REF_RE = re.compile(
    r"(?:Equations?|Eqs?\.?|公式|式)\s*\(?\s*([sSaAbB]?\d+(?:\.\d+)?)\s*\)?",
    re.IGNORECASE,
)

_CID_GARBLED_RE = re.compile(r"\(cid:\d+\)")

_MD_HEADING_RE = re.compile(r"^\s*(#{1,4})\s+(.+?)\s*$")
_MD_TABLE_SEP_RE = re.compile(r"^\s*\|?(?:\s*:?-{2,}:?\s*\|)+\s*:?-{2,}:?\s*\|?\s*$")
_MD_IMAGE_RE = re.compile(r"!\[(?P<alt>[^\]]*)\]\((?P<src>[^)\s]+)(?:\s+[\"'][^\"']*[\"'])?\)")


# ---------------------------------------------------------------------------
# Classification & Text Helpers
# ---------------------------------------------------------------------------


def classify_figure_caption(caption: str) -> Tuple[str, str, List[str]]:
    """Classify figure_kind with strong experimental cues overriding schematic."""
    text = (caption or "").strip()
    low = text.lower()
    if not low:
        return "unknown", "low", []

    matched_exp: List[str] = []
    for cue in EXP_DATA_CUES:
        if cue in ("%", "f1", "auc", "rmse", "p <"):
            if cue == "%":
                if "%" in low:
                    matched_exp.append("%")
            elif re.search(r"\b" + re.escape(cue) + r"\b", low):
                matched_exp.append(cue)
        else:
            if cue.isascii():
                if re.search(r"\b" + re.escape(cue) + r"s?\b", low):
                    matched_exp.append(cue)
            else:
                if cue in low:
                    matched_exp.append(cue)

    for cue in EXP_SECONDARY_CUES:
        if cue.isascii():
            if re.search(r"\b" + re.escape(cue) + r"s?\b", low) and cue not in matched_exp:
                matched_exp.append(cue)
        else:
            if cue in low and cue not in matched_exp:
                matched_exp.append(cue)

    matched_schem: List[str] = []
    for cue in SCHEMATIC_CUES:
        if cue.isascii():
            if re.search(r"\b" + re.escape(cue) + r"s?\b", low):
                matched_schem.append(cue)
        else:
            if cue in low:
                matched_schem.append(cue)

    matched_qual: List[str] = []
    for cue in QUALITATIVE_CUES:
        if cue.isascii():
            if re.search(r"\b" + re.escape(cue) + r"s?\b", low):
                matched_qual.append(cue)
        else:
            if cue in low:
                matched_qual.append(cue)

    has_percent = "%" in matched_exp
    metric_non_pct = [c for c in matched_exp if c != "%"]

    # Rule 1: Strong experimental cues (>=2 matches or % + metric/comparison cue)
    # override schematic cues like "overview" or "framework".
    if len(matched_exp) >= 2 or (has_percent and len(metric_non_pct) >= 1):
        return "experimental_data", "high", matched_exp

    # Rule 2: Schematic diagram cues
    if matched_schem:
        conf = "high" if len(matched_schem) >= 2 else "medium"
        return "schematic_diagram", conf, matched_schem

    # Rule 3: Single experimental cue (when no schematic cue present)
    if len(matched_exp) == 1:
        return "experimental_data", "medium", matched_exp

    # Rule 4: Qualitative visual cues
    if matched_qual:
        conf = "high" if len(matched_qual) >= 2 else "medium"
        return "qualitative_visual", conf, matched_qual

    return "unknown", "low", []


def _slugify_doc_id(path: Path, seen_ids: Set[str]) -> str:
    stem = re.sub(r"[^a-zA-Z0-9_]+", "_", path.stem).strip("_").lower() or "doc"
    candidate = stem
    idx = 2
    while candidate in seen_ids:
        candidate = f"{stem}_{idx}"
        idx += 1
    seen_ids.add(candidate)
    return candidate


def _clean_line(line: str) -> str:
    return re.sub(r"[ \t]+", " ", line.replace("\x00", "")).strip()


def _safe_float(text: str) -> Optional[float]:
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# Pure-Stdlib PDF Stream Fallback (`BT ... ET` + zlib)
# ---------------------------------------------------------------------------


def _decode_pdf_literal_string(raw: bytes) -> str:
    """Decode a PDF literal string (...) handling escapes and octal codes."""
    out = bytearray()
    i = 0
    n = len(raw)
    while i < n:
        ch = raw[i]
        if ch == 92 and i + 1 < n:  # backslash
            nxt = raw[i + 1]
            if nxt == ord("n"):
                out.append(10)
                i += 2
            elif nxt == ord("r"):
                out.append(13)
                i += 2
            elif nxt == ord("t"):
                out.append(9)
                i += 2
            elif nxt == ord("b"):
                out.append(8)
                i += 2
            elif nxt == ord("f"):
                out.append(12)
                i += 2
            elif nxt in (ord("("), ord(")"), 92):
                out.append(nxt)
                i += 2
            elif nxt in (10, 13):
                # Line continuation
                i += 2
                if nxt == 13 and i < n and raw[i] == 10:
                    i += 1
            elif 48 <= nxt <= 55:
                oct_digits = bytes([nxt])
                j = i + 2
                while j < min(n, i + 4) and 48 <= raw[j] <= 55:
                    oct_digits += bytes([raw[j]])
                    j += 1
                out.append(int(oct_digits, 8) & 0xFF)
                i = j
            else:
                out.append(nxt)
                i += 2
        else:
            out.append(ch)
            i += 1
    try:
        return out.decode("utf-8")
    except UnicodeDecodeError:
        return out.decode("latin-1", errors="replace")


def _decode_pdf_hex_string(raw_hex: bytes) -> str:
    cleaned = re.sub(rb"\s+", b"", raw_hex)
    if len(cleaned) % 2 == 1:
        cleaned += b"0"
    try:
        data = bytes.fromhex(cleaned.decode("ascii"))
    except ValueError:
        return ""
    if data.startswith(b"\xfe\xff"):
        return data[2:].decode("utf-16-be", errors="replace")
    return data.decode("latin-1", errors="replace")


def _extract_text_from_pdf_stream(stream_data: bytes) -> str:
    """Extract text from BT...ET blocks inside a single PDF content stream."""
    if b"BT" not in stream_data or b"ET" not in stream_data:
        return ""
    chunks: List[str] = []
    # Iterate BT...ET segments
    for bt_match in re.finditer(rb"\bBT\b(.*?)\bET\b", stream_data, re.DOTALL):
        block = bt_match.group(1)
        pos = 0
        length = len(block)
        cur_line: List[str] = []
        while pos < length:
            b = block[pos]
            if b == ord("("):
                # Read balanced PDF literal string
                depth = 1
                start = pos + 1
                pos += 1
                while pos < length and depth > 0:
                    c = block[pos]
                    if c == 92:
                        pos += 2
                        continue
                    if c == ord("("):
                        depth += 1
                    elif c == ord(")"):
                        depth -= 1
                    pos += 1
                lit = block[start : pos - 1] if depth == 0 else block[start:pos]
                decoded = _decode_pdf_literal_string(lit)
                if decoded:
                    cur_line.append(decoded)
            elif b == ord("<") and (pos + 1 >= length or block[pos + 1] != ord("<")):
                end_hex = block.find(b">", pos + 1)
                if end_hex != -1:
                    decoded = _decode_pdf_hex_string(block[pos + 1 : end_hex])
                    if decoded:
                        cur_line.append(decoded)
                    pos = end_hex + 1
                else:
                    pos += 1
            elif b in (ord("T"), ord("'")):
                # Check line-advancing operators Td, TD, T*, Tm
                tail = block[pos : pos + 3]
                if tail[:2] in (b"Td", b"TD", b"T*", b"Tm"):
                    if cur_line:
                        chunks.append("".join(cur_line))
                        cur_line = []
                    pos += 2
                else:
                    pos += 1
            else:
                pos += 1
        if cur_line:
            chunks.append("".join(cur_line))
    return "\n".join(line for line in chunks if line.strip())


def _extract_pdf_stdlib_zlib(pdf_path: Path) -> Tuple[List[Dict[str, Any]], int]:
    """Pure-stdlib zlib PDF stream fallback returning per-page dicts and page count."""
    raw = pdf_path.read_bytes()
    # Count individual /Type /Page objects (not /Pages)
    page_objs = re.findall(rb"/Type\s*/Page(?![A-Za-z])", raw)
    page_count = max(1, len(page_objs)) if b"%PDF-" in raw[:1024] else 1

    stream_texts: List[str] = []
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\n?endstream", raw, re.DOTALL):
        s_bytes = m.group(1)
        decompressed: Optional[bytes] = None
        if b"BT" in s_bytes and b"ET" in s_bytes:
            decompressed = s_bytes
        else:
            for wbits in (15, -15):
                try:
                    decompressed = zlib.decompress(s_bytes, wbits)
                    break
                except zlib.error:
                    continue
        if decompressed:
            txt = _extract_text_from_pdf_stream(decompressed)
            if txt.strip():
                stream_texts.append(txt.strip())

    pages: List[Dict[str, Any]] = []
    if not stream_texts:
        for pno in range(1, page_count + 1):
            pages.append({"page": pno, "text": "", "blocks": [], "tables": []})
        return pages, page_count

    if len(stream_texts) == page_count:
        for idx, txt in enumerate(stream_texts, start=1):
            pages.append({"page": idx, "text": txt, "blocks": [], "tables": []})
    elif len(stream_texts) > page_count and page_count > 1:
        # Group streams evenly across page_count
        per = max(1, len(stream_texts) // page_count)
        for idx in range(page_count):
            start = idx * per
            end = len(stream_texts) if idx == page_count - 1 else (idx + 1) * per
            pages.append(
                {
                    "page": idx + 1,
                    "text": "\n".join(stream_texts[start:end]),
                    "blocks": [],
                    "tables": [],
                }
            )
    else:
        combined = "\n".join(stream_texts)
        pages.append({"page": 1, "text": combined, "blocks": [], "tables": []})
        for pno in range(2, page_count + 1):
            pages.append({"page": pno, "text": "", "blocks": [], "tables": []})

    return pages, page_count


# ---------------------------------------------------------------------------
# PDF Two-Column Reading Order & Extractor Cascade
# ---------------------------------------------------------------------------


def _sort_blocks_two_column_aware(
    raw_blocks: Sequence[Tuple[float, float, float, float, str, int, int]],
    page_width: float,
    page_height: float,
) -> List[Dict[str, Any]]:
    """Sort PyMuPDF text blocks respecting two-column layouts without interleaving."""
    text_blocks: List[Dict[str, Any]] = []
    for b in raw_blocks:
        if len(b) < 7:
            continue
        x0, y0, x1, y1, txt, bno, btype = b[:7]
        if btype != 0:
            continue
        cleaned = (txt or "").strip()
        if not cleaned:
            continue
        text_blocks.append(
            {
                "bbox": [float(x0), float(y0), float(x1), float(y1)],
                "text": cleaned,
                "block_no": int(bno),
            }
        )

    if not text_blocks or page_width <= 0:
        return text_blocks

    mid_x = page_width * 0.5
    tol = page_width * 0.04
    left_narrow = [
        blk
        for blk in text_blocks
        if blk["bbox"][2] <= mid_x + tol and (blk["bbox"][2] - blk["bbox"][0]) < page_width * 0.55
    ]
    right_narrow = [
        blk
        for blk in text_blocks
        if blk["bbox"][0] >= mid_x - tol and (blk["bbox"][2] - blk["bbox"][0]) < page_width * 0.55
    ]

    is_two_col = len(left_narrow) >= 2 and len(right_narrow) >= 2
    if not is_two_col:
        return sorted(text_blocks, key=lambda blk: (round(blk["bbox"][1] / 4.0) * 4.0, blk["bbox"][0]))

    # Partition into top-spanning, column body (left then right), and bottom-spanning
    col_y_coords = [blk["bbox"][1] for blk in left_narrow + right_narrow]
    col_top_min = min(col_y_coords) if col_y_coords else page_height * 0.2
    col_bot_max = max(blk["bbox"][3] for blk in left_narrow + right_narrow) if col_y_coords else page_height * 0.9

    top_span: List[Dict[str, Any]] = []
    left_col: List[Dict[str, Any]] = []
    right_col: List[Dict[str, Any]] = []
    bottom_span: List[Dict[str, Any]] = []

    for blk in text_blocks:
        x0, y0, x1, y1 = blk["bbox"]
        spans_center = x0 < mid_x - tol and x1 > mid_x + tol and (x1 - x0) >= page_width * 0.52
        if spans_center:
            if y0 <= col_top_min + 20.0:
                top_span.append(blk)
            elif y0 >= col_bot_max - 40.0:
                bottom_span.append(blk)
            else:
                # Mid-page spanning figure/table caption or banner
                left_col.append(blk)
        else:
            cx = (x0 + x1) * 0.5
            if cx < mid_x:
                left_col.append(blk)
            else:
                right_col.append(blk)

    top_span.sort(key=lambda blk: (blk["bbox"][1], blk["bbox"][0]))
    left_col.sort(key=lambda blk: (blk["bbox"][1], blk["bbox"][0]))
    right_col.sort(key=lambda blk: (blk["bbox"][1], blk["bbox"][0]))
    bottom_span.sort(key=lambda blk: (blk["bbox"][1], blk["bbox"][0]))

    return top_span + left_col + right_col + bottom_span


def _extract_pdf_with_fitz(
    pdf_path: Path,
    doc_id: str,
    work_dir: Path,
    render_pages: bool,
    crop_figures: bool,
    has_pdfplumber: bool,
    has_pil: bool,
) -> Dict[str, Any]:
    """Extract PDF pages, blocks, images, drawings, and optional renders via PyMuPDF."""
    import fitz  # type: ignore

    doc = fitz.open(str(pdf_path))
    try:
        if getattr(doc, "is_encrypted", False):
            auth_ok = False
            try:
                auth_ok = bool(doc.authenticate(""))
            except Exception:
                auth_ok = False
            if not auth_ok:
                return {"status": "encrypted", "page_count": len(doc), "pages": [], "rendered_pages": []}

        page_count = len(doc)
        pages: List[Dict[str, Any]] = []
        rendered_pages: List[Dict[str, Any]] = []
        assets_dir = work_dir / "paper_assets"
        if render_pages or crop_figures:
            assets_dir.mkdir(parents=True, exist_ok=True)

        plumber_tables_by_page: Dict[int, List[List[List[Optional[str]]]]] = {}
        if has_pdfplumber:
            try:
                import pdfplumber  # type: ignore

                with pdfplumber.open(str(pdf_path)) as pdoc:
                    for p_idx, ppage in enumerate(pdoc.pages, start=1):
                        tbls = ppage.extract_tables() or []
                        if tbls:
                            plumber_tables_by_page[p_idx] = tbls
            except Exception:
                pass

        for idx in range(page_count):
            page = doc[idx]
            pno = idx + 1
            rect = page.rect
            pw, ph = float(rect.width), float(rect.height)
            raw_blocks = page.get_text("blocks") or []
            sorted_blocks = _sort_blocks_two_column_aware(raw_blocks, pw, ph)
            page_text = "\n".join(blk["text"] for blk in sorted_blocks)

            # Image rects & xrefs for figure cropping / equation detection
            image_infos: List[Dict[str, Any]] = []
            try:
                for img_meta in page.get_image_info(xrefs=True) or []:
                    ibbox = img_meta.get("bbox")
                    if ibbox and len(ibbox) == 4:
                        image_infos.append(
                            {
                                "xref": img_meta.get("xref", 0),
                                "bbox": [float(v) for v in ibbox],
                                "width": img_meta.get("width"),
                                "height": img_meta.get("height"),
                            }
                        )
            except Exception:
                try:
                    for img_tup in page.get_images(full=True) or []:
                        xref = img_tup[0]
                        for irect in page.get_image_rects(xref):
                            image_infos.append(
                                {
                                    "xref": xref,
                                    "bbox": [float(irect.x0), float(irect.y0), float(irect.x1), float(irect.y1)],
                                    "width": None,
                                    "height": None,
                                }
                            )
                except Exception:
                    pass

            # Vector drawing bounding boxes
            drawing_rects: List[List[float]] = []
            try:
                for drw in page.get_drawings() or []:
                    dr = drw.get("rect")
                    if dr is not None:
                        drawing_rects.append([float(dr.x0), float(dr.y0), float(dr.x1), float(dr.y1)])
            except Exception:
                pass

            if render_pages:
                out_png = assets_dir / f"{doc_id}_page_{pno:02d}.png"
                pix = page.get_pixmap(dpi=150)
                if has_pil:
                    from PIL import Image  # type: ignore

                    im = Image.open(io.BytesIO(pix.tobytes("png")))
                    im.save(str(out_png), format="PNG")
                    rw, rh = im.size
                else:
                    pix.save(str(out_png))
                    rw, rh = pix.width, pix.height
                rendered_pages.append(
                    {
                        "doc_id": doc_id,
                        "page": pno,
                        "asset_path": str(out_png),
                        "width": int(rw),
                        "height": int(rh),
                    }
                )

            pages.append(
                {
                    "page": pno,
                    "width": pw,
                    "height": ph,
                    "text": page_text,
                    "blocks": sorted_blocks,
                    "images": image_infos,
                    "drawings": drawing_rects,
                    "tables": plumber_tables_by_page.get(pno, []),
                    "_fitz_page_idx": idx,
                }
            )

        return {
            "status": "ok",
            "page_count": page_count,
            "pages": pages,
            "rendered_pages": rendered_pages,
            "_fitz_doc_path": str(pdf_path),
        }
    finally:
        doc.close()


def _extract_pdf_with_pdfplumber(pdf_path: Path) -> Dict[str, Any]:
    import pdfplumber  # type: ignore

    pages: List[Dict[str, Any]] = []
    with pdfplumber.open(str(pdf_path)) as doc:
        for idx, page in enumerate(doc.pages, start=1):
            txt = page.extract_text() or ""
            tbls = page.extract_tables() or []
            pages.append(
                {
                    "page": idx,
                    "width": float(page.width or 612.0),
                    "height": float(page.height or 792.0),
                    "text": txt,
                    "blocks": [],
                    "images": [],
                    "drawings": [],
                    "tables": tbls,
                }
            )
    return {"status": "ok", "page_count": len(pages), "pages": pages, "rendered_pages": []}


def _extract_pdf_with_pypdf(pdf_path: Path) -> Dict[str, Any]:
    import pypdf  # type: ignore

    reader = pypdf.PdfReader(str(pdf_path))
    if getattr(reader, "is_encrypted", False):
        dec = 0
        try:
            dec = reader.decrypt("")
        except Exception:
            dec = 0
        if not dec:
            return {"status": "encrypted", "page_count": 0, "pages": [], "rendered_pages": []}
    pages: List[Dict[str, Any]] = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = page.extract_text() or ""
        pages.append(
            {
                "page": idx,
                "width": 612.0,
                "height": 792.0,
                "text": txt,
                "blocks": [],
                "images": [],
                "drawings": [],
                "tables": [],
            }
        )
    return {"status": "ok", "page_count": len(pages), "pages": pages, "rendered_pages": []}


def _extract_pdf_with_pdftotext(pdf_path: Path, pdftotext_bin: str) -> Dict[str, Any]:
    proc = subprocess.run(
        [pdftotext_bin, "-layout", str(pdf_path), "-"],
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    if proc.returncode != 0:
        raise RuntimeError(proc.stderr.strip() or f"pdftotext exited {proc.returncode}")
    raw_pages = proc.stdout.split("\x0c")
    if raw_pages and not raw_pages[-1].strip():
        raw_pages = raw_pages[:-1]
    if not raw_pages:
        raw_pages = [proc.stdout]
    pages: List[Dict[str, Any]] = []
    for idx, ptext in enumerate(raw_pages, start=1):
        pages.append(
            {
                "page": idx,
                "width": 612.0,
                "height": 792.0,
                "text": ptext.strip(),
                "blocks": [],
                "images": [],
                "drawings": [],
                "tables": [],
            }
        )
    return {"status": "ok", "page_count": len(pages), "pages": pages, "rendered_pages": []}


def _run_ocr_on_pdf(
    pdf_path: Path,
    pages: List[Dict[str, Any]],
    has_fitz: bool,
    pdftoppm_bin: Optional[str],
    has_pytesseract: bool,
    has_pil: bool,
    tesseract_bin: Optional[str],
) -> Tuple[bool, Optional[str]]:
    """Attempt per-page OCR on a scanned PDF. Returns (ocr_used, reason_if_failed)."""
    if not (has_pytesseract and has_pil) and not tesseract_bin:
        return False, "Neither pytesseract+PIL nor tesseract CLI is available."
    if not has_fitz and not pdftoppm_bin:
        return False, "Neither fitz nor pdftoppm is available to render PDF pages for OCR."

    with tempfile.TemporaryDirectory(prefix="ppt_ocr_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        page_images: List[Tuple[int, Path]] = []

        if has_fitz:
            try:
                import fitz  # type: ignore

                doc = fitz.open(str(pdf_path))
                try:
                    for idx in range(len(doc)):
                        pix = doc[idx].get_pixmap(dpi=200)
                        img_file = tmp_path / f"ocr_p{idx + 1:03d}.png"
                        pix.save(str(img_file))
                        page_images.append((idx + 1, img_file))
                finally:
                    doc.close()
            except Exception as exc:
                if not pdftoppm_bin:
                    return False, f"fitz page rendering failed: {exc}"

        if not page_images and pdftoppm_bin:
            prefix = tmp_path / "page"
            proc = subprocess.run(
                [pdftoppm_bin, "-png", "-r", "200", str(pdf_path), str(prefix)],
                capture_output=True,
                text=True,
                timeout=60,
                check=False,
            )
            if proc.returncode != 0:
                return False, f"pdftoppm failed: {proc.stderr.strip()}"
            rendered = sorted(tmp_path.glob("page-*.png"))
            for idx, img_file in enumerate(rendered, start=1):
                page_images.append((idx, img_file))

        if not page_images:
            return False, "No page images produced for OCR."

        ocr_any = False
        for pno, img_file in page_images:
            ocr_text = ""
            if has_pytesseract and has_pil:
                try:
                    import pytesseract  # type: ignore
                    from PIL import Image  # type: ignore

                    with Image.open(str(img_file)) as im:
                        ocr_text = pytesseract.image_to_string(im) or ""
                except Exception:
                    ocr_text = ""
            if not ocr_text and tesseract_bin:
                try:
                    proc = subprocess.run(
                        [tesseract_bin, str(img_file), "stdout"],
                        capture_output=True,
                        text=True,
                        timeout=30,
                        check=False,
                    )
                    if proc.returncode == 0:
                        ocr_text = proc.stdout or ""
                except Exception:
                    ocr_text = ""
            if ocr_text.strip():
                ocr_any = True
                if 1 <= pno <= len(pages):
                    existing = pages[pno - 1].get("text", "").strip()
                    pages[pno - 1]["text"] = (
                        f"{existing}\n{ocr_text.strip()}".strip() if existing else ocr_text.strip()
                    )

        if not ocr_any:
            return False, "OCR engine produced empty output on all pages."
        return True, None


# ---------------------------------------------------------------------------
# Figure Cropping (Raster + Vector Region Render)
# ---------------------------------------------------------------------------


def _rects_intersect(a: Sequence[float], b: Sequence[float]) -> bool:
    return not (a[2] <= b[0] or b[2] <= a[0] or a[3] <= b[1] or b[3] <= a[1])


def _crop_figure_asset_fitz(
    fitz_doc: Any,
    page_dict: Dict[str, Any],
    caption_bbox: Optional[List[float]],
    norm_id: str,
    out_png: Path,
    has_pil: bool,
) -> Optional[Dict[str, Any]]:
    """Crop raster or vector figure near caption_bbox into out_png."""
    if not has_pil:
        return None
    from PIL import Image  # type: ignore

    pno_idx = int(page_dict.get("_fitz_page_idx", page_dict["page"] - 1))
    page = fitz_doc[pno_idx]
    pw = float(page_dict.get("width") or page.rect.width)
    ph = float(page_dict.get("height") or page.rect.height)
    images = page_dict.get("images") or []
    blocks = page_dict.get("blocks") or []
    drawings = page_dict.get("drawings") or []

    # Fallback caption_bbox near middle if exact block wasn't matched
    if caption_bbox is None:
        cap_box = [pw * 0.08, ph * 0.55, pw * 0.92, ph * 0.60]
    else:
        cap_box = caption_bbox

    cap_cx = (cap_box[0] + cap_box[2]) * 0.5
    cap_w = cap_box[2] - cap_box[0]

    # 1) Try matching an embedded raster image near caption
    best_img: Optional[Dict[str, Any]] = None
    best_score = float("inf")
    for img in images:
        ib = img["bbox"]
        iw = ib[2] - ib[0]
        ih = ib[3] - ib[1]
        if iw < 35.0 or ih < 35.0:
            continue
        # Prefer images in same column or horizontally overlapping caption
        horiz_overlap = min(ib[2], cap_box[2]) - max(ib[0], cap_box[0])
        if cap_w < pw * 0.52 and horiz_overlap < -pw * 0.15:
            continue
        # Vertical distance: prefer image above caption (bottom-captioned)
        if ib[3] <= cap_box[1] + 15.0:
            vdist = max(0.0, cap_box[1] - ib[3])
        else:
            vdist = max(0.0, ib[1] - cap_box[3]) + 80.0
        icx = (ib[0] + ib[2]) * 0.5
        score = vdist + abs(icx - cap_cx) * 0.25
        if vdist < ph * 0.65 and score < best_score:
            best_score = score
            best_img = img

    if best_img is not None:
        xref = int(best_img.get("xref") or 0)
        if xref > 0:
            try:
                extracted = fitz_doc.extract_image(xref)
                img_bytes = extracted.get("image")
                if img_bytes:
                    im = Image.open(io.BytesIO(img_bytes))
                    if im.mode not in ("RGB", "RGBA"):
                        im = im.convert("RGB")
                    if im.width >= 40 and im.height >= 40:
                        out_png.parent.mkdir(parents=True, exist_ok=True)
                        im.save(str(out_png), format="PNG")
                        return {
                            "asset_path": str(out_png),
                            "width": int(im.width),
                            "height": int(im.height),
                            "extraction_method": "raster",
                        }
            except Exception:
                pass
        # Render image bbox if raw extract_image failed
        import fitz  # type: ignore

        ib = best_img["bbox"]
        clip = fitz.Rect(
            max(0.0, ib[0] - 4.0),
            max(0.0, ib[1] - 4.0),
            min(pw, ib[2] + 4.0),
            min(ph, ib[3] + 4.0),
        )
        if clip.width >= 30 and clip.height >= 30:
            pix = page.get_pixmap(clip=clip, dpi=200)
            im = Image.open(io.BytesIO(pix.tobytes("png")))
            out_png.parent.mkdir(parents=True, exist_ok=True)
            im.save(str(out_png), format="PNG")
            return {
                "asset_path": str(out_png),
                "width": int(im.width),
                "height": int(im.height),
                "extraction_method": "raster",
            }

    # 2) Vector-drawn figure fallback: render region above (or below) caption
    import fitz  # type: ignore

    # Determine horizontal crop bounds
    if cap_w >= pw * 0.55 or caption_bbox is None:
        rx0, rx1 = pw * 0.05, pw * 0.95
    else:
        if cap_cx < pw * 0.5:
            rx0, rx1 = pw * 0.04, pw * 0.51
        else:
            rx0, rx1 = pw * 0.49, pw * 0.96
    rx0 = min(rx0, max(0.0, cap_box[0] - 8.0))
    rx1 = max(rx1, min(pw, cap_box[2] + 8.0))

    # Candidate region ABOVE caption (bottom-captioned figure)
    above_limit = max(24.0, cap_box[1] - ph * 0.48)
    for blk in blocks:
        bb = blk["bbox"]
        if bb == cap_box:
            continue
        # Only stop at blocks that overlap horizontally with [rx0, rx1] and are clearly above caption
        if bb[3] <= cap_box[1] - 8.0 and min(bb[2], rx1) > max(bb[0], rx0):
            # Ignore short internal labels inside vector diagram if vector drawings surround them
            txt = blk["text"].strip()
            is_long_prose = len(txt) > 90 or _FIGURE_CAPTION_RE.match(txt) or _TABLE_CAPTION_RE.match(txt)
            if is_long_prose:
                above_limit = max(above_limit, bb[3] + 4.0)

    # Refine with drawing rects inside horizontal window above caption
    cand_drawings_above = [
        dr
        for dr in drawings
        if dr[3] <= cap_box[1] - 2.0
        and dr[1] >= above_limit - 10.0
        and min(dr[2], rx1) > max(dr[0], rx0)
        and (dr[2] - dr[0]) < pw * 0.92
        and (dr[3] - dr[1]) < ph * 0.85
    ]

    above_height = (cap_box[1] - 4.0) - above_limit
    if cand_drawings_above:
        d_top = max(20.0, min(dr[1] for dr in cand_drawings_above) - 10.0)
        d_bot = min(cap_box[1] - 2.0, max(dr[3] for dr in cand_drawings_above) + 8.0)
        d_left = max(12.0, min(rx0, min(dr[0] for dr in cand_drawings_above) - 8.0))
        d_right = min(pw - 12.0, max(rx1, max(dr[2] for dr in cand_drawings_above) + 8.0))
        if (d_bot - d_top) >= 45.0:
            clip = fitz.Rect(d_left, d_top, d_right, d_bot)
            pix = page.get_pixmap(clip=clip, dpi=200)
            im = Image.open(io.BytesIO(pix.tobytes("png")))
            out_png.parent.mkdir(parents=True, exist_ok=True)
            im.save(str(out_png), format="PNG")
            return {
                "asset_path": str(out_png),
                "width": int(im.width),
                "height": int(im.height),
                "extraction_method": "vector_region_render",
            }

    if above_height >= 60.0:
        clip = fitz.Rect(rx0, above_limit, rx1, cap_box[1] - 4.0)
    else:
        # Top-captioned figure/table: render region BELOW caption
        below_limit = min(ph - 24.0, cap_box[3] + ph * 0.45)
        for blk in blocks:
            bb = blk["bbox"]
            if bb == cap_box:
                continue
            if bb[1] >= cap_box[3] + 8.0 and min(bb[2], rx1) > max(bb[0], rx0):
                txt = blk["text"].strip()
                if len(txt) > 90 or _FIGURE_CAPTION_RE.match(txt) or _TABLE_CAPTION_RE.match(txt):
                    below_limit = min(below_limit, bb[1] - 4.0)
        if below_limit - (cap_box[3] + 4.0) < 45.0:
            below_limit = min(ph - 20.0, cap_box[3] + max(80.0, ph * 0.25))
        clip = fitz.Rect(rx0, cap_box[3] + 4.0, rx1, below_limit)

    if clip.width < 40.0 or clip.height < 30.0:
        return None

    pix = page.get_pixmap(clip=clip, dpi=200)
    im = Image.open(io.BytesIO(pix.tobytes("png")))
    out_png.parent.mkdir(parents=True, exist_ok=True)
    im.save(str(out_png), format="PNG")
    return {
        "asset_path": str(out_png),
        "width": int(im.width),
        "height": int(im.height),
        "extraction_method": "vector_region_render",
    }


# ---------------------------------------------------------------------------
# Section, Figure, Table, Numeric Claim & Equation Extraction
# ---------------------------------------------------------------------------


def _segment_sections(
    pages: Sequence[Dict[str, Any]], doc_id: str
) -> List[Dict[str, Any]]:
    """Segment pages into academic sections with start_page, end_page, char_count."""
    markers: List[Tuple[int, int, str, str]] = []  # (page_no, line_idx, title, body_start_text)
    page_lines: List[Tuple[int, List[str]]] = []

    for p in pages:
        pno = int(p["page"])
        lines = [ln.rstrip() for ln in (p.get("text") or "").splitlines()]
        page_lines.append((pno, lines))
        for l_idx, raw_line in enumerate(lines):
            stripped = _clean_line(raw_line)
            if not stripped or len(stripped) > 95:
                continue
            if _FIGURE_CAPTION_RE.match(stripped) or _TABLE_CAPTION_RE.match(stripped):
                continue
            m_known = _KNOWN_HEADING_RE.match(stripped)
            if m_known:
                markers.append((pno, l_idx, m_known.group("title").strip(), stripped))
                continue
            m_num = _NUMBERED_HEADING_RE.match(stripped)
            if m_num:
                title_part = m_num.group("title").strip()
                # Avoid false positives like "2024 Benchmark on 100 samples." or math equations
                if (
                    not title_part.endswith(".")
                    and not re.match(r"^\d", m_num.group("num")) is False
                    and len(title_part.split()) <= 10
                    and "=" not in title_part
                    and "%" not in title_part
                ):
                    num_val = m_num.group("num")
                    if num_val.isdigit() and int(num_val) > 30:
                        continue
                    markers.append((pno, l_idx, stripped, stripped))

    if not markers:
        all_text = "\n".join(p.get("text") or "" for p in pages).strip()
        last_page = int(pages[-1]["page"]) if pages else 1
        return [
            {
                "doc_id": doc_id,
                "section_id": "sec_1",
                "title": "Document Body",
                "start_page": int(pages[0]["page"]) if pages else 1,
                "end_page": last_page,
                "char_count": len(all_text),
                "summary_excerpt": re.sub(r"\s+", " ", all_text)[:240],
            }
        ]

    # Flatten (pno, l_idx, line) stream to gather exact body between markers
    flat: List[Tuple[int, int, str]] = []
    for pno, lines in page_lines:
        for l_idx, line in enumerate(lines):
            flat.append((pno, l_idx, line))

    marker_positions: List[Tuple[int, str]] = []
    marker_set = {(pno, l_idx): title for pno, l_idx, title, _ in markers}
    for flat_idx, (pno, l_idx, _) in enumerate(flat):
        if (pno, l_idx) in marker_set:
            marker_positions.append((flat_idx, marker_set[(pno, l_idx)]))

    sections: List[Dict[str, Any]] = []
    for idx, (pos, title) in enumerate(marker_positions):
        end_pos = marker_positions[idx + 1][0] if idx + 1 < len(marker_positions) else len(flat)
        slice_items = flat[pos:end_pos]
        start_p = slice_items[0][0]
        end_p = slice_items[-1][0]
        body_lines = [item[2] for item in slice_items[1:]]
        body_text = re.sub(r"\s+", " ", "\n".join(body_lines)).strip()
        sections.append(
            {
                "doc_id": doc_id,
                "section_id": f"sec_{idx + 1}",
                "title": title,
                "start_page": start_p,
                "end_page": end_p,
                "char_count": len(body_text),
                "summary_excerpt": body_text[:240],
            }
        )
    return sections


def _section_for_page(sections: Sequence[Dict[str, Any]], page: Optional[int]) -> Optional[str]:
    if page is None or not sections:
        return sections[0]["section_id"] if sections else None
    chosen = sections[0]["section_id"]
    for sec in sections:
        if sec["start_page"] <= page <= sec["end_page"]:
            chosen = sec["section_id"]
    return chosen


def _find_block_bbox_for_caption(
    page_dict: Dict[str, Any], label: str, cap_snippet: str
) -> Optional[List[float]]:
    blocks = page_dict.get("blocks") or []
    if not blocks:
        return None
    low_label = re.sub(r"\s+", " ", label).lower().strip()
    low_snip = re.sub(r"\s+", " ", cap_snippet[:40]).lower().strip()
    for blk in blocks:
        btxt = re.sub(r"\s+", " ", blk["text"]).lower()
        if low_label and low_label in btxt:
            if not low_snip or low_snip[:16] in btxt:
                return blk["bbox"]
    for blk in blocks:
        btxt = re.sub(r"\s+", " ", blk["text"]).lower()
        if low_label and btxt.startswith(low_label[:8]):
            return blk["bbox"]
    return None


def _heuristic_table_from_lines(lines: Sequence[str], start_idx: int) -> Tuple[List[str], List[List[str]]]:
    """Extract table headers/rows from aligned text lines near a Table caption."""
    candidate_rows: List[List[str]] = []
    # Scan up to 20 lines after caption (and up to 10 lines before if bottom-captioned)
    scan_ranges = [
        range(start_idx + 1, min(len(lines), start_idx + 22)),
        range(max(0, start_idx - 12), start_idx),
    ]
    for r in scan_ranges:
        rows: List[List[str]] = []
        for idx in r:
            ln = lines[idx].strip()
            if not ln:
                if rows:
                    break
                continue
            if _TABLE_CAPTION_RE.match(ln) or _FIGURE_CAPTION_RE.match(ln):
                if rows:
                    break
                continue
            if "|" in ln:
                if _MD_TABLE_SEP_RE.match(ln):
                    continue
                cells = [c.strip() for c in ln.strip("|").split("|")]
                if len(cells) >= 2:
                    rows.append(cells)
                    continue
            # Multi-space separated columns
            parts = re.split(r"\s{2,}|\t+", ln)
            if len(parts) >= 2:
                rows.append([p.strip() for p in parts])
            elif rows:
                break
        if len(rows) >= 2:
            candidate_rows = rows
            break

    if not candidate_rows:
        return [], []
    headers = candidate_rows[0]
    body = candidate_rows[1:]
    return headers, body


def _clean_plumber_table(raw_table: Sequence[Sequence[Optional[str]]]) -> Tuple[List[str], List[List[str]]]:
    cleaned: List[List[str]] = []
    for row in raw_table:
        cells = [re.sub(r"\s+", " ", (c or "")).strip() for c in row]
        if any(cells):
            cleaned.append(cells)
    if not cleaned:
        return [], []
    return cleaned[0], cleaned[1:]


def _extract_figures_and_tables_from_pages(
    pages: Sequence[Dict[str, Any]],
    sections: Sequence[Dict[str, Any]],
    doc_id: str,
    crop_figures: bool,
    fitz_doc: Any,
    assets_dir: Path,
    has_pil: bool,
    uncertainties: List[Dict[str, Any]],
    used_asset_names: Set[str],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    figures: List[Dict[str, Any]] = []
    tables: List[Dict[str, Any]] = []
    seen_fig_ids: Set[str] = set()
    seen_tbl_ids: Set[str] = set()

    for p in pages:
        pno = int(p["page"])
        sec_id = _section_for_page(sections, pno)
        lines = (p.get("text") or "").splitlines()
        plumber_tbls = list(p.get("tables") or [])
        used_plumber_idx: Set[int] = set()

        i = 0
        while i < len(lines):
            line = _clean_line(lines[i])
            if not line:
                i += 1
                continue

            m_fig = _FIGURE_CAPTION_RE.match(line)
            if m_fig:
                label = m_fig.group("label").strip()
                cap_parts = [m_fig.group("caption").strip()] if m_fig.group("caption") else []
                # Gather continuation lines of caption
                j = i + 1
                while j < len(lines) and j < i + 6:
                    nxt = _clean_line(lines[j])
                    if (
                        not nxt
                        or _FIGURE_CAPTION_RE.match(nxt)
                        or _TABLE_CAPTION_RE.match(nxt)
                        or _KNOWN_HEADING_RE.match(nxt)
                        or _NUMBERED_HEADING_RE.match(nxt)
                    ):
                        break
                    # Stop if continuation looks like new paragraph (after ending period + long line)
                    if cap_parts and cap_parts[-1].endswith(".") and len(nxt) > 85:
                        break
                    cap_parts.append(nxt)
                    j += 1
                caption = re.sub(r"\s+", " ", " ".join(part for part in cap_parts if part)).strip()
                norm_id = normalize_ref_id(label)
                if norm_id and norm_id not in seen_fig_ids:
                    seen_fig_ids.add(norm_id)
                    bbox = _find_block_bbox_for_caption(p, label, caption)
                    fig_kind, conf, cues = classify_figure_caption(caption)
                    asset_info: Optional[Dict[str, Any]] = None
                    if crop_figures:
                        if fitz_doc is not None and has_pil:
                            base_name = norm_id.replace(":", "_")
                            if base_name in used_asset_names:
                                base_name = f"{doc_id}_{base_name}"
                            used_asset_names.add(base_name)
                            out_png = assets_dir / f"{base_name}.png"
                            asset_info = _crop_figure_asset_fitz(
                                fitz_doc=fitz_doc,
                                page_dict=p,
                                caption_bbox=bbox,
                                norm_id=norm_id,
                                out_png=out_png,
                                has_pil=has_pil,
                            )
                            if asset_info is None:
                                uncertainties.append(
                                    make_uncertainty(
                                        "FIGURE_ASSET_UNEXTRACTED",
                                        f"Could not crop image region for {norm_id} on page {pno}.",
                                        severity="warning",
                                        scope=doc_id,
                                    )
                                )
                        else:
                            uncertainties.append(
                                make_uncertainty(
                                    "FIGURE_ASSET_UNEXTRACTED",
                                    f"Cannot crop {norm_id} on page {pno}: fitz or PIL unavailable.",
                                    severity="warning",
                                    scope=doc_id,
                                )
                            )
                    figures.append(
                        make_figure_record(
                            figure_id=norm_id,
                            display_label=label,
                            doc_id=doc_id,
                            page=pno,
                            section_id=sec_id,
                            caption=caption,
                            bbox=bbox,
                            figure_kind=fig_kind,
                            classification_confidence=conf,
                            classification_cues=cues,
                            asset_path=asset_info["asset_path"] if asset_info else None,
                            extraction_method=asset_info["extraction_method"] if asset_info else None,
                            width=asset_info["width"] if asset_info else None,
                            height=asset_info["height"] if asset_info else None,
                        )
                    )
                i = j
                continue

            m_tbl = _TABLE_CAPTION_RE.match(line)
            if m_tbl:
                label = m_tbl.group("label").strip()
                cap_parts = [m_tbl.group("caption").strip()] if m_tbl.group("caption") else []
                j = i + 1
                while j < len(lines) and j < i + 4:
                    nxt = _clean_line(lines[j])
                    if (
                        not nxt
                        or _FIGURE_CAPTION_RE.match(nxt)
                        or _TABLE_CAPTION_RE.match(nxt)
                        or _KNOWN_HEADING_RE.match(nxt)
                        or _NUMBERED_HEADING_RE.match(nxt)
                        or "|" in nxt
                        or len(re.split(r"\s{2,}", nxt)) >= 3
                    ):
                        break
                    if cap_parts and cap_parts[-1].endswith(".") and len(nxt) > 85:
                        break
                    cap_parts.append(nxt)
                    j += 1
                caption = re.sub(r"\s+", " ", " ".join(part for part in cap_parts if part)).strip()
                norm_id = normalize_ref_id(label)
                if norm_id and norm_id not in seen_tbl_ids:
                    seen_tbl_ids.add(norm_id)
                    bbox = _find_block_bbox_for_caption(p, label, caption)
                    headers, rows = _heuristic_table_from_lines(lines, i)
                    # Prefer pdfplumber extracted table if available on this page
                    for pidx, raw_tbl in enumerate(plumber_tbls):
                        if pidx not in used_plumber_idx:
                            phdrs, prows = _clean_plumber_table(raw_tbl)
                            if phdrs:
                                headers, rows = phdrs, prows
                                used_plumber_idx.add(pidx)
                                break
                    tables.append(
                        make_table_record(
                            table_id=norm_id,
                            display_label=label,
                            doc_id=doc_id,
                            page=pno,
                            section_id=sec_id,
                            caption=caption,
                            bbox=bbox,
                            headers=headers,
                            rows=rows,
                            asset_path=None,
                        )
                    )
                i = j
                continue

            i += 1

        # Any uncaptioned pdfplumber tables remaining on this page
        for pidx, raw_tbl in enumerate(plumber_tbls):
            if pidx in used_plumber_idx:
                continue
            phdrs, prows = _clean_plumber_table(raw_tbl)
            if len(phdrs) >= 2 and len(prows) >= 1:
                auto_num = len(tables) + 1
                tid = f"table:auto_{pno}_{auto_num}"
                if tid not in seen_tbl_ids:
                    seen_tbl_ids.add(tid)
                    tables.append(
                        make_table_record(
                            table_id=tid,
                            display_label=f"Table (p.{pno})",
                            doc_id=doc_id,
                            page=pno,
                            section_id=sec_id,
                            caption=f"Extracted table on page {pno}",
                            bbox=None,
                            headers=phdrs,
                            rows=prows,
                            asset_path=None,
                        )
                    )

    return figures, tables


def _extract_numeric_claims_and_equations(
    pages: Sequence[Dict[str, Any]],
    sections: Sequence[Dict[str, Any]],
    doc_id: str,
    uncertainties: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    claims: List[Dict[str, Any]] = []
    equations: List[Dict[str, Any]] = []
    seen_claims: Set[Tuple[int, str, str]] = set()
    seen_eqs: Set[str] = set()
    claim_counter = 1
    eq_counter = 1
    flagged_garbled_pages: Set[int] = set()

    for p in pages:
        pno = int(p["page"])
        sec_id = _section_for_page(sections, pno)
        text = p.get("text") or ""

        # 1) Numeric claims with units
        for m in _NUMERIC_CLAIM_RE.finditer(text):
            val_str = m.group("val")
            unit_str = m.group("unit")
            err_str = m.group("err")
            num_val = _safe_float(val_str)
            value_text = m.group(0).strip()
            start = max(0, m.start() - 50)
            end = min(len(text), m.end() + 50)
            snippet = re.sub(r"\s+", " ", text[start:end]).strip()
            dedup_key = (pno, value_text, snippet[:40])
            if dedup_key in seen_claims:
                continue
            seen_claims.add(dedup_key)
            unit_full = f"±{err_str} {unit_str}" if err_str else unit_str
            claims.append(
                {
                    "claim_id": f"{doc_id}_claim_{claim_counter}",
                    "doc_id": doc_id,
                    "page": pno,
                    "section_id": sec_id,
                    "value_text": value_text,
                    "numeric_value": num_val,
                    "unit": unit_full,
                    "context_snippet": snippet,
                }
            )
            claim_counter += 1

        # 2) Equations & garbled / image-only formula detection
        has_replacement = "\ufffd" in text
        has_cid = bool(_CID_GARBLED_RE.search(text))
        blocks = p.get("blocks") or []
        images = p.get("images") or []

        for line in text.splitlines():
            stripped = _clean_line(line)
            if not stripped:
                continue
            line_garbled = ("\ufffd" in stripped) or bool(_CID_GARBLED_RE.search(stripped))
            eq_match = _EQ_REF_RE.search(stripped)
            trailing_eq = re.search(r"\((\d+(?:\.\d+)?)\)\s*$", stripped)
            looks_math = "=" in stripped and len(stripped) < 160 and (
                trailing_eq is not None or any(sym in stripped for sym in ("∑", "∏", "∫", "α", "β", "θ", "λ", "≤", "≥", "≈", "→", "^", "_"))
            )

            if eq_match or looks_math or line_garbled:
                eq_num = eq_match.group(1) if eq_match else (trailing_eq.group(1) if trailing_eq else str(eq_counter))
                eq_id = normalize_ref_id(f"eq:{eq_num}")
                if eq_id in seen_eqs:
                    if not line_garbled:
                        continue
                    eq_id = f"eq:{pno}_{eq_counter}"
                seen_eqs.add(eq_id)
                is_img_only = bool(line_garbled)
                equations.append(
                    {
                        "eq_id": eq_id,
                        "doc_id": doc_id,
                        "page": pno,
                        "text": stripped[:240],
                        "is_image_only": is_img_only,
                    }
                )
                eq_counter += 1
                if is_img_only and pno not in flagged_garbled_pages:
                    flagged_garbled_pages.add(pno)
                    uncertainties.append(
                        make_uncertainty(
                            "IMAGE_ONLY_FORMULA",
                            f"Garbled glyph/font encoding (\\ufffd or cid) near equation on page {pno} of {doc_id}.",
                            severity="warning",
                            scope=doc_id,
                        )
                    )

        # Check isolated image blocks near "Eq." / "Equation" blocks
        if blocks and images:
            for blk in blocks:
                if _EQ_REF_RE.search(blk["text"]):
                    bb = blk["bbox"]
                    for img in images:
                        ib = img["bbox"]
                        ih = ib[3] - ib[1]
                        iw = ib[2] - ib[0]
                        # Small/wide strip image vertically close to Eq. mention
                        if 10.0 <= ih <= 120.0 and iw >= 40.0 and abs(ib[1] - bb[1]) < 140.0:
                            eq_id = f"eq:img_{pno}_{eq_counter}"
                            if eq_id not in seen_eqs:
                                seen_eqs.add(eq_id)
                                equations.append(
                                    {
                                        "eq_id": eq_id,
                                        "doc_id": doc_id,
                                        "page": pno,
                                        "text": _clean_line(blk["text"])[:200],
                                        "is_image_only": True,
                                    }
                                )
                                eq_counter += 1
                                if pno not in flagged_garbled_pages:
                                    flagged_garbled_pages.add(pno)
                                    uncertainties.append(
                                        make_uncertainty(
                                            "IMAGE_ONLY_FORMULA",
                                            f"Isolated image block near equation reference on page {pno} of {doc_id}.",
                                            severity="warning",
                                            scope=doc_id,
                                        )
                                    )

        if (has_replacement or has_cid) and pno not in flagged_garbled_pages:
            flagged_garbled_pages.add(pno)
            equations.append(
                {
                    "eq_id": f"eq:garbled_p{pno}",
                    "doc_id": doc_id,
                    "page": pno,
                    "text": "[garbled formula or symbol glyphs detected on page]",
                    "is_image_only": True,
                }
            )
            uncertainties.append(
                make_uncertainty(
                    "IMAGE_ONLY_FORMULA",
                    f"Unicode replacement or (cid:...) glyphs detected on page {pno} of {doc_id}.",
                    severity="warning",
                    scope=doc_id,
                )
            )

    return claims, equations


# ---------------------------------------------------------------------------
# Non-PDF Material Parsers (.tex, .md, .txt, .csv, .json)
# ---------------------------------------------------------------------------


def _extract_braced_arg(text: str, start_brace: int) -> Tuple[str, int]:
    """Extract balanced {...} content starting at index of '{'."""
    if start_brace >= len(text) or text[start_brace] != "{":
        return "", start_brace
    depth = 0
    pos = start_brace
    buf: List[str] = []
    while pos < len(text):
        ch = text[pos]
        if ch == "\\" and pos + 1 < len(text):
            buf.append(text[pos : pos + 2])
            pos += 2
            continue
        if ch == "{":
            if depth > 0:
                buf.append(ch)
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return "".join(buf), pos + 1
            buf.append(ch)
        else:
            if depth > 0:
                buf.append(ch)
        pos += 1
    return "".join(buf), pos


def _strip_tex_markup(text: str) -> str:
    cleaned = re.sub(r"\\(?:textbf|textit|emph|texttt|mathrm|underline)\{([^{}]*)\}", r"\1", text)
    cleaned = re.sub(r"\\cite[pt]?\{[^}]*\}", "", cleaned)
    cleaned = re.sub(r"\\ref\{([^}]*)\}", r"\1", cleaned)
    cleaned = re.sub(r"\\[a-zA-Z]+\*?(?:\[[^\]]*\])?", " ", cleaned)
    cleaned = cleaned.replace("{", "").replace("}", "").replace("~", " ")
    return re.sub(r"\s+", " ", cleaned).strip()


def _parse_tex_material(
    path: Path, doc_id: str, has_pil: bool
) -> Dict[str, Any]:
    raw = path.read_text(encoding="utf-8", errors="replace")
    # Remove unescaped % comments
    no_comments = "\n".join(re.sub(r"(?<!\\)%.*$", "", ln) for ln in raw.splitlines())

    # Sections
    sections: List[Dict[str, Any]] = []
    sec_matches = list(re.finditer(r"\\(?:sub)*section\*?\{", no_comments))
    if sec_matches:
        for idx, m in enumerate(sec_matches):
            title_raw, body_start = _extract_braced_arg(no_comments, m.end() - 1)
            body_end = sec_matches[idx + 1].start() if idx + 1 < len(sec_matches) else len(no_comments)
            body_txt = _strip_tex_markup(no_comments[body_start:body_end])
            sections.append(
                {
                    "doc_id": doc_id,
                    "section_id": f"sec_{idx + 1}",
                    "title": _strip_tex_markup(title_raw) or f"Section {idx + 1}",
                    "start_page": 1,
                    "end_page": 1,
                    "char_count": len(body_txt),
                    "summary_excerpt": body_txt[:240],
                }
            )
    else:
        plain = _strip_tex_markup(no_comments)
        sections.append(
            {
                "doc_id": doc_id,
                "section_id": "sec_1",
                "title": "LaTeX Document",
                "start_page": 1,
                "end_page": 1,
                "char_count": len(plain),
                "summary_excerpt": plain[:240],
            }
        )

    figures: List[Dict[str, Any]] = []
    for idx, m in enumerate(
        re.finditer(r"\\begin\{figure\*?\}(.*?)\\end\{figure\*?\}", no_comments, re.DOTALL),
        start=1,
    ):
        env = m.group(1)
        cap_m = re.search(r"\\caption\*?(?:\[[^\]]*\])?\{", env)
        caption = ""
        if cap_m:
            cap_raw, _ = _extract_braced_arg(env, cap_m.end() - 1)
            caption = _strip_tex_markup(cap_raw)
        inc_m = re.search(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]+)\}", env)
        asset_path: Optional[str] = None
        width: Optional[int] = None
        height: Optional[int] = None
        ext_method: Optional[str] = None
        if inc_m:
            cand = (path.parent / inc_m.group(1).strip()).resolve()
            if not cand.exists():
                for ext in (".png", ".jpg", ".jpeg", ".pdf"):
                    if cand.with_suffix(ext).exists():
                        cand = cand.with_suffix(ext)
                        break
            if cand.exists():
                asset_path = str(cand)
                ext_method = "tex_includegraphics"
                if has_pil and cand.suffix.lower() in (".png", ".jpg", ".jpeg"):
                    try:
                        from PIL import Image  # type: ignore

                        with Image.open(str(cand)) as im:
                            width, height = im.size
                    except Exception:
                        pass
        fig_kind, conf, cues = classify_figure_caption(caption)
        figures.append(
            make_figure_record(
                figure_id=f"fig:{idx}",
                display_label=f"Figure {idx}",
                doc_id=doc_id,
                page=1,
                section_id=sections[0]["section_id"] if sections else None,
                caption=caption,
                bbox=None,
                figure_kind=fig_kind,
                classification_confidence=conf,
                classification_cues=cues,
                asset_path=asset_path,
                extraction_method=ext_method,
                width=width,
                height=height,
            )
        )

    tables: List[Dict[str, Any]] = []
    for idx, m in enumerate(
        re.finditer(r"\\begin\{table\*?\}(.*?)\\end\{table\*?\}", no_comments, re.DOTALL),
        start=1,
    ):
        env = m.group(1)
        cap_m = re.search(r"\\caption\*?(?:\[[^\]]*\])?\{", env)
        caption = ""
        if cap_m:
            cap_raw, _ = _extract_braced_arg(env, cap_m.end() - 1)
            caption = _strip_tex_markup(cap_raw)
        tab_m = re.search(r"\\begin\{tabular\}(?:\{[^}]*\})?(.*?)\\end\{tabular\}", env, re.DOTALL)
        headers: List[str] = []
        rows: List[List[str]] = []
        if tab_m:
            tbody = tab_m.group(1)
            for row_str in re.split(r"\\\\", tbody):
                row_clean = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|cline\{[^}]*\})", "", row_str).strip()
                if not row_clean:
                    continue
                cells = [_strip_tex_markup(c) for c in row_clean.split("&")]
                if any(cells):
                    if not headers:
                        headers = cells
                    else:
                        rows.append(cells)
        tables.append(
            make_table_record(
                table_id=f"table:{idx}",
                display_label=f"Table {idx}",
                doc_id=doc_id,
                page=1,
                section_id=sections[0]["section_id"] if sections else None,
                caption=caption,
                bbox=None,
                headers=headers,
                rows=rows,
                asset_path=None,
            )
        )

    plain_for_claims = _strip_tex_markup(no_comments)
    fake_pages = [{"page": 1, "text": plain_for_claims, "blocks": [], "images": []}]
    uncertainties: List[Dict[str, Any]] = []
    claims, equations = _extract_numeric_claims_and_equations(
        fake_pages, sections, doc_id, uncertainties
    )
    # Also capture \begin{equation} / \[...\] blocks
    for idx, m in enumerate(
        re.finditer(r"\\begin\{(?:equation|align)\*?\}(.*?)\\end\{(?:equation|align)\*?\}", no_comments, re.DOTALL),
        start=1,
    ):
        equations.append(
            {
                "eq_id": f"eq:tex_{idx}",
                "doc_id": doc_id,
                "page": 1,
                "text": re.sub(r"\s+", " ", m.group(1)).strip()[:240],
                "is_image_only": False,
            }
        )

    return {
        "doc": {
            "doc_id": doc_id,
            "path": str(path),
            "format": "tex",
            "status": "ok",
            "extractor_used": "stdlib_tex",
            "ocr_used": False,
            "page_count": 1,
            "mean_chars_per_page": float(len(plain_for_claims)),
            "char_count": len(plain_for_claims),
        },
        "sections": sections,
        "figures": figures,
        "tables": tables,
        "numeric_claims": claims,
        "equations": equations,
        "uncertainty": uncertainties,
    }


def _parse_text_or_md_material(
    path: Path, doc_id: str, fmt: str, has_pil: bool
) -> Dict[str, Any]:
    raw = path.read_text(encoding="utf-8", errors="replace")
    lines = raw.splitlines()
    sections: List[Dict[str, Any]] = []
    if fmt == "md":
        markers: List[Tuple[int, str]] = []
        for idx, ln in enumerate(lines):
            hm = _MD_HEADING_RE.match(ln)
            if hm:
                markers.append((idx, hm.group(2).strip()))
        if markers:
            for s_idx, (pos, title) in enumerate(markers):
                end_pos = markers[s_idx + 1][0] if s_idx + 1 < len(markers) else len(lines)
                body = re.sub(r"\s+", " ", "\n".join(lines[pos + 1 : end_pos])).strip()
                sections.append(
                    {
                        "doc_id": doc_id,
                        "section_id": f"sec_{s_idx + 1}",
                        "title": title,
                        "start_page": 1,
                        "end_page": 1,
                        "char_count": len(body),
                        "summary_excerpt": body[:240],
                    }
                )
    fake_pages = [{"page": 1, "text": raw, "blocks": [], "images": [], "tables": []}]
    if not sections:
        sections = _segment_sections(fake_pages, doc_id)

    uncertainties: List[Dict[str, Any]] = []
    figures, tables = _extract_figures_and_tables_from_pages(
        pages=fake_pages,
        sections=sections,
        doc_id=doc_id,
        crop_figures=False,
        fitz_doc=None,
        assets_dir=Path("."),
        has_pil=has_pil,
        uncertainties=uncertainties,
        used_asset_names=set(),
    )

    # Also capture markdown image links ![alt](src)
    if fmt == "md":
        seen_figs = {f["figure_id"] for f in figures}
        for idx, m in enumerate(_MD_IMAGE_RE.finditer(raw), start=len(figures) + 1):
            alt = m.group("alt").strip()
            src = m.group("src").strip()
            cand = (path.parent / src).resolve()
            asset_path = str(cand) if cand.exists() else None
            fid = normalize_ref_id(alt) if re.search(r"(?:fig|figure|图)", alt, re.I) else f"fig:{idx}"
            if fid in seen_figs:
                fid = f"fig:{idx}"
            seen_figs.add(fid)
            fig_kind, conf, cues = classify_figure_caption(alt)
            figures.append(
                make_figure_record(
                    figure_id=fid,
                    display_label=alt or f"Figure {idx}",
                    doc_id=doc_id,
                    page=1,
                    section_id=sections[0]["section_id"] if sections else None,
                    caption=alt,
                    bbox=None,
                    figure_kind=fig_kind,
                    classification_confidence=conf,
                    classification_cues=cues,
                    asset_path=asset_path,
                    extraction_method="markdown_image" if asset_path else None,
                )
            )

        # Capture uncaptioned Markdown tables
        i = 0
        while i < len(lines):
            if "|" in lines[i] and i + 1 < len(lines) and _MD_TABLE_SEP_RE.match(lines[i + 1]):
                hdrs = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                rows: List[List[str]] = []
                j = i + 2
                while j < len(lines) and "|" in lines[j] and lines[j].strip():
                    rows.append([c.strip() for c in lines[j].strip().strip("|").split("|")])
                    j += 1
                if not any(t.get("headers") == hdrs for t in tables):
                    t_num = len(tables) + 1
                    tables.append(
                        make_table_record(
                            table_id=f"table:{t_num}",
                            display_label=f"Table {t_num}",
                            doc_id=doc_id,
                            page=1,
                            section_id=sections[0]["section_id"] if sections else None,
                            caption="",
                            headers=hdrs,
                            rows=rows,
                        )
                    )
                i = j
                continue
            i += 1

    claims, equations = _extract_numeric_claims_and_equations(
        fake_pages, sections, doc_id, uncertainties
    )
    return {
        "doc": {
            "doc_id": doc_id,
            "path": str(path),
            "format": fmt,
            "status": "ok",
            "extractor_used": f"stdlib_{fmt}",
            "ocr_used": False,
            "page_count": 1,
            "mean_chars_per_page": float(len(raw)),
            "char_count": len(raw),
        },
        "sections": sections,
        "figures": figures,
        "tables": tables,
        "numeric_claims": claims,
        "equations": equations,
        "uncertainty": uncertainties,
    }


def _parse_csv_material(path: Path, doc_id: str) -> Dict[str, Any]:
    raw = path.read_text(encoding="utf-8", errors="replace")
    reader = csv.reader(io.StringIO(raw))
    all_rows = [row for row in reader if any(c.strip() for c in row)]
    headers = all_rows[0] if all_rows else []
    body = all_rows[1:] if len(all_rows) > 1 else []
    sections = [
        {
            "doc_id": doc_id,
            "section_id": "sec_1",
            "title": f"CSV Data: {path.name}",
            "start_page": 1,
            "end_page": 1,
            "char_count": len(raw),
            "summary_excerpt": ", ".join(headers)[:240],
        }
    ]
    tables = [
        make_table_record(
            table_id="table:1",
            display_label=f"Table 1 ({path.name})",
            doc_id=doc_id,
            page=1,
            section_id="sec_1",
            caption=f"Tabular data from {path.name}",
            headers=headers,
            rows=body,
        )
    ]
    uncertainties: List[Dict[str, Any]] = []
    fake_pages = [{"page": 1, "text": raw, "blocks": [], "images": []}]
    claims, equations = _extract_numeric_claims_and_equations(
        fake_pages, sections, doc_id, uncertainties
    )
    return {
        "doc": {
            "doc_id": doc_id,
            "path": str(path),
            "format": "csv",
            "status": "ok",
            "extractor_used": "stdlib_csv",
            "ocr_used": False,
            "page_count": 1,
            "mean_chars_per_page": float(len(raw)),
            "char_count": len(raw),
        },
        "sections": sections,
        "figures": [],
        "tables": tables,
        "numeric_claims": claims,
        "equations": equations,
        "uncertainty": uncertainties,
    }


def _parse_json_material(path: Path, doc_id: str) -> Dict[str, Any]:
    raw = path.read_text(encoding="utf-8", errors="replace")
    try:
        data = json.loads(raw)
        pretty = json.dumps(data, ensure_ascii=False, indent=2)
    except Exception:
        pretty = raw
    sections = [
        {
            "doc_id": doc_id,
            "section_id": "sec_1",
            "title": f"JSON Material: {path.name}",
            "start_page": 1,
            "end_page": 1,
            "char_count": len(pretty),
            "summary_excerpt": re.sub(r"\s+", " ", pretty)[:240],
        }
    ]
    uncertainties: List[Dict[str, Any]] = []
    fake_pages = [{"page": 1, "text": pretty, "blocks": [], "images": []}]
    claims, equations = _extract_numeric_claims_and_equations(
        fake_pages, sections, doc_id, uncertainties
    )
    return {
        "doc": {
            "doc_id": doc_id,
            "path": str(path),
            "format": "json",
            "status": "ok",
            "extractor_used": "stdlib_json",
            "ocr_used": False,
            "page_count": 1,
            "mean_chars_per_page": float(len(pretty)),
            "char_count": len(pretty),
        },
        "sections": sections,
        "figures": [],
        "tables": [],
        "numeric_claims": claims,
        "equations": equations,
        "uncertainty": uncertainties,
    }


# ---------------------------------------------------------------------------
# Main Document Processing & CLI
# ---------------------------------------------------------------------------


def _process_pdf_document(
    pdf_path: Path,
    doc_id: str,
    work_dir: Path,
    render_pages: bool,
    crop_figures: bool,
    ocr_auto: bool,
    py_caps: Dict[str, Dict[str, Any]],
    bin_caps: Dict[str, Optional[str]],
    used_asset_names: Set[str],
    force_stdlib: bool = False,
) -> Dict[str, Any]:
    uncertainties: List[Dict[str, Any]] = []
    has_fitz = (not force_stdlib) and bool(py_caps.get("fitz", {}).get("available"))
    has_plumber = (not force_stdlib) and bool(py_caps.get("pdfplumber", {}).get("available"))
    has_pypdf = (not force_stdlib) and bool(py_caps.get("pypdf", {}).get("available"))
    has_pil = bool(py_caps.get("PIL", {}).get("available"))
    has_pytess = bool(py_caps.get("pytesseract", {}).get("available"))
    pdftotext_bin = None if force_stdlib else bin_caps.get("pdftotext")
    pdftoppm_bin = None if force_stdlib else bin_caps.get("pdftoppm")
    tesseract_bin = bin_caps.get("tesseract")

    if not pdf_path.exists():
        uncertainties.append(
            make_uncertainty("MISSING_PDF", f"PDF file not found: {pdf_path}", severity="error", scope=doc_id)
        )
        return {
            "doc": {
                "doc_id": doc_id,
                "path": str(pdf_path),
                "format": "pdf",
                "status": "error",
                "extractor_used": None,
                "ocr_used": False,
                "page_count": 0,
                "mean_chars_per_page": 0.0,
                "char_count": 0,
            },
            "sections": [],
            "figures": [],
            "tables": [],
            "numeric_claims": [],
            "equations": [],
            "rendered_pages": [],
            "uncertainty": uncertainties,
        }

    # Check header encryption marker early (may still attempt fitz/pypdf if empty password works)
    header_encrypted = is_pdf_encrypted_header(pdf_path)

    extracted: Optional[Dict[str, Any]] = None
    extractor_used: Optional[str] = None

    if has_fitz:
        try:
            extracted = _extract_pdf_with_fitz(
                pdf_path=pdf_path,
                doc_id=doc_id,
                work_dir=work_dir,
                render_pages=render_pages,
                crop_figures=crop_figures,
                has_pdfplumber=has_plumber,
                has_pil=has_pil,
            )
            extractor_used = "fitz"
        except Exception as exc:
            uncertainties.append(
                make_uncertainty("FITZ_EXTRACT_ERROR", f"fitz failed on {pdf_path}: {exc}", severity="warning", scope=doc_id)
            )
            extracted = None

    if extracted is None and has_plumber:
        try:
            extracted = _extract_pdf_with_pdfplumber(pdf_path)
            extractor_used = "pdfplumber"
        except Exception as exc:
            uncertainties.append(
                make_uncertainty("PDFPLUMBER_EXTRACT_ERROR", f"pdfplumber failed on {pdf_path}: {exc}", severity="warning", scope=doc_id)
            )
            extracted = None

    if extracted is None and has_pypdf:
        try:
            extracted = _extract_pdf_with_pypdf(pdf_path)
            extractor_used = "pypdf"
        except Exception as exc:
            uncertainties.append(
                make_uncertainty("PYPDF_EXTRACT_ERROR", f"pypdf failed on {pdf_path}: {exc}", severity="warning", scope=doc_id)
            )
            extracted = None

    if extracted is None and pdftotext_bin and not header_encrypted:
        try:
            extracted = _extract_pdf_with_pdftotext(pdf_path, pdftotext_bin)
            extractor_used = "pdftotext"
        except Exception as exc:
            uncertainties.append(
                make_uncertainty("PDFTOTEXT_EXTRACT_ERROR", f"pdftotext failed on {pdf_path}: {exc}", severity="warning", scope=doc_id)
            )
            extracted = None

    if extracted is None:
        if header_encrypted:
            uncertainties.append(
                make_uncertainty(
                    "ENCRYPTED_PDF_DETECTED",
                    f"PDF is encrypted and cannot be read without a password: {pdf_path}",
                    severity="error",
                    scope=doc_id,
                )
            )
            return {
                "doc": {
                    "doc_id": doc_id,
                    "path": str(pdf_path),
                    "format": "pdf",
                    "status": "encrypted",
                    "extractor_used": None,
                    "ocr_used": False,
                    "page_count": 0,
                    "mean_chars_per_page": 0.0,
                    "char_count": 0,
                },
                "sections": [],
                "figures": [],
                "tables": [],
                "numeric_claims": [],
                "equations": [],
                "rendered_pages": [],
                "uncertainty": uncertainties,
            }

        # Pure-stdlib zlib stream scan fallback
        uncertainties.append(
            make_uncertainty(
                "missing_extractor",
                "Primary PDF extractors (fitz, pdfplumber, pypdf, pdftotext) unavailable; used pure-stdlib zlib PDF stream fallback.",
                severity="warning",
                scope=doc_id,
            )
        )
        pages_fb, pcount_fb = _extract_pdf_stdlib_zlib(pdf_path)
        extracted = {
            "status": "ok",
            "page_count": pcount_fb,
            "pages": pages_fb,
            "rendered_pages": [],
        }
        extractor_used = "stdlib_zlib"

    if extracted.get("status") == "encrypted":
        uncertainties.append(
            make_uncertainty(
                "ENCRYPTED_PDF_DETECTED",
                f"PDF is encrypted and cannot be read without a password: {pdf_path}",
                severity="error",
                scope=doc_id,
            )
        )
        return {
            "doc": {
                "doc_id": doc_id,
                "path": str(pdf_path),
                "format": "pdf",
                "status": "encrypted",
                "extractor_used": extractor_used,
                "ocr_used": False,
                "page_count": int(extracted.get("page_count") or 0),
                "mean_chars_per_page": 0.0,
                "char_count": 0,
            },
            "sections": [],
            "figures": [],
            "tables": [],
            "numeric_claims": [],
            "equations": [],
            "rendered_pages": [],
            "uncertainty": uncertainties,
        }

    pages: List[Dict[str, Any]] = extracted.get("pages") or []
    page_count = int(extracted.get("page_count") or len(pages))
    total_chars = sum(len((p.get("text") or "").strip()) for p in pages)
    mean_chars = (total_chars / float(page_count)) if page_count > 0 else 0.0
    ocr_used = False
    doc_status = "ok"

    # Scanned-PDF detection
    if page_count > 0 and mean_chars < LOW_TEXT_CHARS_PER_PAGE_THRESHOLD:
        if ocr_auto:
            ocr_ok, ocr_reason = _run_ocr_on_pdf(
                pdf_path=pdf_path,
                pages=pages,
                has_fitz=has_fitz,
                pdftoppm_bin=pdftoppm_bin,
                has_pytesseract=has_pytess,
                has_pil=has_pil,
                tesseract_bin=tesseract_bin,
            )
            if ocr_ok:
                ocr_used = True
                total_chars = sum(len((p.get("text") or "").strip()) for p in pages)
                mean_chars = total_chars / float(page_count)
                uncertainties.append(
                    make_uncertainty(
                        "OCR_EXTRACTED_TEXT",
                        f"Scanned PDF detected (<80 chars/page); OCR extracted {total_chars} chars across {page_count} pages.",
                        severity="info",
                        scope=doc_id,
                    )
                )
            else:
                doc_status = "partial"
                uncertainties.append(
                    make_uncertainty(
                        "SCANNED_PDF_OCR_UNAVAILABLE",
                        f"Scanned PDF detected ({mean_chars:.1f} chars/page < 80) and OCR failed/unavailable: {ocr_reason}",
                        severity="warning",
                        scope=doc_id,
                    )
                )
        else:
            doc_status = "partial"
            uncertainties.append(
                make_uncertainty(
                    "SCANNED_PDF_DETECTED",
                    f"Low text density ({mean_chars:.1f} chars/page < 80); PDF appears scanned/image-only (enable --ocr-auto to attempt OCR).",
                    severity="warning",
                    scope=doc_id,
                )
            )

    # Render pages via pdftoppm if requested and fitz didn't already render them
    rendered_pages = list(extracted.get("rendered_pages") or [])
    if render_pages and not rendered_pages:
        if pdftoppm_bin:
            assets_dir = work_dir / "paper_assets"
            assets_dir.mkdir(parents=True, exist_ok=True)
            prefix = assets_dir / f"{doc_id}_page"
            proc = subprocess.run(
                [pdftoppm_bin, "-png", "-r", "150", str(pdf_path), str(prefix)],
                capture_output=True,
                text=True,
                timeout=60,
                check=False,
            )
            if proc.returncode == 0:
                for p_idx, png_path in enumerate(sorted(assets_dir.glob(f"{doc_id}_page-*.png")), start=1):
                    w, h = None, None
                    if has_pil:
                        try:
                            from PIL import Image  # type: ignore

                            with Image.open(str(png_path)) as im:
                                w, h = im.size
                        except Exception:
                            pass
                    rendered_pages.append(
                        {"doc_id": doc_id, "page": p_idx, "asset_path": str(png_path), "width": w, "height": h}
                    )
        else:
            uncertainties.append(
                make_uncertainty(
                    "PAGE_RENDER_UNAVAILABLE",
                    "Requested --render-pages, but neither fitz nor pdftoppm is available.",
                    severity="warning",
                    scope=doc_id,
                )
            )

    sections = _segment_sections(pages, doc_id)

    fitz_doc = None
    if crop_figures and has_fitz and extracted.get("_fitz_doc_path"):
        try:
            import fitz  # type: ignore

            fitz_doc = fitz.open(extracted["_fitz_doc_path"])
        except Exception:
            fitz_doc = None

    try:
        figures, tables = _extract_figures_and_tables_from_pages(
            pages=pages,
            sections=sections,
            doc_id=doc_id,
            crop_figures=crop_figures,
            fitz_doc=fitz_doc,
            assets_dir=work_dir / "paper_assets",
            has_pil=has_pil,
            uncertainties=uncertainties,
            used_asset_names=used_asset_names,
        )
    finally:
        if fitz_doc is not None:
            fitz_doc.close()

    claims, equations = _extract_numeric_claims_and_equations(
        pages=pages,
        sections=sections,
        doc_id=doc_id,
        uncertainties=uncertainties,
    )

    return {
        "doc": {
            "doc_id": doc_id,
            "path": str(pdf_path),
            "format": "pdf",
            "status": doc_status,
            "extractor_used": extractor_used,
            "ocr_used": ocr_used,
            "page_count": page_count,
            "mean_chars_per_page": round(mean_chars, 2),
            "char_count": total_chars,
        },
        "sections": sections,
        "figures": figures,
        "tables": tables,
        "numeric_claims": claims,
        "equations": equations,
        "rendered_pages": rendered_pages,
        "uncertainty": uncertainties,
    }


def parse_papers(
    pdf_paths: Sequence[Path],
    material_paths: Sequence[Path],
    preflight_path: Optional[Path],
    work_dir: Path,
    out_path: Path,
    render_pages: bool = False,
    crop_figures: bool = False,
    ocr_auto: bool = False,
    force_stdlib: bool = False,
) -> Dict[str, Any]:
    """Parse all specified PDF and non-PDF scientific materials into paper_evidence.json."""
    py_caps = probe_python_modules(["fitz", "pdfplumber", "pypdf", "PIL", "pytesseract"])
    bin_caps = probe_binaries(["pdftotext", "pdftoppm", "tesseract"])

    resolved_pdfs: List[Path] = []
    resolved_materials: List[Path] = []
    seen_files: Set[str] = set()

    def _add_path(p: Path, bucket: List[Path]) -> None:
        key = str(p.resolve()) if p.exists() else str(p)
        if key not in seen_files:
            seen_files.add(key)
            bucket.append(p)

    for p in pdf_paths:
        _add_path(p, resolved_pdfs)
    for m in material_paths:
        _add_path(m, resolved_materials)

    if preflight_path is not None and preflight_path.exists():
        try:
            pf = read_json(preflight_path)
            inputs = pf.get("inputs") or {}
            for item in inputs.get("pdfs") or []:
                if isinstance(item, dict) and item.get("path"):
                    _add_path(Path(item["path"]), resolved_pdfs)
            for item in inputs.get("materials") or []:
                if isinstance(item, dict) and item.get("path"):
                    _add_path(Path(item["path"]), resolved_materials)
        except Exception:
            pass

    documents: List[Dict[str, Any]] = []
    sections: List[Dict[str, Any]] = []
    figures: List[Dict[str, Any]] = []
    tables: List[Dict[str, Any]] = []
    numeric_claims: List[Dict[str, Any]] = []
    equations: List[Dict[str, Any]] = []
    rendered_pages: List[Dict[str, Any]] = []
    uncertainties: List[Dict[str, Any]] = []

    seen_doc_ids: Set[str] = set()
    used_asset_names: Set[str] = set()
    has_pil = bool(py_caps.get("PIL", {}).get("available"))

    for pdf_p in resolved_pdfs:
        doc_id = _slugify_doc_id(pdf_p, seen_doc_ids)
        res = _process_pdf_document(
            pdf_path=pdf_p,
            doc_id=doc_id,
            work_dir=work_dir,
            render_pages=render_pages,
            crop_figures=crop_figures,
            ocr_auto=ocr_auto,
            py_caps=py_caps,
            bin_caps=bin_caps,
            used_asset_names=used_asset_names,
            force_stdlib=force_stdlib,
        )
        documents.append(res["doc"])
        sections.extend(res["sections"])
        figures.extend(res["figures"])
        tables.extend(res["tables"])
        numeric_claims.extend(res["numeric_claims"])
        equations.extend(res["equations"])
        rendered_pages.extend(res.get("rendered_pages") or [])
        uncertainties.extend(res["uncertainty"])

    for mat_p in resolved_materials:
        doc_id = _slugify_doc_id(mat_p, seen_doc_ids)
        if not mat_p.exists():
            uncertainties.append(
                make_uncertainty("MISSING_MATERIAL", f"Material file not found: {mat_p}", severity="warning", scope=doc_id)
            )
            documents.append(
                {
                    "doc_id": doc_id,
                    "path": str(mat_p),
                    "format": mat_p.suffix.lower().lstrip("."),
                    "status": "error",
                    "extractor_used": None,
                    "ocr_used": False,
                    "page_count": 0,
                    "mean_chars_per_page": 0.0,
                    "char_count": 0,
                }
            )
            continue

        ext = mat_p.suffix.lower()
        if ext == ".tex":
            res = _parse_tex_material(mat_p, doc_id, has_pil=has_pil)
        elif ext in (".md", ".markdown"):
            res = _parse_text_or_md_material(mat_p, doc_id, fmt="md", has_pil=has_pil)
        elif ext in (".txt", ".bib"):
            res = _parse_text_or_md_material(mat_p, doc_id, fmt=ext.lstrip("."), has_pil=has_pil)
        elif ext == ".csv":
            res = _parse_csv_material(mat_p, doc_id)
        elif ext == ".json":
            res = _parse_json_material(mat_p, doc_id)
        else:
            res = _parse_text_or_md_material(mat_p, doc_id, fmt=ext.lstrip(".") or "txt", has_pil=has_pil)

        documents.append(res["doc"])
        sections.extend(res["sections"])
        figures.extend(res["figures"])
        tables.extend(res["tables"])
        numeric_claims.extend(res["numeric_claims"])
        equations.extend(res["equations"])
        uncertainties.extend(res["uncertainty"])

    if not documents:
        uncertainties.append(
            make_uncertainty(
                "NO_INPUT_PAPERS",
                "No PDF or non-PDF scientific materials were supplied to parse_paper.py.",
                severity="error",
                scope="global",
            )
        )
        overall_status = "error"
    else:
        statuses = {d["status"] for d in documents}
        if statuses == {"encrypted"}:
            overall_status = "encrypted"
        elif statuses == {"error"}:
            overall_status = "error"
        elif "partial" in statuses or "encrypted" in statuses or "error" in statuses or uncertainties:
            # Keep "ok" if uncertainties are only info-level
            has_warn_or_err = any(u.get("severity") in ("warning", "error") for u in uncertainties)
            overall_status = "partial" if (has_warn_or_err or statuses != {"ok"}) else "ok"
        else:
            overall_status = "ok"

    evidence = {
        "schema_version": "1.0.0",
        "status": overall_status,
        "documents": documents,
        "sections": sections,
        "figures": figures,
        "tables": tables,
        "numeric_claims": numeric_claims,
        "equations": equations,
        "rendered_pages": rendered_pages,
        "uncertainty": uncertainties,
    }
    write_json(out_path, evidence)
    return evidence


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Stage 2a: Parse scientific PDFs and non-PDF materials into canonical paper_evidence.json."
    )
    parser.add_argument(
        "--pdf",
        nargs="+",
        action="extend",
        default=[],
        help="Input PDF path(s).",
    )
    parser.add_argument(
        "--material",
        nargs="+",
        action="extend",
        default=[],
        help="Additional non-PDF material path(s) (.tex, .md, .txt, .csv, .json).",
    )
    parser.add_argument(
        "--preflight",
        default=None,
        help="Optional preflight_report.json path to auto-discover PDFs and materials.",
    )
    parser.add_argument(
        "--work-dir",
        default="/app/work",
        help="Working directory for cropped figure assets and page renders (default: /app/work).",
    )
    parser.add_argument(
        "--out",
        default="/app/work/paper_evidence.json",
        help="Output path for paper_evidence.json (default: /app/work/paper_evidence.json).",
    )
    parser.add_argument(
        "--render-pages",
        action="store_true",
        help="Render PDF pages to PNG under <work-dir>/paper_assets/.",
    )
    parser.add_argument(
        "--crop-figures",
        action="store_true",
        help="Crop raster and vector figure regions into <work-dir>/paper_assets/.",
    )
    parser.add_argument(
        "--ocr-auto",
        action="store_true",
        help="Automatically invoke OCR fallback when extracted mean chars/page < 80.",
    )
    parser.add_argument(
        "--force-stdlib",
        action="store_true",
        help="Force pure-stdlib zlib PDF extraction fallback (for testing/diagnostics).",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)
    pdf_paths = [Path(p) for p in args.pdf]
    material_paths = [Path(m) for m in args.material]
    preflight_path = Path(args.preflight) if args.preflight else None
    result = parse_papers(
        pdf_paths=pdf_paths,
        material_paths=material_paths,
        preflight_path=preflight_path,
        work_dir=Path(args.work_dir),
        out_path=Path(args.out),
        render_pages=bool(args.render_pages),
        crop_figures=bool(args.crop_figures),
        ocr_auto=bool(args.ocr_auto),
        force_stdlib=bool(args.force_stdlib),
    )
    return 0 if result.get("status") != "error" else 1


if __name__ == "__main__":
    raise SystemExit(main())
