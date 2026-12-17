"""Shared utilities and canonical cross-milestone contracts for Academic PPT Skill.

Pure Python 3.9+ stdlib only. Never uses Python 3.10+ runtime union syntax.
"""

from __future__ import annotations

import hashlib
import importlib
import importlib.metadata
import importlib.util
import json
import os
import re
import shutil
import tempfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple, Union

SKILL_ROOT: Path = Path(__file__).resolve().parent.parent

_PACKAGE_DIST_ALIASES: Dict[str, str] = {
    "PIL": "Pillow",
    "fitz": "PyMuPDF",
    "pptx": "python-pptx",
    "yaml": "PyYAML",
    "cv2": "opencv-python",
    "sklearn": "scikit-learn",
}

_VALID_SEVERITIES = {"info", "warning", "error"}
_VALID_FIGURE_KINDS = {
    "experimental_data",
    "schematic_diagram",
    "qualitative_visual",
    "unknown",
}
_VALID_CONFIDENCES = {"high", "medium", "low"}


def read_json(path: Union[str, os.PathLike]) -> Any:
    """Read and parse a UTF-8 JSON file."""
    target = Path(path)
    with target.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def write_json(path: Union[str, os.PathLike], data: Any, indent: int = 2) -> Path:
    """Atomically write data as formatted UTF-8 JSON, creating parent directories."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False, indent=indent) + "\n"
    fd, tmp_name = tempfile.mkstemp(
        prefix=".tmp_", suffix=".json", dir=str(target.parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(payload)
        os.replace(tmp_name, str(target))
    except Exception:
        if os.path.exists(tmp_name):
            try:
                os.unlink(tmp_name)
            except OSError:
                pass
        raise
    return target


def _strip_yaml_comment(line: str) -> str:
    """Strip unquoted '#' comments from a single YAML line."""
    in_single = False
    in_double = False
    escaped = False
    for idx, ch in enumerate(line):
        if escaped:
            escaped = False
            continue
        if ch == "\\" and in_double:
            escaped = True
            continue
        if ch == "'" and not in_double:
            in_single = not in_single
        elif ch == '"' and not in_single:
            in_double = not in_double
        elif ch == "#" and not in_single and not in_double:
            if idx == 0 or line[idx - 1].isspace():
                return line[:idx].rstrip()
    return line.rstrip()


def _parse_yaml_scalar(value: str) -> Any:
    """Parse a scalar or simple inline YAML value."""
    text = value.strip()
    if not text or text in ("~", "null", "Null", "NULL"):
        return None
    if text in ("true", "True", "TRUE", "yes", "Yes"):
        return True
    if text in ("false", "False", "FALSE", "no", "No"):
        return False
    if (text.startswith('"') and text.endswith('"')) or (
        text.startswith("'") and text.endswith("'")
    ):
        if len(text) >= 2:
            inner = text[1:-1]
            if text.startswith('"'):
                inner = (
                    inner.replace('\\"', '"')
                    .replace("\\n", "\n")
                    .replace("\\t", "\t")
                    .replace("\\\\", "\\")
                )
            else:
                inner = inner.replace("''", "'")
            return inner
    if text.startswith("[") and text.endswith("]"):
        inner = text[1:-1].strip()
        if not inner:
            return []
        return [_parse_yaml_scalar(part) for part in _split_inline_csv(inner)]
    if text.startswith("{") and text.endswith("}"):
        inner = text[1:-1].strip()
        if not inner:
            return {}
        out: Dict[str, Any] = {}
        for part in _split_inline_csv(inner):
            if ":" in part:
                k, v = part.split(":", 1)
                out[str(_parse_yaml_scalar(k.strip()))] = _parse_yaml_scalar(v)
        return out
    if re.fullmatch(r"[+-]?\d+", text):
        try:
            return int(text)
        except ValueError:
            return text
    if re.fullmatch(r"[+-]?(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?", text):
        try:
            return float(text)
        except ValueError:
            return text
    return text


def _split_inline_csv(text: str) -> List[str]:
    """Split comma-separated YAML flow items respecting quotes."""
    parts: List[str] = []
    cur: List[str] = []
    in_single = False
    in_double = False
    depth = 0
    for ch in text:
        if ch == "'" and not in_double:
            in_single = not in_single
        elif ch == '"' and not in_single:
            in_double = not in_double
        elif not in_single and not in_double:
            if ch in "[{":
                depth += 1
            elif ch in "]}":
                depth = max(0, depth - 1)
            elif ch == "," and depth == 0:
                parts.append("".join(cur).strip())
                cur = []
                continue
        cur.append(ch)
    tail = "".join(cur).strip()
    if tail:
        parts.append(tail)
    return parts


def _split_yaml_kv(line: str) -> Optional[Tuple[str, str]]:
    """Split 'key: value' respecting quoted keys."""
    in_single = False
    in_double = False
    for idx, ch in enumerate(line):
        if ch == "'" and not in_double:
            in_single = not in_single
        elif ch == '"' and not in_single:
            in_double = not in_double
        elif ch == ":" and not in_single and not in_double:
            if idx + 1 == len(line) or line[idx + 1].isspace():
                key = line[:idx].strip()
                val = line[idx + 1 :].strip()
                if (key.startswith('"') and key.endswith('"')) or (
                    key.startswith("'") and key.endswith("'")
                ):
                    key = key[1:-1]
                return key, val
    return None


def _parse_yaml_block(
    tokens: List[Tuple[int, str]], start: int, base_indent: int
) -> Tuple[Any, int]:
    """Recursively parse an indented block of YAML lines."""
    if start >= len(tokens):
        return {}, start
    first_indent, first_content = tokens[start]
    if first_content == "-" or first_content.startswith("- "):
        items: List[Any] = []
        idx = start
        while idx < len(tokens):
            indent, content = tokens[idx]
            if indent < base_indent:
                break
            if indent > base_indent:
                break
            if not (content == "-" or content.startswith("- ")):
                break
            rest = content[1:].strip() if len(content) > 1 else ""
            if not rest:
                idx += 1
                if idx < len(tokens) and tokens[idx][0] > indent:
                    child, idx = _parse_yaml_block(tokens, idx, tokens[idx][0])
                    items.append(child)
                else:
                    items.append(None)
                continue
            kv = _split_yaml_kv(rest)
            if kv is not None:
                k, v = kv
                entry: Dict[str, Any] = {}
                if v:
                    entry[k] = _parse_yaml_scalar(v)
                    idx += 1
                else:
                    idx += 1
                    if idx < len(tokens) and tokens[idx][0] > indent + 2:
                        child, idx = _parse_yaml_block(tokens, idx, tokens[idx][0])
                        entry[k] = child
                    elif idx < len(tokens) and tokens[idx][0] > indent:
                        child, idx = _parse_yaml_block(tokens, idx, tokens[idx][0])
                        entry[k] = child
                    else:
                        entry[k] = None
                # Absorb sibling keys indented under this list item
                if idx < len(tokens) and tokens[idx][0] > indent:
                    sub_indent = tokens[idx][0]
                    sub_content = tokens[idx][1]
                    if not (sub_content == "-" or sub_content.startswith("- ")):
                        extra, idx = _parse_yaml_block(tokens, idx, sub_indent)
                        if isinstance(extra, dict):
                            entry.update(extra)
                items.append(entry)
            else:
                items.append(_parse_yaml_scalar(rest))
                idx += 1
        return items, idx

    mapping: Dict[str, Any] = {}
    idx = start
    while idx < len(tokens):
        indent, content = tokens[idx]
        if indent < base_indent:
            break
        if indent > base_indent:
            idx += 1
            continue
        if content == "-" or content.startswith("- "):
            break
        kv = _split_yaml_kv(content)
        if kv is None:
            idx += 1
            continue
        k, v = kv
        if v in ("|", "|-", ">", ">-"):
            idx += 1
            block_lines: List[str] = []
            block_indent: Optional[int] = None
            while idx < len(tokens):
                c_indent, c_text = tokens[idx]
                if c_indent <= indent:
                    break
                if block_indent is None:
                    block_indent = c_indent
                pad = " " * max(0, c_indent - block_indent)
                block_lines.append(pad + c_text)
                idx += 1
            mapping[k] = "\n".join(block_lines) if v.startswith("|") else " ".join(block_lines)
        elif v:
            mapping[k] = _parse_yaml_scalar(v)
            idx += 1
        else:
            idx += 1
            if idx < len(tokens) and tokens[idx][0] > indent:
                child, idx = _parse_yaml_block(tokens, idx, tokens[idx][0])
                mapping[k] = child
            elif idx < len(tokens) and tokens[idx][0] == indent and (
                tokens[idx][1] == "-" or tokens[idx][1].startswith("- ")
            ):
                child, idx = _parse_yaml_block(tokens, idx, indent)
                mapping[k] = child
            else:
                mapping[k] = None
    return mapping, idx


def parse_simple_yaml(path: Union[str, os.PathLike]) -> Dict[str, Any]:
    """Pure-stdlib YAML fallback parser for resources.yaml with raw_text capture."""
    target = Path(path)
    raw_text = target.read_text(encoding="utf-8")
    tokens: List[Tuple[int, str]] = []
    for raw_line in raw_text.splitlines():
        stripped_comment = _strip_yaml_comment(raw_line)
        if not stripped_comment.strip():
            continue
        if stripped_comment.strip() in ("---", "..."):
            continue
        indent = len(stripped_comment) - len(stripped_comment.lstrip(" "))
        tokens.append((indent, stripped_comment.strip()))

    if not tokens:
        return {"raw_text": raw_text}

    parsed, _ = _parse_yaml_block(tokens, 0, tokens[0][0])
    if isinstance(parsed, dict):
        result = dict(parsed)
        result.setdefault("raw_text", raw_text)
        return result
    return {"items": parsed, "raw_text": raw_text}


def probe_python_modules(names: Sequence[str]) -> Dict[str, Dict[str, Any]]:
    """Safely probe availability and version of Python modules without crashing."""
    results: Dict[str, Dict[str, Any]] = {}
    for name in names:
        info: Dict[str, Any] = {
            "available": False,
            "version": None,
            "origin": None,
        }
        try:
            spec = importlib.util.find_spec(name)
        except Exception as exc:
            info["error"] = f"{type(exc).__name__}: {exc}"
            results[name] = info
            continue

        if spec is None:
            results[name] = info
            continue

        info["available"] = True
        info["origin"] = spec.origin
        dist_candidates = []
        if name in _PACKAGE_DIST_ALIASES:
            dist_candidates.append(_PACKAGE_DIST_ALIASES[name])
        dist_candidates.append(name)
        dist_candidates.append(name.replace("_", "-"))

        version: Optional[str] = None
        for dist_name in dist_candidates:
            try:
                version = importlib.metadata.version(dist_name)
                if version:
                    break
            except Exception:
                continue

        if version is None:
            try:
                mod = importlib.import_module(name)
                raw_ver = getattr(mod, "__version__", None) or getattr(
                    mod, "VERSION", None
                )
                if raw_ver is not None:
                    version = str(raw_ver)
            except Exception:
                pass

        info["version"] = version
        results[name] = info
    return results


def probe_binaries(names: Sequence[str]) -> Dict[str, Optional[str]]:
    """Probe CLI binary availability via shutil.which."""
    return {name: shutil.which(name) for name in names}


_REF_PATTERN = re.compile(
    r"(?:(?:Supplementary|Extended\s+Data|Appendix)?\s*)?"
    r"(?P<kind>"
    r"figures?|figs?|附图|图|"
    r"tables?|tabs?|附表|表|"
    r"equations?|eqs?|公式|式"
    r")"
    r"[\s.:_\-#]*(?:[\(\[（])?\s*"
    r"(?P<num>[sSaAbB]?\d+(?:[.\-]\d+)?)"
    r"(?P<sublabel>(?:[a-zA-Z](?![a-zA-Z])|\s*[\(\[（]\s*[a-zA-Z]\s*[\)\]）]))?"
    r"(?:[\)\]）])?",
    re.IGNORECASE,
)


def normalize_ref_id(ref: str) -> str:
    """Canonicalize figure/table/equation references across languages and punctuation.

    Examples:
        "Fig. 1" -> "fig:1"
        "Figure 2(a)" -> "fig:2a"
        "图 1" -> "fig:1"
        "Table 2" -> "table:2"
        "Tab. S1" -> "table:s1"
        "表 2" -> "table:2"
        "Eq. (3)" -> "eq:3"
    """
    text = (ref or "").strip()
    if not text:
        return ""

    # Already canonical like fig:1 or table:2a
    direct = re.fullmatch(
        r"(fig|table|eq):([sSaAbB]?\d+(?:\.\d+)?[a-zA-Z]?)",
        text.lower(),
    )
    if direct:
        return f"{direct.group(1)}:{direct.group(2)}"

    match = _REF_PATTERN.search(text)
    if not match:
        cleaned = re.sub(r"[\s_]+", ":", text.lower()).strip(":.")
        return cleaned

    raw_kind = match.group("kind").lower()
    if raw_kind.startswith("fig") or raw_kind in ("图", "附图"):
        canon_kind = "fig"
    elif raw_kind.startswith("tab") or raw_kind in ("表", "附表"):
        canon_kind = "table"
    else:
        canon_kind = "eq"

    num = match.group("num").lower().replace("-", ".")
    sub = match.group("sublabel") or ""
    sub_clean = re.sub(r"[\s\(\)\[\]（）]", "", sub).lower()
    return f"{canon_kind}:{num}{sub_clean}"


_TOKEN_SPLIT_RE = re.compile(r"[a-z0-9]+|[\u4e00-\u9fff]+")


def normalize_tokens(text: str) -> List[str]:
    """Extract lowercased alphanumeric words and CJK unigrams + bigrams."""
    if not text:
        return []
    lowered = text.lower()
    tokens: List[str] = []
    for chunk in _TOKEN_SPLIT_RE.findall(lowered):
        if chunk.isascii():
            tokens.append(chunk)
        else:
            chars = list(chunk)
            tokens.extend(chars)
            if len(chars) > 1:
                for i in range(len(chars) - 1):
                    tokens.append(chars[i] + chars[i + 1])
    return tokens


def jaccard_similarity(a: str, b: str) -> float:
    """Compute token-set Jaccard similarity between two strings."""
    set_a = set(normalize_tokens(a))
    set_b = set(normalize_tokens(b))
    if not set_a and not set_b:
        return 0.0
    union = set_a | set_b
    if not union:
        return 0.0
    return len(set_a & set_b) / float(len(union))


def ngram_overlap_ratio(source: str, target: str, n: int = 4) -> float:
    """Compute ratio of target token n-grams appearing in source token n-grams."""
    if n <= 0:
        raise ValueError("n must be a positive integer")
    src_tokens = normalize_tokens(source)
    tgt_tokens = normalize_tokens(target)
    if len(src_tokens) < n or len(tgt_tokens) < n:
        return 0.0
    src_ngrams = {
        tuple(src_tokens[i : i + n]) for i in range(len(src_tokens) - n + 1)
    }
    tgt_ngrams = [
        tuple(tgt_tokens[i : i + n]) for i in range(len(tgt_tokens) - n + 1)
    ]
    if not tgt_ngrams:
        return 0.0
    hits = sum(1 for gram in tgt_ngrams if gram in src_ngrams)
    return hits / float(len(tgt_ngrams))


def make_uncertainty(
    code: str,
    message: str,
    severity: str = "warning",
    scope: str = "global",
    slide_index: Optional[int] = None,
) -> Dict[str, Any]:
    """Construct a canonical uncertainty record."""
    sev = severity if severity in _VALID_SEVERITIES else "warning"
    return {
        "code": str(code),
        "message": str(message),
        "severity": sev,
        "scope": str(scope),
        "slide_index": slide_index,
    }


def make_change_record(
    kind: str,
    target: str,
    detail: str,
    reason: str,
) -> Dict[str, Any]:
    """Construct a canonical change record."""
    return {
        "kind": str(kind),
        "target": str(target),
        "detail": str(detail),
        "reason": str(reason),
    }


def make_figure_record(
    figure_id: str,
    display_label: str,
    doc_id: str,
    page: Optional[int],
    section_id: Optional[str] = None,
    caption: str = "",
    bbox: Optional[Sequence[float]] = None,
    figure_kind: str = "unknown",
    classification_confidence: str = "low",
    classification_cues: Optional[Sequence[str]] = None,
    asset_path: Optional[str] = None,
    extraction_method: Optional[str] = None,
    width: Optional[int] = None,
    height: Optional[int] = None,
) -> Dict[str, Any]:
    """Construct a canonical §4.8 figure record for paper_evidence.json."""
    norm_id = normalize_ref_id(figure_id or display_label)
    kind = figure_kind if figure_kind in _VALID_FIGURE_KINDS else "unknown"
    conf = (
        classification_confidence
        if classification_confidence in _VALID_CONFIDENCES
        else "low"
    )
    bbox_list: Optional[List[float]] = (
        [float(x) for x in bbox] if bbox is not None else None
    )
    return {
        "figure_id": norm_id,
        "display_label": str(display_label or norm_id),
        "doc_id": str(doc_id),
        "page": int(page) if page is not None else None,
        "section_id": str(section_id) if section_id is not None else None,
        "caption": str(caption or ""),
        "bbox": bbox_list,
        "figure_kind": kind,
        "classification_confidence": conf,
        "classification_cues": [str(c) for c in (classification_cues or [])],
        "asset_path": str(asset_path) if asset_path else None,
        "extraction_method": str(extraction_method) if extraction_method else None,
        "width": int(width) if width is not None else None,
        "height": int(height) if height is not None else None,
    }


def make_table_record(
    table_id: str,
    display_label: str,
    doc_id: str,
    page: Optional[int],
    section_id: Optional[str] = None,
    caption: str = "",
    bbox: Optional[Sequence[float]] = None,
    headers: Optional[Sequence[Any]] = None,
    rows: Optional[Sequence[Sequence[Any]]] = None,
    asset_path: Optional[str] = None,
) -> Dict[str, Any]:
    """Construct a canonical §4.8 table record for paper_evidence.json."""
    norm_id = normalize_ref_id(table_id or display_label)
    bbox_list: Optional[List[float]] = (
        [float(x) for x in bbox] if bbox is not None else None
    )
    clean_headers = [str(h) for h in (headers or [])]
    clean_rows = [[str(cell) for cell in row] for row in (rows or [])]
    return {
        "table_id": norm_id,
        "display_label": str(display_label or norm_id),
        "doc_id": str(doc_id),
        "page": int(page) if page is not None else None,
        "section_id": str(section_id) if section_id is not None else None,
        "caption": str(caption or ""),
        "bbox": bbox_list,
        "headers": clean_headers,
        "rows": clean_rows,
        "asset_path": str(asset_path) if asset_path else None,
    }


def make_placeholder_record(
    ph_idx: int,
    ph_type: str,
    name: str,
    left_emu: int,
    top_emu: int,
    width_emu: int,
    height_emu: int,
    font_name: Optional[str] = None,
    font_size_pt: Optional[float] = None,
    is_footer_or_meta: bool = False,
    estimated_max_chars_per_line: Optional[int] = None,
    estimated_max_lines: Optional[int] = None,
    estimated_max_chars: Optional[int] = None,
) -> Dict[str, Any]:
    """Construct a canonical §4.8 placeholder record for template_spec.json."""
    eff_pt = float(font_size_pt) if font_size_pt and font_size_pt > 0 else 16.0
    width_pt = max(0.0, float(width_emu) / 12700.0)
    height_pt = max(0.0, float(height_emu) / 12700.0)

    if estimated_max_chars_per_line is None:
        estimated_max_chars_per_line = max(1, int(width_pt / (eff_pt * 0.55))) if width_pt > 0 else 0
    if estimated_max_lines is None:
        estimated_max_lines = max(1, int(height_pt / (eff_pt * 1.35))) if height_pt > 0 else 0
    if estimated_max_chars is None:
        estimated_max_chars = int(estimated_max_chars_per_line * estimated_max_lines)

    return {
        "ph_idx": int(ph_idx),
        "ph_type": str(ph_type),
        "name": str(name),
        "left_emu": int(left_emu),
        "top_emu": int(top_emu),
        "width_emu": int(width_emu),
        "height_emu": int(height_emu),
        "font_name": str(font_name) if font_name else None,
        "font_size_pt": float(font_size_pt) if font_size_pt is not None else None,
        "is_footer_or_meta": bool(is_footer_or_meta),
        "estimated_max_chars_per_line": int(estimated_max_chars_per_line),
        "estimated_max_lines": int(estimated_max_lines),
        "estimated_max_chars": int(estimated_max_chars),
    }


def make_layout_record(
    layout_index: int,
    layout_name: str,
    master_index: int = 0,
    placeholders: Optional[Sequence[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Construct a canonical §4.8 layout record for template_spec.json."""
    return {
        "layout_index": int(layout_index),
        "layout_name": str(layout_name),
        "master_index": int(master_index),
        "placeholders": list(placeholders or []),
    }


def sha256_file(path: Union[str, os.PathLike]) -> str:
    """Compute SHA-256 hex digest for a file."""
    h = hashlib.sha256()
    with Path(path).open("rb") as fh:
        while True:
            chunk = fh.read(65536)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def is_pdf_encrypted_header(path: Union[str, os.PathLike]) -> bool:
    """Best-effort pure-stdlib check for PDF /Encrypt dictionary marker."""
    target = Path(path)
    try:
        size = target.stat().st_size
        with target.open("rb") as fh:
            head = fh.read(min(size, 65536))
            if not head.lstrip().startswith(b"%PDF-"):
                return False
            if b"/Encrypt" in head:
                return True
            if size > 65536:
                fh.seek(max(0, size - 65536))
                tail = fh.read(65536)
                if b"/Encrypt" in tail:
                    return True
    except OSError:
        return False
    return False
