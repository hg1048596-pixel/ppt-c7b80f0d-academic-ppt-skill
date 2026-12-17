#!/usr/bin/env python3
"""Stage 1: Environment, Input Contract, File Fingerprint & Capability Preflight.

Produces canonical preflight_report.json for downstream stages (M2/M3).
Pure Python 3.9+ stdlib with optional PyYAML support.
"""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _common import (  # noqa: E402
    is_pdf_encrypted_header,
    make_uncertainty,
    parse_simple_yaml,
    probe_binaries,
    probe_python_modules,
    read_json,
    sha256_file,
    write_json,
)

PYTHON_CAPABILITY_MODULES: Tuple[str, ...] = (
    "fitz",
    "pdfplumber",
    "pypdf",
    "pptx",
    "PIL",
    "lxml",
    "pytesseract",
    "yaml",
    "jsonschema",
)

BINARY_CAPABILITIES: Tuple[str, ...] = (
    "soffice",
    "libreoffice",
    "pdftoppm",
    "pdftotext",
    "tesseract",
    "fc-list",
    "pdflatex",
    "xelatex",
)

PDF_EXTS = {".pdf"}
MATERIAL_EXTS = {".tex", ".md", ".txt", ".csv", ".json", ".bib"}
DECK_EXTS = {".pptx", ".potx"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".svg", ".webp", ".bmp", ".tif", ".tiff"}

DEFAULT_RESULT_KEYS: List[str] = [
    "case_id",
    "status",
    "pptx_path",
    "sources",
    "evidence_map",
    "uncertainty",
    "change_records",
]


def _get_nested(obj: Any, dotted_path: str) -> Any:
    """Safely look up a dotted key path inside nested dicts."""
    cur = obj
    for part in dotted_path.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return None
        cur = cur[part]
    return cur


def _first_present(obj: Dict[str, Any], aliases: Sequence[str]) -> Any:
    """Return the first non-None value matching any key or dotted alias."""
    for alias in aliases:
        if "." in alias:
            val = _get_nested(obj, alias)
        else:
            val = obj.get(alias)
        if val is not None and val != "":
            return val
    return None


def _coerce_path_items(raw: Any) -> List[str]:
    """Normalize string / list-of-strings / list-of-dicts into path strings."""
    if raw is None:
        return []
    if isinstance(raw, str):
        return [raw.strip()] if raw.strip() else []
    if isinstance(raw, dict):
        for key in ("path", "file", "filepath", "src", "uri"):
            val = raw.get(key)
            if isinstance(val, str) and val.strip():
                return [val.strip()]
        out: List[str] = []
        for v in raw.values():
            out.extend(_coerce_path_items(v))
        return out
    if isinstance(raw, list):
        out = []
        for item in raw:
            out.extend(_coerce_path_items(item))
        return out
    return []


def _resolve_candidate_path(
    raw_path: str, search_roots: Sequence[Path]
) -> Tuple[Path, bool]:
    """Resolve a path against ordered roots: case parent -> input_dir -> cwd."""
    candidate = Path(raw_path)
    if candidate.is_absolute():
        return candidate, candidate.exists()
    for root in search_roots:
        joined = (root / candidate).resolve()
        if joined.exists():
            return joined, True
    fallback_root = search_roots[0] if search_roots else Path.cwd()
    return (fallback_root / candidate).resolve(), False


def _fingerprint_file(path: Path, source: str) -> Dict[str, Any]:
    """Build deterministic metadata and SHA-256 fingerprint for an input file."""
    exists = path.exists() and path.is_file()
    ext = path.suffix.lower()
    size_bytes: Optional[int] = None
    digest: Optional[str] = None
    encrypted_pdf: Optional[bool] = None

    if exists:
        try:
            size_bytes = path.stat().st_size
            digest = sha256_file(path)
            if ext == ".pdf":
                encrypted_pdf = is_pdf_encrypted_header(path)
        except OSError:
            exists = False

    return {
        "path": str(path),
        "name": path.name,
        "extension": ext,
        "exists": exists,
        "size_bytes": size_bytes,
        "sha256": digest,
        "is_encrypted_pdf": encrypted_pdf,
        "source": source,
    }


def _parse_int_or_none(val: Any) -> Optional[int]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        return int(round(val))
    if isinstance(val, str):
        m = re.search(r"\d+", val)
        if m:
            return int(m.group(0))
    return None


def _parse_float_or_none(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        m = re.search(r"\d+(?:\.\d+)?", val)
        if m:
            return float(m.group(0))
    return None


def _extract_slide_bounds(
    raw_case: Dict[str, Any], constraints_obj: Dict[str, Any]
) -> Tuple[Optional[int], Optional[int]]:
    """Extract (min_slides, max_slides) from aliases and range formats."""
    min_raw = _first_present(
        constraints_obj, ("min_slides", "slide_min")
    ) or _first_present(raw_case, ("min_slides", "slide_min"))
    max_raw = _first_present(
        constraints_obj, ("max_slides", "slide_max", "slide_limit", "max_pages")
    ) or _first_present(
        raw_case, ("max_slides", "slide_max", "slide_limit", "max_pages")
    )
    min_s = _parse_int_or_none(min_raw)
    max_s = _parse_int_or_none(max_raw)

    count_raw = _first_present(
        constraints_obj, ("slide_count", "target_slides", "num_slides", "slides")
    ) or _first_present(
        raw_case, ("slide_count", "target_slides", "num_slides")
    )
    if isinstance(count_raw, dict):
        if min_s is None:
            min_s = _parse_int_or_none(count_raw.get("min"))
        if max_s is None:
            max_s = _parse_int_or_none(count_raw.get("max"))
    elif isinstance(count_raw, str) and "-" in count_raw:
        nums = re.findall(r"\d+", count_raw)
        if len(nums) >= 2:
            if min_s is None:
                min_s = int(nums[0])
            if max_s is None:
                max_s = int(nums[1])
    else:
        exact = _parse_int_or_none(count_raw)
        if exact is not None:
            if max_s is None:
                max_s = exact
            if min_s is None:
                min_s = max(1, exact - 2) if exact >= 5 else exact
    return min_s, max_s


def _detect_output_format(
    raw_case: Dict[str, Any], constraints_obj: Dict[str, Any], task_text: str
) -> str:
    """Default to pptx unless beamer/tex or html is explicitly mandated."""
    explicit = _first_present(
        constraints_obj, ("output_format", "format", "deliverable_format")
    ) or _first_present(
        raw_case, ("output_format", "format", "deliverable_format")
    )
    if isinstance(explicit, str) and explicit.strip():
        low = explicit.strip().lower()
        if "beamer" in low or low in ("tex", "latex"):
            return "beamer"
        if "html" in low or "reveal" in low:
            return "html"
        if "pptx" in low or "powerpoint" in low:
            return "pptx"
        return low

    # Check task.md only for explicit non-PPTX mandate phrases
    if task_text:
        if re.search(
            r"\b(?:must|only|required\s+to)\s+(?:output|deliver|produce)\s+(?:a\s+)?(?:latex\s+)?beamer\b",
            task_text,
            re.IGNORECASE,
        ):
            return "beamer"
        if re.search(
            r"\b(?:must|only|required\s+to)\s+(?:output|deliver|produce)\s+(?:an?\s+)?html\s+(?:deck|slides|presentation)\b",
            task_text,
            re.IGNORECASE,
        ):
            return "html"
    return "pptx"


def _is_artifact_hint(key: str, val: str) -> bool:
    """Return True if a key/value pair looks like an output artifact path."""
    low_k = key.lower()
    low_v = val.strip().lower()
    return (
        low_v.endswith((".pptx", ".pdf", ".png", ".json"))
        or "pptx" in low_k
        or low_k.endswith(("_path", "_file", "_dir"))
        or low_k in ("pptx", "pdf", "presentation", "output", "result")
        or "/app/output" in low_v
    )


def _infer_artifact_paths_from_dict(
    mapping: Dict[str, Any], prefix: str = ""
) -> Dict[str, str]:
    """Extract likely artifact path mappings recursively from a nested dict."""
    found: Dict[str, str] = {}
    for k, v in mapping.items():
        key_str = str(k)
        full_key = f"{prefix}.{key_str}" if prefix else key_str
        if isinstance(v, str) and v.strip():
            if _is_artifact_hint(key_str, v):
                val_s = v.strip()
                found[full_key] = val_s
                if prefix:
                    found.setdefault(key_str, val_s)
        elif isinstance(v, dict):
            sub_found = _infer_artifact_paths_from_dict(v, prefix=full_key)
            for sk, sv in sub_found.items():
                found.setdefault(sk, sv)
    return found


def _extract_schema_defaults_and_paths(
    props_dict: Dict[str, Any], prefix: str = ""
) -> Tuple[Dict[str, Any], Dict[str, str]]:
    """Recursively extract nested default values and artifact paths from JSON Schema properties."""
    defaults: Dict[str, Any] = {}
    artifact_paths: Dict[str, str] = {}

    for k, prop_def in props_dict.items():
        if not isinstance(prop_def, dict):
            continue
        key_str = str(k)
        full_key = f"{prefix}.{key_str}" if prefix else key_str

        if "default" in prop_def:
            defaults[key_str] = prop_def["default"]

        sub_props = prop_def.get("properties")
        if isinstance(sub_props, dict):
            sub_defaults, sub_paths = _extract_schema_defaults_and_paths(
                sub_props, prefix=full_key
            )
            for sk, sv in sub_paths.items():
                artifact_paths.setdefault(sk, sv)
            if sub_defaults:
                existing = defaults.get(key_str)
                if isinstance(existing, dict):
                    merged = dict(sub_defaults)
                    merged.update(existing)
                    defaults[key_str] = merged
                else:
                    defaults[key_str] = sub_defaults
            elif prop_def.get("type") == "object" and key_str not in defaults:
                defaults[key_str] = {}

        candidates: List[Any] = [
            prop_def.get("default"),
            prop_def.get("example"),
            prop_def.get("const"),
        ]
        if isinstance(prop_def.get("examples"), list):
            candidates.extend(prop_def["examples"])

        for hint_val in candidates:
            if isinstance(hint_val, str) and hint_val.strip():
                if _is_artifact_hint(key_str, hint_val):
                    val_s = hint_val.strip()
                    artifact_paths[full_key] = val_s
                    if prefix:
                        artifact_paths.setdefault(key_str, val_s)
                    break

    return defaults, artifact_paths


def _ensure_canonical_pptx_path(
    artifact_paths: Dict[str, str], candidate_keys: Sequence[str] = ()
) -> None:
    """Ensure expected_artifact_paths['pptx_path'] points to any discovered custom .pptx path or default."""
    custom_pptx: Optional[str] = None
    if isinstance(artifact_paths.get("pptx_path"), str) and artifact_paths["pptx_path"].strip().lower().endswith(".pptx"):
        custom_pptx = artifact_paths["pptx_path"].strip()
    else:
        for val in artifact_paths.values():
            if isinstance(val, str) and val.strip().lower().endswith(".pptx"):
                custom_pptx = val.strip()
                break

    if custom_pptx:
        artifact_paths["pptx_path"] = custom_pptx
        return

    for k in candidate_keys:
        if "pptx" in str(k).lower():
            artifact_paths.setdefault(str(k), "/app/output/presentation.pptx")
    artifact_paths.setdefault("pptx_path", "/app/output/presentation.pptx")


def normalize_output_contract(raw_contract: Any) -> Dict[str, Any]:
    """Normalize polymorphic output_contract (dict / list / schema / absent)."""
    if raw_contract is None:
        return {
            "raw": None,
            "kind": "absent",
            "required_keys": list(DEFAULT_RESULT_KEYS),
            "default_values": {},
            "expected_artifact_paths": {"pptx_path": "/app/output/presentation.pptx"},
        }

    if isinstance(raw_contract, list):
        keys = [str(item) for item in raw_contract if item is not None and str(item).strip()]
        artifact_paths: Dict[str, str] = {}
        for k in keys:
            if "pptx" in k.lower():
                artifact_paths[k] = "/app/output/presentation.pptx"
        _ensure_canonical_pptx_path(artifact_paths, keys)
        return {
            "raw": raw_contract,
            "kind": "list",
            "required_keys": keys or list(DEFAULT_RESULT_KEYS),
            "default_values": {},
            "expected_artifact_paths": artifact_paths,
        }

    if isinstance(raw_contract, dict):
        is_schema = (
            isinstance(raw_contract.get("properties"), dict)
            or isinstance(raw_contract.get("required"), list)
            or "$schema" in raw_contract
            or raw_contract.get("type") == "object"
        )
        if is_schema:
            props = raw_contract.get("properties")
            props_dict = props if isinstance(props, dict) else {}
            req = raw_contract.get("required")
            if isinstance(req, list) and req:
                required_keys = [str(k) for k in req]
            elif props_dict:
                required_keys = [str(k) for k in props_dict.keys()]
            else:
                required_keys = list(DEFAULT_RESULT_KEYS)

            default_values, artifact_paths = _extract_schema_defaults_and_paths(props_dict)
            _ensure_canonical_pptx_path(
                artifact_paths, [str(k) for k in props_dict.keys()]
            )
            return {
                "raw": raw_contract,
                "kind": "schema",
                "required_keys": required_keys,
                "default_values": default_values,
                "expected_artifact_paths": artifact_paths,
            }

        # Plain template dict or nested artifact-path map
        required_keys = [str(k) for k in raw_contract.keys()]
        default_values = {str(k): v for k, v in raw_contract.items()}
        artifact_paths = _infer_artifact_paths_from_dict(raw_contract)
        _ensure_canonical_pptx_path(artifact_paths, required_keys)
        return {
            "raw": raw_contract,
            "kind": "dict",
            "required_keys": required_keys or list(DEFAULT_RESULT_KEYS),
            "default_values": default_values,
            "expected_artifact_paths": artifact_paths,
        }

    return {
        "raw": raw_contract,
        "kind": "absent",
        "required_keys": list(DEFAULT_RESULT_KEYS),
        "default_values": {},
        "expected_artifact_paths": {"pptx_path": "/app/output/presentation.pptx"},
    }


def _load_resources_yaml(path: Path) -> Tuple[Dict[str, Any], str]:
    """Load resources.yaml using PyYAML when present, else stdlib fallback."""
    yaml_spec = probe_python_modules(["yaml"]).get("yaml", {})
    if yaml_spec.get("available"):
        try:
            import yaml  # type: ignore

            raw_text = path.read_text(encoding="utf-8")
            loaded = yaml.safe_load(raw_text)
            if isinstance(loaded, dict):
                data = dict(loaded)
                data.setdefault("raw_text", raw_text)
            elif loaded is None:
                data = {"raw_text": raw_text}
            else:
                data = {"items": loaded, "raw_text": raw_text}
            return data, "pyyaml"
        except Exception:
            pass
    return parse_simple_yaml(path), "stdlib_parse_simple_yaml"


def _probe_fc_list_fonts(fc_list_bin: Optional[str]) -> Dict[str, Any]:
    """Collect installed font families via fc-list when available."""
    if not fc_list_bin:
        return {"available": False, "families": [], "count": 0}
    try:
        proc = subprocess.run(
            [fc_list_bin, ":", "family"],
            capture_output=True,
            text=True,
            timeout=10,
            check=False,
        )
        if proc.returncode != 0:
            return {
                "available": False,
                "families": [],
                "count": 0,
                "error": proc.stderr.strip() or f"exit {proc.returncode}",
            }
        families_set: Set[str] = set()
        for line in proc.stdout.splitlines():
            for part in line.split(","):
                name = part.strip()
                if name:
                    families_set.add(name)
        families = sorted(families_set)
        return {
            "available": True,
            "families": families[:500],
            "count": len(families),
            "truncated": len(families) > 500,
        }
    except Exception as exc:
        return {
            "available": False,
            "families": [],
            "count": 0,
            "error": f"{type(exc).__name__}: {exc}",
        }


def _find_optional_file(
    explicit: Optional[str],
    default_flag_val: str,
    candidates: Sequence[Path],
) -> Optional[Path]:
    """Locate task.md or resources.yaml checking explicit path and standard fallbacks."""
    if explicit and explicit != default_flag_val:
        p = Path(explicit)
        return p if p.exists() else None
    p_def = Path(default_flag_val)
    if p_def.exists():
        return p_def
    for cand in candidates:
        if cand.exists() and cand.is_file():
            return cand
    return None


def _classify_deck_role(path: Path, explicit_template: Optional[Path], explicit_starting: Optional[Path]) -> str:
    resolved = path.resolve()
    if explicit_starting is not None and resolved == explicit_starting.resolve():
        return "starting_decks"
    if explicit_template is not None and resolved == explicit_template.resolve():
        return "templates"
    low = path.name.lower()
    if any(tok in low for tok in ("starting", "draft", "existing", "base_deck")):
        return "starting_decks"
    return "templates"


def run_preflight(
    case_path: Path,
    task_path_arg: Optional[str],
    resources_path_arg: Optional[str],
    input_dir: Path,
    out_path: Path,
) -> int:
    """Execute Stage 1 preflight checks and write preflight_report.json."""
    uncertainties: List[Dict[str, Any]] = []
    python_caps = probe_python_modules(PYTHON_CAPABILITY_MODULES)
    binary_caps = probe_binaries(BINARY_CAPABILITIES)
    font_caps = _probe_fc_list_fonts(binary_caps.get("fc-list"))

    if not case_path.exists():
        uncertainties.append(
            make_uncertainty(
                "MISSING_CASE_JSON",
                f"Input case file not found: {case_path}",
                severity="error",
                scope="global",
            )
        )
        error_report = {
            "schema_version": "1.0.0",
            "status": "error",
            "case_id": "unknown_case",
            "raw_case_json": None,
            "output_contract_meta": normalize_output_contract(None),
            "constraints": {
                "audience": None,
                "duration_minutes": None,
                "min_slides": None,
                "max_slides": None,
                "mode": "unspecified",
                "language": None,
                "output_format": "pptx",
            },
            "inputs": {
                "pdfs": [],
                "materials": [],
                "templates": [],
                "starting_decks": [],
                "images": [],
                "other": [],
            },
            "task_meta": {"path": None, "found": False, "char_count": 0, "detected_hints": {}},
            "resources_meta": {"path": None, "found": False, "parser_used": None, "data": {}},
            "capabilities": {
                "python": python_caps,
                "binaries": binary_caps,
                "fonts": font_caps,
            },
            "missing_capabilities": [],
            "recommended_fallbacks": [],
            "uncertainty": uncertainties,
        }
        write_json(out_path, error_report)
        return 1

    try:
        raw_case = read_json(case_path)
    except Exception as exc:
        uncertainties.append(
            make_uncertainty(
                "INVALID_CASE_JSON",
                f"Failed to parse {case_path}: {type(exc).__name__}: {exc}",
                severity="error",
                scope="global",
            )
        )
        write_json(
            out_path,
            {
                "schema_version": "1.0.0",
                "status": "error",
                "case_id": "unknown_case",
                "raw_case_json": None,
                "output_contract_meta": normalize_output_contract(None),
                "constraints": {
                    "audience": None,
                    "duration_minutes": None,
                    "min_slides": None,
                    "max_slides": None,
                    "mode": "unspecified",
                    "language": None,
                    "output_format": "pptx",
                },
                "inputs": {
                    "pdfs": [],
                    "materials": [],
                    "templates": [],
                    "starting_decks": [],
                    "images": [],
                    "other": [],
                },
                "task_meta": {"path": None, "found": False, "char_count": 0, "detected_hints": {}},
                "resources_meta": {"path": None, "found": False, "parser_used": None, "data": {}},
                "capabilities": {
                    "python": python_caps,
                    "binaries": binary_caps,
                    "fonts": font_caps,
                },
                "missing_capabilities": [],
                "recommended_fallbacks": [],
                "uncertainty": uncertainties,
            },
        )
        return 1

    if not isinstance(raw_case, dict):
        uncertainties.append(
            make_uncertainty(
                "INVALID_CASE_STRUCTURE",
                f"case.json root must be a JSON object, got {type(raw_case).__name__}",
                severity="error",
                scope="global",
            )
        )
        raw_case_dict: Dict[str, Any] = {"_raw": raw_case}
    else:
        raw_case_dict = raw_case

    # 1. Case ID & Output Contract
    raw_case_id = _first_present(
        raw_case_dict, ("case_id", "id", "task_id", "case.id")
    )
    case_id = str(raw_case_id) if raw_case_id is not None else "unknown_case"

    raw_contract = _first_present(
        raw_case_dict, ("output_contract", "outputContract", "result_contract")
    )
    output_contract_meta = normalize_output_contract(raw_contract)

    # 2. Task & Resources discovery
    case_parent = case_path.resolve().parent
    task_file = _find_optional_file(
        task_path_arg,
        "/input/task.md",
        [case_parent / "task.md", input_dir / "task.md", Path.cwd() / "task.md"],
    )
    task_text = ""
    task_hints: Dict[str, Any] = {}
    if task_file is not None:
        try:
            task_text = task_file.read_text(encoding="utf-8")
            dur_m = re.search(r"(\d+(?:\.\d+)?)\s*(?:minutes|min|分钟)", task_text, re.IGNORECASE)
            if dur_m:
                task_hints["duration_minutes_hint"] = float(dur_m.group(1))
        except OSError as exc:
            uncertainties.append(
                make_uncertainty(
                    "TASK_MD_UNREADABLE",
                    f"Could not read {task_file}: {exc}",
                    severity="warning",
                )
            )

    resources_file = _find_optional_file(
        resources_path_arg,
        "environment/resources.yaml",
        [
            input_dir / "environment" / "resources.yaml",
            case_parent / "environment" / "resources.yaml",
            Path.cwd() / "environment" / "resources.yaml",
            Path("/environment/resources.yaml"),
            Path("/input/environment/resources.yaml"),
        ],
    )
    resources_meta: Dict[str, Any] = {
        "path": str(resources_file) if resources_file else None,
        "found": resources_file is not None,
        "parser_used": None,
        "data": {},
    }
    if resources_file is not None:
        try:
            res_data, parser_used = _load_resources_yaml(resources_file)
            resources_meta["parser_used"] = parser_used
            resources_meta["data"] = res_data
        except Exception as exc:
            uncertainties.append(
                make_uncertainty(
                    "RESOURCES_YAML_PARSE_ERROR",
                    f"Failed to parse {resources_file}: {type(exc).__name__}: {exc}",
                    severity="warning",
                )
            )

    # 3. Constraints extraction (case.json always wins over task_hints)
    constraints_raw = raw_case_dict.get("constraints")
    constraints_obj = constraints_raw if isinstance(constraints_raw, dict) else {}

    audience = _first_present(constraints_obj, ("audience", "target_audience")) or _first_present(
        raw_case_dict, ("audience", "target_audience")
    )
    duration_raw = _first_present(
        constraints_obj, ("duration_minutes", "time_minutes", "talk_duration", "duration")
    ) or _first_present(
        raw_case_dict, ("duration_minutes", "time_minutes", "talk_duration", "duration")
    )
    duration_minutes = _parse_float_or_none(duration_raw)
    min_slides, max_slides = _extract_slide_bounds(raw_case_dict, constraints_obj)
    language = _first_present(constraints_obj, ("language", "lang")) or _first_present(
        raw_case_dict, ("language", "lang")
    )
    output_format = _detect_output_format(raw_case_dict, constraints_obj, task_text)

    # 4. Path resolution for explicit inputs
    search_roots: List[Path] = [case_parent]
    if input_dir.exists() and input_dir.resolve() != case_parent:
        search_roots.append(input_dir.resolve())
    if Path.cwd().resolve() not in search_roots:
        search_roots.append(Path.cwd().resolve())

    explicit_template_raw = _first_present(
        raw_case_dict, ("template_path", "template", "template_pptx", "constraints.template", "constraints.template_path")
    )
    explicit_starting_raw = _first_present(
        raw_case_dict,
        (
            "starting_deck_path",
            "starting_deck",
            "base_deck",
            "existing_deck",
            "draft_deck",
            "constraints.starting_deck",
            "constraints.starting_deck_path",
        ),
    )

    explicit_template_path: Optional[Path] = None
    explicit_starting_path: Optional[Path] = None

    inputs_buckets: Dict[str, List[Dict[str, Any]]] = {
        "pdfs": [],
        "materials": [],
        "templates": [],
        "starting_decks": [],
        "images": [],
        "other": [],
    }
    seen_paths: Set[str] = set()

    def _register_file(path: Path, bucket: str, source: str) -> None:
        key = str(path.resolve()) if path.exists() else str(path)
        if key in seen_paths:
            return
        seen_paths.add(key)
        fp = _fingerprint_file(path, source=source)
        inputs_buckets[bucket].append(fp)
        if not fp["exists"]:
            uncertainties.append(
                make_uncertainty(
                    "MISSING_INPUT_FILE",
                    f"Referenced input file not found: {path}",
                    severity="warning",
                    scope="global",
                )
            )
        elif fp.get("is_encrypted_pdf"):
            uncertainties.append(
                make_uncertainty(
                    "ENCRYPTED_PDF_DETECTED",
                    f"PDF header contains /Encrypt marker: {path}",
                    severity="warning",
                    scope="global",
                )
            )

    if isinstance(explicit_template_raw, str) and explicit_template_raw.strip():
        resolved_tpl, _ = _resolve_candidate_path(explicit_template_raw.strip(), search_roots)
        explicit_template_path = resolved_tpl
        _register_file(resolved_tpl, "templates", "case_json")

    if isinstance(explicit_starting_raw, str) and explicit_starting_raw.strip():
        resolved_start, _ = _resolve_candidate_path(explicit_starting_raw.strip(), search_roots)
        explicit_starting_path = resolved_start
        _register_file(resolved_start, "starting_decks", "case_json")

    paper_raw_items: List[str] = []
    for alias in (
        "paper_paths",
        "paper_path",
        "paper_pdf",
        "source_pdf",
        "papers",
        "materials",
        "files",
        "inputs",
    ):
        if alias in raw_case_dict:
            paper_raw_items.extend(_coerce_path_items(raw_case_dict[alias]))

    for item in paper_raw_items:
        resolved_p, _ = _resolve_candidate_path(item, search_roots)
        ext = resolved_p.suffix.lower()
        if ext in PDF_EXTS:
            _register_file(resolved_p, "pdfs", "case_json")
        elif ext in DECK_EXTS:
            bucket = _classify_deck_role(
                resolved_p, explicit_template_path, explicit_starting_path
            )
            _register_file(resolved_p, bucket, "case_json")
        elif ext in IMAGE_EXTS:
            _register_file(resolved_p, "images", "case_json")
        elif ext in MATERIAL_EXTS:
            _register_file(resolved_p, "materials", "case_json")
        else:
            _register_file(resolved_p, "other", "case_json")

    # 5. Directory scan on --input-dir
    skip_names = {case_path.name, "resources.yaml"}
    if task_file is not None and task_file.parent.resolve() == input_dir.resolve():
        skip_names.add(task_file.name)

    if input_dir.exists() and input_dir.is_dir():
        for root_str, dirnames, filenames in os.walk(str(input_dir)):
            dirnames[:] = sorted(d for d in dirnames if not d.startswith("."))
            root_path = Path(root_str)
            rel_depth = len(root_path.relative_to(input_dir).parts)
            if rel_depth > 3:
                dirnames[:] = []
                continue
            for fname in sorted(filenames):
                if fname.startswith("."):
                    continue
                fpath = (root_path / fname).resolve()
                if fpath == case_path.resolve():
                    continue
                if task_file is not None and fpath == task_file.resolve():
                    continue
                if resources_file is not None and fpath == resources_file.resolve():
                    continue
                if rel_depth == 0 and fname in skip_names:
                    continue
                ext = fpath.suffix.lower()
                if ext in PDF_EXTS:
                    _register_file(fpath, "pdfs", "input_dir_scan")
                elif ext in MATERIAL_EXTS:
                    _register_file(fpath, "materials", "input_dir_scan")
                elif ext in DECK_EXTS:
                    bucket = _classify_deck_role(
                        fpath, explicit_template_path, explicit_starting_path
                    )
                    _register_file(fpath, bucket, "input_dir_scan")
                elif ext in IMAGE_EXTS:
                    _register_file(fpath, "images", "input_dir_scan")
                else:
                    _register_file(fpath, "other", "input_dir_scan")

    # Determine mode
    mode_raw = _first_present(constraints_obj, ("mode",)) or _first_present(
        raw_case_dict, ("mode",)
    )
    if isinstance(mode_raw, str) and mode_raw.strip() in (
        "create_from_template",
        "adapt_starting_deck",
        "unspecified",
    ):
        mode = mode_raw.strip()
    elif explicit_starting_path is not None or inputs_buckets["starting_decks"]:
        mode = "adapt_starting_deck"
    elif explicit_template_path is not None or inputs_buckets["templates"]:
        mode = "create_from_template"
    else:
        mode = "unspecified"

    # 6. Missing capabilities & recommended fallbacks
    missing_caps: List[str] = []
    fallbacks: List[str] = []

    if not python_caps["fitz"]["available"] and not python_caps["pdfplumber"]["available"]:
        missing_caps.append("pdf_primary_python_extractors (fitz/pdfplumber)")
        if python_caps["pypdf"]["available"]:
            fallbacks.append("Use pypdf for PDF text extraction.")
        elif binary_caps.get("pdftotext"):
            fallbacks.append("Use pdftotext CLI for PDF text extraction.")
        else:
            fallbacks.append("Use pure-stdlib zlib PDF stream fallback in parse_paper.py.")

    if not python_caps["pptx"]["available"]:
        missing_caps.append("python-pptx")
        fallbacks.append(
            "inspect_template.py uses stdlib zipfile+XML fallback; build_deck.py emits honest partial report."
        )

    if not (binary_caps.get("soffice") or binary_caps.get("libreoffice")):
        missing_caps.append("libreoffice/soffice")
        fallbacks.append(
            "Skip PPTX->PDF render in audit_and_export.py and record render_status='partial_missing_renderer'."
        )

    if not binary_caps.get("pdftoppm") and not python_caps["fitz"]["available"]:
        missing_caps.append("pdf_to_png_renderer (pdftoppm/fitz)")
        fallbacks.append("Record missing PNG preview renderer in uncertainty without fabricating previews.")

    if not binary_caps.get("tesseract") and not python_caps["pytesseract"]["available"]:
        missing_caps.append("ocr_engine (tesseract/pytesseract)")
        fallbacks.append("Flag scanned PDFs (<80 chars/page) with OCR_UNAVAILABLE uncertainty.")

    if not binary_caps.get("fc-list"):
        missing_caps.append("fc-list")
        fallbacks.append("Use template font audit defaults and flag unverified system font availability.")

    if missing_caps:
        uncertainties.append(
            make_uncertainty(
                "MISSING_OPTIONAL_CAPABILITIES",
                "Unavailable capabilities: " + ", ".join(missing_caps),
                severity="info",
                scope="global",
            )
        )

    report: Dict[str, Any] = {
        "schema_version": "1.0.0",
        "status": "ok",
        "case_id": case_id,
        "raw_case_json": raw_case,
        "output_contract_meta": output_contract_meta,
        "constraints": {
            "audience": str(audience) if audience is not None else None,
            "duration_minutes": duration_minutes,
            "min_slides": min_slides,
            "max_slides": max_slides,
            "mode": mode,
            "language": str(language) if language is not None else None,
            "output_format": output_format,
        },
        "inputs": inputs_buckets,
        "task_meta": {
            "path": str(task_file) if task_file else None,
            "found": task_file is not None,
            "char_count": len(task_text),
            "detected_hints": task_hints,
        },
        "resources_meta": resources_meta,
        "capabilities": {
            "python": python_caps,
            "binaries": binary_caps,
            "fonts": font_caps,
        },
        "missing_capabilities": missing_caps,
        "recommended_fallbacks": fallbacks,
        "uncertainty": uncertainties,
    }

    write_json(out_path, report)
    return 0


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Stage 1 preflight: parse case.json, normalize output_contract, fingerprint inputs, and probe capabilities."
    )
    parser.add_argument(
        "--case",
        default="/input/case.json",
        help="Path to input case.json (default: /input/case.json)",
    )
    parser.add_argument(
        "--task",
        default="/input/task.md",
        help="Path to task.md (default: /input/task.md)",
    )
    parser.add_argument(
        "--resources",
        default="environment/resources.yaml",
        help="Path to resources.yaml (default: environment/resources.yaml)",
    )
    parser.add_argument(
        "--input-dir",
        default="/input",
        help="Input directory to scan for papers, materials, templates, and images (default: /input)",
    )
    parser.add_argument(
        "--out",
        default="/app/work/preflight_report.json",
        help="Output path for preflight_report.json (default: /app/work/preflight_report.json)",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)
    return run_preflight(
        case_path=Path(args.case),
        task_path_arg=args.task,
        resources_path_arg=args.resources,
        input_dir=Path(args.input_dir),
        out_path=Path(args.out),
    )


if __name__ == "__main__":
    raise SystemExit(main())
