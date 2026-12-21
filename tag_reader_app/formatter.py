"""Data flattening, multi-index pivoting, filename safety, and file exporters."""

from __future__ import annotations

import csv
from datetime import datetime
import json
import os
import re
from collections import defaultdict
from typing import Any

from .tag_query import ExpandedQuery

_WINDOWS_RESERVED_NAMES = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)
_KNOWN_EXT_RE = re.compile(r"\.(csv|xlsx|json)$", re.IGNORECASE)
_BRACKET_END_RE = re.compile(r"^(.*)\[([0-9,\s]+)\]$")
_TOKEN_RE = re.compile(r"^([^[\]]+)(?:\[([0-9,\s]+)\])?$")
_ARRAY_FIELD_RE = re.compile(r"^(.+)\[(\d+)\]$")
_PROGRAM_STRIP_RE = re.compile(r"^program:[^.]+\.", re.IGNORECASE)


def natural_sort_key(name: str) -> list[int | str]:
    """Sort strings containing integers in natural human order (e.g. F[2] before F[10])."""
    return [
        int(part) if part.isdigit() else part.lower()
        for part in re.split(r"(\d+)", str(name))
    ]


def sanitize_filename(filename: str) -> str:
    """Clean a filename for safe cross-platform saving; raises ValueError if empty."""
    cleaned = filename.replace(":", "_")
    cleaned = re.sub(r'[<>"/\\|?*]', "", cleaned)
    cleaned = cleaned.strip()

    # Strip known extensions before leading dots so ".csv" and "???.csv" become empty
    while True:
        updated = _KNOWN_EXT_RE.sub("", cleaned).strip()
        if updated == cleaned:
            break
        cleaned = updated

    cleaned = cleaned.strip().strip(".")

    if not cleaned:
        raise ValueError(
            "Output file name is empty or contains only invalid characters."
        )

    if cleaned.upper() in _WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"

    return cleaned


def resolve_output_paths(
    base_name: str,
    save_location: str,
    ext: str = ".csv",
    include_raw: bool = False,
    use_timestamp: bool = False,
    now: datetime | None = None,
) -> tuple[str, str | None]:
    """Compute synchronized output paths so formatted and _raw files never drift."""
    normalized_ext = ext if ext.startswith(".") else f".{ext}"

    if use_timestamp:
        stamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
        candidate_base = f"{base_name}_{stamp}"
    else:
        candidate_base = base_name

    def _pair_exists(stem: str) -> bool:
        if os.path.exists(os.path.join(save_location, f"{stem}{normalized_ext}")):
            return True
        if include_raw and os.path.exists(os.path.join(save_location, f"{stem}_raw.csv")):
            return True
        return False

    stem = candidate_base
    rev = 1
    while _pair_exists(stem):
        stem = f"{candidate_base}_{rev}"
        rev += 1

    formatted_path = os.path.join(save_location, f"{stem}{normalized_ext}")
    raw_path = os.path.join(save_location, f"{stem}_raw.csv") if include_raw else None
    return formatted_path, raw_path


def _flat_to_coords(flat_index: int, dims: list[int]) -> tuple[int, ...]:
    coords = [0] * len(dims)
    rem = flat_index
    for i in range(len(dims) - 1, -1, -1):
        coords[i] = rem % dims[i]
        rem //= dims[i]
    return tuple(coords)


def _coords_to_flat(coords: tuple[int, ...], dims: list[int]) -> int:
    flat = 0
    for c, size in zip(coords, dims):
        flat = flat * size + c
    return flat


def _array_element_key(
    parent_key: str,
    offset: int,
    dimensions: list[int] | None = None,
) -> str:
    """Build absolute element key for list offset when parent may already end in [start]."""
    match = _BRACKET_END_RE.match(parent_key)
    if match:
        prefix = match.group(1)
        idx_parts = [int(p.strip()) for p in match.group(2).split(",")]
        if len(idx_parts) == 1:
            return f"{prefix}[{idx_parts[0] + offset}]"
        if dimensions and len(dimensions) == len(idx_parts):
            flat_idx = _coords_to_flat(tuple(idx_parts), dimensions) + offset
            new_coords = _flat_to_coords(flat_idx, dimensions)
            return f"{prefix}[{','.join(str(c) for c in new_coords)}]"
    return f"{parent_key}[{offset}]"


def flatten_dict(
    data: dict[str, Any],
    parent_key: str = "",
    sep: str = ".",
    dimensions_map: dict[str, list[int]] | None = None,
) -> dict[str, Any]:
    """Recursively flatten nested dicts and lists into {tag_path: scalar_value}."""
    items: list[tuple[str, Any]] = []
    dims_map = dimensions_map or {}

    def _walk(
        key: str,
        value: Any,
        dims: list[int] | None,
        is_top_level_slice: bool = False,
    ) -> None:
        if isinstance(value, dict):
            for k, v in value.items():
                child_key = f"{key}{sep}{k}" if key else k
                _walk(child_key, v, None, False)
        elif isinstance(value, list):
            for i, item in enumerate(value):
                if is_top_level_slice:
                    elem_key = _array_element_key(key, i, dimensions=dims)
                else:
                    elem_key = f"{key}[{i}]"
                if isinstance(item, dict):
                    for k, v in item.items():
                        _walk(f"{elem_key}{sep}{k}", v, None, False)
                elif isinstance(item, list):
                    _walk(elem_key, item, None, False)
                else:
                    items.append((elem_key, item))
        else:
            items.append((key, value))

    for k, v in data.items():
        new_key = f"{parent_key}{sep}{k}" if parent_key else k
        base_name = _BRACKET_END_RE.sub(r"\1", new_key)
        dims = dims_map.get(base_name) or dims_map.get(base_name.lower())
        _walk(new_key, v, dims, is_top_level_slice=True)

    return dict(items)


def flatten_read_results(
    results: Any,
    dimensions_map: dict[str, list[int]] | None = None,
) -> dict[str, Any]:
    """Flatten one Tag or a list of Tags from pycomm3/MockLogixDriver."""
    result_list = results if isinstance(results, list) else [results]
    merged: dict[str, Any] = {}
    for res in result_list:
        flattened = flatten_dict({res.tag: res.value}, dimensions_map=dimensions_map)
        merged.update(flattened)
    return merged


def _format_cell(value: Any, round_digits: int | None = None) -> Any:
    if value is None:
        return ""
    if round_digits is not None and isinstance(value, float):
        return round(value, round_digits)
    return value


def _parse_key_tokens(key: str) -> list[tuple[str, tuple[int, ...] | None]]:
    stripped = _PROGRAM_STRIP_RE.sub("", key)
    tokens: list[tuple[str, tuple[int, ...] | None]] = []
    for part in stripped.split("."):
        match = _TOKEN_RE.match(part)
        if not match:
            tokens.append((part, None))
            continue
        name = match.group(1)
        idx_str = match.group(2)
        if idx_str is not None:
            coords = tuple(int(p.strip()) for p in idx_str.split(","))
            tokens.append((name, coords))
        else:
            tokens.append((name, None))
    return tokens


def _format_index_tuple(coords: tuple[int, ...] | None) -> int | str:
    if coords is None:
        return ""
    if len(coords) == 1:
        return coords[0]
    return ",".join(str(c) for c in coords)


def _index_sort_key(idx: Any) -> tuple[int, tuple[Any, ...]]:
    if idx is None or idx == "":
        return (2, ())
    if isinstance(idx, int) and not isinstance(idx, bool):
        return (0, (idx,))
    if isinstance(idx, tuple):
        return (0, idx)
    if isinstance(idx, str) and re.fullmatch(r"\d+(?:,\d+)*", idx):
        return (0, tuple(int(p) for p in idx.split(",")))
    return (1, (str(idx),))


def _format_tokens_suffix(tokens: list[tuple[str, tuple[int, ...] | None]]) -> str:
    parts: list[str] = []
    for name, coords in tokens:
        if coords is not None:
            parts.append(f"{name}[{','.join(str(c) for c in coords)}]")
        else:
            parts.append(name)
    return ".".join(parts)


def _infer_varying_segments(raw_data: dict[str, Any]) -> list[tuple[int, str]]:
    """Infer varying segment(s) when format_table is called without ExpandedQuery metadata."""
    if not raw_data:
        return []
    token_rows = [_parse_key_tokens(k) for k in raw_data]
    if not token_rows:
        return []

    max_len = max(len(t) for t in token_rows)
    pos_indices: dict[int, set[tuple[int, ...]]] = defaultdict(set)
    pos_names: dict[int, set[str]] = defaultdict(set)

    for tokens in token_rows:
        for i, (name, coords) in enumerate(tokens):
            if coords is not None:
                pos_indices[i].add(coords)
                pos_names[i].add(name)

    if not pos_indices:
        return []

    # Require every key to share the indexed position
    varying_positions = [
        i
        for i in range(max_len)
        if i in pos_indices
        and len(pos_names[i]) == 1
        and len(pos_indices[i]) > 1
        and all(len(t) > i and t[i][1] is not None for t in token_rows)
    ]
    if varying_positions:
        return [(i, next(iter(pos_names[i]))) for i in varying_positions]

    # Single fixed index with multiple child fields (e.g., single UDT element)
    if all(len(t) > 0 and any(c is not None for _, c in t) for t in token_rows):
        first_pos = min(pos_indices)
        if all(len(t) > first_pos and t[first_pos][1] is not None for t in token_rows):
            child_names = {
                _format_tokens_suffix(t[first_pos + 1 :]) or t[first_pos][0]
                for t in token_rows
            }
            if len(child_names) > 1:
                return [(first_pos, next(iter(pos_names[first_pos])))]

    return []


def _collapse_compact_rows(
    rows: dict[Any, dict[str, Any]],
    index_header: str,
    round_digits: int | None,
) -> tuple[list[str], list[list[Any]]]:
    scalars: dict[Any, dict[str, Any]] = defaultdict(dict)
    arrays: dict[Any, dict[str, dict[int, Any]]] = defaultdict(lambda: defaultdict(dict))
    columns: set[str] = set()

    for idx, fields in rows.items():
        for field, value in fields.items():
            match = _ARRAY_FIELD_RE.match(field)
            if match:
                base_name, elem_idx = match.group(1), int(match.group(2))
                arrays[idx][base_name][elem_idx] = _format_cell(value, round_digits)
                columns.add(base_name)
            else:
                scalars[idx][field] = _format_cell(value, round_digits)
                columns.add(field)

    column_list = sorted(columns, key=natural_sort_key)
    header = [index_header] + column_list
    body: list[list[Any]] = []

    for idx in sorted(rows.keys(), key=_index_sort_key):
        row: list[Any] = [idx]
        for col in column_list:
            if col in scalars.get(idx, {}):
                row.append(scalars[idx][col])
            elif col in arrays.get(idx, {}):
                elems = arrays[idx][col]
                ordered = [elems[k] for k in sorted(elems.keys())]
                row.append(", ".join(str(v) for v in ordered))
            else:
                row.append("")
        body.append(row)
    return header, body


def _explode_long_single_index(
    rows: dict[Any, dict[str, Any]],
    index_header: str,
    round_digits: int | None,
) -> tuple[list[str], list[list[Any]]]:
    """Explode nested arrays inside a single-index table into (index, nested_index, ...)."""
    scalar_cols: set[str] = set()
    nested_cols: set[str] = set()
    has_nested = False

    per_idx_scalars: dict[Any, dict[str, Any]] = defaultdict(dict)
    per_idx_nested: dict[Any, dict[int, dict[str, Any]]] = defaultdict(
        lambda: defaultdict(dict)
    )

    for idx, fields in rows.items():
        for field, value in fields.items():
            nested_match = re.match(r"^([^[\]]+)\[(\d+)\](?:\.(.+))?$", field)
            if nested_match:
                has_nested = True
                base, n_idx_str, sub = (
                    nested_match.group(1),
                    nested_match.group(2),
                    nested_match.group(3),
                )
                n_idx = int(n_idx_str)
                col_name = f"{base}.{sub}" if sub else base
                per_idx_nested[idx][n_idx][col_name] = _format_cell(value, round_digits)
                nested_cols.add(col_name)
            else:
                per_idx_scalars[idx][field] = _format_cell(value, round_digits)
                scalar_cols.add(field)

    if not has_nested:
        column_list = sorted(scalar_cols, key=natural_sort_key)
        header = [index_header] + column_list
        body = [
            [idx] + [per_idx_scalars[idx].get(c, "") for c in column_list]
            for idx in sorted(rows.keys(), key=_index_sort_key)
        ]
        return header, body

    ordered_scalars = sorted(scalar_cols, key=natural_sort_key)
    ordered_nested = sorted(nested_cols, key=natural_sort_key)
    header = [index_header, "nested_index"] + ordered_scalars + ordered_nested
    body: list[list[Any]] = []

    for idx in sorted(rows.keys(), key=_index_sort_key):
        svals = [per_idx_scalars[idx].get(c, "") for c in ordered_scalars]
        nested_map = per_idx_nested.get(idx, {})
        if not nested_map:
            body.append([idx, ""] + svals + [""] * len(ordered_nested))
        else:
            for n_idx in sorted(nested_map.keys()):
                nvals = [nested_map[n_idx].get(c, "") for c in ordered_nested]
                body.append([idx, n_idx] + svals + nvals)

    return header, body


def _pivot_single_varying(
    raw_data: dict[str, Any],
    var_pos: int,
    layout: str,
    round_digits: int | None,
) -> tuple[list[str], list[list[Any]]]:
    rows: dict[Any, dict[str, Any]] = defaultdict(dict)
    columns: set[str] = set()

    for key, value in raw_data.items():
        tokens = _parse_key_tokens(key)
        if var_pos >= len(tokens) or tokens[var_pos][1] is None:
            idx: Any = ""
            child = key
        else:
            idx = _format_index_tuple(tokens[var_pos][1])
            suffix = _format_tokens_suffix(tokens[var_pos + 1 :])
            child = suffix if suffix else tokens[var_pos][0]
        rows[idx][child] = value
        columns.add(child)

    if layout == "compact":
        return _collapse_compact_rows(rows, "index", round_digits)
    if layout == "long":
        return _explode_long_single_index(rows, "index", round_digits)

    column_list = sorted(columns, key=natural_sort_key)
    header = ["index"] + column_list
    body = [
        [idx] + [_format_cell(rows[idx].get(col), round_digits) for col in column_list]
        for idx in sorted(rows.keys(), key=_index_sort_key)
    ]
    return header, body


def _pivot_multi_varying(
    raw_data: dict[str, Any],
    varying_segments: list[tuple[int, str]],
    layout: str,
    round_digits: int | None,
) -> tuple[list[str], list[list[Any]]]:
    if layout in ("wide", "compact"):
        outer_pos, _ = varying_segments[0]
        return _pivot_single_varying(raw_data, outer_pos, layout, round_digits)

    # Long/multi-index layout: one row per unique tuple of varying segment indices
    index_headers = [f"{name}_index" for _, name in varying_segments]
    varying_positions = {pos for pos, _ in varying_segments}
    rows: dict[tuple[Any, ...], dict[str, Any]] = defaultdict(dict)
    columns: set[str] = set()

    for key, value in raw_data.items():
        tokens = _parse_key_tokens(key)
        idx_tuple = tuple(
            _format_index_tuple(tokens[pos][1]) if pos < len(tokens) else ""
            for pos, _ in varying_segments
        )
        non_varying_tail = [
            tokens[pos]
            for pos in range(varying_segments[0][0] + 1, len(tokens))
            if pos not in varying_positions
        ]
        if non_varying_tail:
            col_name = _format_tokens_suffix(non_varying_tail)
        else:
            last_pos = varying_segments[-1][0]
            col_name = tokens[last_pos][0] if last_pos < len(tokens) else key
        rows[idx_tuple][col_name] = _format_cell(value, round_digits)
        columns.add(col_name)

    def _tuple_sort_key(t: tuple[Any, ...]) -> tuple[tuple[int, tuple[Any, ...]], ...]:
        return tuple(_index_sort_key(part) for part in t)

    column_list = sorted(columns, key=natural_sort_key)
    header = index_headers + column_list
    body = [
        list(idx_tuple) + [rows[idx_tuple].get(col, "") for col in column_list]
        for idx_tuple in sorted(rows.keys(), key=_tuple_sort_key)
    ]
    return header, body


def _transpose_table(
    raw_data: dict[str, Any],
    round_digits: int | None,
) -> tuple[list[str], list[list[Any]]]:
    tags = list(raw_data.keys())
    return tags, [[_format_cell(raw_data[t], round_digits) for t in tags]]


def _raw_kv_table(
    raw_data: dict[str, Any],
    round_digits: int | None,
) -> tuple[list[str], list[list[Any]]]:
    return (
        ["tag", "value"],
        [[tag, _format_cell(val, round_digits)] for tag, val in raw_data.items()],
    )


def format_table(
    raw_data: dict[str, Any],
    layout: str = "wide",
    expanded_queries: list[ExpandedQuery] | None = None,
    round_digits: int | None = None,
) -> tuple[list[str], list[list[Any]]]:
    """Convert flattened PLC tag data into tabular (header, rows)."""
    if not raw_data:
        return [], []

    normalized_layout = layout if layout in {"wide", "compact", "long"} else "wide"

    if expanded_queries:
        if len(expanded_queries) == 1:
            varying = expanded_queries[0].varying_segments
            if len(varying) == 1:
                return _pivot_single_varying(
                    raw_data, varying[0][0], normalized_layout, round_digits
                )
            if len(varying) >= 2:
                return _pivot_multi_varying(
                    raw_data, varying, normalized_layout, round_digits
                )
            return _transpose_table(raw_data, round_digits)

        # Multi-tag batch: check if all queries share one identical varying segment
        all_single = all(len(eq.varying_segments) == 1 for eq in expanded_queries)
        if all_single:
            positions = {eq.varying_segments[0][0] for eq in expanded_queries}
            bases = {eq.query.base_tag_name.lower() for eq in expanded_queries}
            if len(positions) == 1 and len(bases) == 1:
                var_pos = next(iter(positions))
                return _pivot_single_varying(
                    raw_data, var_pos, normalized_layout, round_digits
                )

        if all(not eq.varying_segments for eq in expanded_queries):
            return _transpose_table(raw_data, round_digits)

        return _raw_kv_table(raw_data, round_digits)

    # No query metadata supplied — infer structure directly from flattened keys
    inferred = _infer_varying_segments(raw_data)
    if len(inferred) == 1:
        return _pivot_single_varying(
            raw_data, inferred[0][0], normalized_layout, round_digits
        )
    if len(inferred) >= 2:
        return _pivot_multi_varying(
            raw_data, inferred, normalized_layout, round_digits
        )
    return _transpose_table(raw_data, round_digits)


def write_raw_csv(raw_data: dict[str, Any], path: str) -> None:
    """Write exact unrounded tag/value pairs as UTF-8-SIG CSV."""
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=["tag", "value"])
        writer.writeheader()
        for tag, value in raw_data.items():
            writer.writerow({"tag": tag, "value": "" if value is None else value})


def write_formatted_csv(
    header: list[str],
    rows: list[list[Any]],
    path: str,
) -> None:
    """Write formatted table rows as UTF-8-SIG CSV (Excel-safe UTF-8)."""
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        if header:
            writer.writerow(header)
        writer.writerows(rows)


def write_formatted_xlsx(
    header: list[str],
    rows: list[list[Any]],
    path: str,
) -> None:
    """Write formatted table to an Excel workbook, preserving leading zeros on strings."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Tag Data"

    if header:
        ws.append(header)
        bold_font = Font(bold=True)
        for col_idx in range(1, len(header) + 1):
            ws.cell(row=1, column=col_idx).font = bold_font
        ws.freeze_panes = "A2"

    for r_idx, row in enumerate(rows, start=2 if header else 1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if isinstance(val, str):
                cell.number_format = "@"

    # Estimate readable column widths capped reasonably for wide UDT exports
    sample_rows = rows[:100]
    for col_idx, col_name in enumerate(header, start=1):
        max_len = len(str(col_name))
        for r in sample_rows:
            if col_idx - 1 < len(r):
                max_len = max(max_len, len(str(r[col_idx - 1])))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 10), 42)

    wb.save(path)


def write_formatted_json(
    raw_data: dict[str, Any],
    header: list[str],
    rows: list[list[Any]],
    metadata: dict[str, Any],
    path: str,
) -> None:
    """Write formatted table, raw key/value data, and metadata as indented UTF-8 JSON."""
    payload = {
        "metadata": metadata,
        "columns": header,
        "rows": rows,
        "records": [dict(zip(header, row)) for row in rows] if header else [],
        "raw": raw_data,
    }
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(payload, handle, indent=2, ensure_ascii=False, default=str)


def append_poll_csv(
    path: str,
    header: list[str],
    rows: list[list[Any]],
    timestamp_str: str,
) -> None:
    """Append timestamped rows to a polling CSV, writing the header on first creation."""
    file_exists = os.path.exists(path) and os.path.getsize(path) > 0
    with open(path, "a", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        if not file_exists and header:
            writer.writerow(["timestamp"] + header)
        for row in rows:
            writer.writerow([timestamp_str] + row)
