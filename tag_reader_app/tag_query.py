"""Tag syntax parser, wildcard resolver, and multi-index query expander."""

from __future__ import annotations

from dataclasses import dataclass, replace
from itertools import product
import math
import re
from typing import Any

MAX_EXPANDED_REQUESTS = 5000

_PROGRAM_PREFIX_RE = re.compile(r"^program:([^.]+)\.(.+)$", re.IGNORECASE)
_TRAILING_COUNTS_RE = re.compile(r"((?:\{[^}]*\})\s*){2,}$")
_SINGLE_COUNT_TOKEN_RE = re.compile(r"\{([^}]*)\}")
_SEGMENT_RE = re.compile(
    r"^([A-Za-z_][A-Za-z0-9_]*|\d+)(?:\[([^\]]*)\])?(?:\{([^}]*)\})?$"
)


@dataclass(frozen=True)
class TagSegment:
    """One dot-separated segment of a Logix tag path."""

    name: str
    indices: tuple[int, ...] | None = None
    count: int | str | None = None

    @property
    def is_ranged(self) -> bool:
        return self.count is not None

    def start_index(self) -> int:
        if self.indices:
            return self.indices[0]
        return 0

    def format_concrete(self, indices: tuple[int, ...] | None = None) -> str:
        idx = self.indices if indices is None else indices
        if idx is None:
            return self.name
        return f"{self.name}[{','.join(str(i) for i in idx)}]"

    def format_terminal(self) -> str:
        if self.count == "*":
            idx = self.indices if self.indices is not None else (0,)
            return f"{self.name}[{','.join(str(i) for i in idx)}]{{*}}"
        if isinstance(self.count, int):
            idx = self.indices if self.indices is not None else (0,)
            if self.count == 1:
                return f"{self.name}[{','.join(str(i) for i in idx)}]"
            return f"{self.name}[{','.join(str(i) for i in idx)}]{{{self.count}}}"
        return self.format_concrete()


@dataclass(frozen=True)
class ParsedTagQuery:
    """Structured representation of a single user-entered tag query."""

    raw: str
    program: str | None
    segments: tuple[TagSegment, ...]

    @property
    def base_tag_name(self) -> str:
        first = self.segments[0].name
        if self.program:
            return f"{self.program}.{first}"
        return first

    @property
    def has_wildcards(self) -> bool:
        return any(seg.count == "*" for seg in self.segments)

    @property
    def varying_segments(self) -> list[tuple[int, str]]:
        return [(i, seg.name) for i, seg in enumerate(self.segments) if seg.is_ranged]


@dataclass(frozen=True)
class ExpandedQuery:
    """Concrete pycomm3 read requests generated from a ParsedTagQuery."""

    query: ParsedTagQuery
    requests: list[str]
    varying_segments: list[tuple[int, str]]


def split_tag_inputs(raw_text: str) -> list[str]:
    """Split multi-tag input on newlines and semicolons, skipping blanks."""
    if not raw_text:
        return []
    parts: list[str] = []
    for line in raw_text.splitlines():
        for chunk in line.split(";"):
            cleaned = chunk.strip()
            if cleaned:
                parts.append(cleaned)
    return parts


def _parse_count_token(token: str, raw: str) -> int | str:
    cleaned = token.strip()
    if cleaned == "*":
        return "*"
    if not re.fullmatch(r"\d+", cleaned):
        raise ValueError(
            f"Invalid array length '{{{token}}}' in '{raw}'. "
            "Use a positive integer or '*'."
        )
    value = int(cleaned)
    if value < 1:
        raise ValueError(
            f"Array length must be at least 1 in '{raw}', got '{{{value}}}'."
        )
    return value


def _parse_indices_token(token: str, raw: str) -> tuple[int, ...]:
    cleaned = token.strip()
    if not cleaned:
        raise ValueError(f"Empty array brackets '[]' in '{raw}'.")
    items = [part.strip() for part in cleaned.split(",")]
    parsed: list[int] = []
    for item in items:
        if not re.fullmatch(r"\d+", item):
            raise ValueError(
                f"Invalid array index '{item}' in '{raw}'. "
                "Indices must be non-negative integers."
            )
        parsed.append(int(item))
    return tuple(parsed)


def parse_tag_query(raw: str) -> ParsedTagQuery:
    """Parse a Logix tag query with optional inline or trailing {y}{z} ranges."""
    cleaned = raw.strip()
    if not cleaned:
        raise ValueError("Tag name cannot be empty.")

    program: str | None = None
    body = cleaned

    if body.lower().startswith("program:"):
        match = _PROGRAM_PREFIX_RE.match(body)
        if not match:
            raise ValueError(
                f"Invalid program-scoped tag '{cleaned}'. "
                "Use Program:ProgramName.TagName."
            )
        prog_name = match.group(1).strip()
        if not prog_name or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", prog_name):
            raise ValueError(
                f"Invalid program name '{prog_name}' in '{cleaned}'."
            )
        program = f"Program:{prog_name}"
        body = match.group(2).strip()
        if not body:
            raise ValueError(
                f"Program-scoped tag '{cleaned}' must specify a tag name after '.'."
            )

    trailing_counts: list[int | str] = []
    trailing_match = _TRAILING_COUNTS_RE.search(body)
    if trailing_match:
        trailing_str = trailing_match.group(0)
        trailing_counts = [
            _parse_count_token(m.group(1), cleaned)
            for m in _SINGLE_COUNT_TOKEN_RE.finditer(trailing_str)
        ]
        body = body[: trailing_match.start()].rstrip()
        if not body:
            raise ValueError(f"Missing tag name before range syntax in '{cleaned}'.")

    if "{" in body and trailing_counts:
        raise ValueError(
            f"Cannot mix inline '{{count}}' ranges with trailing "
            f"'{{y}}{{z}}' shorthand in '{cleaned}'."
        )

    raw_parts = body.split(".")
    if any(not part.strip() for part in raw_parts):
        raise ValueError(f"Invalid empty path segment in tag '{cleaned}'.")

    segments: list[TagSegment] = []
    for pos, raw_part in enumerate(raw_parts):
        part = raw_part.strip()
        match = _SEGMENT_RE.match(part)
        if not match:
            raise ValueError(f"Invalid tag segment '{part}' in '{cleaned}'.")
        name, idx_str, cnt_str = match.group(1), match.group(2), match.group(3)

        if name.isdigit():
            if pos == 0:
                raise ValueError(
                    f"Tag name cannot be purely numeric ('{name}') in '{cleaned}'."
                )
            if idx_str is not None or cnt_str is not None:
                raise ValueError(
                    f"Bit index '.{name}' cannot have array brackets or range in '{cleaned}'."
                )

        indices = _parse_indices_token(idx_str, cleaned) if idx_str is not None else None
        count = _parse_count_token(cnt_str, cleaned) if cnt_str is not None else None
        segments.append(TagSegment(name=name, indices=indices, count=count))

    if trailing_counts:
        num_counts = len(trailing_counts)
        if num_counts > len(segments):
            raise ValueError(
                f"Got {num_counts} trailing range counts in '{cleaned}', "
                f"but the tag only has {len(segments)} path segment(s)."
            )
        bracketed_positions = [i for i, seg in enumerate(segments) if seg.indices is not None]
        if len(bracketed_positions) >= num_counts:
            target_positions = bracketed_positions[-num_counts:]
        else:
            target_positions = list(range(len(segments) - num_counts, len(segments)))

        for target_idx, count_val in zip(target_positions, trailing_counts):
            seg = segments[target_idx]
            if seg.name.isdigit():
                raise ValueError(
                    f"Cannot apply array range '{{{count_val}}}' to bit index "
                    f"'.{seg.name}' in '{cleaned}'."
                )
            segments[target_idx] = replace(seg, count=count_val)

    return ParsedTagQuery(raw=cleaned, program=program, segments=tuple(segments))


def _lookup_case_insensitive(mapping: dict[str, Any], key: str) -> tuple[str | None, Any]:
    if key in mapping:
        return key, mapping[key]
    lowered = key.lower()
    for existing_key, value in mapping.items():
        if existing_key.lower() == lowered:
            return existing_key, value
    return None, None


def _active_dimensions(raw_dims: Any) -> list[int]:
    if isinstance(raw_dims, (list, tuple)):
        return [int(d) for d in raw_dims if isinstance(d, int) and d > 0]
    if isinstance(raw_dims, int) and raw_dims > 0:
        return [raw_dims]
    return []


def _remaining_elements(dims: list[int], indices: tuple[int, ...] | None, label: str) -> int:
    if not dims:
        raise ValueError(f"'{label}' is not an array; cannot use '{{*}}'.")

    if len(dims) == 1:
        if indices and len(indices) != 1:
            raise ValueError(
                f"'{label}' is a 1D array, got {len(indices)} indices {list(indices)}."
            )
        start = indices[0] if indices else 0
        if start < 0 or start >= dims[0]:
            raise ValueError(
                f"Start index [{start}] is out of bounds for '{label}' (length {dims[0]})."
            )
        return dims[0] - start

    if indices is None:
        coords = (0,) * len(dims)
    elif len(indices) != len(dims):
        raise ValueError(
            f"'{label}' has {len(dims)} dimensions {dims}, "
            f"got {len(indices)} indices {list(indices)}."
        )
    else:
        coords = indices

    for dim_idx, (coord, size) in enumerate(zip(coords, dims)):
        if coord < 0 or coord >= size:
            raise ValueError(
                f"Index {list(coords)} is out of bounds for '{label}' "
                f"(dimension {dim_idx} size {size})."
            )

    flat_start = 0
    for coord, size in zip(coords, dims):
        flat_start = flat_start * size + coord
    total = math.prod(dims)
    return total - flat_start


def _extract_struct_def(tag_or_member_def: dict[str, Any], plc_data_types: dict[str, Any]) -> dict[str, Any] | None:
    if not isinstance(tag_or_member_def, dict):
        return None
    if tag_or_member_def.get("tag_type") != "struct":
        return None
    dt = tag_or_member_def.get("data_type")
    if isinstance(dt, dict) and "internal_tags" in dt:
        return dt
    dt_name = tag_or_member_def.get("data_type_name")
    if isinstance(dt_name, str) and dt_name in plc_data_types:
        candidate = plc_data_types[dt_name]
        if isinstance(candidate, dict) and "internal_tags" in candidate:
            return candidate
    return None


def resolve_wildcards(
    query: ParsedTagQuery,
    plc_tags: dict[str, Any] | None,
    plc_data_types: dict[str, Any] | None,
) -> ParsedTagQuery:
    """Resolve '{*}' counts to concrete lengths using PLC tag metadata."""
    if not query.has_wildcards:
        return query
    if not plc_tags:
        raise ValueError(
            f"Wildcard '{{*}}' in '{query.raw}' requires PLC tag metadata. "
            "Connect to the PLC or specify explicit lengths."
        )

    data_types = plc_data_types or {}
    resolved_segments = list(query.segments)

    tag_key = query.base_tag_name
    matched_key, tag_def = _lookup_case_insensitive(plc_tags, tag_key)
    if tag_def is None:
        raise ValueError(
            f"Tag '{tag_key}' was not found on the PLC; cannot resolve '{{*}}'."
        )

    seg0 = resolved_segments[0]
    if seg0.count == "*":
        dims = _active_dimensions(tag_def.get("dimensions", []))
        remaining = _remaining_elements(dims, seg0.indices, matched_key or tag_key)
        resolved_segments[0] = replace(seg0, count=remaining)

    current_struct = _extract_struct_def(tag_def, data_types)

    for pos in range(1, len(resolved_segments)):
        seg = resolved_segments[pos]
        if seg.name.isdigit():
            break

        if current_struct is None:
            if seg.count == "*":
                raise ValueError(
                    f"Cannot resolve '{{*}}' for member '{seg.name}' in '{query.raw}': "
                    "parent tag is not a structure with known members."
                )
            continue

        internal_tags = current_struct.get("internal_tags", {})
        _, member_def = _lookup_case_insensitive(internal_tags, seg.name)
        if member_def is None:
            if seg.count == "*":
                raise ValueError(
                    f"Member '{seg.name}' not found on type "
                    f"'{current_struct.get('name', '?')}' in '{query.raw}'."
                )
            current_struct = None
            continue

        if seg.count == "*":
            dims = _active_dimensions(member_def.get("array", 0))
            remaining = _remaining_elements(dims, seg.indices, seg.name)
            resolved_segments[pos] = replace(seg, count=remaining)

        current_struct = _extract_struct_def(member_def, data_types)

    return replace(query, segments=tuple(resolved_segments))


def expand_tag_query(
    query: ParsedTagQuery,
    max_requests: int = MAX_EXPANDED_REQUESTS,
) -> ExpandedQuery:
    """Expand mid-path ranges into batched pycomm3 tag requests.

    A ranged terminal segment stays as a single native pycomm3 '{N}' read so
    multi-index queries minimize PLC round-trips (e.g. Stations[1]{5}.Force[0]{10}
    produces 5 requests, not 50).
    """
    if query.has_wildcards:
        raise ValueError(
            f"Unresolved wildcard '{{*}}' in '{query.raw}'. "
            "Connect to a PLC to resolve array sizes."
        )

    non_terminal_choices: list[list[str]] = []
    total_requests = 1

    for pos, seg in enumerate(query.segments[:-1]):
        if isinstance(seg.count, int):
            if seg.indices and len(seg.indices) > 1:
                raise ValueError(
                    f"Mid-path range on '{seg.name}' in '{query.raw}' only supports 1D arrays."
                )
            total_requests *= seg.count
            if total_requests > max_requests:
                raise ValueError(
                    f"Query '{query.raw}' would expand to more than {max_requests} PLC "
                    "requests. Reduce the array range(s) and try again."
                )
            start = seg.start_index()
            choices = [f"{seg.name}[{start + offset}]" for offset in range(seg.count)]
            non_terminal_choices.append(choices)
        else:
            non_terminal_choices.append([seg.format_concrete()])

    terminal = query.segments[-1]
    terminal_token = terminal.format_terminal()

    prefix = f"{query.program}." if query.program else ""
    requests: list[str] = []
    for combo in product(*non_terminal_choices):
        if combo:
            requests.append(f"{prefix}{'.'.join(combo)}.{terminal_token}")
        else:
            requests.append(f"{prefix}{terminal_token}")

    return ExpandedQuery(
        query=query,
        requests=requests,
        varying_segments=query.varying_segments,
    )


def describe_query(raw_text: str) -> tuple[bool, str]:
    """Return (is_valid, concise_summary) for live inline UI feedback."""
    parts = split_tag_inputs(raw_text)
    if not parts:
        return (
            True,
            "Tip: Try Stations[3].PressA_Force[0]{10} (child rows), "
            "Stations[0]{5}.PressA_Force[0]{10} or {5}{10} (multi-index), or {*} for full length.",
        )

    try:
        parsed_queries = [parse_tag_query(part) for part in parts]
    except ValueError as exc:
        return False, str(exc)

    if len(parsed_queries) > 1:
        wildcard_count = sum(1 for q in parsed_queries if q.has_wildcards)
        if wildcard_count:
            return (
                True,
                f"Batch of {len(parsed_queries)} tags ({wildcard_count} with {{*}} wildcard — "
                "resolved on connect).",
            )
        try:
            total_reqs = sum(len(expand_tag_query(q).requests) for q in parsed_queries)
        except ValueError as exc:
            return False, str(exc)
        return (
            True,
            f"Batch of {len(parsed_queries)} tags ({total_reqs} PLC request"
            f"{'' if total_reqs == 1 else 's'}).",
        )

    q = parsed_queries[0]
    varying = q.varying_segments

    if q.has_wildcards:
        dims_desc = " × ".join(
            f"{seg.name}[{seg.start_index()}..{'*' if seg.count == '*' else seg.start_index() + int(seg.count) - 1}]"
            for seg in q.segments
            if seg.is_ranged
        )
        return (
            True,
            f"Wildcard range: {dims_desc} (exact size resolved from PLC tags on read).",
        )

    try:
        expanded = expand_tag_query(q)
    except ValueError as exc:
        return False, str(exc)

    req_count = len(expanded.requests)
    req_word = "request" if req_count == 1 else "requests"

    if not varying:
        return True, f"Single tag read: {expanded.requests[0]} (1 PLC request)."

    if len(varying) == 1:
        seg_idx, seg_name = varying[0]
        seg = q.segments[seg_idx]
        start = seg.start_index()
        end = start + int(seg.count) - 1
        if seg_idx > 0 and seg_idx == len(q.segments) - 1:
            return (
                True,
                f"Nested child array: {expanded.requests[0]} "
                f"({req_count} PLC {req_word}, rows {start}..{end} by {seg_name}).",
            )
        if seg_idx < len(q.segments) - 1:
            return (
                True,
                f"Mid-path range on {seg_name}[{start}..{end}] "
                f"({req_count} PLC {req_word}).",
            )
        return (
            True,
            f"Array read: {expanded.requests[0]} "
            f"({req_count} PLC {req_word}, indices {start}..{end}).",
        )

    dims_desc = " × ".join(
        f"{q.segments[i].name}[{q.segments[i].start_index()}.."
        f"{q.segments[i].start_index() + int(q.segments[i].count) - 1}]"
        for i, _ in varying
    )
    return (
        True,
        f"Multi-index read: {dims_desc} ({req_count} PLC {req_word}).",
    )
