"""Built-in simulated Logix PLC driver for offline testing and demos."""

from __future__ import annotations

import copy
import logging
import math
import time
from typing import Any

from pycomm3 import Tag

from .tag_query import parse_tag_query

DEMO_PATH = "sim://demo"

DEMO_EXAMPLES: list[tuple[str, str]] = [
    ("Nested child array (11 force rows)", "Stations[3].PressA_Force[0]{11}"),
    ("Stations × child force (inline {5}.{11})", "Stations[0]{5}.PressA_Force[0]{11}"),
    ("Stations × child force (shorthand {5}{11})", "Stations[0].PressA_Force[0]{5}{11}"),
    ("Keep outer station index ({1})", "Stations[3]{1}.PressA_Force[0]{11}"),
    ("Wildcard nested UDT array ({*}{*})", "Stations[0]{*}.Steps[0]{*}"),
    ("Full station UDT array (Sta30 history)", "Program:Sta30.Conveyor_DataHistory[0]{10}"),
    ("2D pallet grid slice", "PalletGrid[1,0]{8}"),
    (
        "Multi-tag batch (aligned table)",
        "Stations[0]{6}.PartID; Stations[0]{6}.Status; Stations[0]{6}.RejectCode",
    ),
    ("Scalars (UTF-8 & float noise)", "ActiveRecipe; LineSpeed; PartCount; MachineRunning"),
]


def is_demo_path(path: str, force_demo: bool = False) -> bool:
    """Return True if path targets the built-in simulated PLC."""
    if force_demo:
        return True
    cleaned = path.strip().lower()
    return cleaned in {"demo", "sim", "mock"} or cleaned.startswith("sim://")


def _atomic_member(name: str, data_type: str, array: int = 0) -> dict[str, Any]:
    return {
        "tag_type": "atomic",
        "data_type": data_type,
        "data_type_name": data_type,
        "array": array,
        "offset": 0,
    }


def _string_member(array: int = 0) -> dict[str, Any]:
    return {
        "tag_type": "atomic",
        "data_type": "STRING",
        "data_type_name": "STRING",
        "string": 82,
        "array": array,
        "offset": 0,
    }


def _struct_member(data_type_def: dict[str, Any], array: int = 0) -> dict[str, Any]:
    return {
        "tag_type": "struct",
        "data_type": data_type_def,
        "data_type_name": data_type_def["name"],
        "array": array,
        "offset": 0,
    }


def _build_data_types() -> dict[str, dict[str, Any]]:
    udt_quality = {
        "name": "UDT_Quality",
        "attributes": ["Grade", "Score", "Pass"],
        "internal_tags": {
            "Grade": _string_member(),
            "Score": _atomic_member("Score", "REAL"),
            "Pass": _atomic_member("Pass", "BOOL"),
        },
    }
    udt_step = {
        "name": "UDT_Step",
        "attributes": ["StepNum", "Force", "TimeMs"],
        "internal_tags": {
            "StepNum": _atomic_member("StepNum", "DINT"),
            "Force": _atomic_member("Force", "REAL"),
            "TimeMs": _atomic_member("TimeMs", "DINT"),
        },
    }
    udt_station = {
        "name": "UDT_StationData",
        "attributes": [
            "PartID",
            "Status",
            "Reject",
            "RejectCode",
            "PartPresent",
            "PressA_Force",
            "PressA_Distance",
            "PressB_Force",
            "Quality",
            "Steps",
        ],
        "internal_tags": {
            "PartID": _string_member(),
            "Status": _atomic_member("Status", "DINT"),
            "Reject": _atomic_member("Reject", "BOOL"),
            "RejectCode": _atomic_member("RejectCode", "DINT"),
            "PartPresent": _atomic_member("PartPresent", "BOOL"),
            "PressA_Force": _atomic_member("PressA_Force", "REAL", array=11),
            "PressA_Distance": _atomic_member("PressA_Distance", "REAL", array=11),
            "PressB_Force": _atomic_member("PressB_Force", "REAL", array=11),
            "Quality": _struct_member(udt_quality),
            "Steps": _struct_member(udt_step, array=4),
        },
    }
    return {
        "UDT_Quality": udt_quality,
        "UDT_Step": udt_step,
        "UDT_StationData": udt_station,
    }


def _make_station(index: int, prefix: str = "") -> dict[str, Any]:
    rejected = (index % 4 == 3)
    grades = ["A", "A", "B", "C"]
    grade = grades[index % len(grades)]
    base_force = 1.2 + index * 0.15
    return {
        "PartID": f"000128{1540 + index:04d}",
        "Status": 2 if not rejected else 9,
        "Reject": rejected,
        "RejectCode": 2100 if rejected else 0,
        "PartPresent": True,
        "PressA_Force": [
            round(base_force + math.sin(k * 0.45 + index) * 0.85, 6) + 0.00000031415927
            for k in range(11)
        ],
        "PressA_Distance": [
            round(k * 0.25 + index * 0.01, 6) + 0.00000019283746
            for k in range(11)
        ],
        "PressB_Force": [
            round(0.95 + index * 0.12 + math.cos(k * 0.35 + index) * 0.65, 6)
            for k in range(11)
        ],
        "Quality": {
            "Grade": grade,
            "Score": round(98.5 - index * 1.15 - (8.0 if rejected else 0.0), 4),
            "Pass": not rejected,
        },
        "Steps": [
            {
                "StepNum": s + 1,
                "Force": round(base_force * (s + 1) * 0.6, 5),
                "TimeMs": 120 + index * 5 + s * 40,
            }
            for s in range(4)
        ],
    }


def _build_demo_state() -> tuple[dict[str, dict[str, Any]], dict[str, Any], dict[str, Any]]:
    data_types = _build_data_types()
    udt_station = data_types["UDT_StationData"]

    def atomic_tag(name: str, dtype: str, dims: list[int] | None = None, access: str = "Read/Write") -> dict[str, Any]:
        d = dims if dims is not None else [0, 0, 0]
        active = [x for x in d if x > 0]
        return {
            "tag_name": name,
            "tag_type": "atomic",
            "data_type": dtype,
            "data_type_name": dtype,
            "dim": len(active),
            "dimensions": d,
            "external_access": access,
        }

    def struct_tag(name: str, dt_def: dict[str, Any], dims: list[int]) -> dict[str, Any]:
        active = [x for x in dims if x > 0]
        return {
            "tag_name": name,
            "tag_type": "struct",
            "data_type": dt_def,
            "data_type_name": dt_def["name"],
            "dim": len(active),
            "dimensions": dims,
            "external_access": "Read/Write",
        }

    tags = {
        "LineSpeed": atomic_tag("LineSpeed", "REAL"),
        "PartCount": atomic_tag("PartCount", "DINT"),
        "MachineRunning": atomic_tag("MachineRunning", "BOOL"),
        "ActiveRecipe": atomic_tag("ActiveRecipe", "STRING"),
        "CycleTimes": atomic_tag("CycleTimes", "REAL", [20, 0, 0]),
        "FaultBits": atomic_tag("FaultBits", "BOOL", [32, 0, 0]),
        "PalletGrid": atomic_tag("PalletGrid", "DINT", [4, 5, 0]),
        "Stations": struct_tag("Stations", udt_station, [12, 0, 0]),
        "RestrictedTag": atomic_tag("RestrictedTag", "DINT", access="None"),
        "Program:Sta30.Conveyor_DataHistory": struct_tag(
            "Program:Sta30.Conveyor_DataHistory", udt_station, [50, 0, 0]
        ),
        "Program:Sta30.CycleActive": atomic_tag("Program:Sta30.CycleActive", "BOOL"),
        "Program:Sta30.LastBarcode": atomic_tag("Program:Sta30.LastBarcode", "STRING"),
        "Program:MainProgram.Heartbeat": atomic_tag("Program:MainProgram.Heartbeat", "DINT"),
    }

    values: dict[str, Any] = {
        "LineSpeed": 42.500003814697266,
        "PartCount": 1480,
        "MachineRunning": True,
        "ActiveRecipe": "Part-A 25.4mm ±0.05°C",
        "CycleTimes": [round(12.3 + (i % 5) * 0.41234567, 7) for i in range(20)],
        "FaultBits": [(i in {2, 7, 15}) for i in range(32)],
        "PalletGrid": [[r * 100 + c for c in range(5)] for r in range(4)],
        "Stations": [_make_station(i) for i in range(12)],
        "RestrictedTag": 0,
        "Program:Sta30.Conveyor_DataHistory": [_make_station(i, "Sta30") for i in range(50)],
        "Program:Sta30.CycleActive": True,
        "Program:Sta30.LastBarcode": "(1T)P0001281549",
        "Program:MainProgram.Heartbeat": 100,
    }

    return data_types, tags, values


def _flatten_nd(arr: list[Any]) -> list[Any]:
    out: list[Any] = []
    for item in arr:
        if isinstance(item, list):
            out.extend(_flatten_nd(item))
        else:
            out.append(item)
    return out


class MockLogixDriver:
    """Offline simulator matching pycomm3.LogixDriver's public API."""

    def __init__(
        self,
        path: str = DEMO_PATH,
        *args: Any,
        init_tags: bool = True,
        init_program_tags: bool = True,
        **kwargs: Any,
    ) -> None:
        self._path = path.strip() or DEMO_PATH
        self._init_tags = init_tags
        self._init_program_tags = init_program_tags
        self._connected = False
        self._read_counter = 0
        self._cancel_event: Any | None = None
        self._timeout = 5.0

        self.info = {
            "vendor": "Rockwell Automation/Allen-Bradley (Simulated)",
            "product_type": "Programmable Logic Controller",
            "revision": "33.11",
            "device_type": "1756-L83E/B",
            "keyswitch": "REMOTE RUN",
            "name": "Demo_AssemblyLine",
        }
        self._data_types, self._all_tags, self._values = _build_demo_state()
        self.data_types: dict[str, dict[str, Any]] = {}
        self.tags: dict[str, dict[str, Any]] = {}

    @property
    def connected(self) -> bool:
        return self._connected

    def _wait_interruptible(
        self,
        duration: float,
        timeout: float,
        cancel_event: Any | None,
    ) -> bool:
        """Sleep up to duration checking cancel_event and timeout; returns True if timed out."""
        start = time.monotonic()
        wait_until = start + duration
        timeout_at = start + max(float(timeout), 0.1)
        while True:
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Connection cancelled.")
            now = time.monotonic()
            if now >= timeout_at:
                return True
            if now >= wait_until:
                return False
            remaining = min(0.05, wait_until - now, timeout_at - now)
            time.sleep(max(0.005, remaining))

    def open(
        self,
        timeout: float = 5.0,
        cancel_event: Any | None = None,
    ) -> bool:
        lower = self._path.lower()
        if lower in {"sim://offline", "offline"}:
            self._wait_interruptible(0.25, timeout, cancel_event)
            raise ConnectionError(f"Simulated PLC is unreachable: {self._path}")
        if lower == "sim://timeout":
            self._wait_interruptible(min(float(timeout), 0.5), timeout, cancel_event)
            raise TimeoutError(f"Connection timed out waiting for {self._path}")
        if lower == "sim://slow":
            timed_out = self._wait_interruptible(3.0, timeout, cancel_event)
            if timed_out:
                raise TimeoutError(
                    f"Connection to {self._path} timed out after {timeout:g}s."
                )

        self._connected = True
        self._cancel_event = cancel_event
        self._timeout = timeout
        self.data_types = copy.deepcopy(self._data_types)
        if self._init_tags:
            self.get_tag_list(program="*" if self._init_program_tags else None)
        return True

    def close(self) -> None:
        self._connected = False

    def __enter__(self) -> "MockLogixDriver":
        self.open()
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        self.close()

    def get_tag_list(self, program: str | None = None) -> list[dict[str, Any]]:
        if self._path.lower() == "sim://slowtags":
            # Simulate a big controller: connect is instant, tag/UDT upload is slow.
            pw_log = logging.getLogger("pycomm3.logix_driver.LogixDriver")
            for step in range(40):
                self._wait_interruptible(0.1, 60.0, getattr(self, "_cancel_event", None))
                if step % 2 == 0:
                    pw_log.debug("Uploaded %d tags, last instance: %d", 80, (step + 1) * 80)
                else:
                    pw_log.debug("Getting data type for id %d", 1000 + step)
        if program == "*":
            selected = dict(self._all_tags)
        elif program is None:
            selected = {
                k: v for k, v in self._all_tags.items() if not k.startswith("Program:")
            }
        else:
            prefix = f"Program:{program}."
            selected = {
                k: v for k, v in self._all_tags.items() if k.startswith(prefix)
            }
        self.tags = selected
        return list(selected.values())

    def read(self, *tags: str) -> Tag | list[Tag]:
        if not self._connected:
            raise ConnectionError("Driver is not connected.")
        if not tags:
            raise ValueError("At least one tag name is required.")

        self._read_counter += 1
        # Simulate live changing tags across reads for polling/trending tests
        self._values["PartCount"] += 1
        self._values["Program:MainProgram.Heartbeat"] += 1
        self._values["LineSpeed"] = 42.500003814697266 + round(
            math.sin(self._read_counter * 0.5) * 0.4, 7
        )

        results = [self._read_single(tag) for tag in tags]
        return results[0] if len(results) == 1 else results

    def _read_single(self, raw_tag: str) -> Tag:
        try:
            query = parse_tag_query(raw_tag)
        except ValueError as exc:
            return Tag(raw_tag, None, None, f"Invalid tag request - {exc}")

        if query.has_wildcards:
            return Tag(raw_tag, None, None, "Unresolved wildcard '{*}' in tag request")

        base_name = query.base_tag_name
        matched_key = None
        for k in self._all_tags:
            if k.lower() == base_name.lower():
                matched_key = k
                break

        if matched_key is None:
            return Tag(raw_tag, None, None, f"Tag doesn't exist: {base_name}")

        tag_def = self._all_tags[matched_key]
        if tag_def.get("external_access") == "None":
            return Tag(
                matched_key,
                None,
                tag_def.get("data_type_name"),
                "Privilege violation (external access is None)",
            )

        current_value: Any = self._values[matched_key]
        current_type: str = tag_def["data_type_name"]
        current_struct: dict[str, Any] | None = (
            tag_def["data_type"] if tag_def["tag_type"] == "struct" else None
        )
        dims = [d for d in tag_def.get("dimensions", []) if d > 0]

        # Build canonical user_tag (matches pycomm3: omits trailing {N})
        prefix = f"{query.program}." if query.program else ""
        canonical_parts: list[str] = []

        for pos, seg in enumerate(query.segments):
            is_last = pos == len(query.segments) - 1

            if seg.name.isdigit():
                bit = int(seg.name)
                if not isinstance(current_value, int) or isinstance(current_value, bool):
                    return Tag(raw_tag, None, None, f"Cannot read bit .{bit} of non-integer")
                val = bool((current_value >> bit) & 1)
                canonical_parts.append(seg.name)
                return Tag(f"{prefix}{'.'.join(canonical_parts)}", val, "BOOL", None)

            if pos > 0:
                if not isinstance(current_value, dict) or current_struct is None:
                    return Tag(raw_tag, None, None, f"Tag '{raw_tag}' has no member '{seg.name}'")
                member_key = None
                for k in current_struct["internal_tags"]:
                    if k.lower() == seg.name.lower():
                        member_key = k
                        break
                if member_key is None:
                    return Tag(raw_tag, None, None, f"Member '{seg.name}' not found on {current_type}")
                member_def = current_struct["internal_tags"][member_key]
                current_value = current_value[member_key]
                current_type = member_def["data_type_name"]
                current_struct = (
                    member_def["data_type"] if member_def["tag_type"] == "struct" else None
                )
                arr_len = int(member_def.get("array", 0) or 0)
                dims = [arr_len] if arr_len > 0 else []
                seg_label = member_key
            else:
                seg_label = matched_key.split(".")[-1]

            if dims:
                if not is_last:
                    # Single element access into mid-path array
                    if seg.count is not None and seg.count > 1:
                        return Tag(
                            raw_tag,
                            None,
                            None,
                            f"Mid-path range on '{seg.name}' must be expanded before calling read()",
                        )
                    if len(dims) == 1:
                        idx = seg.indices[0] if seg.indices else 0
                        if idx >= dims[0]:
                            return Tag(
                                raw_tag, None, None,
                                f"Array index [{idx}] out of bounds for {seg_label}[{dims[0]}]",
                            )
                        current_value = current_value[idx]
                        canonical_parts.append(f"{seg_label}[{idx}]")
                        dims = []
                    else:
                        if seg.indices and len(seg.indices) != len(dims):
                            return Tag(raw_tag, None, None, f"Expected {len(dims)} indices for {seg_label}")
                        coords = seg.indices if seg.indices else (0,) * len(dims)
                        val = current_value
                        for d_i, (c, size) in enumerate(zip(coords, dims)):
                            if c >= size:
                                return Tag(raw_tag, None, None, f"Index out of bounds for {seg_label}")
                            val = val[c]
                        current_value = val
                        canonical_parts.append(f"{seg_label}[{','.join(map(str, coords))}]")
                        dims = []
                else:
                    # Terminal array segment: support 1D and multi-dim slices
                    count = seg.count if isinstance(seg.count, int) else 1
                    if len(dims) == 1:
                        start = seg.indices[0] if seg.indices else 0
                        if start + count > dims[0]:
                            return Tag(
                                raw_tag, None, None,
                                f"Array range [{start}]{{{count}}} exceeds length {dims[0]} for {seg_label}",
                            )
                        canonical_parts.append(
                            f"{seg_label}[{start}]" if seg.indices is not None or count > 1 else seg_label
                        )
                        if count == 1:
                            val = copy.deepcopy(current_value[start])
                            ret_type = current_type
                        else:
                            val = copy.deepcopy(current_value[start : start + count])
                            ret_type = f"{current_type}[{count}]"
                    else:
                        coords = seg.indices if seg.indices else (0,) * len(dims)
                        if len(coords) != len(dims):
                            return Tag(raw_tag, None, None, f"Expected {len(dims)} indices for {seg_label}")
                        flat_start = 0
                        for c, size in zip(coords, dims):
                            if c >= size:
                                return Tag(raw_tag, None, None, f"Index out of bounds for {seg_label}")
                            flat_start = flat_start * size + c
                        flat = _flatten_nd(current_value)
                        if flat_start + count > len(flat):
                            return Tag(
                                raw_tag, None, None,
                                f"Array range [{','.join(map(str, coords))}]{{{count}}} exceeds size {len(flat)}",
                            )
                        canonical_parts.append(f"{seg_label}[{','.join(map(str, coords))}]")
                        if count == 1:
                            val = copy.deepcopy(flat[flat_start])
                            ret_type = current_type
                        else:
                            val = copy.deepcopy(flat[flat_start : flat_start + count])
                            ret_type = f"{current_type}[{count}]"

                    return Tag(f"{prefix}{'.'.join(canonical_parts)}", val, ret_type, None)
            else:
                if seg.indices is not None or (isinstance(seg.count, int) and seg.count > 1):
                    return Tag(raw_tag, None, None, f"'{seg_label}' is not an array")
                canonical_parts.append(seg_label)

        return Tag(
            f"{prefix}{'.'.join(canonical_parts)}",
            copy.deepcopy(current_value),
            current_type,
            None,
        )
