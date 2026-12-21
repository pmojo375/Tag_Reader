"""PLC connection reuse, metadata lookup, batched tag reads, paths, and logging."""

from __future__ import annotations

from dataclasses import dataclass
import logging
from logging.handlers import RotatingFileHandler
import os
import sys
import threading
import time
from typing import Any, Callable

from pycomm3 import LogixDriver

from .formatter import flatten_read_results
from .mock_plc import MockLogixDriver, is_demo_path
from .tag_query import (
    ExpandedQuery,
    expand_tag_query,
    parse_tag_query,
    resolve_wildcards,
    split_tag_inputs,
)

logger = logging.getLogger("tag_reader")
_log_handler: RotatingFileHandler | None = None
_log_lock = threading.Lock()


def _base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def get_resource_path(filename: str) -> str:
    """Locate bundled resources both from source and inside a PyInstaller executable."""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidate = os.path.join(meipass, filename)
        if os.path.exists(candidate):
            return candidate
    return os.path.join(_base_dir(), filename)


def _is_writable_dir(path: str) -> bool:
    return os.path.isdir(path) and os.access(path, os.W_OK)


def get_default_save_location() -> str:
    """Return executable/repo folder if writable, else user Documents or home folder."""
    base = _base_dir()
    if _is_writable_dir(base):
        return base
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    if _is_writable_dir(docs):
        return docs
    return os.path.expanduser("~")


def get_log_file_path() -> str:
    return os.path.join(get_default_save_location(), "tag_reader.log")


def resolve_save_location(save_location: str) -> str:
    cleaned = save_location.strip()
    target = os.path.abspath(cleaned if cleaned else get_default_save_location())
    if not os.path.isdir(target):
        raise ValueError(f"Save location does not exist:\n{target}")
    if not os.access(target, os.W_OK):
        raise ValueError(f"Save location is not writable:\n{target}")
    return target


def set_debug_logging(enabled: bool) -> str:
    """Enable/disable rotating debug file logging and restore levels when disabled."""
    global _log_handler
    pycomm3_logger = logging.getLogger("pycomm3")
    log_path = get_log_file_path()

    with _log_lock:
        if enabled:
            if _log_handler is None:
                _log_handler = RotatingFileHandler(
                    log_path,
                    maxBytes=5 * 1024 * 1024,
                    backupCount=3,
                    encoding="utf-8",
                )
                _log_handler.setFormatter(
                    logging.Formatter(
                        "%(asctime)s - %(levelname)s - %(name)s - %(message)s",
                        datefmt="%Y-%m-%d %H:%M:%S",
                    )
                )
                logger.addHandler(_log_handler)
                pycomm3_logger.addHandler(_log_handler)
            logger.setLevel(logging.DEBUG)
            pycomm3_logger.setLevel(logging.DEBUG)
        else:
            if _log_handler is not None:
                logger.removeHandler(_log_handler)
                pycomm3_logger.removeHandler(_log_handler)
                _log_handler.close()
                _log_handler = None
            logger.setLevel(logging.WARNING)
            pycomm3_logger.setLevel(logging.WARNING)
    return log_path


@dataclass
class ReadBatchResult:
    """Result bundle returned by PlcSessionManager.read_queries."""

    results: list[Any]
    expanded_queries: list[ExpandedQuery]
    dimensions_map: dict[str, list[int]]
    raw_data: dict[str, Any]
    elapsed_sec: float
    plc_info: dict[str, Any]
    is_demo: bool
    ip_path: str


def _lookup_tag_dimensions(tags: dict[str, Any], base_tag_name: str) -> list[int] | None:
    tag_def = tags.get(base_tag_name)
    if tag_def is None:
        lowered = base_tag_name.lower()
        for k, v in tags.items():
            if k.lower() == lowered:
                tag_def = v
                break
    if not tag_def:
        return None
    dims = [int(d) for d in tag_def.get("dimensions", []) if isinstance(d, int) and d > 0]
    return dims or None


class PlcSessionManager:
    """Maintains a reusable LogixDriver (or MockLogixDriver) session."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._driver: Any = None
        self._key: tuple[str, bool, bool] | None = None

    @property
    def is_connected(self) -> bool:
        with self._lock:
            return bool(self._driver is not None and getattr(self._driver, "connected", False))

    def _close_locked(self) -> None:
        if self._driver is not None:
            try:
                self._driver.close()
            except Exception:
                logger.debug("Error closing PLC session", exc_info=True)
            finally:
                self._driver = None
                self._key = None

    def disconnect(self) -> None:
        with self._lock:
            self._close_locked()

    def _open_driver(
        self,
        path: str,
        init_program_tags: bool,
        timeout: float,
        use_demo: bool,
    ) -> Any:
        if use_demo:
            driver = MockLogixDriver(
                path,
                init_tags=True,
                init_program_tags=init_program_tags,
            )
            driver.open()
            return driver

        driver = LogixDriver(
            path,
            init_tags=True,
            init_program_tags=init_program_tags,
        )
        # pycomm3 1.2.x configures socket timeout via _cfg rather than __init__ kwargs
        if hasattr(driver, "_cfg") and isinstance(driver._cfg, dict):
            driver._cfg["socket_timeout"] = float(timeout)
        driver.open()
        return driver

    def connect(
        self,
        path: str,
        init_program_tags: bool = True,
        timeout: float = 5.0,
        force_demo: bool = False,
    ) -> dict[str, Any]:
        cleaned_path = path.strip()
        if not cleaned_path and not force_demo:
            raise ValueError("PLC IP / path cannot be empty.")

        use_demo = is_demo_path(cleaned_path, force_demo=force_demo)
        effective_path = cleaned_path or "sim://demo"
        if force_demo and not cleaned_path.lower().startswith("sim://"):
            effective_path = "sim://demo"

        session_key = (effective_path, bool(init_program_tags), use_demo)

        with self._lock:
            if (
                self._driver is not None
                and self._key == session_key
                and getattr(self._driver, "connected", False)
            ):
                driver = self._driver
            else:
                self._close_locked()
                logger.info(
                    "Connecting to %s (demo=%s, program_tags=%s, timeout=%ss)",
                    effective_path,
                    use_demo,
                    init_program_tags,
                    timeout,
                )
                driver = self._open_driver(
                    effective_path, init_program_tags, timeout, use_demo
                )
                self._driver = driver
                self._key = session_key

            return {
                "info": dict(getattr(driver, "info", {}) or {}),
                "tags": dict(getattr(driver, "tags", {}) or {}),
                "data_types": dict(getattr(driver, "data_types", {}) or {}),
                "is_demo": use_demo,
                "path": effective_path,
            }

    def read_queries(
        self,
        raw_tag_text: str,
        ip_path: str,
        *,
        init_program_tags: bool = True,
        timeout: float = 5.0,
        force_demo: bool = False,
        cancel_event: threading.Event | None = None,
        status_cb: Callable[[str], None] | None = None,
    ) -> ReadBatchResult:
        tag_strings = split_tag_inputs(raw_tag_text)
        if not tag_strings:
            raise ValueError("Tag name cannot be empty.")

        parsed_queries = [parse_tag_query(t) for t in tag_strings]
        started = time.perf_counter()

        def _check_cancelled() -> None:
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Operation cancelled by user.")

        _check_cancelled()
        if status_cb:
            status_cb("Connecting to PLC...")

        session_info = self.connect(
            ip_path,
            init_program_tags=init_program_tags,
            timeout=timeout,
            force_demo=force_demo,
        )
        _check_cancelled()

        tags_meta = session_info["tags"]
        data_types_meta = session_info["data_types"]

        resolved_queries = [
            resolve_wildcards(q, tags_meta, data_types_meta) for q in parsed_queries
        ]
        expanded_queries = [expand_tag_query(q) for q in resolved_queries]

        all_requests: list[str] = []
        dimensions_map: dict[str, list[int]] = {}
        for eq in expanded_queries:
            all_requests.extend(eq.requests)
            dims = _lookup_tag_dimensions(tags_meta, eq.query.base_tag_name)
            if dims:
                short_name = eq.query.base_tag_name
                dimensions_map[short_name] = dims
                dimensions_map[short_name.lower()] = dims

        if status_cb:
            req_n = len(all_requests)
            status_cb(
                f"Reading {req_n} tag request{'' if req_n == 1 else 's'}..."
            )
        logger.info("Reading %d request(s) from %s: %s", len(all_requests), session_info["path"], all_requests[:10])

        def _execute_read() -> list[Any]:
            with self._lock:
                if self._driver is None or not getattr(self._driver, "connected", False):
                    raise ConnectionError("PLC session is not connected.")
                raw_res = self._driver.read(*all_requests)
            return raw_res if isinstance(raw_res, list) else [raw_res]

        try:
            results = _execute_read()
        except InterruptedError:
            raise
        except Exception as first_err:
            # One transparent reconnect in case a cached socket went stale
            logger.warning("Read failed (%s); attempting single reconnect...", first_err)
            _check_cancelled()
            self.disconnect()
            session_info = self.connect(
                ip_path,
                init_program_tags=init_program_tags,
                timeout=timeout,
                force_demo=force_demo,
            )
            results = _execute_read()

        _check_cancelled()

        # Check truthiness of every Tag (pycomm3 Tag.__bool__ checks value is not None AND error is None)
        failures = [
            f"{res.tag}: {res.error or 'empty value returned'}"
            for res in results
            if not res
        ]
        if failures:
            preview = "\n".join(failures[:5])
            extra = f"\n...and {len(failures) - 5} more." if len(failures) > 5 else ""
            logger.error("PLC read errors: %s", preview)
            raise RuntimeError(f"PLC read failed:\n{preview}{extra}")

        raw_data = flatten_read_results(results, dimensions_map=dimensions_map)
        elapsed = time.perf_counter() - started
        logger.info("Read succeeded in %.3fs (%d flattened points)", elapsed, len(raw_data))

        return ReadBatchResult(
            results=results,
            expanded_queries=expanded_queries,
            dimensions_map=dimensions_map,
            raw_data=raw_data,
            elapsed_sec=elapsed,
            plc_info=session_info["info"],
            is_demo=session_info["is_demo"],
            ip_path=session_info["path"],
        )
