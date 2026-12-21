"""PLC connection reuse, bounded timeouts, instant abort, batched reads, paths, and logging."""

from __future__ import annotations

from dataclasses import dataclass
import errno
import ipaddress
import logging
from logging.handlers import RotatingFileHandler
import os
import select
import socket
import struct
import sys
import threading
import time
from typing import Any, Callable

from pycomm3 import LogixDriver
from pycomm3.cip_driver import parse_connection_path
from pycomm3.exceptions import CommError, RequestError
from pycomm3.socket_ import HEADER_SIZE, Socket as PycommSocket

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

_IN_PROGRESS_ERRNOS = frozenset(
    code
    for code in (
        errno.EINPROGRESS,
        errno.EWOULDBLOCK,
        errno.EAGAIN,
        getattr(errno, "WSAEINPROGRESS", 10036),
        getattr(errno, "WSAEWOULDBLOCK", 10035),
        10035,
        10036,
    )
    if code is not None
)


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


class _SafePycommSocket(PycommSocket):
    """pycomm3 Socket subclass that avoids infinite recv loops and unbounded IP DNS calls."""

    def connect(self, host: str, port: int) -> None:
        try:
            try:
                ipaddress.ip_address(host)
                resolved = host
            except ValueError:
                resolved = socket.gethostbyname(host)
            self.sock.connect((resolved, port))
        except socket.timeout as err:
            raise CommError(f"Timed out connecting to {host}:{port}") from err
        except OSError as err:
            raise CommError(f"Failed to open socket to {host}:{port}: {err}") from err

    def receive(self, timeout: float = 0) -> bytes:
        try:
            if timeout != 0:
                self.sock.settimeout(timeout)

            data = self.sock.recv(256)
            if not data:
                raise CommError("PLC closed the connection unexpectedly.")

            while len(data) < HEADER_SIZE:
                chunk = self.sock.recv(HEADER_SIZE - len(data))
                if not chunk:
                    raise CommError("PLC closed the connection unexpectedly.")
                data += chunk

            data_len = struct.unpack_from("<H", data, 2)[0]
            target_len = HEADER_SIZE + data_len
            while len(data) < target_len:
                chunk = self.sock.recv(min(4096, target_len - len(data)))
                if not chunk:
                    raise CommError("PLC closed the connection unexpectedly.")
                data += chunk

            return data
        except CommError:
            raise
        except socket.timeout as err:
            raise CommError("PLC did not respond before timeout.") from err
        except OSError as err:
            raise CommError(f"socket connection broken: {err}") from err


def _resolve_host_bounded(
    host: str,
    port: int,
    deadline: float,
    timeout: float,
    cancel_event: threading.Event | None,
) -> str:
    try:
        ipaddress.ip_address(host)
        return host
    except ValueError:
        pass

    result_box: dict[str, Any] = {}
    done = threading.Event()

    def _lookup() -> None:
        try:
            infos = socket.getaddrinfo(host, port, socket.AF_INET, socket.SOCK_STREAM)
            if infos:
                result_box["ip"] = infos[0][4][0]
            else:
                result_box["error"] = OSError(f"No IPv4 address found for '{host}'")
        except OSError as err:
            result_box["error"] = err
        finally:
            done.set()

    threading.Thread(target=_lookup, daemon=True).start()

    while not done.is_set():
        if cancel_event is not None and cancel_event.is_set():
            raise InterruptedError("Connection cancelled.")
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise TimeoutError(
                f"DNS lookup for '{host}' timed out after {timeout:g}s."
            )
        done.wait(min(0.05, remaining))

    if "error" in result_box:
        raise ConnectionError(f"Could not resolve host '{host}': {result_box['error']}")
    return str(result_box["ip"])


def _preflight_tcp(
    host: str,
    port: int,
    timeout: float,
    cancel_event: threading.Event | None,
) -> str:
    """Bounded, cancellable TCP reachability check before handing off to pycomm3."""
    eff_timeout = max(float(timeout), 0.1)
    deadline = time.monotonic() + eff_timeout
    resolved_ip = _resolve_host_bounded(host, port, deadline, eff_timeout, cancel_event)

    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        sock.setblocking(False)
        err = sock.connect_ex((resolved_ip, port))
        if err != 0 and err not in _IN_PROGRESS_ERRNOS:
            reason = os.strerror(err) if err < 10000 else f"error {err}"
            raise ConnectionError(f"Cannot reach PLC at {host}:{port} ({reason}).")

        while err != 0:
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Connection cancelled.")
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise TimeoutError(
                    f"Connection to {host}:{port} timed out after {eff_timeout:g}s. "
                    f"Check that the PLC IP is reachable and port {port} is open."
                )
            _, writable, exceptional = select.select([], [sock], [sock], min(0.05, remaining))
            if writable or exceptional:
                so_err = sock.getsockopt(socket.SOL_SOCKET, socket.SO_ERROR)
                if so_err == 0:
                    break
                reason = os.strerror(so_err) if so_err < 10000 else f"error {so_err}"
                raise ConnectionError(f"Cannot reach PLC at {host}:{port} ({reason}).")
    finally:
        try:
            sock.close()
        except OSError:
            pass

    return resolved_ip


def _has_cause(exc: BaseException, target_types: tuple[type[BaseException], ...]) -> BaseException | None:
    seen: set[int] = set()
    cur: BaseException | None = exc
    while cur is not None and id(cur) not in seen:
        seen.add(id(cur))
        if isinstance(cur, target_types):
            return cur
        cur = cur.__cause__ or cur.__context__
    return None


def _format_open_exception(
    exc: Exception,
    host: str,
    port: int,
    timeout: float,
) -> Exception:
    if _has_cause(exc, (socket.timeout, TimeoutError)):
        return TimeoutError(
            f"Connection to {host}:{port} timed out after {timeout:g}s. "
            "The device did not respond to EtherNet/IP requests."
        )
    cause = exc.__cause__ or exc.__context__
    if cause is not None and str(cause) and str(cause) != str(exc):
        return ConnectionError(f"Failed to connect to {host}:{port}: {cause}")
    return ConnectionError(f"Failed to connect to {host}:{port}: {exc}")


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


class _TagListUploadError(ConnectionError):
    """Raised when the PLC connected fine but uploading its tag list failed."""


class _UploadProgress(logging.Handler):
    """Counts pycomm3 tag-list upload log records to give the user live progress."""

    def __init__(self, status_cb: Callable[[str], None] | None) -> None:
        super().__init__(level=logging.DEBUG)
        self._status_cb = status_cb
        self._started = time.monotonic()
        self._last_emit = 0.0
        self.tag_count = 0
        self.type_count = 0

    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = record.getMessage()
        except Exception:
            return
        if msg.startswith("Uploaded "):
            parts = msg.split()
            if len(parts) > 1 and parts[1].isdigit():
                self.tag_count += int(parts[1])
        elif msg.startswith("Getting data type for id"):
            self.type_count += 1
        else:
            return
        self.report()

    def report(self, force: bool = False) -> None:
        if self._status_cb is None:
            return
        now = time.monotonic()
        if not force and now - self._last_emit < 0.25:
            return
        self._last_emit = now
        parts = []
        if self.tag_count:
            parts.append(f"{self.tag_count} tags")
        if self.type_count:
            parts.append(f"{self.type_count} data types")
        detail = f": {', '.join(parts)}" if parts else ""
        try:
            self._status_cb(f"Uploading tag list from PLC{detail}")
        except Exception:
            pass


class PlcSessionManager:
    """Maintains a reusable LogixDriver (or MockLogixDriver) session with abort support."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._pending_lock = threading.Lock()
        self._driver: Any = None
        self._pending_driver: Any = None
        self._key: tuple[str, bool, bool] | None = None

    @property
    def is_connected(self) -> bool:
        with self._lock:
            return bool(self._driver is not None and getattr(self._driver, "connected", False))

    def _force_close_socket(self, driver: Any) -> None:
        if driver is None:
            return
        sock_wrapper = getattr(driver, "_sock", None)
        raw_sock = getattr(sock_wrapper, "sock", None)
        if raw_sock is not None:
            try:
                raw_sock.shutdown(socket.SHUT_RDWR)
            except OSError:
                pass
            try:
                raw_sock.close()
            except OSError:
                pass

    def abort_pending(self) -> None:
        """Immediately unblock any in-flight connect/read socket operation."""
        with self._pending_lock:
            pending = self._pending_driver
        self._force_close_socket(pending)

    def _close_locked(self) -> None:
        if self._driver is not None:
            try:
                self._driver.close()
            except Exception:
                logger.debug("Error closing PLC session", exc_info=True)
            finally:
                self._force_close_socket(self._driver)
                self._driver = None
                self._key = None

    def disconnect(self) -> None:
        self.abort_pending()
        with self._lock:
            self._close_locked()

    def _open_driver(
        self,
        path: str,
        init_program_tags: bool,
        timeout: float,
        use_demo: bool,
        cancel_event: threading.Event | None,
        status_cb: Callable[[str], None] | None = None,
    ) -> Any:
        eff_timeout = max(float(timeout), 0.1)

        if use_demo:
            driver = MockLogixDriver(
                path,
                init_tags=False,
                init_program_tags=init_program_tags,
            )
            driver.open(timeout=eff_timeout, cancel_event=cancel_event)
            try:
                self._upload_tag_list(driver, init_program_tags, cancel_event, status_cb)
            except BaseException:
                self._safe_discard_driver(driver)
                raise
            return driver

        host, port, _ = parse_connection_path(path, True)
        target_port = port or 44818
        _preflight_tcp(host, target_port, eff_timeout, cancel_event)

        # Connect first WITHOUT the tag upload. The upload is a separate, visible and
        # cancellable phase (it can take 10-30+ s on big controllers and is not
        # something the connect timeout should - or could - bound).
        driver = LogixDriver(
            path,
            init_tags=False,
            init_program_tags=init_program_tags,
        )
        # pycomm3 1.2.x configures socket timeout via property/_cfg; pre-attach safe socket
        driver.socket_timeout = eff_timeout
        driver._sock = _SafePycommSocket(eff_timeout)

        stop_watchdog = threading.Event()

        def _watchdog() -> None:
            while not stop_watchdog.is_set():
                if cancel_event is not None and cancel_event.is_set():
                    self._force_close_socket(driver)
                    return
                stop_watchdog.wait(0.05)

        with self._pending_lock:
            self._pending_driver = driver

        watchdog_thread = threading.Thread(target=_watchdog, daemon=True)
        watchdog_thread.start()
        try:
            opened = driver.open()
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Connection cancelled.")
            if not opened:
                raise ConnectionError(
                    f"Failed to register EtherNet/IP session with {host}:{target_port}."
                )
            self._upload_tag_list(driver, init_program_tags, cancel_event, status_cb)
            return driver
        except InterruptedError:
            self._safe_discard_driver(driver)
            raise
        except _TagListUploadError:
            self._safe_discard_driver(driver)
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Connection cancelled.")
            raise
        except Exception as exc:
            self._safe_discard_driver(driver)
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Connection cancelled.") from exc
            raise _format_open_exception(exc, host, target_port, eff_timeout) from exc
        finally:
            stop_watchdog.set()
            with self._pending_lock:
                if self._pending_driver is driver:
                    self._pending_driver = None

    def _upload_tag_list(
        self,
        driver: Any,
        init_program_tags: bool,
        cancel_event: threading.Event | None,
        status_cb: Callable[[str], None] | None,
    ) -> None:
        """Upload controller (and optionally program) tags with live progress."""
        if cancel_event is not None and cancel_event.is_set():
            raise InterruptedError("Connection cancelled.")
        if status_cb:
            status_cb("Connected. Uploading tag list from PLC")
        pw_logger = logging.getLogger("pycomm3.logix_driver.LogixDriver")
        handler = _UploadProgress(status_cb)
        prev_level = pw_logger.level
        started = time.monotonic()
        pw_logger.addHandler(handler)
        if pw_logger.getEffectiveLevel() > logging.DEBUG:
            pw_logger.setLevel(logging.DEBUG)
        try:
            driver.get_tag_list(program="*" if init_program_tags else None)
        except InterruptedError:
            raise
        except Exception as exc:
            if cancel_event is not None and cancel_event.is_set():
                raise InterruptedError("Connection cancelled.") from exc
            raise _TagListUploadError(
                f"Connected to the PLC, but uploading its tag list failed: {exc}"
            ) from exc
        finally:
            pw_logger.removeHandler(handler)
            pw_logger.setLevel(prev_level)
        logger.info(
            "Tag list uploaded in %.1fs (%d tags, %d data types)",
            time.monotonic() - started,
            len(getattr(driver, "tags", {}) or {}),
            len(getattr(driver, "data_types", {}) or {}),
        )

    def _safe_discard_driver(self, driver: Any) -> None:
        self._force_close_socket(driver)
        try:
            driver.close()
        except Exception:
            pass

    def connect(
        self,
        path: str,
        init_program_tags: bool = True,
        timeout: float = 5.0,
        force_demo: bool = False,
        cancel_event: threading.Event | None = None,
        status_cb: Callable[[str], None] | None = None,
    ) -> dict[str, Any]:
        cleaned_path = path.strip()
        if not cleaned_path and not force_demo:
            raise ValueError("PLC IP / path cannot be empty.")

        use_demo = is_demo_path(cleaned_path, force_demo=force_demo)
        effective_path = cleaned_path or "sim://demo"
        if force_demo and not cleaned_path.lower().startswith("sim://"):
            effective_path = "sim://demo"

        session_key = (effective_path, bool(init_program_tags), use_demo)

        # Quick check/close under lock, then perform blocking I/O OUTSIDE self._lock
        with self._lock:
            if (
                self._driver is not None
                and self._key == session_key
                and getattr(self._driver, "connected", False)
            ):
                driver = self._driver
                return {
                    "info": dict(getattr(driver, "info", {}) or {}),
                    "tags": dict(getattr(driver, "tags", {}) or {}),
                    "data_types": dict(getattr(driver, "data_types", {}) or {}),
                    "is_demo": use_demo,
                    "path": effective_path,
                }
            self._close_locked()

        logger.info(
            "Connecting to %s (demo=%s, program_tags=%s, timeout=%ss)",
            effective_path,
            use_demo,
            init_program_tags,
            timeout,
        )
        driver = self._open_driver(
            effective_path,
            init_program_tags,
            timeout,
            use_demo,
            cancel_event,
            status_cb,
        )

        if cancel_event is not None and cancel_event.is_set():
            self._safe_discard_driver(driver)
            raise InterruptedError("Connection cancelled.")

        with self._lock:
            self._close_locked()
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
            cancel_event=cancel_event,
            status_cb=status_cb,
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
                driver = self._driver
                if driver is None or not getattr(driver, "connected", False):
                    raise ConnectionError("PLC session is not connected.")
            with self._pending_lock:
                self._pending_driver = driver
            try:
                raw_res = driver.read(*all_requests)
            finally:
                with self._pending_lock:
                    if self._pending_driver is driver:
                        self._pending_driver = None
            return raw_res if isinstance(raw_res, list) else [raw_res]

        try:
            results = _execute_read()
        except InterruptedError:
            raise
        except Exception as first_err:
            _check_cancelled()
            if isinstance(first_err, RequestError):
                # Bad tag name / unsupported request: reconnecting (and re-uploading
                # the whole tag list) won't help.
                raise
            # One transparent reconnect in case a cached socket went stale
            logger.warning("Read failed (%s); attempting single reconnect...", first_err)
            self.disconnect()
            session_info = self.connect(
                ip_path,
                init_program_tags=init_program_tags,
                timeout=timeout,
                force_demo=force_demo,
                cancel_event=cancel_event,
                status_cb=status_cb,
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
