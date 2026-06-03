"""
Resident mode - keep a document open in memory for near-zero latency.

Provides a :class:`ResidentServer` that listens on a Unix domain socket
(or named pipe on Windows) and processes JSON commands, and a
:class:`ResidentClient` for sending commands to a running server.

The server automatically shuts down after an idle timeout to free resources.
"""

from __future__ import annotations

import json
import os
import signal
import socket
import struct
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

from ..core.exceptions import CliException, FileNotFoundException

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Directory where per-file Unix domain sockets are placed.
_SOCKET_DIR = Path.home() / ".officecli" / "resident"
_SOCKET_PREFIX = "officecli_"
_IDLE_CHECK_INTERVAL = 5  # seconds between idle timeout checks
_MAX_MESSAGE_SIZE = 16 * 1024 * 1024  # 16 MB max message
_MAGIC = b"OCLI"  # 4-byte magic for framing


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _socket_path_for_file(file_path: str) -> str:
    """Return a stable socket path derived from the absolute file path."""
    abs_path = Path(file_path).resolve()
    # Use a hash to keep the socket name short and portable.
    name_hash = hash(str(abs_path))
    safe_name = _SOCKET_PREFIX + f"{abs(name_hash):016x}.sock"
    return str(_SOCKET_DIR / safe_name)


def _pid_path_for_file(file_path: str) -> str:
    """Return the path to the PID file for a resident server."""
    return _socket_path_for_file(file_path) + ".pid"


def _frame_message(payload: bytes) -> bytes:
    """Wrap *payload* with a length-prefixed frame header."""
    header = struct.pack("!4sI", _MAGIC, len(payload))
    return header + payload


def _read_frame(sock: socket.socket) -> bytes:
    """Read one length-prefixed frame from *sock*. Blocks until complete."""
    # Read header: 4 bytes magic + 4 bytes length.
    header = b""
    while len(header) < 8:
        chunk = sock.recv(8 - len(header))
        if not chunk:
            raise ConnectionError("Connection closed while reading header.")
        header += chunk

    magic, length = struct.unpack("!4sI", header)
    if magic != _MAGIC:
        raise ValueError(f"Invalid frame magic: {magic!r}")

    if length > _MAX_MESSAGE_SIZE:
        raise ValueError(
            f"Message too large: {length} bytes (max {_MAX_MESSAGE_SIZE})"
        )

    # Read payload.
    payload = b""
    while len(payload) < length:
        chunk = sock.recv(min(length - len(payload), 65536))
        if not chunk:
            raise ConnectionError("Connection closed while reading payload.")
        payload += chunk

    return payload


def _write_json(sock: socket.socket, data: dict) -> None:
    """Serialise *data* as JSON and write a framed message."""
    sock.sendall(_frame_message(json.dumps(data, ensure_ascii=False).encode("utf-8")))


def _read_json(sock: socket.socket) -> dict:
    """Read a framed message and deserialise as JSON."""
    payload = _read_frame(sock)
    return json.loads(payload.decode("utf-8"))


# ---------------------------------------------------------------------------
# ResidentServer
# ---------------------------------------------------------------------------

class ResidentServer:
    """Server that keeps a document open in memory.

    Communication is via a Unix domain socket (Linux / macOS) or a named
    pipe (Windows).  Each request is a JSON dict with at least an
    ``"action"`` key; each response is a JSON dict with ``"success"`` and
    (on success) ``"data"`` keys, or (on failure) ``"error"`` with ``"code"``
    and ``"message"``.

    The server runs until the idle timeout is exceeded, at which point it
    saves the document and shuts down.
    """

    def __init__(self, file_path: str, idle_timeout: int = 720) -> None:
        """
        Args:
            file_path:     Path to the document to keep resident.
            idle_timeout:  Seconds of inactivity before auto-shutdown (default 720 = 12 min).
        """
        self.file_path: str = os.path.abspath(file_path)
        self.idle_timeout: int = idle_timeout
        self._last_access: float = time.time()
        self._handler: Any = None
        self._server_socket: Optional[socket.socket] = None
        self._running: bool = False
        self._pid: int = os.getpid()
        self._socket_path: str = _socket_path_for_file(file_path)

    # ------------------------------------------------------------------
    # Handler lifecycle
    # ------------------------------------------------------------------

    def _open_handler(self) -> None:
        """Open the document handler."""
        from .cli import open_handler
        self._handler = open_handler(self.file_path, editable=True)

    def _close_handler(self) -> None:
        """Close the document handler if open."""
        if self._handler is not None:
            try:
                self._handler.close()
            except Exception:
                pass
            self._handler = None

    # ------------------------------------------------------------------
    # Command dispatch
    # ------------------------------------------------------------------

    def _handle_command(self, command: Dict[str, Any]) -> Dict[str, Any]:
        """Process a single JSON command.  Returns a response dict."""
        self._last_access = time.time()
        action = command.get("action", "")

        if action == "ping":
            return self._resp({"alive": True, "pid": self._pid})

        elif action == "get":
            return self._do_get(command)
        elif action == "query":
            return self._do_query(command)
        elif action == "set":
            return self._do_set(command)
        elif action == "add":
            return self._do_add(command)
        elif action == "remove":
            return self._do_remove(command)
        elif action == "move":
            return self._do_move(command)
        elif action == "swap":
            return self._do_swap(command)
        elif action == "view":
            return self._do_view(command)
        elif action == "validate":
            return self._do_validate(command)
        elif action == "batch":
            return self._do_batch(command)
        elif action == "dump":
            return self._do_dump(command)
        elif action == "save":
            return self._do_save(command)
        elif action == "close":
            return self._do_close()
        else:
            return self._err_resp(
                "unknown_action",
                f"Unknown action: {action}",
                suggestion="Valid actions: ping, get, query, set, add, remove, "
                           "move, swap, view, validate, batch, dump, save, close.",
            )

    # -- individual action implementations --------------------------------

    def _do_get(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            path = cmd.get("path", "/")
            depth = cmd.get("depth", 1)
            node = self._handler.get(path, depth=depth)
            return self._resp(node.to_dict())
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_query(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            selector = cmd.get("selector", "")
            results = self._handler.query(selector)
            return self._resp([n.to_dict() for n in results])
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_set(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            path = cmd.get("path", "")
            props = cmd.get("props", {})
            changed = self._handler.set_props(path, props)
            return self._resp({"changed": changed, "count": len(changed)})
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_add(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            from ..core.parse_helpers import parse_insert_position
            parent_path = cmd.get("parent_path", "/")
            element_type = cmd.get("type", "")
            props = cmd.get("props", {})
            position_data = cmd.get("position")
            position = None
            if position_data:
                position = parse_insert_position(position_data)
            new_path = self._handler.add(
                parent_path,
                type=element_type,
                position=position.__dict__ if position else None,
                properties=props,
            )
            return self._resp({"created": new_path})
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_remove(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            path = cmd.get("path", "")
            removed = self._handler.remove(path)
            return self._resp({"removed": removed})
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_move(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            from ..core.parse_helpers import parse_insert_position
            source = cmd.get("source", "")
            target = cmd.get("target_parent_path", "")
            position_data = cmd.get("position")
            position = None
            if position_data:
                position = parse_insert_position(position_data)
            new_path = self._handler.move(
                source,
                target_parent_path=target,
                position=position.__dict__ if position else None,
            )
            return self._resp({"moved": source, "to": new_path})
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_swap(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            p1 = cmd.get("path1", "")
            p2 = cmd.get("path2", "")
            result = self._handler.swap(p1, p2)
            return self._resp(result)
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_view(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            mode = cmd.get("mode", "text")
            kwargs = {}
            for key in ("start_line", "end_line", "max_lines"):
                val = cmd.get(key)
                if val is not None:
                    kwargs[key] = val
            cols = cmd.get("cols")
            if cols:
                kwargs["cols"] = set(c.strip() for c in cols.split(","))

            if mode == "text":
                result = self._handler.view_as_text(**kwargs)
                return self._resp({"text": result})
            elif mode == "annotated":
                result = self._handler.view_as_annotated(**kwargs)
                return self._resp({"text": result})
            elif mode == "outline":
                result = self._handler.view_as_outline()
                return self._resp({"text": result})
            elif mode == "stats":
                result = self._handler.view_as_stats()
                return self._resp(result)
            elif mode == "issues":
                limit = kwargs.get("max_lines")
                result = self._handler.view_as_issues(limit=limit)
                return self._resp({"issues": result})
            else:
                return self._err_resp(
                    "invalid_value",
                    f"Unknown view mode: {mode}",
                    suggestion="Supported modes: text, annotated, outline, stats, issues",
                )
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_validate(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            issues = self._handler.validate()
            return self._resp({"valid": len(issues) == 0, "issues": issues})
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_batch(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            operations = cmd.get("operations", [])
            results = self._handler.batch(operations)
            return self._resp({"results": results, "count": len(operations)})
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_dump(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            path = cmd.get("path")
            result = self._handler.dump(path=path)
            return self._resp(result)
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_save(self, cmd: Dict[str, Any]) -> Dict[str, Any]:
        try:
            self._handler.save()
            return self._resp({"saved": True})
        except CliException as exc:
            return self._err_resp(exc.code, str(exc), exc.suggestion)
        except Exception as exc:
            return self._err_resp("unknown_error", str(exc))

    def _do_close(self) -> Dict[str, Any]:
        result = self.save_and_close()
        return self._resp(result)

    # ------------------------------------------------------------------
    # Response helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _resp(data: Any) -> Dict[str, Any]:
        return {"success": True, "data": data}

    @staticmethod
    def _err_resp(code: str, message: str, suggestion: str = "") -> Dict[str, Any]:
        err: Dict[str, Any] = {"code": code, "message": message}
        if suggestion:
            err["suggestion"] = suggestion
        return {"success": False, "error": err}

    # ------------------------------------------------------------------
    # Server lifecycle
    # ------------------------------------------------------------------

    def run(self) -> None:
        """Main server loop.  Listens for commands until idle timeout."""
        if not Path(self.file_path).exists():
            raise FileNotFoundException(self.file_path)

        # Ensure socket directory exists.
        _SOCKET_DIR.mkdir(parents=True, exist_ok=True)

        # Clean stale socket if present.
        if os.path.exists(self._socket_path):
            os.unlink(self._socket_path)

        # Open the document.
        self._open_handler()

        # Write PID file.
        _write_pid(self._socket_path, self._pid)

        # Handle SIGTERM / SIGINT for graceful shutdown.
        def _shutdown(signum: int, frame: Any) -> None:
            self._running = False

        signal.signal(signal.SIGTERM, _shutdown)
        signal.signal(signal.SIGINT, _shutdown)

        # Create and bind socket.
        self._server_socket = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        self._server_socket.bind(self._socket_path)
        self._server_socket.listen(4)
        self._server_socket.settimeout(_IDLE_CHECK_INTERVAL)
        self._running = True

        try:
            while self._running:
                # Check idle timeout.
                if time.time() - self._last_access > self.idle_timeout:
                    break

                try:
                    client_sock, _ = self._server_socket.accept()
                except socket.timeout:
                    continue

                # Handle one client in a thread so the accept loop stays free.
                thread = threading.Thread(
                    target=self._serve_client,
                    args=(client_sock,),
                    daemon=True,
                )
                thread.start()

        except Exception:
            pass
        finally:
            # Auto-save and clean up.
            self.save_and_close()
            self._cleanup()

    def _serve_client(self, client_sock: socket.socket) -> None:
        """Serve a single client connection."""
        try:
            client_sock.settimeout(30)
            request = _read_json(client_sock)
            response = self._handle_command(request)
            _write_json(client_sock, response)
        except (ConnectionError, OSError, json.JSONDecodeError, ValueError) as exc:
            try:
                error_resp = self._err_resp("protocol_error", str(exc))
                _write_json(client_sock, error_resp)
            except Exception:
                pass
        finally:
            try:
                client_sock.close()
            except Exception:
                pass

    def save_and_close(self) -> Dict[str, Any]:
        """Save and close the document.  Returns final status."""
        result: Dict[str, Any] = {"saved": False, "closed": False}
        if self._handler is not None:
            try:
                self._handler.save()
                result["saved"] = True
            except Exception as exc:
                result["save_error"] = str(exc)
            try:
                self._handler.close()
                result["closed"] = True
            except Exception as exc:
                result["close_error"] = str(exc)
        self._handler = None
        return result

    def _cleanup(self) -> None:
        """Remove socket and PID files."""
        try:
            if self._server_socket:
                self._server_socket.close()
        except Exception:
            pass
        try:
            if os.path.exists(self._socket_path):
                os.unlink(self._socket_path)
        except Exception:
            pass
        try:
            pid_path = _pid_path_for_file(self.file_path)
            if os.path.exists(pid_path):
                os.unlink(pid_path)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# PID helpers
# ---------------------------------------------------------------------------

def _write_pid(socket_path: str, pid: int) -> None:
    pid_path = socket_path + ".pid"
    try:
        with open(pid_path, "w") as f:
            f.write(str(pid))
    except OSError:
        pass


def _read_pid(socket_path: str) -> Optional[int]:
    pid_path = socket_path + ".pid"
    if not os.path.exists(pid_path):
        return None
    try:
        with open(pid_path, "r") as f:
            return int(f.read().strip())
    except (OSError, ValueError):
        return None


def _is_pid_alive(pid: int) -> bool:
    """Check whether a process with the given PID exists."""
    if sys.platform == "win32":
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(0x100000, False, pid)  # SYNCHRONIZE
            if handle:
                kernel32.CloseHandle(handle)
                return True
            return False
        except Exception:
            return False
    else:
        try:
            os.kill(pid, 0)  # Signal 0 only checks existence.
            return True
        except OSError:
            return False


# ---------------------------------------------------------------------------
# ResidentClient
# ---------------------------------------------------------------------------

class ResidentClient:
    """Client for communicating with a running :class:`ResidentServer`.

    All methods are static and accept the target file path to derive the
    server's socket address.
    """

    @staticmethod
    def _connect(file_path: str) -> socket.socket:
        """Create and return a connected socket to the resident server."""
        sock_path = _socket_path_for_file(file_path)

        if not os.path.exists(sock_path):
            raise CliException(
                "No resident server running for this file.",
                code="not_found",
                suggestion="Start a resident server first with 'officecli resident start <file>'",
            )

        sock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        sock.settimeout(10)
        sock.connect(sock_path)
        return sock

    @staticmethod
    def send_command(file_path: str, command: Dict[str, Any]) -> Dict[str, Any]:
        """Send a JSON command to the resident server and return the response.

        Args:
            file_path: Path to the target document.
            command:   Dict with at least an ``"action"`` key.

        Returns:
            Response dict from the server.

        Raises:
            CliException: If the server is not running or communication fails.
        """
        sock = None
        try:
            sock = ResidentClient._connect(file_path)
            _write_json(sock, command)
            response = _read_json(sock)
            if not response.get("success", False):
                err = response.get("error", {})
                raise CliException(
                    err.get("message", "Unknown server error"),
                    code=err.get("code", "unknown_error"),
                    suggestion=err.get("suggestion", ""),
                )
            return response.get("data", {})
        except CliException:
            raise
        except (ConnectionError, OSError) as exc:
            raise CliException(
                f"Cannot connect to resident server: {exc}",
                code="connection_error",
                suggestion="The resident server may have stopped. Try restarting it.",
            )
        except (json.JSONDecodeError, ValueError) as exc:
            raise CliException(
                f"Invalid response from resident server: {exc}",
                code="protocol_error",
            )
        finally:
            if sock:
                try:
                    sock.close()
                except Exception:
                    pass

    @staticmethod
    def try_connect(file_path: str) -> bool:
        """Check if a resident server is running for the given file.

        Returns:
            ``True`` if a live server is detected, ``False`` otherwise.
        """
        sock_path = _socket_path_for_file(file_path)

        # Quick file-system check first.
        if not os.path.exists(sock_path):
            return False

        # Verify the PID is alive.
        pid = _read_pid(sock_path)
        if pid is None or not _is_pid_alive(pid):
            # Stale — clean up.
            try:
                os.unlink(sock_path)
            except Exception:
                pass
            pid_path = _pid_path_for_file(file_path)
            try:
                if os.path.exists(pid_path):
                    os.unlink(pid_path)
            except Exception:
                pass
            return False

        # Try a quick ping.
        sock = None
        try:
            sock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
            sock.settimeout(2)
            sock.connect(sock_path)
            _write_json(sock, {"action": "ping"})
            response = _read_json(sock)
            return response.get("success", False)
        except Exception:
            return False
        finally:
            if sock:
                try:
                    sock.close()
                except Exception:
                    pass

    @staticmethod
    def send_close(file_path: str) -> bool:
        """Tell the resident server to save and close.

        Returns:
            ``True`` if the close command was acknowledged, ``False`` otherwise.
        """
        sock = None
        try:
            sock = ResidentClient._connect(file_path)
            _write_json(sock, {"action": "close"})
            response = _read_json(sock)
            return response.get("success", False)
        except Exception:
            return False
        finally:
            if sock:
                try:
                    sock.close()
                except Exception:
                    pass

    @staticmethod
    def start_server(file_path: str, idle_timeout: int = 720) -> None:
        """Launch a resident server as a background daemon process.

        The server process detaches from the terminal and runs independently.

        Args:
            file_path:     Document path.
            idle_timeout:  Idle timeout in seconds.
        """
        pid = os.fork() if hasattr(os, "fork") else None
        if pid is None:
            # Windows fallback — spawn a new process.
            import subprocess
            import __main__

            script = f"""
import sys, os
sys.path.insert(0, {os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))!r})
from officecli.commands.resident import ResidentServer
server = ResidentServer({file_path!r}, idle_timeout={idle_timeout})
server.run()
"""
            subprocess.Popen(
                [sys.executable, "-c", script],
                creationflags=subprocess.CREATE_NEW_PROCESS_GROUP
                if sys.platform == "win32" else 0,
                close_fds=True,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
        elif pid == 0:
            # Child process: redirect std streams and run.
            try:
                devnull = os.open(os.devnull, os.O_RDWR)
                os.dup2(devnull, sys.stdin.fileno())
                os.dup2(devnull, sys.stdout.fileno())
                os.dup2(devnull, sys.stderr.fileno())
                os.close(devnull)
            except Exception:
                pass

            server = ResidentServer(file_path, idle_timeout=idle_timeout)
            server.run()
            os._exit(0)
        else:
            # Parent: wait briefly to confirm startup.
            time.sleep(0.3)
            if ResidentClient.try_connect(file_path):
                print(f"Resident server started (pid={pid}) for: {file_path}")
            else:
                print(f"Warning: resident server may have failed to start (pid={pid}).", file=sys.stderr)
