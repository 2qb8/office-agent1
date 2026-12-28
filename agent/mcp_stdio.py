"""A small MCP stdio client: line-delimited JSON-RPC 2.0, no dependencies.

DeskDive (and most MCP servers) speak JSON-RPC over stdin/stdout, one JSON
object per line. This client starts the server process, does the
``initialize`` handshake, lists tools and calls tools. It uses only the
standard library so a desktop bridge adds no new package.
"""

from __future__ import annotations

import collections
import json
import os
import queue
import subprocess
import threading
import time
from pathlib import Path
from typing import Any, Mapping, Sequence

MCP_PROTOCOL_VERSION = "2024-11-05"
CLIENT_NAME = "office-agent"


class MCPError(RuntimeError):
    """Base error for the MCP stdio transport."""


class MCPServerNotFound(MCPError):
    """The server command does not exist."""


def parse_tool_result(result: Any) -> dict[str, Any]:
    """Normalize one MCP ``tools/call`` result into a small dictionary.

    MCP returns content blocks: text JSON and optional base64 images. Some
    servers also send ``structuredContent``. The text block on an image
    observation holds the metadata JSON; the image block holds the JPEG.
    """

    if not isinstance(result, dict):
        result = {}

    content = result.get("content")
    content = content if isinstance(content, list) else []
    texts: list[str] = []
    images: list[dict[str, Any]] = []

    for item in content:
        if not isinstance(item, dict):
            continue

        if item.get("type") == "text":
            texts.append(str(item.get("text") or ""))
        elif item.get("type") == "image":
            images.append(item)

    text = "\n".join(texts)
    data: dict[str, Any] | None = None

    if isinstance(result.get("structuredContent"), dict):
        data = result["structuredContent"]
    elif text:
        try:
            parsed = json.loads(text)
        except (TypeError, ValueError):
            parsed = None

        if isinstance(parsed, dict):
            data = parsed

    return {
        "is_error": bool(result.get("isError")),
        "text": text,
        "data": data or {},
        "images": images,
        "raw": result,
    }


class MCPStdioClient:
    """Start one MCP server and send JSON-RPC requests to it."""

    def __init__(
        self,
        command: Sequence[str],
        *,
        cwd: Path | str | None = None,
        env: Mapping[str, str] | None = None,
        timeout: float = 60.0,
    ) -> None:
        self.command = [str(part) for part in command]
        self.cwd = Path(cwd) if cwd is not None else None
        self.env = dict(env) if env is not None else None
        self.timeout = float(timeout)
        self._process: subprocess.Popen | None = None
        self._lines: queue.Queue[str | None] = queue.Queue()
        self._stderr: collections.deque[str] = collections.deque(maxlen=30)
        self._next_id = 0
        self._lock = threading.Lock()
        self._started = False

    @property
    def started(self) -> bool:
        return self._started

    def start(self) -> "MCPStdioClient":
        if self._started:
            return self

        if not self.command or not self.command[0]:
            raise MCPError("MCP server command is empty")

        run_env = None

        if self.env is not None:
            run_env = dict(os.environ)
            run_env.update({str(key): str(value) for key, value in self.env.items()})

        try:
            self._process = subprocess.Popen(
                self.command,
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                cwd=str(self.cwd) if self.cwd is not None else None,
                env=run_env,
            )
        except FileNotFoundError as exc:
            raise MCPServerNotFound(
                f"server command not found: {self.command[0]}"
            ) from exc
        except OSError as exc:
            raise MCPError(
                f"could not start MCP server {self.command[0]}: {exc}"
            ) from exc

        threading.Thread(target=self._read_stdout, daemon=True).start()
        threading.Thread(target=self._read_stderr, daemon=True).start()
        self._started = True

        try:
            self.request(
                "initialize",
                {
                    "protocolVersion": MCP_PROTOCOL_VERSION,
                    "capabilities": {},
                    "clientInfo": {
                        "name": CLIENT_NAME,
                        "version": "1.6.0",
                    },
                },
            )
            self.notify("notifications/initialized", {})
        except Exception:
            self.close()
            raise

        return self

    def close(self) -> None:
        self._started = False
        process = self._process
        self._process = None

        if process is None:
            return

        try:
            if process.stdin is not None:
                process.stdin.close()
        except OSError:
            pass

        try:
            process.wait(timeout=2)
        except Exception:
            try:
                process.terminate()
                process.wait(timeout=2)
            except Exception:
                try:
                    process.kill()
                except Exception:
                    pass

        for stream in (process.stdout, process.stderr):
            try:
                if stream is not None:
                    stream.close()
            except OSError:
                pass

    def __enter__(self) -> "MCPStdioClient":
        return self.start()

    def __exit__(self, exc_type, exc, traceback) -> None:
        self.close()

    # ------------------------------------------------------------------
    # Transport
    # ------------------------------------------------------------------

    def _read_stdout(self) -> None:
        process = self._process

        if process is None or process.stdout is None:
            self._lines.put(None)
            return

        try:
            for line in process.stdout:
                if line.strip():
                    self._lines.put(line)
        except Exception:
            pass
        finally:
            self._lines.put(None)

    def _read_stderr(self) -> None:
        process = self._process

        if process is None or process.stderr is None:
            return

        try:
            for line in process.stderr:
                if line.strip():
                    self._stderr.append(line.strip())
        except Exception:
            pass

    def _stderr_tail(self) -> str:
        return " | ".join(list(self._stderr)[-4:])

    def _send(self, payload: dict[str, Any]) -> None:
        process = self._process

        if process is None or process.stdin is None:
            raise MCPError("MCP server is not running")

        try:
            process.stdin.write(
                json.dumps(payload, ensure_ascii=False) + "\n"
            )
            process.stdin.flush()
        except (OSError, ValueError) as exc:
            tail = self._stderr_tail()
            raise MCPError(
                "could not write to the MCP server"
                + (f" ({tail})" if tail else "")
            ) from exc

    def notify(self, method: str, params: dict[str, Any] | None = None) -> None:
        payload: dict[str, Any] = {"jsonrpc": "2.0", "method": method}

        if params is not None:
            payload["params"] = params

        self._send(payload)

    def request(
        self,
        method: str,
        params: dict[str, Any] | None = None,
        *,
        timeout: float | None = None,
    ) -> Any:
        """Send one request and wait for the response with the same id."""

        wait = self.timeout if timeout is None else float(timeout)

        with self._lock:
            self._next_id += 1
            request_id = self._next_id
            payload: dict[str, Any] = {
                "jsonrpc": "2.0",
                "id": request_id,
                "method": method,
            }

            if params is not None:
                payload["params"] = params

            self._send(payload)
            deadline = time.monotonic() + wait

            while True:
                remaining = deadline - time.monotonic()

                if remaining <= 0:
                    raise MCPError(
                        f"MCP request '{method}' timed out after {wait:g}s"
                    )

                try:
                    line = self._lines.get(timeout=remaining)
                except queue.Empty:
                    raise MCPError(
                        f"MCP request '{method}' timed out after {wait:g}s"
                    ) from None

                if line is None:
                    tail = self._stderr_tail()
                    code = (
                        self._process.poll()
                        if self._process is not None
                        else None
                    )
                    raise MCPError(
                        f"MCP server closed the connection during '{method}'"
                        + (f" (exit {code})" if code is not None else "")
                        + (f": {tail}" if tail else "")
                    )

                try:
                    message = json.loads(line)
                except ValueError:
                    continue

                if not isinstance(message, dict):
                    continue

                # A server-to-client request: answer with an error so the
                # server is never left waiting, then keep reading.
                if "method" in message and "id" in message:
                    try:
                        self._send(
                            {
                                "jsonrpc": "2.0",
                                "id": message.get("id"),
                                "error": {
                                    "code": -32601,
                                    "message": "client method not supported",
                                },
                            }
                        )
                    except MCPError:
                        pass
                    continue

                if message.get("id") != request_id:
                    continue

                if "error" in message:
                    error = message.get("error") or {}
                    detail = (
                        error.get("message")
                        if isinstance(error, dict)
                        else str(error)
                    )
                    code = (
                        error.get("code")
                        if isinstance(error, dict)
                        else None
                    )
                    raise MCPError(
                        f"MCP error for '{method}'"
                        + (f" ({code})" if code is not None else "")
                        + f": {detail}"
                    )

                return message.get("result")

    # ------------------------------------------------------------------
    # Tools
    # ------------------------------------------------------------------

    def list_tools(self) -> list[dict[str, Any]]:
        result = self.request("tools/list", {})
        tools = result.get("tools") if isinstance(result, dict) else None

        return [item for item in tools or [] if isinstance(item, dict)]

    def call_tool(
        self,
        name: str,
        arguments: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        result = self.request(
            "tools/call",
            {"name": str(name), "arguments": dict(arguments or {})},
        )

        return parse_tool_result(result)
