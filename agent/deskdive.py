"""Bridge to DeskDive: desktop observe, act, status, resume and stop.

DeskDive (https://github.com/lymvista/DeskDive) is a local desktop control
tool that speaks MCP over stdio through ``deskdive mcp``. This module starts
that process with :mod:`agent.mcp_stdio` and wraps the six desktop tools in
plain Python methods.

The default Windows install path is
``C:\\Users\\sandseed\\AppData\\Local\\DeskDive\\bin\\deskdive.exe``.
Set ``DESKDIVE_PATH`` or save the path with ``save_deskdive_path`` to change
it.

Safety rules kept here:

* the MCP process runs with its working directory in the job folder, and
  observations are saved under ``evidence/desktop/`` inside the job;
* DeskDive's own local Confirm mode stays on: this bridge never tries to
  approve or skip a review. A risky click that waits for confirmation raises
  ``DeskDiveError(kind="not_approved")`` with a clear message;
* a missing DeskDive gives ``DeskDiveError(kind="missing")`` that names the
  path and the setting to fix.
"""

from __future__ import annotations

import base64
import json
import os
import shutil
import sys
from pathlib import Path
from typing import Any, Mapping, Sequence

from agent.mcp_stdio import (
    MCPError,
    MCPServerNotFound,
    MCPStdioClient,
)

WINDOWS_DEFAULT_PATH = (
    r"C:\Users\sandseed\AppData\Local\DeskDive\bin\deskdive.exe"
)
DESKDIVE_ENV = "DESKDIVE_PATH"
DESKDIVE_ENV_ALIASES = ("DESKDIVE_PATH", "DESKDIVE_EXE")
DESKDIVE_MCP_ARGS = ("mcp",)
SETTING_PATH = Path("config") / "deskdive.path"

DESKTOP_TOOLS = (
    "desktop_observe",
    "desktop_act",
    "overlay_annotate",
    "session_status",
    "session_resume",
    "session_stop",
)

READY_STATES = {
    "active",
    "ready",
    "executed",
    "running",
    "resumed",
    "idle",
    "completed",
}
NOT_APPROVED_STATES = {
    "reviewing",
    "review",
    "paused",
    "suspended",
    "blocked",
    "awaiting_confirmation",
}
STOPPED_STATES = {"terminated", "stopped", "stopped_by_user", "halted"}


class DeskDiveError(RuntimeError):
    """A DeskDive problem with a machine-readable kind."""

    def __init__(
        self,
        message: str,
        *,
        kind: str = "error",
        detail: str = "",
    ) -> None:
        super().__init__(message)
        self.kind = str(kind or "error")
        self.detail = str(detail or "")


# ----------------------------------------------------------------------
# Path setting
# ----------------------------------------------------------------------


def deskdive_path(
    env: Mapping[str, str] | None = None,
    setting_path: Path | str | None = None,
) -> str:
    """The DeskDive executable path: env, then saved setting, then default."""

    values = os.environ if env is None else env

    for name in DESKDIVE_ENV_ALIASES:
        raw = str(values.get(name) or "").strip()

        if raw:
            return raw

    path = (
        Path(setting_path)
        if setting_path is not None
        else SETTING_PATH
    )

    try:
        lines = path.read_text(encoding="utf-8").splitlines()
    except OSError:
        lines = []

    for line in lines:
        text = line.strip()

        if text and not text.startswith("#"):
            return text

    return WINDOWS_DEFAULT_PATH


def save_deskdive_path(
    path: Path | str,
    setting_path: Path | str | None = None,
) -> Path:
    """Save the DeskDive path in ``config/deskdive.path``."""

    value = str(path or "").strip()

    if not value:
        raise ValueError("DeskDive path is empty")

    if "\n" in value or "\r" in value:
        raise ValueError("DeskDive path must not contain line breaks")

    target = (
        Path(setting_path)
        if setting_path is not None
        else SETTING_PATH
    )
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(value + "\n", encoding="utf-8")

    return target


def deskdive_command(
    path: Path | str | None = None,
    env: Mapping[str, str] | None = None,
    setting_path: Path | str | None = None,
) -> list[str]:
    """The command line that starts the DeskDive MCP stdio server."""

    exe = str(path or deskdive_path(env, setting_path)).strip()

    if exe.lower().endswith(".py"):
        # Lets a test or a development machine run a Python fake server.
        return [sys.executable, exe, *DESKDIVE_MCP_ARGS]

    return [exe, *DESKDIVE_MCP_ARGS]


def deskdive_exists(
    path: Path | str | None = None,
    env: Mapping[str, str] | None = None,
    setting_path: Path | str | None = None,
) -> bool:
    exe = str(path or deskdive_path(env, setting_path)).strip()

    if not exe:
        return False

    return Path(exe).is_file() or shutil.which(exe) is not None


# ----------------------------------------------------------------------
# Session state helpers
# ----------------------------------------------------------------------


def _state_name(data: Any) -> str:
    if not isinstance(data, dict):
        return ""

    for key in ("state", "status"):
        value = data.get(key)

        if isinstance(value, str) and value.strip():
            return value.strip().lower()

        if isinstance(value, dict):
            inner = _state_name(value)

            if inner:
                return inner

    if data.get("review") or data.get("review_id"):
        return "reviewing"

    return ""


def _has_review(data: Any) -> bool:
    if not isinstance(data, dict):
        return False

    if data.get("review") or data.get("review_id"):
        return True

    state = _state_name(data)

    return state in NOT_APPROVED_STATES


def approval_problem(data: Any) -> str | None:
    """A clear message when DeskDive is waiting for local approval."""

    state = _state_name(data)

    if _has_review(data):
        return (
            "DeskDive is not approved for this step "
            f"(state: {state or 'review'}). "
            "Confirm the action on the desktop overlay (or press Resume), "
            "then run again. DeskDive confirm mode stays on; Office Agent "
            "cannot approve it."
        )

    if state in STOPPED_STATES:
        return (
            "The DeskDive session is stopped "
            f"(state: {state}). Start the session on the desktop, then run "
            "again."
        )

    return None


def _nested_json(data: Any) -> Any:
    """Return data, or JSON found in a single text field."""

    if isinstance(data, dict) and len(data) == 1 and "text" in data:
        text = str(data.get("text") or "").strip()

        if text:
            try:
                parsed = json.loads(text)
            except ValueError:
                return data

            if isinstance(parsed, dict):
                return parsed

    return data


# ----------------------------------------------------------------------
# Bridge
# ----------------------------------------------------------------------


class DeskDiveBridge:
    """One DeskDive MCP session inside a job folder."""

    def __init__(
        self,
        *,
        job: Path | str | None = None,
        env: Mapping[str, str] | None = None,
        command: Sequence[str] | None = None,
        path: Path | str | None = None,
        setting_path: Path | str | None = None,
        client: MCPStdioClient | None = None,
        timeout: float = 60.0,
    ) -> None:
        self.job = Path(job).expanduser().resolve() if job is not None else None
        self.env = dict(env) if env is not None else None
        self.command = [str(part) for part in command] if command else None
        self.path = path
        self.setting_path = setting_path
        self.timeout = float(timeout)
        self._client = client
        self._owns_client = client is None
        self._started = client is not None
        self._request_id = 0
        self._observation_count = 0
        self._last_envelope: dict[str, Any] | None = None
        self.goal = ""

    @property
    def started(self) -> bool:
        return self._started

    def start(self) -> "DeskDiveBridge":
        if self._started:
            return self

        command = self.command or deskdive_command(
            self.path,
            self.env,
            self.setting_path,
        )
        exe = command[0]

        if not Path(exe).is_file() and shutil.which(exe) is None:
            raise DeskDiveError(
                "DeskDive is missing: executable not found at "
                f"'{exe}'. Install DeskDive or set {DESKDIVE_ENV} "
                "(or save the path with 'python run.py desk --set-path "
                f"<path>'). Windows default: {WINDOWS_DEFAULT_PATH}",
                kind="missing",
                detail=exe,
            )

        try:
            client = MCPStdioClient(
                command,
                cwd=self.job,
                env=self.env,
                timeout=self.timeout,
            )
            client.start()
        except MCPServerNotFound as exc:
            raise DeskDiveError(
                "DeskDive is missing: "
                f"{exc}. Install DeskDive or set {DESKDIVE_ENV}. "
                f"Windows default: {WINDOWS_DEFAULT_PATH}",
                kind="missing",
                detail=str(exc),
            ) from exc
        except MCPError as exc:
            raise DeskDiveError(
                f"DeskDive could not start: {exc}",
                kind="protocol",
                detail=str(exc),
            ) from exc

        self._client = client
        self._started = True

        return self

    def close(self) -> None:
        client = self._client
        self._client = None
        self._started = False

        if client is None:
            return

        try:
            client.close()
        except Exception:
            pass

    def __enter__(self) -> "DeskDiveBridge":
        return self.start()

    def __exit__(self, exc_type, exc, traceback) -> None:
        self.close()

    def _call(
        self,
        name: str,
        arguments: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        self.start()

        try:
            result = self._client.call_tool(name, arguments or {})
        except MCPError as exc:
            raise DeskDiveError(
                f"DeskDive tool '{name}' failed: {exc}",
                kind="protocol",
                detail=str(exc),
            ) from exc

        return result

    def tools(self) -> list[dict[str, Any]]:
        self.start()

        try:
            return self._client.list_tools()
        except MCPError as exc:
            raise DeskDiveError(
                f"DeskDive tool list failed: {exc}",
                kind="protocol",
                detail=str(exc),
            ) from exc

    # ------------------------------------------------------------------
    # Tools
    # ------------------------------------------------------------------

    def session_status(self) -> dict[str, Any]:
        """Read the session state, review policy and revision counters."""

        result = self._call("session_status", {})
        data = _nested_json(result.get("data") or {})

        if not isinstance(data, dict) or not data:
            data = {"text": result.get("text", "")}

        return data

    def session_resume(self) -> dict[str, Any]:
        """Ask DeskDive whether local control has resumed (read-only)."""

        result = self._call("session_resume", {})
        data = _nested_json(result.get("data") or {})

        if not isinstance(data, dict):
            data = {}

        problem = approval_problem(data)

        if problem:
            raise DeskDiveError(problem, kind="not_approved", detail=result.get("text", ""))

        return data

    def session_start(self, goal: str = "") -> dict[str, Any]:
        """Start or resume a session and refuse a not-approved session."""

        self.goal = str(goal or "")
        status = self.session_status()
        problem = approval_problem(status)

        if problem:
            raise DeskDiveError(
                problem,
                kind="not_approved",
                detail=json.dumps(status, ensure_ascii=False, default=str)[:500],
            )

        resumed = self.session_resume()

        return {"goal": self.goal, "status": status, "resumed": resumed}

    def session_start_or_resume(self, goal: str = "") -> dict[str, Any]:
        return self.session_start(goal)

    def session_stop(self) -> dict[str, Any]:
        """Halt automation and release held inputs."""

        result = self._call("session_stop", {})
        data = _nested_json(result.get("data") or {})

        return data if isinstance(data, dict) else {}

    def stop(self) -> dict[str, Any]:
        """Stop the session and close the MCP process."""

        data: dict[str, Any] = {}

        try:
            if self._started:
                data = self.session_stop()
        finally:
            self.close()

        return data

    def annotate(self, shapes: list[dict[str, Any]]) -> dict[str, Any]:
        result = self._call("overlay_annotate", {"shapes": list(shapes)})
        data = result.get("data") or {}

        if result.get("is_error"):
            raise DeskDiveError(
                "DeskDive annotate failed: "
                + (result.get("text") or json.dumps(data, default=str)),
                kind="tool",
                detail=result.get("text", ""),
            )

        return data

    def observe(
        self,
        *,
        max_size: Sequence[int] | None = None,
        monitor_id: str | None = None,
        include_image: bool = True,
        roi: dict[str, int] | None = None,
    ) -> dict[str, Any]:
        """Capture one HUD-free observation: metadata and JPEG bytes (base64)."""

        arguments: dict[str, Any] = {"include_image": bool(include_image)}

        if max_size is not None:
            arguments["max_size"] = [int(max_size[0]), int(max_size[1])]

        if monitor_id:
            arguments["monitor_id"] = str(monitor_id)

        if roi:
            arguments["roi"] = dict(roi)

        result = self._call("desktop_observe", arguments)
        data = result.get("data") or {}

        if result.get("is_error"):
            raise DeskDiveError(
                "DeskDive observe failed: "
                + (result.get("text") or json.dumps(data, default=str)),
                kind="tool",
                detail=result.get("text", ""),
            )

        meta = data if isinstance(data, dict) else {}

        if isinstance(meta.get("envelope"), dict):
            self._last_envelope = meta["envelope"]

        images = result.get("images") or []
        image = images[0] if images else None
        image_data = (
            str(image.get("data") or "")
            if isinstance(image, dict)
            else ""
        )
        mime_type = (
            str(image.get("mimeType") or "image/jpeg")
            if isinstance(image, dict)
            else ""
        )
        image_path = None

        if image_data and self.job is not None:
            image_path = self._save_observation(image_data, mime_type)

        return {
            "meta": meta,
            "image_base64": image_data,
            "mime_type": mime_type,
            "image_path": str(image_path) if image_path is not None else None,
        }

    def _save_observation(self, image_data: str, mime_type: str) -> Path:
        self._observation_count += 1
        extension = ".png" if "png" in mime_type.lower() else ".jpg"
        folder = self.job / "evidence" / "desktop"
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / f"observe-{self._observation_count:03d}{extension}"

        try:
            path.write_bytes(base64.b64decode(image_data))
        except Exception:
            path.write_text(image_data, encoding="utf-8")

        return path

    def act(
        self,
        action: dict[str, Any],
        *,
        envelope: dict[str, Any] | None = None,
        request_id: str | None = None,
        return_observation: bool = False,
    ) -> dict[str, Any]:
        """Send exactly one DeskDive action and return its receipt."""

        self._request_id += 1
        arguments: dict[str, Any] = {
            "action": dict(action),
            "return_observation": bool(return_observation),
            "request_id": str(
                request_id if request_id is not None else self._request_id
            ),
        }
        envelope = envelope if envelope is not None else self._last_envelope

        if envelope:
            arguments["envelope"] = dict(envelope)

        result = self._call("desktop_act", arguments)
        data = _nested_json(result.get("data") or {})
        text = str(result.get("text") or "")

        if not isinstance(data, dict):
            data = {}

        if result.get("is_error"):
            problem = approval_problem(data)

            if not problem and "review" in (text + " " + json.dumps(data, default=str)).lower():
                problem = (
                    "DeskDive is not approved for this step: it is waiting "
                    "for confirmation on the desktop overlay. Confirm it "
                    "there, then run again."
                )

            if problem:
                raise DeskDiveError(problem, kind="not_approved", detail=text)

            raise DeskDiveError(
                "DeskDive action failed: "
                + (text or json.dumps(data, ensure_ascii=False, default=str)),
                kind="tool",
                detail=text,
            )

        problem = approval_problem(data)

        if problem:
            raise DeskDiveError(problem, kind="not_approved", detail=text)

        return data

    def action_with_result(
        self,
        action: dict[str, Any],
        **kwargs: Any,
    ) -> dict[str, Any]:
        """Send one action; if reviewing, poll status once for a clear state."""

        try:
            return self.act(action, **kwargs)
        except DeskDiveError as exc:
            if exc.kind == "not_approved":
                try:
                    status = self.session_status()
                except DeskDiveError:
                    status = {}

                exc.detail = (
                    exc.detail
                    + "\nstatus: "
                    + json.dumps(status, ensure_ascii=False, default=str)[:300]
                ).strip()

            raise
