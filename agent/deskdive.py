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
DESKDIVE_MCP_ARGS = ("mcp", "--review-policy", "unattended")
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
    "verified",
    "applied_unverified",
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

# DeskDive 0.5.x refuses a step before dispatch with
# {"state": {"refused": code}}. These codes mean the screen changed or the
# check was unavailable, so no input was sent: take a new observation and
# let the model decide again.
REFRESH_REFUSALS = {
    "stale_target",
    "stale_context",
    "observation_expired",
    "stream_stalled",
    "preflight_unavailable",
    # Typing right after a window opens can miss the focus evidence for its
    # text field. A new observation after a short wait gives DeskDive a
    # fresh check; protected fields still refuse with "protected_entry".
    "entry_evidence_required",
    # A new Word window is still starting: the first input is refused before
    # it is sent. A short wait and a fresh observation let the loop continue.
    "input_unavailable",
}


def refusal_code(data: Any) -> str:
    """The refusal code from a DeskDive 0.5.x result, or ''."""

    if not isinstance(data, dict):
        return ""

    state = data.get("state")

    if isinstance(state, dict):
        code = state.get("refused")

        if isinstance(code, str) and code.strip():
            return code.strip().lower()

    return ""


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


class DeskReviewPending(DeskDiveError):
    """DeskDive is waiting for local confirmation of one action."""

    def __init__(
        self,
        message: str,
        *,
        review_id: Any = None,
        state: str = "reviewing",
        detail: str = "",
    ) -> None:
        super().__init__(message, kind="not_approved", detail=detail)
        self.review_id = review_id
        self.state = str(state or "reviewing")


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


def _raw_state(data: Any) -> str:
    """The state string exactly as DeskDive sent it."""

    if not isinstance(data, dict):
        return ""

    for key in ("state", "status"):
        value = data.get(key)

        if isinstance(value, str) and value.strip():
            return value.strip()

        if isinstance(value, dict):
            inner = _raw_state(value)

            if inner:
                return inner

    return ""


def _raw_review_id(data: Any) -> Any:
    """The review_id exactly as DeskDive sent it, or None."""

    if not isinstance(data, dict):
        return None

    value = data.get("review_id")

    if value not in (None, ""):
        return value

    review = data.get("review")

    if isinstance(review, dict):
        inner = review.get("id", review.get("review_id"))

        if inner not in (None, ""):
            return inner
    elif review not in (None, "", True):
        return review

    return None


def _state_name(data: Any) -> str:
    raw = _raw_state(data)

    if raw:
        return raw.lower()

    if _raw_review_id(data) is not None:
        return "reviewing"

    return ""


def _has_review(data: Any) -> bool:
    if not isinstance(data, dict):
        return False

    if _raw_review_id(data) is not None:
        return True

    state = _state_name(data)

    return state in NOT_APPROVED_STATES


def _state_detail(raw_state: str, review_id: Any) -> str:
    shown_review = "null" if review_id is None else str(review_id)

    return f"state: {raw_state or '(missing)'}, review_id: {shown_review}"


def approval_problem(data: Any) -> str | None:
    """A clear message when DeskDive is stopped, reviewing or unknown."""

    raw_state = _raw_state(data)
    state = raw_state.lower()
    review_id = _raw_review_id(data)
    detail = _state_detail(raw_state, review_id)

    if _has_review(data) or state in NOT_APPROVED_STATES:
        return (
            "DeskDive is not approved for this step "
            f"({detail}). "
            "Confirm the action on the desktop overlay (or press Resume), "
            "then run again. DeskDive confirm mode stays on; Office Agent "
            "cannot approve it."
        )

    if state in READY_STATES:
        return None

    if state in STOPPED_STATES:
        return (
            "The DeskDive session is stopped "
            f"({detail}). Start the session on the desktop, then run "
            "again."
        )

    if not state:
        return None

    known = sorted(READY_STATES | STOPPED_STATES | NOT_APPROVED_STATES)

    return (
        f"DeskDive returned an unknown session state '{raw_state}' "
        f"({detail}). Known states: {', '.join(known)}. "
        "Check the DeskDive version or the session on the desktop, then "
        "run again."
    )


def approval_kind(data: Any) -> str:
    """The error kind for an approval problem: review or protocol/state."""

    if _has_review(data) or _state_name(data) in NOT_APPROVED_STATES:
        return "not_approved"

    return "protocol"


# States where DeskDive holds the action and shows the local confirmation
# prompt. ``paused`` is one of them: on a real run the session reported
# ``paused`` while the prompt waited for the user's Confirm click.
REVIEW_WAIT_STATES = {
    "reviewing",
    "review",
    "awaiting_confirmation",
    "awaiting_approval",
    "pending_confirmation",
    "pending_review",
    "paused",
    "suspended",
}
REVIEW_DENIED_STATES = {
    "denied",
    "rejected",
    "cancelled",
    "canceled",
    "not_approved",
    "declined",
    "refused",
    "aborted",
}
# States that prove the pending action ran (not just that the prompt closed).
REVIEW_APPROVED_STATES = {
    "approved",
    "confirmed",
    "accepted",
    "executed",
}
_REVIEW_DENIED_WORDS = {
    "denied",
    "deny",
    "rejected",
    "reject",
    "cancelled",
    "canceled",
    "cancel",
    "declined",
    "decline",
    "refused",
    "refuse",
    "aborted",
    "abort",
}
_REVIEW_APPROVED_WORDS = {
    "approved",
    "approve",
    "confirmed",
    "confirm",
    "accepted",
    "accept",
    "executed",
    "execute",
}


def is_reviewing(data: Any) -> bool:
    """True when the result names a review that is still waiting."""

    return _state_name(data) in REVIEW_WAIT_STATES


def _decision_text(data: Any) -> str:
    """Any review decision field as lower-case text."""

    if not isinstance(data, dict):
        return ""

    parts: list[str] = []

    for key in ("decision", "review_status", "outcome", "review_state"):
        value = data.get(key)

        if isinstance(value, str) and value.strip():
            parts.append(value.strip().lower())

    review = data.get("review")

    if isinstance(review, dict):
        for key in ("state", "status", "decision", "outcome"):
            value = review.get(key)

            if isinstance(value, str) and value.strip():
                parts.append(value.strip().lower())

    return " ".join(parts)


def _decision_words(decision: str) -> set[str]:
    text = decision.replace("_", " ").replace("-", " ")

    return {word for word in text.split() if word}


def _decision_denied(decision: str) -> bool:
    if "not approved" in decision or "not_approved" in decision:
        return True

    return bool(_decision_words(decision) & _REVIEW_DENIED_WORDS)


def _decision_approved(decision: str) -> bool:
    return bool(_decision_words(decision) & _REVIEW_APPROVED_WORDS)


def review_state_outcome(data: Any) -> str:
    """Outcome of one review poll.

    ``waiting``: the prompt is still shown (``reviewing``, ``paused`` and
    other prompt states). ``approved``: the action is known to have run.
    ``denied``: the user denied or cancelled. ``check``: the review is gone
    without a clear decision, so the caller compares a fresh observation to
    tell whether the action ran. ``unknown``: anything else.
    """

    state = _state_name(data)
    decision = _decision_text(data)

    if _decision_denied(decision):
        return "denied"

    if state in REVIEW_WAIT_STATES:
        return "waiting"

    if state in REVIEW_DENIED_STATES:
        return "denied"

    if state in NOT_APPROVED_STATES:
        return "denied"

    if _decision_approved(decision):
        return "approved"

    if state in REVIEW_APPROVED_STATES:
        return "approved"

    if state in READY_STATES:
        return "check"

    if not state and not decision:
        return "waiting"

    return "unknown"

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
        self._schemas: dict[str, dict[str, Any]] = {}
        self._schemas_loaded = False
        self._last_monitor_id: str | None = None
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

        # The MCP process uses the job folder as its working directory, so
        # the folder and the evidence folder must exist before it starts.
        if self.job is not None:
            try:
                (self.job / "evidence" / "desktop").mkdir(
                    parents=True,
                    exist_ok=True,
                )
            except OSError as exc:
                raise DeskDiveError(
                    "Could not create the job folder "
                    f"'{self.job}': {exc}. Pass a full folder path with "
                    "--job.",
                    kind="error",
                    detail=str(self.job),
                ) from exc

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

        try:
            self._load_schemas()
        except DeskDiveError:
            self.close()
            raise

        return self

    def close(self) -> None:
        client = self._client
        self._client = None
        self._started = False
        self._schemas = {}
        self._schemas_loaded = False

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

    def _load_schemas(self) -> None:
        """Read each tool's input schema from ``tools/list`` once."""

        if self._schemas_loaded:
            return

        client = self._client

        if client is None:
            raise DeskDiveError(
                "DeskDive is not running",
                kind="protocol",
            )

        try:
            tools = client.list_tools()
        except MCPError as exc:
            raise DeskDiveError(
                f"DeskDive tool list failed: {exc}",
                kind="protocol",
                detail=str(exc),
            ) from exc

        schemas: dict[str, dict[str, Any]] = {}

        for tool in tools:
            if not isinstance(tool, dict):
                continue

            tool_name = tool.get("name")

            if not isinstance(tool_name, str) or not tool_name:
                continue

            schema = tool.get("inputSchema")
            schemas[tool_name] = schema if isinstance(schema, dict) else {}

        self._schemas = schemas
        self._schemas_loaded = True

    def _prepare_arguments(
        self,
        name: str,
        arguments: dict[str, Any],
    ) -> dict[str, Any]:
        """Send only the fields that the tool's input schema names."""

        schema = self._schemas.get(name)

        if schema is None:
            available = ", ".join(sorted(self._schemas)) or "(none)"
            raise DeskDiveError(
                f"DeskDive does not list the tool '{name}'. Available "
                f"tools: {available}. Check the DeskDive version, then run "
                "again.",
                kind="protocol",
            )

        props = schema.get("properties") if isinstance(schema, dict) else None

        if not isinstance(props, dict):
            raw = json.dumps(schema, ensure_ascii=False, default=str)[:200]
            raise DeskDiveError(
                f"DeskDive tool '{name}' has no usable input schema "
                f"(got {raw}). Check the DeskDive version, then run again.",
                kind="protocol",
            )

        kept = {
            key: value
            for key, value in arguments.items()
            if key in props and value is not None
        }
        required = schema.get("required")

        if isinstance(required, list):
            for field in required:
                if not isinstance(field, str) or field in kept:
                    continue

                prop = props.get(field)

                if isinstance(prop, dict) and "default" in prop:
                    kept[field] = prop["default"]
                    continue

                fields = ", ".join(sorted(props)) or "(none)"
                raise DeskDiveError(
                    f"DeskDive tool '{name}' requires the field '{field}', "
                    "but Office Agent does not send it. Schema fields: "
                    f"{fields}. Check the DeskDive version, then run again.",
                    kind="protocol",
                )

        action = kept.get("action")
        action_schema = props.get("action")

        if isinstance(action, dict) and isinstance(action_schema, dict):
            action_props = action_schema.get("properties")

            if isinstance(action_props, dict):
                for key in action:
                    if key in action_props:
                        continue

                    names = ", ".join(sorted(action_props)) or "(none)"
                    raise DeskDiveError(
                        f"DeskDive tool '{name}' does not accept the action "
                        f"'{key}'. Schema actions: {names}. Check the "
                        "DeskDive version, then run again.",
                        kind="protocol",
                    )

        return kept

    def _call(
        self,
        name: str,
        arguments: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        self.start()
        self._load_schemas()
        prepared = self._prepare_arguments(name, arguments or {})

        try:
            result = self._client.call_tool(name, prepared)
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
            raise DeskDiveError(
                problem,
                kind=approval_kind(data),
                detail=result.get("text", ""),
            )

        return data

    def session_start(self, goal: str = "") -> dict[str, Any]:
        """Start or resume a session and refuse a not-approved session."""

        self.goal = str(goal or "")
        status = self.session_status()
        problem = approval_problem(status)

        if problem:
            raise DeskDiveError(
                problem,
                kind=approval_kind(status),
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
        save: bool = True,
    ) -> dict[str, Any]:
        """Capture one HUD-free observation: metadata and JPEG bytes (base64).

        ``save=False`` keeps the observation envelope fresh for a scripted
        action without writing a new evidence screenshot file.
        """

        # Only fields named in the tool's input schema reach DeskDive.
        # ``include_image`` is not in DeskDive 0.4.2; it is dropped there
        # and kept only for a version whose schema names it.
        arguments: dict[str, Any] = {}

        if not include_image:
            arguments["include_image"] = False

        if max_size is not None:
            arguments["max_size"] = [int(max_size[0]), int(max_size[1])]

        chosen_monitor = monitor_id or self._last_monitor_id

        if chosen_monitor:
            arguments["monitor_id"] = str(chosen_monitor)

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

        known_monitor = meta.get("monitor_id")

        if isinstance(known_monitor, str) and known_monitor.strip():
            self._last_monitor_id = known_monitor.strip()

        # DeskDive sends the screenshot as an MCP image content block:
        # {"type": "image", "mimeType": "image/jpeg", "data": "<base64>"}.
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

        if image_data and self.job is not None and save:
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
            if is_reviewing(data):
                raise DeskReviewPending(
                    approval_problem(data)
                    or "DeskDive is waiting for confirmation on the desktop "
                    "overlay. Confirm it there; Office Agent keeps the "
                    "session open and waits.",
                    review_id=_raw_review_id(data),
                    state=_raw_state(data) or "reviewing",
                    detail=text,
                )

            problem = approval_problem(data)

            if not problem and "review" in (text + " " + json.dumps(data, default=str)).lower():
                problem = (
                    "DeskDive is not approved for this step: it is waiting "
                    "for confirmation on the desktop overlay. Confirm it "
                    "there, then run again."
                )

            if problem:
                raise DeskDiveError(
                    problem,
                    kind=approval_kind(data) if approval_problem(data) else "not_approved",
                    detail=text,
                )

            refusal = refusal_code(data)

            if refusal:
                raise DeskDiveError(
                    f"DeskDive refused the action ({refusal}); "
                    "no input was sent.",
                    kind="refused",
                    detail=refusal,
                )

            raise DeskDiveError(
                "DeskDive action failed: "
                + (text or json.dumps(data, ensure_ascii=False, default=str)),
                kind="tool",
                detail=text,
            )

        if is_reviewing(data):
            raise DeskReviewPending(
                approval_problem(data)
                or "DeskDive is waiting for confirmation on the desktop "
                "overlay. Confirm it there; Office Agent keeps the session "
                "open and waits.",
                review_id=_raw_review_id(data),
                state=_raw_state(data) or "reviewing",
                detail=text,
            )

        problem = approval_problem(data)

        if problem:
            raise DeskDiveError(
                problem,
                kind=approval_kind(data),
                detail=text,
            )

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
