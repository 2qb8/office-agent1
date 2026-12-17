"""Do the work: write a file, run a command, take a browser screenshot.

A report must show what really happened, so this tool is the one place that
touches the machine. Every run has a working directory, a timeout and a saved
log, and it returns the real stdout, stderr and exit code. A browser
screenshot is here too: some assignments need a page, not a program.

The command runs as the user who started the app. It is not a sandbox: the
working directory, the timeout, the process-group kill, the output cap and
the scrubbed child environment are the guard rails. Code from an untrusted
assignment additionally needs allow_untrusted=True or the
OFFICE_AGENT_ALLOW_UNTRUSTED=1 environment variable.
"""

from __future__ import annotations

import os
import signal
import subprocess
import threading
import time
from pathlib import Path
from typing import Any

from agent.models import ToolResult
from tools.base import Tool

DEFAULT_TIMEOUT = 60
MAX_TIMEOUT = 600
MAX_OUTPUT = 200_000

# A child process must not inherit API keys or tokens from the agent.
SECRET_ENV_MARKERS = (
    "KEY",
    "TOKEN",
    "SECRET",
    "PASSWORD",
    "CREDENTIAL",
    "AUTH",
)

TRUST_ENV = "OFFICE_AGENT_ALLOW_UNTRUSTED"


class CodeTool(Tool):
    name = "code"

    actions = (
        "write",
        "run",
        "browser",
    )

    def run(
        self,
        action: str,
        arguments: dict[str, Any],
    ) -> ToolResult:

        if action == "write":
            return self._write(arguments)

        if action == "run":
            return self._run(arguments)

        if action == "browser":
            return self._browser(arguments)

        return ToolResult(
            success=False,
            error=f"Unknown code action: {action}",
        )

    # ------------------------------------------------------------------
    # Write
    # ------------------------------------------------------------------

    def _write(self, arguments: dict[str, Any]) -> ToolResult:

        raw_path = arguments.get("path")

        if not raw_path:
            return ToolResult(
                success=False,
                error="code.write requires 'path'.",
            )

        content = arguments.get("content")
        lines = arguments.get("lines")

        if content is None and lines is not None:
            if not isinstance(lines, list):
                return ToolResult(
                    success=False,
                    error="'lines' must be a list.",
                )

            content = "\n".join(str(line) for line in lines)

            if arguments.get("trailing_newline", True):
                content += "\n"

        if content is None:
            return ToolResult(
                success=False,
                error="code.write requires 'content' or 'lines'.",
            )

        path = Path(str(raw_path)).resolve()

        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(str(content), encoding="utf-8")
        except OSError as exc:
            return ToolResult(
                success=False,
                error=f"Failed to write {path}: {exc}",
            )

        text = str(content)

        return ToolResult(
            success=True,
            message=(
                f"Wrote {path.name}: {len(text)} characters, "
                f"{len(text.splitlines())} line(s)"
            ),
            data={
                "path": str(path),
                "bytes": path.stat().st_size,
                "line_count": len(text.splitlines()),
            },
            evidence=[str(path)],
        )

    # ------------------------------------------------------------------
    # Run
    # ------------------------------------------------------------------

    @staticmethod
    def _trusted(arguments: dict[str, Any]) -> bool:
        if arguments.get("untrusted") is not True:
            return True

        if arguments.get("allow_untrusted") is True:
            return True

        return os.environ.get(TRUST_ENV, "").strip().lower() in {
            "1",
            "true",
            "yes",
        }

    @staticmethod
    def _child_env() -> dict[str, str]:
        """The environment for a child process, without agent secrets."""

        env = {
            key: value
            for key, value in os.environ.items()
            if not any(marker in key.upper() for marker in SECRET_ENV_MARKERS)
            and not key.upper().startswith("LLM_")
        }
        env["PYTHONIOENCODING"] = "utf-8"

        return env

    @staticmethod
    def _collect_stream(
        stream: Any,
        key: str,
        chunks: dict[str, list[str]],
        kept: dict[str, int],
        totals: dict[str, int],
    ) -> None:
        """Keep at most MAX_OUTPUT characters, but drain the rest."""

        try:
            while True:
                piece = stream.read(8192)

                if not piece:
                    break

                totals[key] += len(piece)
                room = MAX_OUTPUT - kept[key]

                if room > 0:
                    part = piece[:room]
                    chunks[key].append(part)
                    kept[key] += len(part)
        except (OSError, ValueError):
            pass

    @staticmethod
    def _kill_tree(process: subprocess.Popen) -> None:
        try:
            if os.name == "nt":
                subprocess.run(
                    [
                        "taskkill",
                        "/F",
                        "/T",
                        "/PID",
                        str(process.pid),
                    ],
                    capture_output=True,
                    timeout=10,
                )
            else:
                os.killpg(process.pid, signal.SIGKILL)
        except Exception:
            try:
                process.kill()
            except Exception:
                pass

    def _run(self, arguments: dict[str, Any]) -> ToolResult:

        command = arguments.get("command")

        if not command:
            return ToolResult(
                success=False,
                error="code.run requires 'command'.",
            )

        if not self._trusted(arguments):
            return ToolResult(
                success=False,
                error=(
                    "Refusing to run untrusted code from the assignment: "
                    "check the source, then pass allow_untrusted=True or "
                    f"set {TRUST_ENV}=1."
                ),
            )

        raw_cwd = arguments.get("cwd") or arguments.get("job_dir")

        if not raw_cwd:
            return ToolResult(
                success=False,
                error="code.run requires 'cwd' (the job folder).",
            )

        cwd = Path(str(raw_cwd)).resolve()

        if not cwd.is_dir():
            return ToolResult(
                success=False,
                error=f"Working directory not found: {cwd}",
            )

        try:
            timeout = int(arguments.get("timeout", DEFAULT_TIMEOUT))
        except (TypeError, ValueError):
            timeout = DEFAULT_TIMEOUT

        timeout = max(1, min(timeout, MAX_TIMEOUT))

        shell = isinstance(command, str)
        started = time.monotonic()
        creation = (
            getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
            if os.name == "nt"
            else 0
        )

        try:
            process = subprocess.Popen(
                command,
                shell=shell,
                cwd=str(cwd),
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=self._child_env(),
                start_new_session=os.name != "nt",
                creationflags=creation,
            )
        except OSError as exc:
            return ToolResult(
                success=False,
                error=f"Could not run command: {exc}",
            )

        chunks: dict[str, list[str]] = {"stdout": [], "stderr": []}
        kept = {"stdout": 0, "stderr": 0}
        totals = {"stdout": 0, "stderr": 0}
        readers = []

        for key, stream in (
            ("stdout", process.stdout),
            ("stderr", process.stderr),
        ):
            reader = threading.Thread(
                target=self._collect_stream,
                args=(stream, key, chunks, kept, totals),
                daemon=True,
            )
            reader.start()
            readers.append((reader, stream))

        timed_out = False

        try:
            process.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            timed_out = True
            self._kill_tree(process)

            try:
                process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                pass

        for reader, stream in readers:
            reader.join(timeout=5)

            if not reader.is_alive():
                try:
                    stream.close()
                except OSError:
                    pass

        stdout = "".join(chunks["stdout"])
        stderr = "".join(chunks["stderr"])
        seconds = time.monotonic() - started

        if timed_out:
            log_path = self._log(
                cwd,
                command,
                None,
                stdout,
                stderr,
                note=f"timed out after {timeout}s",
            )

            return ToolResult(
                success=False,
                error=f"Command timed out after {timeout}s: {command}",
                data={
                    "command": command,
                    "cwd": str(cwd),
                    "timeout": timeout,
                    "stdout": stdout,
                    "stderr": stderr,
                    "exit_code": None,
                    "timed_out": True,
                    "log_path": str(log_path),
                },
                evidence=[str(log_path)],
            )

        truncated = any(totals[key] > MAX_OUTPUT for key in totals)
        log_path = self._log(
            cwd,
            command,
            process.returncode,
            stdout,
            stderr,
            note="output truncated" if truncated else "",
        )

        data = {
            "command": command,
            "cwd": str(cwd),
            "exit_code": process.returncode,
            "stdout": stdout,
            "stderr": stderr,
            "truncated": truncated,
            "seconds": round(seconds, 2),
            "log_path": str(log_path),
        }

        if process.returncode != 0:
            detail = (stderr or stdout or "").strip()
            detail = " ".join(detail.split())[:200]

            return ToolResult(
                success=False,
                error=(
                    f"Command exited with {process.returncode}: "
                    f"{detail or command}"
                ),
                data=data,
                evidence=[str(log_path)],
            )

        return ToolResult(
            success=True,
            message=(
                f"Ran {command} in {seconds:.1f}s, "
                f"exit 0, {len(stdout)} characters of output"
            ),
            data=data,
            evidence=[str(log_path)],
        )

    @staticmethod
    def _log(
        cwd: Path,
        command: Any,
        exit_code: int | None,
        stdout: str,
        stderr: str,
        note: str = "",
    ) -> Path:
        """Keep the run's own record beside the job's evidence."""

        directory = cwd / "evidence"
        directory.mkdir(parents=True, exist_ok=True)

        number = 1

        while (directory / f"run-{number:02d}.log").exists():
            number += 1

        log_path = directory / f"run-{number:02d}.log"

        lines = [
            f"command: {command}",
            f"cwd: {cwd}",
            f"exit_code: {exit_code}",
        ]

        if note:
            lines.append(f"note: {note}")

        lines.extend(
            [
                "",
                "--- stdout ---",
                stdout.rstrip(),
                "",
                "--- stderr ---",
                stderr.rstrip(),
                "",
            ]
        )

        log_path.write_text("\n".join(lines), encoding="utf-8")

        return log_path

    # ------------------------------------------------------------------
    # Browser
    # ------------------------------------------------------------------

    @staticmethod
    def _browser_hint(exc: Exception) -> str:
        """One short line for the two failures a new machine usually hits.

        Playwright's own launch log is thousands of characters; the useful
        part is which install step is missing.
        """

        text = str(exc)

        if "Executable doesn't exist" in text:
            return (
                "Chromium is not downloaded: "
                "run playwright install chromium"
            )

        if (
            "loading shared libraries" in text
            or "Target page, context or browser has been closed" in text
            or "Last resort fallback font" in text
        ):
            return (
                "Chromium could not start: its system libraries or fonts "
                "are missing. Run playwright install-deps chromium"
            )

        line = text.strip().splitlines()[0] if text.strip() else ""

        return line[:300] or type(exc).__name__

    def _browser(self, arguments: dict[str, Any]) -> ToolResult:

        target = arguments.get("url") or arguments.get("path")
        raw_output = arguments.get("output_path")

        if not target or not raw_output:
            return ToolResult(
                success=False,
                error="code.browser requires 'url' (or 'path') and 'output_path'.",
            )

        output_path = Path(str(raw_output)).resolve()

        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            return ToolResult(
                success=False,
                error=(
                    "Browser screenshots need Playwright: "
                    "pip install playwright && playwright install chromium"
                ),
            )

        address = str(target)

        if "://" not in address:
            address = Path(address).resolve().as_uri()

        width = int(arguments.get("width", 1280))
        height = int(arguments.get("height", 800))
        wait_ms = int(arguments.get("wait_ms", 500))

        try:
            output_path.parent.mkdir(parents=True, exist_ok=True)

            with sync_playwright() as playwright:
                browser = playwright.chromium.launch()
                page = browser.new_page(
                    viewport={"width": width, "height": height}
                )
                page.goto(address, wait_until="load")
                page.wait_for_timeout(wait_ms)
                page.screenshot(
                    path=str(output_path),
                    full_page=bool(arguments.get("full_page", False)),
                )
                browser.close()
        except Exception as exc:
            return ToolResult(
                success=False,
                error=f"Browser screenshot failed: {self._browser_hint(exc)}",
            )

        return ToolResult(
            success=True,
            message=f"Saved browser screenshot: {output_path.name}",
            data={
                "path": str(output_path),
                "target": address,
                "width": width,
                "height": height,
            },
            evidence=[str(output_path)],
        )
