"""Load versioned prompt files and fill their user message template.

A prompt file is Markdown with three sections: ``## System``,
``## User message template`` and ``## Settings``. The file name carries the
version (``planner.v1.md``), and each recipe pins the version it expects,
so a prompt cannot change under a saved spec without the recipe saying so.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from agent.resources import data_dir


class PromptError(ValueError):
    """Raised when a prompt file is missing, malformed or a value is missing."""


SECTION_PATTERN = re.compile(
    r"^##\s+(System|User message template|Settings)\s*$",
    re.MULTILINE,
)

PLACEHOLDER = re.compile(r"\{\{\s*([A-Za-z_][A-Za-z0-9_]*)\s*\}\}")


@dataclass(frozen=True)
class Prompt:
    name: str
    version: str
    system: str
    template: str
    settings: str
    path: Path

    def render(self, values: dict[str, Any]) -> str:
        return render(self.template, values)


def prompts_dir() -> Path:
    return data_dir("prompts")


def prompt_path(name: str, version: str = "v1") -> Path:
    return prompts_dir() / f"{name}.{version}.md"


def load_prompt(name: str, version: str = "v1") -> Prompt:
    """Read one prompt file and split it into its three sections."""

    path = prompt_path(name, version)

    if not path.is_file():
        raise PromptError(
            f"Prompt file not found: {path} "
            f"(prompt '{name}', version '{version}')"
        )

    text = path.read_text(encoding="utf-8")
    matches = list(SECTION_PATTERN.finditer(text))

    if not matches:
        raise PromptError(f"Prompt file has no sections: {path}")

    sections: dict[str, str] = {}

    for index, match in enumerate(matches):
        end = (
            matches[index + 1].start()
            if index + 1 < len(matches)
            else len(text)
        )
        sections[match.group(1)] = text[match.end():end].strip()

    missing = [
        name
        for name in ("System", "User message template", "Settings")
        if not sections.get(name)
    ]

    if missing:
        raise PromptError(
            f"Prompt file {path.name} is missing section(s): "
            + ", ".join(missing)
        )

    return Prompt(
        name=name,
        version=version,
        system=sections["System"],
        template=sections["User message template"],
        settings=sections["Settings"],
        path=path,
    )


def render(template: str, values: dict[str, Any]) -> str:
    """Replace ``{{name}}`` placeholders; raise when a value is missing."""

    def replace(match: re.Match[str]) -> str:
        key = match.group(1)

        if key not in values:
            raise PromptError(f"No value for prompt placeholder '{key}'")

        return str(values[key])

    return PLACEHOLDER.sub(replace, template)


def parse_settings(text: str) -> dict[str, str]:
    """Read simple ``key value, key value`` settings as a mapping."""

    values: dict[str, str] = {}

    for part in text.replace("\n", " ").split(","):
        cleaned = part.strip()

        if not cleaned:
            continue

        pieces = cleaned.split(" ", 1)
        key = pieces[0].strip().lower()
        value = pieces[1].strip() if len(pieces) > 1 else ""

        if key:
            values[key] = value

    return values


def available_prompts() -> list[str]:
    directory = prompts_dir()

    if not directory.is_dir():
        return []

    return sorted(path.name for path in directory.glob("*.md"))
