"""Build and check a report from a plain JSON description.

The model does not have to write one huge plan. It writes a report spec —
sections and blocks — and this tool renders it with real formatting and then
checks the result against the spec. A block is one of the element types the
word tool understands (paragraph, code, console, table, image, caption,
list, page_break), so the two tools never drift apart.

A spec looks like this:

    {
      "title": ["Лабораторная работа №7", "Создание клиент-серверных приложений"],
      "setup": {"preset": "report"},
      "sections": [
        {"heading": "1. Задание", "blocks": [
          {"type": "paragraph", "text": "…"},
          {"type": "bullet_list", "items": ["…", "…"]}
        ]},
        {"heading": "4. Код и пояснения", "blocks": [
          {"type": "code", "path": "work/SocketServer.java",
           "caption": "java/SocketServer.java"},
          {"type": "console", "text": "…", "command": "java SocketServer"}
        ]}
      ]
    }

``check`` is the point: it reads the finished docx back and compares it with
the spec and with the files on disk. A listing must match its source file, an
image must exist, captions must be numbered in order, every section must be
there, and no placeholder may survive.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from docx import Document

from agent import docbuild
from agent.deterministic import save_document
from agent.models import ToolResult
from tools.base import Tool

PLACEHOLDERS = ("TODO", "TBD", "XXX", "{{", "заполнить", "FIXME")

TITLE_SIZES = (16, 14, 12)


class ReportTool(Tool):
    name = "report"

    actions = (
        "build",
        "check",
        "append_section",
    )

    def run(
        self,
        action: str,
        arguments: dict[str, Any],
    ) -> ToolResult:

        if action == "build":
            return self._build(arguments)

        if action == "check":
            return self._check(arguments)

        if action == "append_section":
            return self._append_section(arguments)

        return ToolResult(
            success=False,
            error=f"Unknown report action: {action}",
        )

    # ------------------------------------------------------------------
    # Spec handling
    # ------------------------------------------------------------------

    @staticmethod
    def _spec(arguments: dict[str, Any]) -> tuple[dict | None, ToolResult | None]:

        spec = arguments.get("spec")
        raw_path = arguments.get("spec_path")

        if spec is None and raw_path:
            path = Path(str(raw_path)).resolve()

            if not path.is_file():
                return None, ToolResult(
                    success=False,
                    error=f"Report spec not found: {path}",
                )

            try:
                spec = json.loads(path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError) as exc:
                return None, ToolResult(
                    success=False,
                    error=f"Failed to read report spec: {exc}",
                )

        if not isinstance(spec, dict):
            return None, ToolResult(
                success=False,
                error="report requires 'spec' or 'spec_path'.",
            )

        if not isinstance(spec.get("sections"), list):
            return None, ToolResult(
                success=False,
                error="Report spec needs a 'sections' list.",
            )

        return spec, None

    # ------------------------------------------------------------------
    # Build
    # ------------------------------------------------------------------

    def _build(self, arguments: dict[str, Any]) -> ToolResult:

        spec, failure = self._spec(arguments)

        if failure is not None:
            return failure

        raw_output = arguments.get("output_path") or spec.get("output_path")

        if not raw_output:
            return ToolResult(
                success=False,
                error="report.build requires 'output_path'.",
            )

        output_path = Path(str(raw_output)).resolve()

        if output_path.suffix.lower() != ".docx":
            return ToolResult(
                success=False,
                error=f"Output must be DOCX: {output_path}",
            )

        document = Document()
        setup = spec.get("setup")

        if setup is None:
            setup = {"preset": "report"}

        try:
            docbuild.apply_preset(document, setup)
            counters = docbuild.count_captions(document)

            for index, line in enumerate(spec.get("title", [])):
                size = TITLE_SIZES[min(index, len(TITLE_SIZES) - 1)]

                docbuild.add_element(
                    document,
                    {
                        "type": "paragraph",
                        "text": str(line),
                        "align": "center",
                        "bold": True,
                        "size": size,
                        "indent_cm": 0,
                        "space_after": 6,
                    },
                    counters,
                )

            for section in spec["sections"]:
                heading = section.get("heading")

                if heading:
                    docbuild.add_element(
                        document,
                        {
                            "type": "heading",
                            "text": str(heading),
                            "level": int(section.get("level", 1)),
                            "size": 14,
                            "bold": True,
                            "align": "left",
                        },
                        counters,
                    )

                for block in section.get("blocks", []):
                    docbuild.add_element(document, block, counters)

            output_path.parent.mkdir(parents=True, exist_ok=True)
            save_document(document, output_path)
        except Exception as exc:
            return ToolResult(
                success=False,
                error=f"Failed to build report: {exc}",
            )

        return ToolResult(
            success=True,
            message=(
                f"Built {output_path.name}: {len(spec['sections'])} "
                f"section(s), {counters['figure']} figure(s), "
                f"{counters['table']} table(s), "
                f"{counters['listing']} listing(s)"
            ),
            data={
                "path": str(output_path),
                "size_bytes": output_path.stat().st_size,
                "sections": len(spec["sections"]),
                "figures": counters["figure"],
                "tables": counters["table"],
                "listings": counters["listing"],
            },
            evidence=[str(output_path)],
        )

    # ------------------------------------------------------------------
    # Check
    # ------------------------------------------------------------------

    def _check(self, arguments: dict[str, Any]) -> ToolResult:

        spec, failure = self._spec(arguments)

        if failure is not None:
            return failure

        raw_path = arguments.get("path") or arguments.get("output_path")

        if not raw_path:
            return ToolResult(
                success=False,
                error="report.check requires 'path'.",
            )

        path = Path(str(raw_path)).resolve()

        if not path.is_file():
            return ToolResult(
                success=False,
                error=f"Report not found: {path}",
            )

        try:
            document = Document(path)
        except Exception as exc:
            return ToolResult(
                success=False,
                error=f"Failed to read report: {exc}",
            )

        paragraphs = [
            paragraph.text.strip()
            for paragraph in document.paragraphs
        ]
        text = "\n".join(paragraphs)
        failures: list[str] = []

        # 1. Every section is there, in the order the spec gives.
        position = 0

        for section in spec["sections"]:
            heading = str(section.get("heading") or "").strip()

            if not heading:
                continue

            try:
                found = paragraphs.index(heading, position)
            except ValueError:
                failures.append(f"missing section: {heading}")
                continue

            position = found + 1

        # 2. Every listing matches the file it came from.
        for section in spec["sections"]:
            for block in section.get("blocks", []):
                if block.get("type") not in {"code", "console"}:
                    continue

                lines = block.get("lines")

                if lines is None:
                    body = block.get("text")

                    if body is None and block.get("path"):
                        source = Path(str(block["path"])).resolve()

                        if not source.is_file():
                            failures.append(f"missing code file: {source}")
                            continue

                        body = source.read_text(encoding="utf-8")

                    lines = str(body or "").splitlines()

                lines = [str(line) for line in lines if str(line).strip()]

                if not lines:
                    failures.append("an empty code block")
                    continue

                missing = [
                    line for line in lines[:3] + lines[-3:]
                    if docbuild.clean_text(line).strip() not in text
                ]

                if missing:
                    failures.append(
                        "listing does not match its source: "
                        + " / ".join(missing[:2])
                    )

        # 3. Every picture exists.
        for section in spec["sections"]:
            for block in section.get("blocks", []):
                if block.get("type") != "image":
                    continue

                raw_image = block.get("path") or block.get("image_path")

                if not raw_image or not Path(str(raw_image)).is_file():
                    failures.append(f"missing image: {raw_image}")

        # 4. Captions are numbered in order, without gaps.
        for kind, (label, _) in docbuild.CAPTION_LABELS.items():
            numbers = []

            for line in paragraphs:
                if not line.startswith(label + " "):
                    continue

                digits = ""

                for character in line[len(label) + 1:]:
                    if character.isdigit():
                        digits += character
                    else:
                        break

                if digits:
                    numbers.append(int(digits))

            if numbers != list(range(1, len(numbers) + 1)):
                failures.append(
                    f"{label.lower()} captions are out of order: {numbers}"
                )

        # 5. No placeholder survived.
        for placeholder in PLACEHOLDERS:
            if placeholder in text:
                failures.append(f"placeholder left in the text: {placeholder}")

        return ToolResult(
            success=not failures,
            message=(
                f"{path.name} matches the spec"
                if not failures
                else f"{len(failures)} problem(s) in {path.name}"
            ),
            data={
                "path": str(path),
                "failures": failures,
                "paragraph_count": len(paragraphs),
                "table_count": len(document.tables),
            },
            evidence=[str(path)],
            error=None if not failures else "; ".join(failures[:4]),
        )

    # ------------------------------------------------------------------
    # Append a section
    # ------------------------------------------------------------------

    def _append_section(self, arguments: dict[str, Any]) -> ToolResult:
        """Add one section to a spec file, so a model can write it piece by piece."""

        raw_path = arguments.get("spec_path")
        section = arguments.get("section")

        if not raw_path:
            return ToolResult(
                success=False,
                error="report.append_section requires 'spec_path'.",
            )

        if not isinstance(section, dict) or not section.get("heading"):
            return ToolResult(
                success=False,
                error="'section' must be an object with a 'heading'.",
            )

        path = Path(str(raw_path)).resolve()

        try:
            if path.is_file():
                spec = json.loads(path.read_text(encoding="utf-8"))
            else:
                spec = {"title": [], "sections": []}
        except (OSError, json.JSONDecodeError) as exc:
            return ToolResult(
                success=False,
                error=f"Failed to read report spec: {exc}",
            )

        spec.setdefault("sections", []).append(section)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(
            json.dumps(spec, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

        return ToolResult(
            success=True,
            message=(
                f"Added section '{section['heading']}' "
                f"({len(spec['sections'])} in total)"
            ),
            data={
                "spec_path": str(path),
                "sections": len(spec["sections"]),
            },
            evidence=[str(path)],
        )
