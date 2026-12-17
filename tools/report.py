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
        "from_assignment",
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

        if action == "from_assignment":
            return self._from_assignment(arguments)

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
        doc_lines = [
            docbuild.clean_text(line).strip() for line in paragraphs
        ]
        text = "\n".join(paragraphs)
        failures: list[str] = []

        # 0. The title lines come before the first heading.
        title = [str(line).strip() for line in spec.get("title", [])]

        if title:
            opening = [line for line in doc_lines if line][: len(title)]

            if opening != [docbuild.clean_text(line).strip() for line in title]:
                failures.append("title does not match the spec")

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

        # 2. Every code and console line matches its source, in order.
        cursor = 0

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

                        body = source.read_text(
                            encoding="utf-8",
                            errors="replace",
                        )

                    lines = str(body or "").splitlines()

                expected = [
                    docbuild.clean_text(str(line)).strip()
                    for line in lines
                    if str(line).strip()
                ]

                if not expected:
                    failures.append("an empty code block")
                    continue

                for line in expected:
                    try:
                        found = doc_lines.index(line, cursor)
                    except ValueError:
                        failures.append(
                            "listing does not match its source: "
                            + line[:120]
                        )
                        break

                    cursor = found + 1

                command = block.get("command")

                if command:
                    clean_command = docbuild.clean_text(str(command)).strip()

                    if clean_command not in text:
                        failures.append(
                            f"missing console command: {clean_command}"
                        )

                evidence_path = block.get("evidence_path")

                if evidence_path:
                    evidence_file = Path(str(evidence_path)).resolve()

                    if not evidence_file.is_file():
                        failures.append(
                            f"missing evidence file: {evidence_file}"
                        )
                    else:
                        recorded = [
                            docbuild.clean_text(line).strip()
                            for line in evidence_file.read_text(
                                encoding="utf-8",
                                errors="replace",
                            ).splitlines()
                            if line.strip()
                        ]

                        if recorded != expected:
                            failures.append(
                                "console block does not match its evidence "
                                f"file: {evidence_file.name}"
                            )

                if block.get("source") == "ocr":
                    page = block.get("source_page")

                    ocr_note = "распознан по снимку экрана" in text

                    if page is not None:
                        ocr_note = (
                            ocr_note and f"страница {page}" in text
                        )

                    if not ocr_note:
                        failures.append(
                            "missing OCR note for an image listing"
                        )

        # 3. Every picture exists and its caption is in the document.
        for section in spec["sections"]:
            for block in section.get("blocks", []):
                if block.get("type") != "image":
                    continue

                raw_image = block.get("path") or block.get("image_path")

                if not raw_image or not Path(str(raw_image)).is_file():
                    failures.append(f"missing image: {raw_image}")

                caption = block.get("caption")

                if caption:
                    clean_caption = docbuild.clean_text(str(caption)).strip()

                    if not any(
                        clean_caption in line for line in paragraphs
                    ):
                        failures.append(
                            f"missing image caption: {clean_caption}"
                        )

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
    # Assignment report
    # ------------------------------------------------------------------

    def _from_assignment(self, arguments: dict[str, Any]) -> ToolResult:
        """Read a methodic PDF/DOCX, run its code and build the report."""

        raw_assignment = arguments.get("assignment") or arguments.get(
            "assignment_path"
        )
        raw_output = (
            arguments.get("output_path")
            or arguments.get("output")
            or arguments.get("out")
        )
        raw_job = arguments.get("job") or arguments.get("job_path")

        if not raw_assignment:
            return ToolResult(
                success=False,
                error="report.from_assignment requires 'assignment'.",
            )

        assignment = Path(str(raw_assignment)).resolve()

        if not assignment.is_file():
            return ToolResult(
                success=False,
                error=f"Assignment not found: {assignment}",
            )

        job = (
            Path(str(raw_job)).resolve()
            if raw_job
            else assignment.parent / "jobs" / assignment.stem[:40]
        )
        output = (
            Path(str(raw_output)).resolve()
            if raw_output
            else job / "output" / "report.docx"
        )

        from agent.report_pipeline import run as run_assignment

        database = arguments.get("db") if isinstance(
            arguments.get("db"), dict
        ) else None

        try:
            result = run_assignment(
                assignment,
                job,
                output,
                allow_untrusted=arguments.get("allow_untrusted") is True,
                db=database,
                use_ai=(
                    arguments.get("use_ai")
                    if isinstance(arguments.get("use_ai"), bool)
                    else None
                ),
            )
        except RuntimeError as exc:
            return ToolResult(
                success=False,
                error=f"The report stopped: {exc}",
            )

        if not result["checked"]:
            return ToolResult(
                success=False,
                error=(
                    "The report was built but did not pass the check: "
                    + "; ".join(result.get("failures", [])[:4])
                ),
                data=result,
                evidence=[result["path"]],
            )

        return ToolResult(
            success=True,
            message=(
                f"Built and checked {Path(result['path']).name}: "
                f"{result['assignment']['tasks']} task(s), "
                f"{len(result['evidence']['files'])} class(es)"
            ),
            data=result,
            evidence=[result["path"]],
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
