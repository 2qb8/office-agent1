"""The local report engine: spec in, formatted and checked DOCX out.

It reuses the deterministic renderer in :mod:`agent.docbuild` and the report
check in :mod:`tools.report`, and adds the pieces a finished academic DOCX
needs: a table of contents field, page numbers, metadata stamping with the
author ``sandseed`` and the Office application name, and checks for the
required sections, caption numbering, layout and real-run evidence.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.shared import Cm

from agent import docbuild
from agent.deterministic import STABLE_DATE, save_document
from agent.registry import build_registry

AUTHOR = "sandseed"
WORD_APPLICATION = "Microsoft Office Word"
EXCEL_APPLICATION = "Microsoft Office Excel"

TITLE_SIZES = (16, 14, 12)

APPLICATION_TYPES = {
    ".docx": WORD_APPLICATION,
    ".xlsx": EXCEL_APPLICATION,
}

EXTENDED_PROPERTIES_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "extended-properties+xml"
)
EXTENDED_PROPERTIES_REL = (
    "http://schemas.openxmlformats.org/officeDocument/2006/"
    "relationships/extended-properties"
)


# ----------------------------------------------------------------------
# Build
# ----------------------------------------------------------------------


def add_toc_field(document: Document, title: str = "Содержание") -> None:
    """Insert a Word TOC field after the document title."""

    heading = document.add_paragraph()
    run = heading.add_run(title)
    run.bold = True
    heading.alignment = 1  # center
    heading.paragraph_format.first_line_indent = Cm(0)
    heading.paragraph_format.keep_with_next = True

    paragraph = document.add_paragraph()

    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    field_run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = ' TOC \\o "1-3" \\h \\z \\u '
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "Обновите поле в Word, чтобы построить оглавление."
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    field_run._r.append(begin)
    field_run._r.append(instruction)
    field_run._r.append(separate)
    field_run._r.append(placeholder)
    field_run._r.append(end)

    paragraph.paragraph_format.first_line_indent = Cm(0)


def build_report_docx(
    spec: dict[str, Any],
    output_path: Path,
    author: str = AUTHOR,
    toc: bool = True,
) -> dict[str, Any]:
    """Render a report spec into a formatted DOCX with TOC and metadata."""

    spec = dict(spec)
    output_path = Path(output_path)

    if not isinstance(spec.get("sections"), list):
        raise ValueError("Report spec needs a 'sections' list.")

    document = Document()
    setup = spec.get("setup") or {"preset": "report"}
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

    if toc:
        add_toc_field(document)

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
    stamp_office_metadata(output_path, "docx", author=author)

    return {
        "path": str(output_path),
        "size_bytes": output_path.stat().st_size,
        "sections": len(spec["sections"]),
        "figures": counters["figure"],
        "tables": counters["table"],
        "listings": counters["listing"],
    }


# ----------------------------------------------------------------------
# Metadata stamping
# ----------------------------------------------------------------------


def _replace_element(xml: str, tag: str, value: str, attrs: str = "") -> str:
    escaped = re.escape(tag)
    selfclose = re.compile(rf"<({escaped}(?:\s[^>]*?)?)\s*/>")

    if selfclose.search(xml):
        return selfclose.sub(
            lambda match: f"<{match.group(1)}>{value}</{tag}>",
            xml,
            count=1,
        )

    pattern = re.compile(
        rf"(<{escaped}(?:\s[^>]*?)?(?<!/)>).*?(</{escaped}>)",
        re.DOTALL,
    )

    if pattern.search(xml):
        return pattern.sub(
            lambda match: match.group(1) + value + match.group(2),
            xml,
            count=1,
        )

    close_root = xml.rfind("</")

    if close_root == -1:
        return xml

    element = f"<{tag}{attrs}>{value}</{tag}>"

    return xml[:close_root] + element + xml[close_root:]


def stamp_office_metadata(
    path: Path,
    kind: str | None = None,
    author: str = AUTHOR,
) -> Path:
    """Set core author/last modified by and the OOXML Application name.

    ``docx`` gets Microsoft Office Word and ``xlsx`` gets Microsoft Office
    Excel. Other files are left alone.
    """

    path = Path(path)

    if not path.is_file():
        return path

    suffix = path.suffix.lower()
    application = APPLICATION_TYPES.get(suffix)

    if application is None:
        return path

    try:
        with zipfile.ZipFile(path) as archive:
            members = {
                info.filename: archive.read(info)
                for info in archive.infolist()
                if not info.is_dir()
            }
    except (OSError, zipfile.BadZipFile):
        return path

    core_name = "docProps/core.xml"
    app_name = "docProps/app.xml"

    core = members.get(core_name, b"").decode("utf-8")

    if not core:
        return path

    core = _replace_element(core, "dc:creator", author)
    core = _replace_element(core, "cp:lastModifiedBy", author)
    members[core_name] = core.encode("utf-8")

    app = members.get(app_name, b"").decode("utf-8")

    if not app:
        app = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Properties xmlns="http://schemas.openxmlformats.org/'
            'officeDocument/2006/extended-properties">'
            f"<Application>{application}</Application>"
            "</Properties>"
        )
    else:
        app = _replace_element(app, "Application", application)

    members[app_name] = app.encode("utf-8")

    content_types = members.get("[Content_Types].xml", b"").decode("utf-8")

    if content_types and 'PartName="/docProps/app.xml"' not in content_types:
        override = (
            '<Override PartName="/docProps/app.xml" '
            f'ContentType="{EXTENDED_PROPERTIES_TYPE}"/>'
        )
        content_types = content_types.replace(
            "</Types>",
            override + "</Types>",
            1,
        )
        members["[Content_Types].xml"] = content_types.encode("utf-8")

    rels = members.get("_rels/.rels", b"").decode("utf-8")

    if rels and "docProps/app.xml" not in rels:
        max_id = max(
            (int(value) for value in re.findall(r'Id="rId(\d+)"', rels)),
            default=0,
        )
        relationship = (
            f'<Relationship Id="rId{max_id + 1}" '
            f'Type="{EXTENDED_PROPERTIES_REL}" '
            'Target="docProps/app.xml"/>'
        )
        rels = rels.replace(
            "</Relationships>",
            relationship + "</Relationships>",
            1,
        )
        members["_rels/.rels"] = rels.encode("utf-8")

    _enable_update_fields(members)

    temporary = path.with_name(path.name + ".stamped")

    with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as archive:
        for name in sorted(members):
            info = zipfile.ZipInfo(name, date_time=STABLE_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.create_system = 0
            info.external_attr = 0o600 << 16
            archive.writestr(info, members[name])

    temporary.replace(path)

    return path


def _enable_update_fields(members: dict[str, bytes]) -> None:
    """Ask Word to update the TOC field when the document opens."""

    settings_name = "word/settings.xml"

    if settings_name not in members:
        return

    settings = members[settings_name].decode("utf-8")

    if "updateFields" in settings:
        return

    element = '<w:updateFields w:val="true"/>'

    if "</w:settings>" in settings:
        settings = settings.replace(
            "</w:settings>",
            element + "</w:settings>",
            1,
        )
        members[settings_name] = settings.encode("utf-8")


def read_office_metadata(path: Path) -> dict[str, str]:
    """Read author, last modified by and Application from a DOCX/XLSX."""

    path = Path(path)

    result = {"author": "", "last_modified_by": "", "application": "", "path": str(path)}

    try:
        with zipfile.ZipFile(path) as archive:
            core = archive.read("docProps/core.xml").decode("utf-8")
            try:
                app = archive.read("docProps/app.xml").decode("utf-8")
            except KeyError:
                app = ""
    except (OSError, KeyError, zipfile.BadZipFile):
        return result

    creator = re.search(r"<dc:creator\b[^>]*>(.*?)</dc:creator>", core, re.S)
    modified = re.search(
        r"<cp:lastModifiedBy\b[^>]*>(.*?)</cp:lastModifiedBy>",
        core,
        re.S,
    )
    application = re.search(
        r"<Application\b[^>]*>(.*?)</Application>",
        app,
        re.S,
    )

    result["author"] = (creator.group(1) if creator else "").strip()
    result["last_modified_by"] = (modified.group(1) if modified else "").strip()
    result["application"] = (application.group(1) if application else "").strip()

    return result


# ----------------------------------------------------------------------
# Checks
# ----------------------------------------------------------------------


def _document_lines(path: Path) -> list[str]:
    document = Document(path)

    return [
        docbuild.clean_text(paragraph.text).strip()
        for paragraph in document.paragraphs
        if paragraph.text.strip()
    ]


def _check_spec_match(
    spec: dict[str, Any],
    path: Path,
    inner_spec: dict[str, Any] | None,
) -> list[str]:
    if inner_spec is not None:
        report = build_registry().get("report")
        checked = report.run(
            "check",
            {"spec": inner_spec, "path": str(path)},
        )

        return list(checked.data.get("failures", [])) if not checked.success else []

    output = str(spec.get("output") or "")

    if not path.is_file() or path.stat().st_size == 0:
        return [f"output is missing or empty: {path.name}"]

    if output and Path(output).name != path.name:
        return [f"output name does not match the spec: {Path(output).name}"]

    if path.suffix.lower() == ".docx":
        try:
            Document(path)
        except Exception as exc:
            return [f"output is not a readable DOCX: {exc}"]

    return []


def _check_required_sections(
    recipe_sections: list[str],
    inner_spec: dict[str, Any] | None,
    lines: list[str],
) -> list[str]:
    expected = list(recipe_sections)

    if inner_spec is not None:
        for section in inner_spec.get("sections", []):
            heading = str(section.get("heading") or "").strip()

            if heading and heading not in expected:
                expected.append(heading)

    if not expected:
        return []

    problems: list[str] = []
    position = 0

    for heading in expected:
        try:
            found = lines.index(heading, position)
        except ValueError:
            problems.append(f"missing section: {heading}")
            continue

        position = found + 1

    return problems


def _check_caption_numbering(lines: list[str]) -> list[str]:
    problems: list[str] = []

    for kind, (label, _) in docbuild.CAPTION_LABELS.items():
        numbers: list[int] = []

        for line in lines:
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
            problems.append(
                f"{label.lower()} captions are out of order: {numbers}"
            )

    return problems


def _check_metadata(path: Path) -> list[str]:
    expected = APPLICATION_TYPES.get(path.suffix.lower())

    if expected is None:
        return []

    metadata = read_office_metadata(path)
    problems: list[str] = []

    if metadata["author"] != AUTHOR:
        problems.append(
            f"author is '{metadata['author'] or '(empty)'}', expected '{AUTHOR}'"
        )

    if metadata["last_modified_by"] != AUTHOR:
        problems.append(
            "last modified by is "
            f"'{metadata['last_modified_by'] or '(empty)'}', "
            f"expected '{AUTHOR}'"
        )

    if metadata["application"] != expected:
        problems.append(
            f"application is '{metadata['application'] or '(empty)'}', "
            f"expected '{expected}'"
        )

    return problems


def _check_layout(path: Path, toc_required: bool) -> list[str]:
    if path.suffix.lower() != ".docx":
        return []

    try:
        document = Document(path)
    except Exception as exc:
        return [f"cannot read the DOCX layout: {exc}"]

    problems: list[str] = []
    normal = document.styles["Normal"]

    if normal.font.name != "Times New Roman":
        problems.append(
            f"body font is '{normal.font.name}', expected 'Times New Roman'"
        )

    if normal.font.size is None or abs(normal.font.size.pt - 14.0) > 0.1:
        size = normal.font.size.pt if normal.font.size else None
        problems.append(f"body font size is {size}, expected 14 pt")

    if normal.paragraph_format.line_spacing != 1.5:
        problems.append(
            "line spacing is "
            f"{normal.paragraph_format.line_spacing}, expected 1.5"
        )

    section = document.sections[0]
    margins = (
        ("left", 3.0),
        ("right", 1.5),
        ("top", 2.0),
        ("bottom", 2.0),
    )

    for name, expected_cm in margins:
        actual = getattr(section, f"{name}_margin")
        actual_cm = actual.cm if actual is not None else None

        if actual_cm is None or abs(actual_cm - expected_cm) > 0.05:
            problems.append(
                f"{name} margin is {actual_cm}, expected {expected_cm} cm"
            )

    footer_xml = section.footer._element.xml

    if "PAGE" not in footer_xml:
        problems.append("page number field is missing from the footer")

    if toc_required:
        body_xml = document.element.body.xml

        if "TOC \\o" not in body_xml and "TOC \\\\o" not in body_xml:
            problems.append("table of contents field is missing")

    return problems


def _check_evidence(
    spec: dict[str, Any],
    path: Path,
    lines: list[str],
    evidence: dict[str, Any] | None,
) -> list[str]:
    from agent.report_pipeline import (
        _has_compile_evidence,
        _has_console_evidence,
    )

    evidence = evidence or {}
    problems: list[str] = []

    if not path.is_file() or path.stat().st_size == 0:
        problems.append("output file is missing or empty")

    for item in evidence.get("files", []) or []:
        raw = item.get("path") if isinstance(item, dict) else item

        if raw and not Path(str(raw)).is_file():
            problems.append(f"evidence file is missing: {raw}")

    if not lines and path.suffix.lower() == ".docx":
        return problems + ["document has no text"]

    text = "\n".join(lines)

    if evidence.get("compile") or evidence.get("console"):
        if not _has_compile_evidence(text, evidence):
            problems.append(
                "the report does not state the real compile exit code"
            )

        if not _has_console_evidence(text, evidence):
            problems.append(
                "the report drops real console output or lacks an "
                "encoding-error marker for a garbled console"
            )

    extracts = str(evidence.get("extracts") or "")

    if extracts:
        from agent.field_writer import grounding_problems

        for name, value in (spec.get("text_fields") or {}).items():
            text_value = " ".join(str(value or "").split())

            if not text_value:
                continue

            for problem in grounding_problems(text_value, extracts, 10_000):
                if problem.startswith("number ") or problem.startswith("quoted "):
                    problems.append(f"field '{name}': {problem}")

    return problems


def check_document(
    recipe: Any,
    spec: dict[str, Any],
    path: Path,
    inner_spec: dict[str, Any] | None = None,
    evidence: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Run the recipe's checks on a finished file."""

    path = Path(path)
    lines = _document_lines(path) if path.suffix.lower() == ".docx" and path.is_file() else []

    results: list[dict[str, Any]] = []

    for check in recipe.checks:
        if check == "spec_match":
            messages = _check_spec_match(spec, path, inner_spec)
        elif check == "required_sections":
            messages = _check_required_sections(
                list(getattr(recipe, "required_sections", []) or []),
                inner_spec,
                lines,
            )
        elif check == "caption_numbering":
            messages = _check_caption_numbering(lines)
        elif check == "metadata":
            messages = _check_metadata(path)
        elif check == "layout":
            toc_required = inner_spec is not None or bool(spec.get("toc"))
            messages = _check_layout(path, toc_required)
        elif check == "evidence":
            messages = _check_evidence(spec, path, lines, evidence)
        else:
            messages = [f"unknown check in recipe: {check}"]

        results.append(
            {"name": check, "ok": not messages, "messages": messages}
        )

    failures = [
        f"{item['name']}: {message}"
        for item in results
        if not item["ok"]
        for message in item["messages"]
    ]

    return {
        "ok": not failures,
        "checks": results,
        "failures": failures,
    }
