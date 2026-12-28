"""The local report engine: spec in, formatted and checked DOCX out.

It reuses the deterministic renderer in :mod:`agent.docbuild` and the report
check in :mod:`tools.report`, and adds the pieces a finished academic DOCX
needs: a table of contents field, page numbers, metadata stamping with the
author ``sandseed`` and the Office application name, and checks for the
required sections, caption numbering, layout and real-run evidence.
"""

from __future__ import annotations

import csv
import re
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.shared import Cm, Pt
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from agent import docbuild
from agent.deterministic import (
    STABLE_DATE,
    save_document,
    save_workbook,
)
from agent.metadata import pin_default_dates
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
# DOCX edit and format builder
# ----------------------------------------------------------------------


def _job_path(
    job: Path,
    raw: Any,
    label: str,
    under: str | None = None,
) -> Path:
    """Resolve a spec path inside the job folder; reject anything outside."""

    job = Path(job).resolve()

    if not isinstance(raw, (str, Path)) or not str(raw).strip():
        raise ValueError(f"{label} path is missing")

    target = (job / str(raw)).resolve()

    try:
        relative = target.relative_to(job)
    except ValueError:
        raise ValueError(
            f"{label} path must stay inside the job folder: {raw}"
        ) from None

    if under is not None and (
        not relative.parts or relative.parts[0] != under
    ):
        raise ValueError(f"{label} path must be under {under}/: {raw}")

    return target


def _docx_containers(document: Document):
    """The body plus each distinct header and footer part."""

    yield document
    seen: set[int] = set()

    for section in document.sections:
        for part in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            key = id(part._element)

            if key in seen:
                continue

            seen.add(key)
            yield part


def _apply_docx_replacements(
    document: Document,
    replacements: dict[str, Any],
) -> dict[str, int]:
    from tools.word import iter_paragraphs, replace_in_paragraph

    mapping = {str(key): str(value) for key, value in replacements.items()}
    counts = {key: 0 for key in mapping}

    for container in _docx_containers(document):
        for paragraph in iter_paragraphs(container):
            replace_in_paragraph(paragraph, mapping, counts)

    missing = [key for key, count in counts.items() if count == 0]

    if missing:
        raise ValueError(
            "replacement text was not found in the document: "
            + ", ".join(repr(item) for item in missing)
        )

    return counts


def _apply_docx_formatting(
    document: Document,
    formatting: dict[str, Any],
) -> None:
    from tools.word import iter_paragraphs

    if not formatting:
        return

    normal = document.styles["Normal"]
    alignment = None
    alignment_name = formatting.get("alignment")

    if alignment_name is not None:
        key = str(alignment_name).lower()

        if key not in docbuild.ALIGNMENTS:
            raise ValueError(f"unknown alignment: {alignment_name}")

        alignment = docbuild.ALIGNMENTS[key]
        normal.paragraph_format.alignment = alignment

    font_name = None

    if "font" in formatting:
        font_name = str(formatting["font"])
        normal.font.name = font_name
        docbuild._set_rfonts(normal.element.get_or_add_rPr(), font_name)

    if "size" in formatting:
        normal.font.size = Pt(float(formatting["size"]))

    if "line_spacing" in formatting:
        normal.paragraph_format.line_spacing = float(
            formatting["line_spacing"]
        )

    margins = formatting.get("margins_cm")

    if isinstance(margins, dict):
        for section in document.sections:
            for side in ("left", "right", "top", "bottom"):
                if side in margins:
                    setattr(
                        section,
                        f"{side}_margin",
                        Cm(float(margins[side])),
                    )

    if alignment is not None:
        for paragraph in document.paragraphs:
            paragraph.alignment = alignment

    if font_name is not None or "size" in formatting:
        for container in _docx_containers(document):
            for paragraph in iter_paragraphs(container):
                for run in paragraph.runs:
                    if font_name is not None:
                        run.font.name = font_name
                        docbuild._set_rfonts(
                            run._element.get_or_add_rPr(),
                            font_name,
                        )

                    if "size" in formatting:
                        run.font.size = Pt(float(formatting["size"]))


def _apply_docx_header_footer(
    document: Document,
    header: dict[str, Any],
) -> None:
    if not header:
        return

    if not document.sections:
        raise ValueError("document has no section for header edits")

    section = document.sections[0]

    if "text" in header:
        part = section.header
        paragraph = (
            part.paragraphs[0] if part.paragraphs else part.add_paragraph()
        )
        paragraph.text = str(header["text"])

    if "footer" in header:
        part = section.footer
        paragraph = (
            part.paragraphs[0] if part.paragraphs else part.add_paragraph()
        )
        paragraph.text = str(header["footer"])

    if header.get("page_numbers"):
        if "PAGE" not in section.footer._element.xml:
            docbuild.add_page_number_footer(document)


def _apply_docx_table_edits(
    document: Document,
    edits: list[dict[str, Any]],
) -> None:
    for edit in edits:
        action = str(edit.get("action") or "")

        if action == "add":
            continue

        table_index = int(edit.get("table") or 0)

        if table_index < 1 or table_index > len(document.tables):
            raise ValueError(f"table index {table_index} is out of range")

        table = document.tables[table_index - 1]
        row = int(edit.get("row") or 0)
        column = int(edit.get("column") or 0)

        if action == "set_cell":
            if row < 1 or row > len(table.rows):
                raise ValueError(
                    f"table {table_index}: row {row} is out of range"
                )

            if column < 1 or column > len(table.columns):
                raise ValueError(
                    f"table {table_index}: column {column} is out of range"
                )

            table.rows[row - 1].cells[column - 1].text = str(
                edit.get("text", "")
            )
        elif action == "append_row":
            values = [str(value) for value in (edit.get("values") or [])]

            if len(values) != len(table.columns):
                raise ValueError(
                    f"table {table_index}: append_row needs "
                    f"{len(table.columns)} value(s), got {len(values)}"
                )

            cells = table.add_row().cells

            for index, value in enumerate(values):
                cells[index].text = value
        else:
            raise ValueError(f"unknown table edit action: {action}")


def _apply_docx_added_tables(
    document: Document,
    edits: list[dict[str, Any]],
    counters: dict[str, int],
) -> None:
    for edit in edits:
        if str(edit.get("action") or "") != "add":
            continue

        headers = [str(item) for item in (edit.get("headers") or [])]

        if not headers:
            raise ValueError("add table edit needs a non-empty 'headers' list")

        rows = edit.get("rows") or []

        for row in rows:
            if not isinstance(row, (list, tuple)):
                raise ValueError("add table edit: each row must be a list")

            if len(row) != len(headers):
                raise ValueError(
                    "add table edit: row length does not match headers"
                )

        docbuild.add_table(
            document,
            {
                "headers": headers,
                "rows": rows,
                "caption": edit.get("caption"),
                "bold_header": edit.get("bold_header", True),
            },
            counters,
        )


def build_docx_edit(
    spec: dict[str, Any],
    job: Path,
    author: str = AUTHOR,
) -> dict[str, Any]:
    """Apply requested edits to a copy of the source DOCX in output/."""

    job = Path(job).resolve()
    source = _job_path(job, spec.get("source"), "source", under="inputs")

    if not source.is_file():
        raise ValueError(
            f"source document not found: {spec.get('source')}"
        )

    output = _job_path(job, spec.get("output"), "output", under="output")

    if source == output:
        raise ValueError("output must not replace the source document")

    document = Document(source)
    counters = docbuild.count_captions(document)
    source_paragraphs = [paragraph.text for paragraph in document.paragraphs]
    source_shapes = len(document.inline_shapes)
    tables = list(spec.get("tables") or [])

    applied = {
        "replacements": 0,
        "images": 0,
        "table_edits": len(tables),
        "toc": False,
    }

    replacements = spec.get("replacements") or {}

    if replacements:
        counts = _apply_docx_replacements(document, replacements)
        applied["replacements"] = sum(counts.values())

    _apply_docx_table_edits(document, tables)
    _apply_docx_formatting(document, spec.get("formatting") or {})
    _apply_docx_header_footer(document, spec.get("header") or {})

    images = list(spec.get("images") or [])

    for item in images:
        image_path = _job_path(
            job, item.get("path"), "image", under="inputs"
        )

        if not image_path.is_file():
            raise ValueError(f"image not found: {item.get('path')}")

        element: dict[str, Any] = {
            "path": str(image_path),
            "caption": item.get("caption"),
        }

        if item.get("width_inches") is not None:
            element["width_cm"] = float(item["width_inches"]) * 2.54

        docbuild.add_image(document, element, counters)

    applied["images"] = len(images)
    _apply_docx_added_tables(document, tables, counters)

    if spec.get("toc"):
        add_toc_field(document)
        applied["toc"] = True

    output.parent.mkdir(parents=True, exist_ok=True)
    save_document(document, output)
    stamp_office_metadata(output, author=author)

    return {
        "path": str(output),
        "size_bytes": output.stat().st_size,
        "source_paragraphs": source_paragraphs,
        "source_shapes": source_shapes,
        "applied": applied,
    }


# ----------------------------------------------------------------------
# XLSX data task builder
# ----------------------------------------------------------------------


HEADER_FILL = PatternFill(fill_type="solid", fgColor="D9EAF7")


def _coerce_csv_value(raw: str) -> Any:
    text = raw.strip()

    if not text:
        return ""

    if text.startswith("="):
        return text

    if re.fullmatch(r"[+-]?\d+", text):
        return int(text)

    if re.fullmatch(r"[+-]?(\d+\.\d*|\.\d+)", text):
        return float(text)

    return text


def _read_csv_rows(path: Path) -> list[list[Any]]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    rows: list[list[Any]] = []

    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle, delimiter=delimiter)

        for raw in reader:
            if not raw or all(str(cell).strip() == "" for cell in raw):
                continue

            rows.append([_coerce_csv_value(str(cell)) for cell in raw])

    return rows


def _sheet_has_data(worksheet: Any) -> bool:
    for row in worksheet.iter_rows():
        for cell in row:
            if cell.value is not None:
                return True

    return False


def _last_used_row(worksheet: Any) -> int:
    last = 0

    for row in worksheet.iter_rows():
        for cell in row:
            if cell.value is not None and cell.row > last:
                last = cell.row

    return last


def _style_header_row(
    worksheet: Any,
    row: int,
    columns: int,
    bold: bool,
) -> None:
    for column in range(1, columns + 1):
        cell = worksheet.cell(row=row, column=column)
        cell.font = Font(bold=bold)

        if bold:
            cell.fill = HEADER_FILL


def build_xlsx_task(
    spec: dict[str, Any],
    job: Path,
    author: str = AUTHOR,
) -> dict[str, Any]:
    """Build or edit a workbook from the spec, with real values and formulas."""

    job = Path(job).resolve()
    source = _job_path(job, spec.get("source"), "source", under="inputs")

    if not source.is_file():
        raise ValueError(f"source data file not found: {spec.get('source')}")

    output = _job_path(job, spec.get("output"), "output", under="output")

    if source == output:
        raise ValueError("output must not replace the source workbook")

    mode = str(spec.get("mode") or "build").lower()

    if mode not in {"build", "edit"}:
        raise ValueError(f"unknown workbook mode: {mode}")

    if mode == "edit":
        if source.suffix.lower() == ".xlsx":
            workbook = load_workbook(source)
        else:
            workbook = Workbook()
            workbook.remove(workbook.active)
            sheet_name = str(spec.get("source_sheet") or "Data")

            if len(sheet_name) > 31:
                raise ValueError(
                    f"source sheet name is too long: {sheet_name}"
                )

            worksheet = workbook.create_sheet(sheet_name)

            for row in _read_csv_rows(source):
                worksheet.append(row)
    else:
        workbook = Workbook()
        workbook.remove(workbook.active)

    for old, new in (spec.get("rename_sheets") or {}).items():
        old_name = str(old)
        new_name = str(new)

        if old_name not in workbook.sheetnames:
            raise ValueError(f"sheet to rename was not found: {old_name}")

        if new_name != old_name and new_name in workbook.sheetnames:
            raise ValueError(
                f"target sheet name already exists: {new_name}"
            )

        workbook[old_name].title = new_name

    definitions = list(spec.get("sheets") or [])

    if mode == "build" and not definitions:
        raise ValueError("build mode requires at least one sheet definition")

    expected_cells: dict[str, Any] = {}
    expected_headers: dict[str, dict[str, Any]] = {}
    expected_widths: dict[str, dict[str, float]] = {}
    rows_sample: list[list[Any]] = []
    row_count = 0
    column_count = 0

    for definition in definitions:
        name = str(definition.get("name") or "").strip()

        if not name:
            raise ValueError("sheet definition needs a name")

        if len(name) > 31:
            raise ValueError(f"sheet name is too long: {name}")

        action = str(
            definition.get("action")
            or (
                "update"
                if mode == "edit" and name in workbook.sheetnames
                else "create"
            )
        ).lower()

        if action not in {"create", "replace", "update"}:
            raise ValueError(f"unknown sheet action: {action}")

        if action == "update" and mode != "edit":
            raise ValueError(
                f"sheet '{name}': update is only valid in edit mode"
            )

        if action == "create":
            if name in workbook.sheetnames:
                raise ValueError(f"sheet already exists: {name}")

            worksheet = workbook.create_sheet(title=name)
        elif action == "replace":
            if name in workbook.sheetnames:
                index = workbook.sheetnames.index(name)
                workbook.remove(workbook[name])
                worksheet = workbook.create_sheet(title=name, index=index)
            else:
                worksheet = workbook.create_sheet(title=name)
        else:
            if name not in workbook.sheetnames:
                raise ValueError(f"sheet was not found: {name}")

            worksheet = workbook[name]

        has_data = _sheet_has_data(worksheet)
        headers = definition.get("headers")
        header_row_written = False
        rows_start = 1

        if isinstance(headers, list) and headers:
            if action != "update" or not has_data:
                for column, header in enumerate(headers, start=1):
                    worksheet.cell(
                        row=1, column=column, value=str(header)
                    )
                    expected_cells[
                        f"{name}!{get_column_letter(column)}1"
                    ] = str(header)

                header_row_written = True
                rows_start = 2
            else:
                rows_start = _last_used_row(worksheet) + 1
        else:
            rows_start = (
                1
                if action != "update"
                else _last_used_row(worksheet) + 1
            )

        bold = definition.get("header_bold")

        if header_row_written:
            bold_value = True if bold is None else bool(bold)
            _style_header_row(worksheet, 1, len(headers), bold_value)
            expected_headers[name] = {
                "row": 1,
                "columns": len(headers),
                "bold": bold_value,
            }
        elif "header_bold" in definition:
            bold_value = bool(bold)
            columns = max(worksheet.max_column, 1)
            _style_header_row(worksheet, 1, columns, bold_value)
            expected_headers[name] = {
                "row": 1,
                "columns": columns,
                "bold": bold_value,
            }

        rows = definition.get("rows")

        if isinstance(rows, list):
            for offset, row in enumerate(rows):
                if not isinstance(row, (list, tuple)):
                    raise ValueError(
                        f"sheet '{name}': each row must be a list"
                    )

                excel_row = rows_start + offset
                values = list(row)

                for column, value in enumerate(values, start=1):
                    worksheet.cell(
                        row=excel_row, column=column, value=value
                    )
                    expected_cells[
                        f"{name}!{get_column_letter(column)}{excel_row}"
                    ] = value

                rows_sample.append([name, *values])
                row_count += 1
                column_count = max(column_count, len(values))

        for entry in definition.get("cells") or []:
            coordinate = str(entry.get("cell") or "")

            if not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*", coordinate):
                raise ValueError(
                    f"sheet '{name}': bad cell address: {coordinate}"
                )

            value = entry.get("value")
            worksheet[coordinate] = value
            expected_cells[f"{name}!{coordinate}"] = value

        for column, width in (
            definition.get("column_widths") or {}
        ).items():
            letter = str(column).upper()

            if not re.fullmatch(r"[A-Z]{1,3}", letter):
                raise ValueError(
                    f"sheet '{name}': bad column letter: {letter}"
                )

            worksheet.column_dimensions[letter].width = float(width)
            expected_widths.setdefault(name, {})[letter] = float(width)

    if not workbook.sheetnames:
        raise ValueError("the workbook has no sheets")

    expected_sheets = list(workbook.sheetnames)
    pin_default_dates(workbook)
    output.parent.mkdir(parents=True, exist_ok=True)
    save_workbook(workbook, output)
    workbook.close()
    stamp_office_metadata(output, author=author)

    formula_count = sum(
        1
        for value in expected_cells.values()
        if isinstance(value, str) and value.startswith("=")
    )

    return {
        "path": str(output),
        "size_bytes": output.stat().st_size,
        "sheets": expected_sheets,
        "cells": expected_cells,
        "headers": expected_headers,
        "widths": expected_widths,
        "rows": rows_sample[:200],
        "row_count": row_count,
        "column_count": column_count,
        "formula_count": formula_count,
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

    if path.suffix.lower() == ".xlsx":
        try:
            workbook = load_workbook(path)
            workbook.close()
        except Exception as exc:
            return [f"output is not a readable XLSX: {exc}"]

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


# ----------------------------------------------------------------------
# DOCX edit checks
# ----------------------------------------------------------------------


def _docx_text_parts(document: Document) -> list[str]:
    texts = [paragraph.text for paragraph in document.paragraphs]

    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                texts.append(cell.text)

    for section in document.sections:
        for part in (section.header, section.footer):
            for paragraph in part.paragraphs:
                texts.append(paragraph.text)

    return texts


def _docx_caption_texts(document: Document) -> list[str]:
    labels = tuple(label for label, _ in docbuild.CAPTION_LABELS.values())

    return [
        paragraph.text.strip()
        for paragraph in document.paragraphs
        if paragraph.text.strip()
        and any(
            paragraph.text.strip().startswith(label + " ")
            for label in labels
        )
    ]


def _check_docx_edits(
    spec: dict[str, Any],
    path: Path,
    evidence: dict[str, Any] | None,
) -> list[str]:
    try:
        document = Document(path)
    except Exception as exc:
        return [f"cannot read the DOCX edits: {exc}"]

    problems: list[str] = []
    texts = _docx_text_parts(document)
    joined = "\n".join(texts)

    for old, new in (spec.get("replacements") or {}).items():
        old_text = str(old)
        new_text = str(new)

        if old_text and old_text != new_text and old_text not in new_text:
            if any(old_text in text for text in texts):
                problems.append(
                    f"replacement was not applied: '{old_text}' is still "
                    "in the document"
                )

        if new_text and new_text not in joined:
            problems.append(
                f"replacement result is missing: '{new_text}'"
            )

    header = spec.get("header") or {}

    if document.sections:
        section = document.sections[0]

        if "text" in header:
            header_text = "\n".join(
                paragraph.text for paragraph in section.header.paragraphs
            )

            if str(header["text"]) not in header_text:
                problems.append(
                    "header text is missing: " + str(header["text"])
                )

        if "footer" in header:
            footer_text = "\n".join(
                paragraph.text for paragraph in section.footer.paragraphs
            )

            if str(header["footer"]) not in footer_text:
                problems.append(
                    "footer text is missing: " + str(header["footer"])
                )

        if header.get("page_numbers"):
            if "PAGE" not in section.footer._element.xml:
                problems.append(
                    "page number field is missing from the footer"
                )
    elif header:
        problems.append("document has no section for header edits")

    images = list(spec.get("images") or [])
    info = (evidence or {}).get("document") or {}
    source_shapes = int(info.get("source_shapes") or 0)
    expected_shapes = source_shapes + len(images)

    if len(document.inline_shapes) < expected_shapes:
        problems.append(
            f"expected {expected_shapes} image(s), found "
            f"{len(document.inline_shapes)}"
        )

    captions = _docx_caption_texts(document)

    for item in images:
        caption = str(item.get("caption") or "").strip()

        if caption and not any(
            caption in line and line.startswith("Рисунок ")
            for line in captions
        ):
            problems.append(f"figure caption is missing: {caption}")

    appended: dict[int, list[list[str]]] = {}

    for index, edit in enumerate(spec.get("tables") or [], start=1):
        action = str(edit.get("action") or "")

        if action == "set_cell":
            table_index = int(edit.get("table") or 0)
            row = int(edit.get("row") or 0)
            column = int(edit.get("column") or 0)

            try:
                cell = document.tables[table_index - 1].rows[row - 1].cells[
                    column - 1
                ]
            except IndexError:
                problems.append(
                    f"table edit {index}: table {table_index} row {row} "
                    f"or column {column} is missing"
                )
                continue

            expected = str(edit.get("text", ""))

            if cell.text != expected:
                problems.append(
                    f"table {table_index} row {row} column {column} is "
                    f"'{cell.text}', expected '{expected}'"
                )
        elif action == "append_row":
            table_index = int(edit.get("table") or 0)
            appended.setdefault(table_index, []).append(
                [str(value) for value in (edit.get("values") or [])]
            )
        elif action == "add":
            headers = [str(item) for item in (edit.get("headers") or [])]
            rows = [
                [str(value) for value in row]
                for row in (edit.get("rows") or [])
            ]
            found = False

            for table in reversed(document.tables):
                actual_headers = (
                    [cell.text for cell in table.rows[0].cells]
                    if table.rows
                    else []
                )

                if actual_headers != headers:
                    continue

                actual_rows = [
                    [cell.text for cell in row.cells]
                    for row in table.rows[1:]
                ]

                if actual_rows == rows:
                    found = True
                    break

            if not found:
                problems.append(
                    "added table is missing or does not match: "
                    + ", ".join(headers)
                )

            caption = str(edit.get("caption") or "").strip()

            if caption and not any(
                caption in line and line.startswith("Таблица ")
                for line in captions
            ):
                problems.append(f"table caption is missing: {caption}")

    for table_index, rows in appended.items():
        if table_index < 1 or table_index > len(document.tables):
            problems.append(
                f"appended rows target missing table {table_index}"
            )
            continue

        table = document.tables[table_index - 1]

        if len(table.rows) < len(rows):
            problems.append(
                f"table {table_index} does not have the appended rows"
            )
            continue

        actual_rows = [
            [cell.text for cell in row.cells]
            for row in table.rows[-len(rows):]
        ]

        if actual_rows != rows:
            problems.append(
                f"table {table_index} appended rows do not match the spec"
            )

    if spec.get("toc"):
        body_xml = document.element.body.xml

        if "TOC \\o" not in body_xml and "TOC \\\\o" not in body_xml:
            problems.append("table of contents field is missing")

    return problems


def _check_docx_formatting(spec: dict[str, Any], path: Path) -> list[str]:
    formatting = spec.get("formatting") or {}

    if not formatting or path.suffix.lower() != ".docx":
        return []

    try:
        document = Document(path)
    except Exception as exc:
        return [f"cannot read the DOCX formatting: {exc}"]

    problems: list[str] = []
    normal = document.styles["Normal"]

    if "font" in formatting:
        expected = str(formatting["font"])

        if normal.font.name != expected:
            problems.append(
                f"body font is '{normal.font.name}', expected '{expected}'"
            )

        for paragraph in document.paragraphs:
            for run in paragraph.runs:
                if run.font.name is not None and run.font.name != expected:
                    problems.append(
                        f"a run uses font '{run.font.name}', "
                        f"expected '{expected}'"
                    )
                    break

            else:
                continue

            break

    if "size" in formatting:
        expected = float(formatting["size"])
        actual = normal.font.size.pt if normal.font.size is not None else None

        if actual is None or abs(actual - expected) > 0.1:
            problems.append(
                f"body font size is {actual}, expected {expected:g} pt"
            )

    if "line_spacing" in formatting:
        expected = float(formatting["line_spacing"])
        actual = normal.paragraph_format.line_spacing

        if actual is None or abs(float(actual) - expected) > 0.01:
            problems.append(
                f"line spacing is {actual}, expected {expected:g}"
            )

    if "alignment" in formatting:
        key = str(formatting["alignment"]).lower()
        expected_align = docbuild.ALIGNMENTS.get(key)
        labels = tuple(
            label for label, _ in docbuild.CAPTION_LABELS.values()
        )
        normal_align = normal.paragraph_format.alignment

        for paragraph in document.paragraphs:
            text = paragraph.text.strip()

            if not text or text == "Содержание":
                continue

            if any(text.startswith(label + " ") for label in labels):
                continue

            actual = (
                paragraph.alignment
                if paragraph.alignment is not None
                else normal_align
            )

            if expected_align is not None and actual != expected_align:
                problems.append(
                    f"paragraph alignment is {actual}, expected "
                    f"'{key}': {text[:40]}"
                )
                break

    margins = formatting.get("margins_cm") or {}

    if margins:
        section = document.sections[0]

        for side in ("left", "right", "top", "bottom"):
            if side not in margins:
                continue

            expected = float(margins[side])
            actual_attr = getattr(section, f"{side}_margin")
            actual = actual_attr.cm if actual_attr is not None else None

            if actual is None or abs(actual - expected) > 0.05:
                problems.append(
                    f"{side} margin is {actual}, expected {expected:g} cm"
                )

    return problems


def _check_docx_preservation(
    spec: dict[str, Any],
    path: Path,
    evidence: dict[str, Any] | None,
) -> list[str]:
    source_paragraphs = (
        ((evidence or {}).get("document") or {}).get("source_paragraphs")
    )

    if source_paragraphs is None:
        return ["source paragraph baseline is missing"]

    try:
        document = Document(path)
    except Exception as exc:
        return [f"cannot read the DOCX content: {exc}"]

    replacements = [
        (str(old), str(new))
        for old, new in (spec.get("replacements") or {}).items()
    ]
    expected: list[str] = []

    for text in source_paragraphs:
        value = str(text)

        for old, new in replacements:
            if old:
                value = value.replace(old, new)

        expected.append(value)

    actual = [paragraph.text for paragraph in document.paragraphs]

    if len(actual) < len(expected):
        return ["the output lost paragraphs from the source document"]

    for index, (want, got) in enumerate(
        zip(expected, actual), start=1
    ):
        if want != got:
            return [
                f"source paragraph {index} changed: expected "
                f"'{want[:60]}', found '{got[:60]}'"
            ]

    return []


# ----------------------------------------------------------------------
# XLSX data task checks
# ----------------------------------------------------------------------


def _load_xlsx_output(path: Path):
    try:
        return load_workbook(path, data_only=False), None
    except Exception as exc:
        return None, f"output is not a readable XLSX: {exc}"


def _cell_equal(actual: Any, expected: Any) -> bool:
    if isinstance(expected, bool):
        return isinstance(actual, bool) and actual == expected

    if isinstance(expected, (int, float)):
        return (
            isinstance(actual, (int, float))
            and not isinstance(actual, bool)
            and abs(float(actual) - float(expected)) < 1e-9
        )

    return actual == expected


def _expected_xlsx_cells(
    evidence: dict[str, Any] | None,
) -> dict[str, Any] | None:
    cells = ((evidence or {}).get("xlsx") or {}).get("cells")

    return cells if isinstance(cells, dict) else None


def _check_xlsx_sheets(
    spec: dict[str, Any],
    path: Path,
    evidence: dict[str, Any] | None,
) -> list[str]:
    workbook, error = _load_xlsx_output(path)

    if error:
        return [error]

    actual = list(workbook.sheetnames)
    info = (evidence or {}).get("xlsx") or {}
    problems: list[str] = []
    expected = info.get("sheets")

    if expected is not None:
        if actual != list(expected):
            problems.append(
                f"sheet names are {actual}, expected {list(expected)}"
            )
    else:
        definitions = spec.get("sheets") or []
        names = [str(item.get("name")) for item in definitions]
        mode = str(spec.get("mode") or "build").lower()

        if mode == "build":
            if actual != names:
                problems.append(
                    f"sheet names are {actual}, expected {names}"
                )
        else:
            for name in names:
                if name not in actual:
                    problems.append(f"sheet is missing: {name}")

    for definition in spec.get("sheets") or []:
        name = str(definition.get("name"))

        if name not in actual:
            problems.append(f"sheet is missing: {name}")

    for old, new in (spec.get("rename_sheets") or {}).items():
        old_name = str(old)
        new_name = str(new)

        if new_name not in actual:
            problems.append(f"renamed sheet is missing: {new_name}")
        elif old_name != new_name and old_name in actual:
            problems.append(
                f"old sheet name is still present: {old_name}"
            )

    workbook.close()

    return problems


def _check_xlsx_cells(
    spec: dict[str, Any],
    path: Path,
    evidence: dict[str, Any] | None,
) -> list[str]:
    workbook, error = _load_xlsx_output(path)

    if error:
        return [error]

    expected_cells = _expected_xlsx_cells(evidence)

    if expected_cells is None:
        workbook.close()
        return ["workbook cell baseline is missing"]

    problems: list[str] = []

    for key, expected in expected_cells.items():
        if "!" not in key:
            continue

        sheet_name, coordinate = key.split("!", 1)

        if sheet_name not in workbook.sheetnames:
            problems.append(f"sheet is missing for cell {key}")
            continue

        if isinstance(expected, str) and expected.startswith("="):
            continue

        actual = workbook[sheet_name][coordinate].value

        if not _cell_equal(actual, expected):
            problems.append(
                f"cell {key} is {actual!r}, expected {expected!r}"
            )

    workbook.close()

    return problems


def _check_xlsx_formulas(
    spec: dict[str, Any],
    path: Path,
    evidence: dict[str, Any] | None,
) -> list[str]:
    workbook, error = _load_xlsx_output(path)

    if error:
        return [error]

    expected_cells = _expected_xlsx_cells(evidence)

    if expected_cells is None:
        workbook.close()
        return ["workbook cell baseline is missing"]

    problems: list[str] = []

    for key, expected in expected_cells.items():
        if "!" not in key:
            continue

        sheet_name, coordinate = key.split("!", 1)

        if sheet_name not in workbook.sheetnames:
            continue

        cell = workbook[sheet_name][coordinate]
        actual = cell.value

        if isinstance(expected, str) and expected.startswith("="):
            if (
                cell.data_type != "f"
                or not isinstance(actual, str)
                or not actual.startswith("=")
            ):
                problems.append(
                    f"cell {key} must hold a real formula {expected!r}, "
                    f"found {actual!r}"
                )
            elif actual != expected:
                problems.append(
                    f"cell {key} formula is {actual!r}, "
                    f"expected {expected!r}"
                )
        elif cell.data_type == "f" or (
            isinstance(actual, str) and actual.startswith("=")
        ):
            problems.append(
                f"cell {key} is a formula, expected plain value "
                f"{expected!r}"
            )

    workbook.close()

    return problems


def _check_xlsx_formatting(
    spec: dict[str, Any],
    path: Path,
    evidence: dict[str, Any] | None,
) -> list[str]:
    workbook, error = _load_xlsx_output(path)

    if error:
        return [error]

    info = (evidence or {}).get("xlsx") or {}
    headers = info.get("headers") or {}
    widths = info.get("widths") or {}
    problems: list[str] = []

    for sheet_name, header in headers.items():
        if sheet_name not in workbook.sheetnames:
            continue

        worksheet = workbook[sheet_name]
        row = int(header.get("row") or 1)
        columns = int(header.get("columns") or 0)
        bold = bool(header.get("bold"))

        for column in range(1, columns + 1):
            cell = worksheet.cell(row=row, column=column)
            actual_bold = bool(cell.font.bold)

            if bold and not actual_bold:
                problems.append(
                    f"sheet '{sheet_name}' header cell "
                    f"{cell.coordinate} is not bold"
                )

            if not bold and actual_bold:
                problems.append(
                    f"sheet '{sheet_name}' header cell "
                    f"{cell.coordinate} should not be bold"
                )

            if bold and (
                cell.fill is None or cell.fill.fill_type != "solid"
            ):
                problems.append(
                    f"sheet '{sheet_name}' header cell "
                    f"{cell.coordinate} has no header fill"
                )

    for sheet_name, columns in widths.items():
        if sheet_name not in workbook.sheetnames:
            continue

        worksheet = workbook[sheet_name]

        for column, expected in columns.items():
            actual = worksheet.column_dimensions[column].width

            if actual is None or abs(float(actual) - float(expected)) > 0.1:
                problems.append(
                    f"sheet '{sheet_name}' column {column} width is "
                    f"{actual}, expected {float(expected):g}"
                )

    workbook.close()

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
        elif check == "edits":
            messages = _check_docx_edits(spec, path, evidence)
        elif check == "formatting":
            if path.suffix.lower() == ".xlsx":
                messages = _check_xlsx_formatting(spec, path, evidence)
            else:
                messages = _check_docx_formatting(spec, path)
        elif check == "preservation":
            messages = _check_docx_preservation(spec, path, evidence)
        elif check == "sheets":
            messages = _check_xlsx_sheets(spec, path, evidence)
        elif check == "cells":
            messages = _check_xlsx_cells(spec, path, evidence)
        elif check == "formulas":
            messages = _check_xlsx_formulas(spec, path, evidence)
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
