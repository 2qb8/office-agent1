"""Render Word elements with real formatting.

The word tool and the report tool both build documents through this module,
so a caption is numbered the same way wherever it comes from and a code
listing is always monospace. Formatting is data: a caller asks for a font, a
size, an alignment or a caption and gets exactly that.

Element types:

    heading      text, level, and optionally size/bold/align/font
    paragraph    text, and optionally bold/italic/size/font/align/indent_cm
    page_break
    bullet_list  items
    numbered_list items
    table        headers, rows, optional caption (numbered above the table)
    code         lines or text, optional caption (numbered above the code)
    console      text, optional command and caption (a real program's output)
    caption      kind (figure/table/listing) and text, numbered by the tool
    image        path, optional width_cm and caption (numbered below)

Captions number themselves: «Рисунок 1. …», «Таблица 1 — …»,
«Листинг 1 — …». The counters are read back from the document, so appending
to a finished file continues the numbering instead of starting again.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from tools.tabular import format_cell

ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

CAPTION_LABELS = {
    "figure": ("Рисунок", "."),
    "table": ("Таблица", " —"),
    "listing": ("Листинг", " —"),
}

# A PDF often carries form feeds and other control bytes. Word refuses
# them, so they are dropped before any text reaches the document.
CONTROL_CHARACTERS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

CODE_FONT = "Consolas"
CODE_SIZE = 9
CAPTION_SIZE = 11

# A Russian lab report: Times New Roman 14, one and a half spacing, a 1.25 cm
# first-line indent, justified, GOST margins, page numbers at the bottom.
REPORT_PRESET = {
    "font": "Times New Roman",
    "size": 14,
    "line_spacing": 1.5,
    "first_line_indent_cm": 1.25,
    "align": "justify",
    "page_width_cm": 21.0,
    "page_height_cm": 29.7,
    "margins_cm": {
        "left": 3.0,
        "right": 1.5,
        "top": 2.0,
        "bottom": 2.0,
    },
    "page_numbers": True,
}


def clean_text(value: Any) -> str:
    """Text Word can hold: no control bytes, no NULLs."""

    return CONTROL_CHARACTERS.sub("", str(value))


def _set_rfonts(rpr, name: str) -> None:
    """Point every script at one font, Cyrillic included."""

    if rpr is None:
        return

    fonts = rpr.find(qn("w:rFonts"))

    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)

    for attribute in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(attribute), name)


def apply_preset(document: Document, preset: Any = None) -> dict[str, Any]:
    """Apply the report layout: page, margins, body font, page numbers."""

    values = dict(REPORT_PRESET)

    if isinstance(preset, dict):
        for key, value in preset.items():
            if key == "margins_cm" and isinstance(value, dict):
                values["margins_cm"] = {**values["margins_cm"], **value}
            elif value is not None:
                values[key] = value

    normal = document.styles["Normal"]
    normal.font.name = str(values["font"])
    normal.font.size = Pt(float(values["size"]))
    _set_rfonts(normal.element.get_or_add_rPr(), str(values["font"]))

    paragraph_format = normal.paragraph_format
    paragraph_format.line_spacing = float(values["line_spacing"])
    paragraph_format.first_line_indent = Cm(
        float(values["first_line_indent_cm"])
    )
    paragraph_format.alignment = ALIGNMENTS.get(
        str(values["align"]).lower(),
        WD_ALIGN_PARAGRAPH.JUSTIFY,
    )

    section = document.sections[0]
    section.page_width = Cm(float(values["page_width_cm"]))
    section.page_height = Cm(float(values["page_height_cm"]))

    margins = values["margins_cm"]
    section.left_margin = Cm(float(margins["left"]))
    section.right_margin = Cm(float(margins["right"]))
    section.top_margin = Cm(float(margins["top"]))
    section.bottom_margin = Cm(float(margins["bottom"]))

    if values.get("page_numbers"):
        add_page_number_footer(document)

    return values


def add_page_number_footer(document: Document) -> None:
    """A centered PAGE field in the footer."""

    footer = document.sections[0].footer
    paragraph = (
        footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    )
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = "PAGE"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    run._r.append(begin)
    run._r.append(instruction)
    run._r.append(end)


def count_captions(document: Document) -> dict[str, int]:
    """How many captions of each kind the document already has."""

    counts = {kind: 0 for kind in CAPTION_LABELS}

    for paragraph in document.paragraphs:
        text = paragraph.text.strip()

        for kind, (label, _) in CAPTION_LABELS.items():
            if text.startswith(label + " "):
                counts[kind] += 1

    return counts


def caption_line(kind: str, number: int, text: Any) -> str:
    """«Рисунок 1. Подпись», «Таблица 1 — Подпись»."""

    label, separator = CAPTION_LABELS.get(kind, CAPTION_LABELS["figure"])
    body = clean_text(text or "").strip()

    if not body:
        return f"{label} {number}"

    return f"{label} {number}{separator} {body}"


def add_caption(
    document: Document,
    kind: str,
    text: Any,
    counters: dict[str, int],
    keep_with_next: bool = False,
):
    """Number and write one caption; returns the paragraph."""

    if kind not in CAPTION_LABELS:
        raise ValueError(
            "Caption kind must be one of: "
            + ", ".join(sorted(CAPTION_LABELS))
        )

    counters[kind] = counters.get(kind, 0) + 1

    paragraph = document.add_paragraph()
    run = paragraph.add_run(caption_line(kind, counters[kind], text))
    run.font.size = Pt(CAPTION_SIZE)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    paragraph_format = paragraph.paragraph_format
    paragraph_format.first_line_indent = Cm(0)
    paragraph_format.space_before = Pt(6)
    paragraph_format.space_after = Pt(6)
    paragraph_format.keep_with_next = bool(keep_with_next)

    return paragraph


def code_style(document: Document):
    """A monospace paragraph style: no indent, single spacing, kept whole."""

    try:
        return document.styles["Code"]
    except KeyError:
        pass

    style = document.styles.add_style("Code", WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = document.styles["Normal"]
    style.font.name = CODE_FONT
    style.font.size = Pt(CODE_SIZE)
    _set_rfonts(style.element.get_or_add_rPr(), CODE_FONT)

    paragraph_format = style.paragraph_format
    paragraph_format.first_line_indent = Cm(0)
    paragraph_format.left_indent = Cm(0)
    paragraph_format.line_spacing = 1.0
    paragraph_format.space_before = Pt(0)
    paragraph_format.space_after = Pt(0)
    paragraph_format.keep_together = True

    return style


def add_code(
    document: Document,
    element: dict[str, Any],
    counters: dict[str, int],
) -> None:
    """A listing: one paragraph per line, monospace, optional caption."""

    lines = element.get("lines")

    if lines is None:
        text = element.get("text")

        if text is None and element.get("path"):
            source = Path(str(element["path"])).resolve()

            if not source.is_file():
                raise ValueError(f"Code file not found: {source}")

            text = source.read_text(encoding="utf-8")

        lines = str(text or "").splitlines()

    if not isinstance(lines, list):
        raise ValueError("'code' requires 'lines', 'text' or 'path'.")

    lines = [clean_text(line) for line in lines]

    if not lines:
        raise ValueError("'code' requires at least one line.")

    caption = element.get("caption")

    if caption:
        add_caption(
            document,
            "listing",
            caption,
            counters,
            keep_with_next=True,
        )

    style = code_style(document)

    for line in lines:
        paragraph = document.add_paragraph(style=style)
        paragraph.add_run(line if line.strip() else " ")


def add_console(
    document: Document,
    element: dict[str, Any],
    counters: dict[str, int],
) -> None:
    """A program's real output, as a listing with the command in the caption."""

    caption = element.get("caption") or "Вывод программы"
    command = element.get("command")

    if command:
        caption = f"{caption} (команда: {command})"

    add_code(document, {**element, "caption": caption}, counters)


def add_image(
    document: Document,
    element: dict[str, Any],
    counters: dict[str, int],
) -> None:
    """A picture, centered, with an optional numbered caption below it."""

    raw_path = element.get("path") or element.get("image_path")

    if not raw_path:
        raise ValueError("'image' requires 'path'.")

    image_path = Path(str(raw_path)).resolve()

    if not image_path.is_file():
        raise ValueError(f"Image not found: {image_path}")

    width = element.get("width_cm")

    if width is not None:
        document.add_picture(str(image_path), width=Cm(float(width)))
    else:
        document.add_picture(str(image_path))

    document.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    caption = element.get("caption")

    if caption:
        add_caption(document, "figure", caption, counters)


def add_table(
    document: Document,
    element: dict[str, Any],
    counters: dict[str, int],
) -> None:
    """A grid table, with an optional numbered caption above it."""

    headers = element.get("headers", [])
    rows = element.get("rows", [])

    if not headers:
        raise ValueError("Table requires a non-empty 'headers' list.")

    if element.get("caption"):
        add_caption(
            document,
            "table",
            element["caption"],
            counters,
            keep_with_next=True,
        )

    header_cells = [clean_text(format_cell(header)) for header in headers]

    table = document.add_table(rows=1, cols=len(header_cells))
    table.style = "Table Grid"

    for index, header in enumerate(header_cells):
        cell = table.rows[0].cells[index]
        cell.text = header

        if element.get("bold_header"):
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True

    for row in rows:

        if not isinstance(row, (list, tuple)):
            raise ValueError("Each table row must be a list.")

        if len(row) != len(header_cells):
            raise ValueError(
                "Table row length does not match header count: "
                f"{len(row)} values for {len(header_cells)} headers."
            )

        cells = table.add_row().cells

        for index, value in enumerate(row):
            cells[index].text = clean_text(format_cell(value))


def add_paragraph(document: Document, element: dict[str, Any]) -> None:
    """A paragraph, plain unless formatting was asked for."""

    text = clean_text(element.get("text", ""))
    paragraph = document.add_paragraph()
    run = paragraph.add_run(text)

    if element.get("bold"):
        run.bold = True

    if element.get("italic"):
        run.italic = True

    if element.get("size") is not None:
        run.font.size = Pt(float(element["size"]))

    font = element.get("font")

    if font:
        run.font.name = str(font)
        _set_rfonts(run._element.get_or_add_rPr(), str(font))

    align = element.get("align")

    if align:
        paragraph.alignment = ALIGNMENTS.get(
            str(align).lower(),
            WD_ALIGN_PARAGRAPH.LEFT,
        )

    paragraph_format = paragraph.paragraph_format

    if element.get("indent_cm") is not None:
        paragraph_format.first_line_indent = Cm(
            float(element["indent_cm"])
        )

    if element.get("space_after") is not None:
        paragraph_format.space_after = Pt(float(element["space_after"]))

    if element.get("keep_with_next"):
        paragraph_format.keep_with_next = True


def add_heading(document: Document, element: dict[str, Any]) -> None:
    """A heading: the Word style, or a formatted paragraph when asked."""

    text = clean_text(element.get("text", ""))
    level = int(element.get("level", 1))

    styled = any(
        element.get(key) is not None
        for key in ("size", "bold", "align", "font")
    )

    if not styled:
        document.add_heading(text, level=level)
        return

    paragraph = document.add_paragraph()
    run = paragraph.add_run(text)
    run.bold = bool(element.get("bold", True))

    if element.get("size") is not None:
        run.font.size = Pt(float(element["size"]))

    font = element.get("font")

    if font:
        run.font.name = str(font)
        _set_rfonts(run._element.get_or_add_rPr(), str(font))

    paragraph.alignment = ALIGNMENTS.get(
        str(element.get("align", "left")).lower(),
        WD_ALIGN_PARAGRAPH.LEFT,
    )
    paragraph.paragraph_format.keep_with_next = True


def add_element(
    document: Document,
    element: dict[str, Any],
    counters: dict[str, int] | None = None,
) -> None:
    """Render one element into an open document."""

    if not isinstance(element, dict):
        raise ValueError("Each Word element must be an object.")

    if counters is None:
        counters = count_captions(document)

    element_type = element.get("type")

    if element_type == "heading":
        add_heading(document, element)
        return

    if element_type == "paragraph":
        add_paragraph(document, element)
        return

    if element_type == "page_break":
        document.add_page_break()
        return

    if element_type in {"bullet_list", "numbered_list"}:
        items = element.get("items", [])

        if not isinstance(items, list):
            raise ValueError(
                f"'{element_type}' requires an 'items' list."
            )

        style = (
            "List Bullet"
            if element_type == "bullet_list"
            else "List Number"
        )

        for item in items:
            document.add_paragraph(clean_text(item), style=style)

        return

    if element_type == "table":
        add_table(document, element, counters)
        return

    if element_type == "code":
        add_code(document, element, counters)
        return

    if element_type == "console":
        add_console(document, element, counters)
        return

    if element_type == "caption":
        add_caption(
            document,
            str(element.get("kind", "figure")),
            element.get("text", ""),
            counters,
        )
        return

    if element_type == "image":
        add_image(document, element, counters)
        return

    raise ValueError(f"Unknown Word element type: {element_type}")
