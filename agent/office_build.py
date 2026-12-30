"""Build Word (.docx) and Excel (.xlsx) deliverables with Python.

A plan step that names a .docx or .xlsx output is not typed or clicked on
the screen: a builder applies the step's ``values`` to the file directly.

Each value of such a step is one directive ``ключ: значение`` in Russian.
The text after the colon is copied unchanged into the file. Examples:

Word:
    заголовок 1: Введение
    заголовок 2: Название 1 пункта
    титул: МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ
    абзац: текст абзаца
    жирный: текст          курсив: текст
    выравнивание: по центру
    шрифт: Times New Roman
    размер: 14
    межстрочный интервал: 1.5
    поле слева: 3 см
    ориентация: альбомная
    разрыв страницы
    оглавление: да
    колонтитул: Ф.И.О. студента, № группы
    нижний колонтитул: текст
    номера страниц: да
    номер на титуле: нет
    список 1: пункт; пункт
    маркированный список: a; b
    таблица: a;b;c | d;e;f
    рисунок: имя.png
    подпись: текст
    источник: текст
    заполнить: Фамилия студента, № группы

Excel:
    лист: Типы данных
    ячейка A1: Текст
    число B2: 15
    формула B5: =СУММ(B2:B4)
    формат B2: денежный
    ширина A: 20
    объединить A1:C1
    границы A1:C5
    полужирный A1:C1
    курсив A1
    размер A1: 14
    шрифт A1: Arial
    перенос слов A1:C1
    выравнивание A1:C1: по центру
    заливка A1:C1: #FFFFCC
    диаграмма: гистограмма; данные B2:B6; категории A2:A6; заголовок Выручка
    верхний колонтитул: текст
    нижний колонтитул: текст

A value that is not a directive is still used: in Word it becomes a normal
paragraph; in Excel it is recorded as ignored. Values equal to an output
file name are skipped. A directive that cannot be applied is recorded in
``notes``, never dropped silently.
"""

from __future__ import annotations

import copy
import json
import re
from pathlib import Path
from typing import Any

DOCX_SUFFIXES = (".docx",)
XLSX_SUFFIXES = (".xlsx", ".xlsm")
OFFICE_SUFFIXES = DOCX_SUFFIXES + XLSX_SUFFIXES

ALIGN_WORDS = {
    "по центру": "center",
    "центр": "center",
    "по левому краю": "left",
    "слева": "left",
    "по правому краю": "right",
    "справа": "right",
    "по ширине": "justify",
}
VALIGN_WORDS = {
    "по вертикали по центру": "center",
    "по центру по вертикали": "center",
    "сверху": "top",
    "по верхнему краю": "top",
    "снизу": "bottom",
    "по нижнему краю": "bottom",
}
FORMAT_WORDS = {
    "денежный": "#,##0.00",
    "процент": "0.00%",
    "процентный": "0.00%",
    "дата": "DD.MM.YYYY",
    "целое": "0",
    "числовой": "0.00",
}
CHART_TYPES = {
    "гистограмма": "bar",
    "столбчатая": "bar",
    "линейчатая": "bar_h",
    "круговая": "pie",
    "график": "line",
    "с областями": "area",
    "кольцевая": "doughnut",
}
FILL_WORDS = ("фамилия", "группы", "фио")

KEY_RE = re.compile(r"^\s*([A-Za-zА-Яа-яЁё0-9 .]+?)\s*:\s*(.*)$", re.DOTALL)
RANGE_RE = re.compile(r"^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$")
COLS_RE = re.compile(r"^([A-Z]{1,3})(?::([A-Z]{1,3}))?$")
# Range directives carry a colon inside the address (A1:C1), so they are
# read from the whole string before the generic "key: value" split.
RANGE_OP_RE = re.compile(
    r"^\s*(?P<key>размер|шрифт|имя шрифта|цвет шрифта|заливка|границы|"
    r"объединить|полужирный|жирный|курсив|перенос слов|выравнивание)\s+"
    r"(?P<area>[A-Za-z]{1,3}\d{1,7}(?::[A-Za-z]{1,3}\d{1,7})?)"
    r"\s*(?::\s*(?P<body>.*))?$",
    re.IGNORECASE,
)
WIDTH_OP_RE = re.compile(
    r"^\s*ширина\s+(?P<area>[A-Za-z]{1,3}(?::[A-Za-z]{1,3})?)\s*:\s*(?P<body>.+)$",
    re.IGNORECASE,
)
HEIGHT_OP_RE = re.compile(
    r"^\s*высота\s+(?P<area>\d{1,5}(?::\d{1,5})?)\s*:\s*(?P<body>.+)$",
    re.IGNORECASE,
)
INSERT_COL_RE = re.compile(
    r"^\s*вставить\s+столбец\s*:?\s*перед\s+(?P<col>[A-Za-z]{1,3})\b",
    re.IGNORECASE,
)
INSERT_ROW_RE = re.compile(
    r"^\s*вставить\s+строку\s*:?\s*перед\s+(?P<row>\d{1,7})\b",
    re.IGNORECASE,
)
# A value that starts with something like "ключ:" and is not a known directive
# is a rejected directive, not Word paragraph text.
DIRECTIVE_HINT_RE = re.compile(r"^\s*[^\W\d_][\w .-]{0,40}\s*:", re.UNICODE)


def is_docx(name: str) -> bool:
    return Path(str(name)).suffix.lower() in DOCX_SUFFIXES


def is_xlsx(name: str) -> bool:
    return Path(str(name)).suffix.lower() in XLSX_SUFFIXES


def is_office(name: str) -> bool:
    return Path(str(name)).suffix.lower() in OFFICE_SUFFIXES


def _split_key(value: str) -> tuple[str, str] | None:
    match = KEY_RE.match(value or "")

    if not match:
        return None

    return " ".join(match.group(1).lower().split()), match.group(2).strip()


def _num_cm(text: str) -> float | None:
    match = re.search(r"(\d+(?:[.,]\d+)?)\s*(см|cm)?", text.lower())

    if not match:
        return None

    value = float(match.group(1).replace(",", "."))

    if match.group(2) is None and value > 20:
        # Points given without a unit.
        return round(value / 28.3465, 2)

    return value


def _num(text: str) -> float | None:
    match = re.search(r"-?\d+(?:[.,]\d+)?", str(text))

    if not match:
        return None

    return float(match.group(0).replace(",", "."))


def _items(text: str) -> list[str]:
    return [part.strip() for part in re.split(r"[;\n]", text) if part.strip()]


def _is_yes(text: str) -> bool:
    return text.strip().lower() in {"да", "yes", "true", "1", "есть"}


def _is_no(text: str) -> bool:
    return text.strip().lower() in {"нет", "no", "false", "0"}


# ----------------------------------------------------------------------
# Directive parsers (shared by the builder and the generated check)
# ----------------------------------------------------------------------


def parse_docx_value(value: str) -> dict[str, Any] | None:
    """One Word directive as a dict, or None when value is plain text."""

    bare = " ".join(str(value).split()).lower().rstrip(".")

    if bare in {"разрыв страницы", "разрыв: страницы", "разрыв: страница"}:
        return {"op": "page_break"}

    split = _split_key(value)

    if split is None:
        return None

    key, body = split

    match = re.fullmatch(r"заголовок\s+(\d)", key)

    if match:
        level = max(1, min(9, int(match.group(1))))
        return {"op": "heading", "level": level, "text": body} if body else None

    if key in {"титул", "титульная строка"}:
        return {"op": "title_line", "text": body} if body else None

    if key in {"абзац", "текст"}:
        return {"op": "paragraph", "text": body} if body else None

    if key == "жирный":
        return {"op": "bold", "text": body} if body else None

    if key == "курсив":
        return {"op": "italic", "text": body} if body else None

    if key in {"жирный курсив", "полужирный курсив"}:
        return {"op": "bold_italic", "text": body} if body else None

    if key in {"выравнивание", "выравнивание абзаца"}:
        word = ALIGN_WORDS.get(body.strip().lower())

        if word:
            return {"op": "align", "value": word}

        return None

    if key in {"шрифт", "имя шрифта"}:
        return {"op": "font", "name": body} if body else None

    if key in {"размер", "размер шрифта", "кегль"}:
        number = _num(body)

        return {"op": "size", "pt": number} if number else None

    if key in {"межстрочный интервал", "интервал"}:
        number = _num(body)

        return {"op": "spacing", "value": number} if number else None

    match = re.fullmatch(r"пол[ея]\s+(сверху|снизу|слева|справа)", key)

    if match:
        cm = _num_cm(body)

        if cm is None:
            return None

        side = {
            "сверху": "top",
            "снизу": "bottom",
            "слева": "left",
            "справа": "right",
        }[match.group(1)]
        return {"op": "margin", "side": side, "cm": cm}

    if key in {"поля", "поля страницы"}:
        cm = _num_cm(body)
        return {"op": "margins_all", "cm": cm} if cm is not None else None

    if key in {"ориентация", "ориентация страницы"}:
        low = body.strip().lower()

        if "альбом" in low or "landscape" in low:
            return {"op": "orientation", "value": "landscape"}

        if "книж" in low or "portrait" in low:
            return {"op": "orientation", "value": "portrait"}

        return None

    if key in {"разрыв страницы", "разрыв"} and (
        not body or "страниц" in body.lower()
    ):
        return {"op": "page_break"}

    if key in {"оглавление", "содержание", "автооглавление"}:
        return {"op": "toc"} if _is_yes(body) else None

    if key in {"колонтитул", "верхний колонтитул"}:
        return {"op": "header", "text": body} if body else None

    if key == "нижний колонтитул":
        return {"op": "footer", "text": body} if body else None

    if key in {"номера страниц", "нумерация страниц"}:
        return {"op": "page_numbers"} if _is_yes(body) else None

    if key in {"номер на титуле", "номер страницы на титуле"}:
        return {"op": "first_page_diff"} if _is_no(body) else None

    match = re.fullmatch(r"список\s+(\d)", key)

    if match:
        items = _items(body)

        if items:
            level = max(1, min(3, int(match.group(1))))
            return {"op": "list", "level": level, "items": items}

        return None

    if key in {"маркированный список", "список маркерами"}:
        items = _items(body)
        return {"op": "bullets", "items": items} if items else None

    if key in {"нумерованный список", "список"}:
        items = _items(body)
        return {"op": "numbered", "items": items} if items else None

    if key == "таблица":
        rows = [
            [cell.strip() for cell in row.split(";")]
            for row in body.split("|")
            if row.strip()
        ]
        return {"op": "table", "rows": rows} if rows else None

    if key in {"рисунок", "изображение", "картинка"}:
        return {"op": "image", "path": body} if body else None

    if key == "подпись":
        return {"op": "caption", "text": body} if body else None

    if key in {"источник", "литература"}:
        return {"op": "source", "text": body} if body else None

    if key in {"заполнить", "нужен человек"}:
        return {"op": "needs_fill", "text": body} if body else None

    return None


def parse_xlsx_value(value: str) -> dict[str, Any] | None:
    """One Excel directive as a dict, or None when value is plain text."""

    text = str(value).strip()
    match = INSERT_COL_RE.match(text)

    if match and not text[match.end():].strip(" ."):
        return {"op": "insert_cols", "col": match.group("col").upper()}

    match = INSERT_ROW_RE.match(text)

    if match and not text[match.end():].strip(" ."):
        return {"op": "insert_rows", "row": int(match.group("row"))}

    match = WIDTH_OP_RE.match(text)

    if match:
        number = _num(match.group("body"))
        cols = COLS_RE.match(match.group("area").upper())

        if number is not None and cols:
            return {
                "op": "width",
                "first": cols.group(1),
                "last": cols.group(2) or cols.group(1),
                "value": number,
            }

        return None

    match = HEIGHT_OP_RE.match(text)

    if match:
        number = _num(match.group("body"))
        bounds = match.group("area").split(":")

        if number is not None:
            return {
                "op": "row_height",
                "first": int(bounds[0]),
                "last": int(bounds[-1]),
                "value": number,
            }

        return None

    match = RANGE_OP_RE.match(text)

    if match:
        key = " ".join(match.group("key").lower().split())
        area = match.group("area").upper()
        body = (match.group("body") or "").strip()

        if key == "размер":
            number = _num(body)
            return {"op": "font_size", "range": area, "pt": number} if number else None

        if key in {"шрифт", "имя шрифта"}:
            return {"op": "font_name", "range": area, "name": body} if body else None

        if key == "цвет шрифта":
            colour = _colour(body)
            return {"op": "font_color", "range": area, "colour": colour} if colour else None

        if key == "заливка":
            colour = _colour(body)
            return {"op": "fill", "range": area, "colour": colour} if colour else None

        if key == "границы":
            return {"op": "border", "range": area}

        if key == "объединить":
            return {"op": "merge", "range": area}

        if key in {"полужирный", "жирный"}:
            return {"op": "bold", "range": area}

        if key == "курсив":
            return {"op": "italic", "range": area}

        if key == "перенос слов":
            return {"op": "wrap", "range": area}

        if key == "выравнивание":
            word = body.lower()
            align = ALIGN_WORDS.get(word)
            valign = VALIGN_WORDS.get(word)

            if align is None and valign is None:
                return None

            return {"op": "align", "range": area, "align": align, "valign": valign}

    split = _split_key(value)

    if split is None:
        return None

    key, body = split

    if key in {"лист", "лист excel"}:
        return {"op": "sheet", "name": body} if body else None

    match = re.fullmatch(r"(ячейка|текст|строка)\s+([A-Z]{1,3}\d{1,7})", key, re.IGNORECASE)

    if match:
        address = match.group(2).upper()

        if not body:
            return None

        if body.startswith("="):
            return {"op": "formula", "address": address, "formula": body}

        return {"op": "cell", "address": address, "text": body}

    match = re.fullmatch(r"(число|значение)\s+([A-Z]{1,3}\d{1,7})", key, re.IGNORECASE)

    if match:
        number = _num(body)

        if number is None:
            return {"op": "cell", "address": match.group(2).upper(), "text": body}

        return {
            "op": "number",
            "address": match.group(2).upper(),
            "value": int(number) if number == int(number) else number,
        }

    match = re.fullmatch(r"формула\s+([A-Z]{1,3}\d{1,7})", key, re.IGNORECASE)

    if match:
        formula = body if body.startswith("=") else "=" + body
        return {"op": "formula", "address": match.group(1).upper(), "formula": formula}

    match = re.fullmatch(r"формат\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        word = body.strip().lower()
        code = FORMAT_WORDS.get(word, body.strip())
        return {"op": "format", "range": match.group(1).upper(), "code": code}

    match = re.fullmatch(r"ширина\s+([A-Za-z:]+)", key, re.IGNORECASE)

    if match:
        number = _num(body)
        cols = COLS_RE.match(match.group(1).upper())

        if number is None or not cols:
            return None

        return {
            "op": "width",
            "first": cols.group(1),
            "last": cols.group(2) or cols.group(1),
            "value": number,
        }

    match = re.fullmatch(r"высота\s+(\d{1,5}(?::\d{1,5})?)", key, re.IGNORECASE)

    if match:
        number = _num(body)
        bounds = match.group(1).split(":")

        if number is None:
            return None

        return {
            "op": "row_height",
            "first": int(bounds[0]),
            "last": int(bounds[-1]),
            "value": number,
        }

    match = re.fullmatch(r"объединить\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        area = match.group(1).upper()
        return {"op": "merge", "range": area} if RANGE_RE.match(area) else None

    match = re.fullmatch(r"границы\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        area = match.group(1).upper()
        return {"op": "border", "range": area} if RANGE_RE.match(area) else None

    for word, op in (
        ("полужирный", "bold"),
        ("жирный", "bold"),
        ("курсив", "italic"),
    ):
        match = re.fullmatch(rf"{word}\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

        if match:
            area = match.group(1).upper()

            if RANGE_RE.match(area):
                return {"op": op, "range": area}

    match = re.fullmatch(r"размер\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        number = _num(body)
        area = match.group(1).upper()

        if number and RANGE_RE.match(area):
            return {"op": "font_size", "range": area, "pt": number}

        return None

    match = re.fullmatch(r"(шрифт|имя шрифта)\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        area = match.group(2).upper()

        if body and RANGE_RE.match(area):
            return {"op": "font_name", "range": area, "name": body}

        return None

    match = re.fullmatch(r"цвет шрифта\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        area = match.group(1).upper()
        colour = _colour(body)

        if colour and RANGE_RE.match(area):
            return {"op": "font_color", "range": area, "colour": colour}

        return None

    match = re.fullmatch(r"перенос слов\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        area = match.group(1).upper()
        return {"op": "wrap", "range": area} if RANGE_RE.match(area) else None

    match = re.fullmatch(r"выравнивание\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        area = match.group(1).upper()
        word = body.strip().lower()
        align = ALIGN_WORDS.get(word)
        valign = VALIGN_WORDS.get(word)

        if not RANGE_RE.match(area) or (align is None and valign is None):
            return None

        return {"op": "align", "range": area, "align": align, "valign": valign}

    match = re.fullmatch(r"заливка\s+([A-Za-z0-9:]+)", key, re.IGNORECASE)

    if match:
        area = match.group(1).upper()
        colour = _colour(body)

        if colour and RANGE_RE.match(area):
            return {"op": "fill", "range": area, "colour": colour}

        return None

    if key in {"диаграмма", "chart", "график диаграмма"}:
        chart = _parse_chart(body)
        return chart

    if key in {"верхний колонтитул", "колонтитул"}:
        return {"op": "header", "text": body} if body else None

    if key == "нижний колонтитул":
        return {"op": "footer", "text": body} if body else None

    if key in {"заполнить", "нужен человек"}:
        return {"op": "needs_fill", "text": body} if body else None

    return None


def _colour(text: str) -> str | None:
    low = text.strip().lower()
    named = {
        "жёлтый": "FFFF00",
        "желтый": "FFFF00",
        "yellow": "FFFF00",
        "красный": "FF0000",
        "red": "FF0000",
        "зелёный": "00FF00",
        "зеленый": "00B050",
        "green": "00FF00",
        "синий": "0000FF",
        "blue": "0000FF",
        "белый": "FFFFFF",
        "white": "FFFFFF",
        "серый": "C0C0C0",
        "чёрный": "000000",
        "черный": "000000",
        "black": "000000",
    }

    if low in named:
        return named[low]

    match = re.search(r"#?([0-9a-f]{6})\b", low)

    if match:
        return match.group(1).upper()

    return None


def _parse_chart(body: str) -> dict[str, Any] | None:
    parts = [part.strip() for part in body.split(";") if part.strip()]

    if not parts:
        return None

    kind_word = parts[0].lower()
    kind = CHART_TYPES.get(kind_word)

    if kind is None:
        for word, value in CHART_TYPES.items():
            if word in kind_word:
                kind = value
                break

    if kind is None:
        kind = "bar"

    chart: dict[str, Any] = {"op": "chart", "chart": kind}

    for part in parts[1:]:
        range_match = re.match(
            r"^(данные|диапазон|источник|категории|подписи)\s*:?\s*"
            r"([A-Za-z]{1,3}\d{1,7}(?::[A-Za-z]{1,3}\d{1,7})?)\s*$",
            part.strip(),
            re.IGNORECASE,
        )

        if range_match:
            field = "data" if range_match.group(1).lower() in {"данные", "диапазон", "источник"} else "categories"
            chart[field] = range_match.group(2).upper()
            continue

        title_match = re.match(r"^(заголовок|название)\s*:?\s*(.+)$", part, re.IGNORECASE)

        if title_match:
            chart["title"] = title_match.group(2).strip()
            continue

        split = _split_key(part)

        if not split:
            continue

        key, value = split

        if key in {"имя", "лист"}:
            chart["name"] = value

    if "data" not in chart:
        return None

    return chart


def parse_value(value: str, target: str) -> dict[str, Any] | None:
    """Parse one plan value for the target file (docx or xlsx)."""

    if is_docx(target):
        return parse_docx_value(value)

    if is_xlsx(target):
        return parse_xlsx_value(value)

    return None


def has_directive(values: list[Any], target: str) -> bool:
    return any(parse_value(str(value), target) is not None for value in values)


# ----------------------------------------------------------------------
# Step target and fill-in placeholders
# ----------------------------------------------------------------------


def step_target(
    step: dict[str, Any],
    files: list[str],
    deliverable: str = "",
) -> str | None:
    """The .docx/.xlsx file a plan step is about, or None."""

    text = f"{step.get('action') or ''} {step.get('details') or ''}".lower()
    named = [
        name
        for name in files
        if is_office(name) and name.lower() in text
    ]

    if named:
        return named[0]

    office = [name for name in files if is_office(name)]

    if len(office) == 1 and deliverable in {"docx_report", "xlsx_workbook"}:
        values = [str(value) for value in step.get("values") or []]

        # A Word step can hold plain text lines without a directive (for
        # example the title page), so any value makes it a step of the file.
        if values or step.get("needs_person"):
            return office[0]

    return None


def needs_fill_for(name: str) -> list[str]:
    """What a person must fill in because the student name is unknown."""

    low = name.lower()
    missing: list[str] = []

    if "фамилия" in low or "фио" in low:
        missing.append("Фамилия студента")

    if "группы" in low:
        missing.append("№ группы")

    return missing


# ----------------------------------------------------------------------
# Word builder
# ----------------------------------------------------------------------


def _set_run_font(run: Any, name: str) -> None:
    from docx.oxml.ns import qn
    from docx.shared import Pt

    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))

    if rfonts is None:
        from docx.oxml import OxmlElement

        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)

    for attribute in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attribute), name)


def _default_font(doc: Any, name: str) -> None:
    from docx.shared import Pt  # noqa: F401

    for style_name in ("Normal", "Heading 1", "Heading 2", "Heading 3"):
        try:
            style = doc.styles[style_name]
        except KeyError:
            continue

        style.font.name = name
        _set_rfonts(style.element, name)


def _set_rfonts(element: Any, name: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    rpr = element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))

    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)

    for attribute in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attribute), name)


def _add_field(paragraph: Any, instruction: str, placeholder: str = "") -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = placeholder
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    run._r.append(text)
    run._r.append(end)


PICTURE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}
MAX_PICTURE_BYTES = 10_000_000


def _find_input(name: str, inputs_dir: Path | None) -> tuple[Path | None, str]:
    """A picture from the job input folder only; returns (path, note)."""

    raw = str(name).strip()

    if (
        not raw
        or "/" in raw
        or "\\" in raw
        or ":" in raw
        or raw in {".", ".."}
        or ".." in raw
        or Path(raw).name != raw
    ):
        return None, f"рисунок не найден: {raw} (нужно только имя файла из папки inputs)"

    if Path(raw).suffix.lower() not in PICTURE_SUFFIXES:
        return None, f"рисунок не найден: {raw} (не файл изображения)"

    if inputs_dir is not None:
        folders = [inputs_dir, inputs_dir.parent / "input", inputs_dir.parent / "inputs"]

        for folder in folders:
            path = folder / raw

            if not path.is_file():
                continue

            try:
                size = path.stat().st_size
            except OSError as exc:
                return None, f"рисунок не открыт: {raw} ({exc})"

            if size > MAX_PICTURE_BYTES:
                return None, f"рисунок не вставлен: {raw} больше {MAX_PICTURE_BYTES} байт"

            return path, ""

    return None, f"рисунок не найден: {raw} (нет файла {raw} в папке input)"


def docx_apply(
    doc: Any,
    values: list[Any],
    *,
    files: list[str] | None = None,
    inputs_dir: Path | None = None,
) -> dict[str, Any]:
    """Apply plan values to an open python-docx Document."""

    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.shared import Cm, Pt, RGBColor

    file_names = {name.lower() for name in (files or [])}
    applied: list[str] = []
    skipped: list[dict[str, str]] = []
    notes: list[str] = []
    needs_fill: list[str] = []
    state: dict[str, Any] = {
        "has_content": any(p.text.strip() for p in doc.paragraphs)
        or bool(doc.tables),
        "last": None,
        "font": None,
        "size": None,
        "landscape": None,
    }
    align_map = {
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }

    def new_paragraph(text: str = "", style: str | None = None) -> Any:
        try:
            paragraph = doc.add_paragraph(text, style=style)
        except KeyError:
            paragraph = doc.add_paragraph(text)
            notes.append(f"style {style!r} is not in the Word template; plain paragraph used")

        state["last"] = paragraph

        if text:
            state["has_content"] = True

            for run in paragraph.runs:
                if state["font"]:
                    _set_run_font(run, state["font"])

                if state["size"]:
                    run.font.size = Pt(state["size"])

        return paragraph

    for raw in values:
        value = str(raw)
        text_value = " ".join(value.split())

        if text_value.lower() in file_names:
            skipped.append({"value": value, "reason": "output file name"})
            continue

        parsed = parse_docx_value(value)

        if parsed is None:
            if DIRECTIVE_HINT_RE.match(value):
                skipped.append({"value": value, "reason": "unknown Word directive"})
                continue

            new_paragraph(value)
            applied.append(value)
            continue

        op = parsed["op"]

        try:
            if op == "needs_fill":
                needs_fill.append(parsed["text"])
            elif op == "heading":
                paragraph = new_paragraph(parsed["text"], f"Heading {parsed['level']}")
                state["has_content"] = True
            elif op == "title_line":
                paragraph = new_paragraph(parsed["text"])
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

                for run in paragraph.runs:
                    run.bold = True
            elif op == "paragraph":
                new_paragraph(parsed["text"])
            elif op in {"bold", "italic", "bold_italic"}:
                paragraph = new_paragraph()
                run = paragraph.add_run(parsed["text"])
                run.bold = op in {"bold", "bold_italic"}
                run.italic = op in {"italic", "bold_italic"}

                if state["font"]:
                    _set_run_font(run, state["font"])

                if state["size"]:
                    run.font.size = Pt(state["size"])

                state["has_content"] = True
            elif op == "align":
                if state["last"] is not None:
                    state["last"].alignment = align_map[parsed["value"]]
                else:
                    notes.append("выравнивание without a paragraph before it")
            elif op == "font":
                state["font"] = parsed["name"]
                _default_font(doc, parsed["name"])
            elif op == "size":
                state["size"] = parsed["pt"]

                try:
                    doc.styles["Normal"].font.size = Pt(parsed["pt"])
                except KeyError:
                    pass
            elif op == "spacing":
                try:
                    doc.styles["Normal"].paragraph_format.line_spacing = parsed["value"]
                except KeyError:
                    pass
            elif op == "margin":
                section = doc.sections[-1]
                attribute = {
                    "top": "top_margin",
                    "bottom": "bottom_margin",
                    "left": "left_margin",
                    "right": "right_margin",
                }[parsed["side"]]
                setattr(section, attribute, Cm(parsed["cm"]))
            elif op == "margins_all":
                section = doc.sections[-1]

                for attribute in (
                    "top_margin",
                    "bottom_margin",
                    "left_margin",
                    "right_margin",
                ):
                    setattr(section, attribute, Cm(parsed["cm"]))
            elif op == "orientation":
                want_landscape = parsed["value"] == "landscape"
                section = doc.sections[-1]

                if state["has_content"]:
                    section = doc.add_section(WD_SECTION.NEW_PAGE)

                width, height = section.page_width, section.page_height

                if want_landscape:
                    section.orientation = WD_ORIENT.LANDSCAPE

                    if width < height:
                        section.page_width, section.page_height = height, width
                else:
                    section.orientation = WD_ORIENT.PORTRAIT

                    if width > height:
                        section.page_width, section.page_height = height, width
            elif op == "page_break":
                paragraph = new_paragraph()
                paragraph.add_run().add_break(WD_BREAK.PAGE)
                state["has_content"] = True
            elif op == "toc":
                paragraph = new_paragraph()
                _add_field(
                    paragraph,
                    'TOC \\o "1-3" \\h \\z \\u',
                    "Оглавление обновляется в Word: выделить и нажать F9.",
                )
                state["has_content"] = True
            elif op == "header":
                header = doc.sections[-1].header
                header.paragraphs[0].text = parsed["text"]
            elif op == "footer":
                footer = doc.sections[-1].footer
                footer.paragraphs[0].text = parsed["text"]
            elif op == "page_numbers":
                footer = doc.sections[-1].footer

                if not footer.paragraphs[0].text.strip():
                    _add_field(footer.paragraphs[0], "PAGE", "2")
            elif op == "first_page_diff":
                doc.sections[-1].different_first_page_header_footer = True
            elif op == "list":
                level = parsed["level"]
                style = "List Number" if level == 1 else f"List Number {level}"

                for item in parsed["items"]:
                    new_paragraph(item, style)
            elif op == "bullets":
                for item in parsed["items"]:
                    new_paragraph(item, "List Bullet")
            elif op == "numbered":
                for item in parsed["items"]:
                    new_paragraph(item, "List Number")
            elif op == "table":
                rows = parsed["rows"]
                columns = max(len(row) for row in rows)
                table = doc.add_table(rows=len(rows), cols=columns)
                table.style = "Table Grid"

                for row_index, row in enumerate(rows):
                    for column_index, cell in enumerate(row):
                        table.cell(row_index, column_index).text = cell

                        if state["size"]:
                            for paragraph in table.cell(
                                row_index, column_index
                            ).paragraphs:
                                for run in paragraph.runs:
                                    run.font.size = Pt(state["size"])

                        if state["font"]:
                            for paragraph in table.cell(
                                row_index, column_index
                            ).paragraphs:
                                for run in paragraph.runs:
                                    _set_run_font(run, state["font"])

                state["has_content"] = True
                state["last"] = None
            elif op == "image":
                path, picture_note = _find_input(parsed["path"], inputs_dir)

                if path is None:
                    notes.append(picture_note)
                    skipped.append({"value": value, "reason": picture_note})
                    continue

                try:
                    doc.add_picture(str(path))
                except Exception as exc:
                    notes.append(f"рисунок не вставлен ({parsed['path']}: {exc})")
                    skipped.append({"value": value, "reason": "cannot insert picture"})
                    continue

                state["has_content"] = True
                state["last"] = doc.paragraphs[-1]
            elif op == "caption":
                paragraph = new_paragraph(parsed["text"])
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

                for run in paragraph.runs:
                    run.italic = True
            elif op == "source":
                new_paragraph(parsed["text"])
            else:
                skipped.append({"value": value, "reason": "unknown Word directive"})
                continue
        except Exception as exc:
            notes.append(f"не выполнено «{value[:80]}»: {exc}")
            skipped.append({"value": value, "reason": str(exc)})
            continue

        applied.append(value)

    return {
        "applied": applied,
        "skipped": skipped,
        "notes": notes,
        "needs_fill": needs_fill,
    }


# ----------------------------------------------------------------------
# Excel builder
# ----------------------------------------------------------------------


def _cell_range(area: str) -> tuple[Any, ...]:
    from openpyxl.utils import range_boundaries

    match = RANGE_RE.match(area)

    if match:
        min_col = _col_index(match.group(1))
        min_row = int(match.group(2))
        max_col = _col_index(match.group(3)) if match.group(3) else min_col
        max_row = int(match.group(4)) if match.group(4) else min_row
    else:
        min_col, min_row, max_col, max_row = range_boundaries(area)

    return min_col, min_row, max_col, max_row


def _col_index(letters: str) -> int:
    from openpyxl.utils import column_index_from_string

    return column_index_from_string(letters)


def _col_letter(index: int) -> str:
    from openpyxl.utils import get_column_letter

    return get_column_letter(index)


def _range_cells(ws: Any, area: str) -> list[Any]:
    min_col, min_row, max_col, max_row = _cell_range(area)
    return [
        ws.cell(row=row, column=column)
        for row in range(min_row, max_row + 1)
        for column in range(min_col, max_col + 1)
    ]


def _style_bold(cell: Any, bold: bool = True) -> None:
    from openpyxl.styles import Font

    font = copy.copy(cell.font)
    cell.font = Font(
        name=font.name,
        size=font.size,
        bold=bold,
        italic=font.italic,
        underline=font.underline,
        color=font.color,
    )


def _style_italic(cell: Any) -> None:
    from openpyxl.styles import Font

    font = copy.copy(cell.font)
    cell.font = Font(
        name=font.name,
        size=font.size,
        bold=font.bold,
        italic=True,
        underline=font.underline,
        color=font.color,
    )


def _style_font(cell: Any, *, name: str | None = None, size: float | None = None,
                colour: str | None = None) -> None:
    from openpyxl.styles import Font

    font = copy.copy(cell.font)
    cell.font = Font(
        name=name or font.name,
        size=size or font.size,
        bold=font.bold,
        italic=font.italic,
        underline=font.underline,
        color=colour or font.color,
    )


def _style_align(cell: Any, *, horizontal: str | None = None,
                 vertical: str | None = None, wrap: bool = False) -> None:
    from openpyxl.styles import Alignment

    old = cell.alignment
    cell.alignment = Alignment(
        horizontal=horizontal if horizontal is not None else old.horizontal,
        vertical=vertical if vertical is not None else old.vertical,
        wrap_text=True if wrap else old.wrap_text,
    )


CELL_REF_RE = re.compile(
    r"(?<![A-Za-zА-Яа-яЁё0-9_!$])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-zА-Яа-яЁё0-9_(])"
)


def shift_formula(
    formula: str,
    *,
    col_at: int | None = None,
    row_at: int | None = None,
) -> str:
    """Move A1 references of a formula right/down after an insert."""

    from openpyxl.utils import column_index_from_string, get_column_letter

    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    if col_at is None and row_at is None:
        return formula

    def replace(match: re.Match[str]) -> str:
        col_before, letters, row_before, digits = match.groups()

        try:
            col = column_index_from_string(letters.upper())
        except Exception:
            return match.group(0)

        row = int(digits)

        if col_at is not None and col >= col_at:
            col += 1

        if row_at is not None and row >= row_at:
            row += 1

        return f"{col_before}{get_column_letter(col)}{row_before}{row}"

    return CELL_REF_RE.sub(replace, formula)


def _shift_sheet_cols(ws: Any, idx: int) -> None:
    """Insert one column before idx; shift merges, widths and formulas."""

    from openpyxl.utils import get_column_letter, range_boundaries

    merged = [str(item) for item in ws.merged_cells.ranges]

    for area in merged:
        ws.unmerge_cells(area)

    ws.insert_cols(idx)

    for area in merged:
        min_col, min_row, max_col, max_row = range_boundaries(area)

        if min_col >= idx:
            min_col += 1
            max_col += 1
        elif max_col >= idx:
            max_col += 1

        ws.merge_cells(
            start_row=min_row,
            start_column=min_col,
            end_row=max_row,
            end_column=max_col,
        )

    dims = [
        (dim.min, dim.max, dim.width, bool(dim.hidden))
        for dim in list(ws.column_dimensions.values())
        if dim.width or dim.hidden
    ]
    ws.column_dimensions.clear()

    for first, last, width, hidden in dims:
        first = int(first or 1)
        last = int(last or first)

        if first >= idx:
            first += 1
            last += 1
        elif last >= idx:
            last += 1

        dim = ws.column_dimensions[get_column_letter(first)]

        if last != first:
            dim.min = first
            dim.max = last

        dim.width = width
        dim.hidden = hidden

    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = shift_formula(cell.value, col_at=idx)


def _shift_sheet_rows(ws: Any, idx: int) -> None:
    """Insert one row before idx; shift merges, heights and formulas."""

    from openpyxl.utils import range_boundaries

    merged = [str(item) for item in ws.merged_cells.ranges]

    for area in merged:
        ws.unmerge_cells(area)

    ws.insert_rows(idx)

    for area in merged:
        min_col, min_row, max_col, max_row = range_boundaries(area)

        if min_row >= idx:
            min_row += 1
            max_row += 1
        elif max_row >= idx:
            max_row += 1

        ws.merge_cells(
            start_row=min_row,
            start_column=min_col,
            end_row=max_row,
            end_column=max_col,
        )

    heights = [
        (int(dim.index or 1), dim.height, bool(dim.hidden))
        for dim in list(ws.row_dimensions.values())
        if dim.height or dim.hidden
    ]
    ws.row_dimensions.clear()

    for index, height, hidden in heights:
        if index >= idx:
            index += 1

        dim = ws.row_dimensions[index]
        dim.height = height
        dim.hidden = hidden

    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = shift_formula(cell.value, row_at=idx)


def xlsx_apply(
    wb: Any,
    values: list[Any],
    *,
    files: list[str] | None = None,
) -> dict[str, Any]:
    """Apply plan values to an open openpyxl Workbook."""

    from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart, Reference
    from openpyxl.styles import Border, PatternFill, Side

    file_names = {name.lower() for name in (files or [])}
    applied: list[str] = []
    skipped: list[dict[str, str]] = []
    notes: list[str] = []
    needs_fill: list[str] = []
    state: dict[str, Any] = {
        "sheet": None,
        "first": wb.active,
        "first_touched": False,
        "charts": 0,
        "chart_sheets": [],
    }
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def default_sheet() -> Any:
        if state["sheet"] is None:
            state["sheet"] = state["first"]
            state["first_touched"] = True

        return state["sheet"]

    def first_is_empty() -> bool:
        first = state["first"]

        if first.title not in wb.sheetnames or first.title in state.get("chart_sheets", []):
            return False

        return (
            not state["first_touched"]
            and first.max_row == 1
            and first.max_column == 1
            and first["A1"].value is None
            and not first.merged_cells.ranges
        )

    def select_sheet(name: str) -> Any:
        # The empty default sheet gets the first name from the plan.
        if (
            first_is_empty()
            and state["sheet"] is None
            and len(wb.sheetnames) == 1
            and name != state["first"].title
        ):
            state["first"].title = name
            state["first_touched"] = True
            state["sheet"] = wb[name]
            return state["sheet"]

        if name not in wb.sheetnames:
            wb.create_sheet(name)

        if name == state["first"].title and state["sheet"] is None:
            state["first_touched"] = True

        state["sheet"] = wb[name]
        return state["sheet"]

    for raw in values:
        value = str(raw)
        text_value = " ".join(value.split())

        if text_value.lower() in file_names:
            skipped.append({"value": value, "reason": "output file name"})
            continue

        parsed = parse_xlsx_value(value)

        if parsed is None:
            reason = (
                "unknown Excel directive"
                if DIRECTIVE_HINT_RE.match(value)
                else "not an Excel directive"
            )
            skipped.append({"value": value, "reason": reason})
            continue

        op = parsed["op"]

        try:
            if op == "needs_fill":
                needs_fill.append(parsed["text"])
            elif op == "sheet":
                select_sheet(parsed["name"])
                applied.append(value)
                continue
            elif op == "chart":
                ws = default_sheet()
                state["first_touched"] = True
                min_col, min_row, max_col, max_row = _cell_range(parsed["data"])
                data = Reference(
                    ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row
                )
                kind = parsed["chart"]

                if kind in {"bar", "bar_h"}:
                    chart = BarChart()
                    chart.type = "bar" if kind == "bar_h" else "col"
                elif kind == "pie":
                    chart = PieChart()
                elif kind == "doughnut":
                    chart = DoughnutChart()
                elif kind == "line":
                    chart = LineChart()
                else:
                    chart = AreaChart()

                chart.add_data(data, titles_from_data=False)

                if parsed.get("categories"):
                    c_min, c_row, c_max, c_row2 = _cell_range(parsed["categories"])
                    chart.set_categories(
                        Reference(
                            ws,
                            min_col=c_min,
                            min_row=c_row,
                            max_col=c_max,
                            max_row=c_row2,
                        )
                    )

                if parsed.get("title"):
                    chart.title = parsed["title"]

                state["charts"] += 1
                name = parsed.get("name") or f"Диаграмма {state['charts']}"

                if name in wb.sheetnames:
                    name = f"{name} {state['charts']}"

                sheet = wb.create_chartsheet(name)
                sheet.add_chart(chart)
                state["chart_sheets"].append(name)
            else:
                ws = default_sheet()

                if op == "cell":
                    ws[parsed["address"]] = parsed["text"]
                elif op == "number":
                    ws[parsed["address"]] = parsed["value"]
                elif op == "formula":
                    ws[parsed["address"]] = parsed["formula"]
                elif op == "format":
                    for cell in _range_cells(ws, parsed["range"]):
                        cell.number_format = parsed["code"]
                elif op == "width":
                    first = _col_index(parsed["first"])
                    last = _col_index(parsed["last"])

                    for index in range(first, last + 1):
                        ws.column_dimensions[_col_letter(index)].width = parsed["value"]
                elif op == "row_height":
                    for index in range(parsed["first"], parsed["last"] + 1):
                        ws.row_dimensions[index].height = parsed["value"]
                elif op == "merge":
                    min_col, min_row, max_col, max_row = _cell_range(parsed["range"])
                    ws.merge_cells(
                        start_row=min_row,
                        start_column=min_col,
                        end_row=max_row,
                        end_column=max_col,
                    )
                elif op == "border":
                    for cell in _range_cells(ws, parsed["range"]):
                        cell.border = border
                elif op == "bold":
                    for cell in _range_cells(ws, parsed["range"]):
                        _style_bold(cell, True)
                elif op == "italic":
                    for cell in _range_cells(ws, parsed["range"]):
                        _style_italic(cell)
                elif op == "font_size":
                    for cell in _range_cells(ws, parsed["range"]):
                        _style_font(cell, size=parsed["pt"])
                elif op == "font_name":
                    for cell in _range_cells(ws, parsed["range"]):
                        _style_font(cell, name=parsed["name"])
                elif op == "font_color":
                    for cell in _range_cells(ws, parsed["range"]):
                        _style_font(cell, colour="FF" + parsed["colour"])
                elif op == "wrap":
                    for cell in _range_cells(ws, parsed["range"]):
                        _style_align(cell, wrap=True)
                elif op == "align":
                    for cell in _range_cells(ws, parsed["range"]):
                        _style_align(
                            cell,
                            horizontal=parsed.get("align"),
                            vertical=parsed.get("valign"),
                        )
                elif op == "fill":
                    fill = PatternFill(
                        start_color="FF" + parsed["colour"],
                        end_color="FF" + parsed["colour"],
                        fill_type="solid",
                    )

                    for cell in _range_cells(ws, parsed["range"]):
                        cell.fill = fill
                elif op == "insert_cols":
                    ws = state["sheet"] or default_sheet()
                    state["first_touched"] = True
                    _shift_sheet_cols(ws, _col_index(parsed["col"]))
                elif op == "insert_rows":
                    ws = state["sheet"] or default_sheet()
                    state["first_touched"] = True
                    _shift_sheet_rows(ws, int(parsed["row"]))
                elif op == "header":
                    ws.oddHeader.center.text = parsed["text"]
                elif op == "footer":
                    footer_text = parsed["text"]

                    if footer_text.strip().lower() in {"дата", "текущая дата", "date"}:
                        footer_text = "&D"

                    ws.oddFooter.center.text = footer_text
                else:
                    skipped.append({"value": value, "reason": "unknown Excel directive"})
                    continue
        except Exception as exc:
            notes.append(f"не выполнено «{value[:80]}»: {exc}")
            skipped.append({"value": value, "reason": str(exc)})
            continue

        applied.append(value)

    # Remove the untouched empty default "Sheet" when the plan named its own.
    first = state.get("first")

    if (
        first is not None
        and not state["first_touched"]
        and first.title in wb.sheetnames
        and len(wb.sheetnames) > 1
        and first.max_row == 1
        and first.max_column == 1
        and first["A1"].value is None
        and not first.merged_cells.ranges
    ):
        wb.remove(first)

    return {
        "applied": applied,
        "skipped": skipped,
        "notes": notes,
        "needs_fill": needs_fill,
    }


# ----------------------------------------------------------------------
# Job build
# ----------------------------------------------------------------------


def _rejected(skipped: list[dict[str, str]]) -> list[dict[str, str]]:
    """Values the builder did not apply (the output file name is not one)."""

    return [item for item in skipped if item.get("reason") != "output file name"]


def _rejected_text(rejected: list[dict[str, str]]) -> str:
    parts = [
        f"«{str(item.get('value'))[:80]}» — {item.get('reason')}"
        for item in rejected[:5]
    ]
    more = f" (+{len(rejected) - 5} more)" if len(rejected) > 5 else ""
    return "rejected values: " + "; ".join(parts) + more


def build_job(
    job: Path,
    plan: dict[str, Any] | None = None,
    *,
    report_name: str = "build.json",
) -> dict[str, Any]:
    """Build every .docx/.xlsx step of the job plan; write build.json."""

    job = Path(job).expanduser().resolve()
    plan_path = job / "plan.json"

    if plan is None:
        if not plan_path.is_file():
            raise FileNotFoundError(f"plan.json not found in the job folder: {job}")

        plan = json.loads(plan_path.read_text(encoding="utf-8"))

    if not isinstance(plan, dict):
        raise ValueError("plan.json must hold a JSON object")

    files = [str(name) for name in plan.get("output_files") or []]
    deliverable = str(plan.get("deliverable") or "")
    output = job / "output"
    output.mkdir(parents=True, exist_ok=True)
    inputs = job / "input"
    steps_result: list[dict[str, Any]] = []
    built_steps: list[int] = []
    needs_fill: list[str] = []
    built_files: list[str] = []

    # A build starts from a clean file: a rebuild must not append the same
    # paragraphs, sheets or pictures to an old output again.
    for name in files:
        if not is_office(name):
            continue

        old = (output / Path(str(name)).name).resolve()

        if old.parent == output.resolve() and old.is_file():
            old.unlink()

    for step in plan.get("steps") or []:
        if not isinstance(step, dict):
            continue

        target = step_target(step, files, deliverable)

        if target is None:
            continue

        entry: dict[str, Any] = {
            "step": step.get("step"),
            "action": str(step.get("action") or ""),
            "file": target,
            "route": "python_builder",
            "status": "built",
        }
        values = [str(value) for value in step.get("values") or []]

        for item in needs_fill_for(target):
            if item not in needs_fill:
                needs_fill.append(item)

        if step.get("needs_person"):
            entry["status"] = "skipped"
            entry["reason"] = "needs_person"
            steps_result.append(entry)
            continue

        path = output / target

        try:
            if is_docx(target):
                from docx import Document

                document = Document(str(path)) if path.is_file() else Document()
                result = docx_apply(
                    document, values, files=files, inputs_dir=inputs
                )

                rejected = _rejected(result["skipped"])

                if not result["applied"] and not path.is_file():
                    if rejected:
                        entry["status"] = "failed"
                        entry["error"] = _rejected_text(rejected)
                        entry["rejected"] = rejected
                    else:
                        entry["status"] = "skipped"
                        entry["reason"] = "no Word directive in the step values"
                        entry["skipped"] = result["skipped"]

                    steps_result.append(entry)
                    continue

                document.save(str(path))
            else:
                from openpyxl import Workbook, load_workbook

                workbook = (
                    load_workbook(str(path)) if path.is_file() else Workbook()
                )
                result = xlsx_apply(workbook, values, files=files)

                rejected = _rejected(result["skipped"])

                if not result["applied"] and not path.is_file():
                    if rejected:
                        entry["status"] = "failed"
                        entry["error"] = _rejected_text(rejected)
                        entry["rejected"] = rejected
                    else:
                        entry["status"] = "skipped"
                        entry["reason"] = "no Excel directive in the step values"
                        entry["skipped"] = result["skipped"]

                    steps_result.append(entry)
                    continue

                workbook.save(str(path))
        except Exception as exc:
            entry["status"] = "failed"
            entry["error"] = str(exc)
            steps_result.append(entry)
            continue

        entry["applied"] = len(result["applied"])
        entry["skipped"] = result["skipped"]
        entry["notes"] = result["notes"]
        rejected = _rejected(result["skipped"])

        for item in result["needs_fill"]:
            if item not in needs_fill:
                needs_fill.append(item)

        if rejected:
            # A value that did not parse means the step is not built as asked.
            entry["status"] = "failed"
            entry["error"] = _rejected_text(rejected)
            entry["rejected"] = rejected
            steps_result.append(entry)
            continue

        if target not in built_files:
            built_files.append(target)

        built_steps.append(int(step.get("step") or len(built_steps) + 1))
        steps_result.append(entry)

    payload = {
        "route": "python_builder",
        "files": built_files,
        "steps": steps_result,
        "built_steps": built_steps,
        "needs_fill": needs_fill,
    }
    (job / report_name).write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return payload
