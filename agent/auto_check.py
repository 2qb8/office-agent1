"""Generate and run a real check script for a job from its plan.

The generator reads ``plan.json`` of a job (output_files, check_criteria,
tasks, steps) and, when the planner wrote it, ``methodic.txt``. It turns
what a machine can see into checks and writes them as a standalone Python
script ``<job>/check_generated.py``:

- every output file exists, is not empty, opens and parses (HTML, DOCX,
  XLSX, Python or text);
- HTML pages have <html>, <body> and, when the plan mentions TITLE,
  a <title> with text;
- elements (tags), attributes, attribute=value pairs, stated texts, links,
  fonts and styles named by the plan or the methodic text are present;
- nested tables, merged cells, alignment, colours, sizes and links that
  a criterion names are present;
- no TODO/TBD/FIXME/XXX/{{/}}/заполнить markers remain.

A criterion with no machine-checkable fact is printed as
``NOT CHECKED CRITERION`` and is never counted as passed.

``run_check`` runs the script with a Python interpreter (``sys.executable``
by default, the .venv one in this project) and returns a dict. A crash or
a timeout is returned as ``status: "error"`` with the message; it is never
swallowed and never treated as a pass.
"""

from __future__ import annotations

import json
import os
import pprint
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

from agent import office_build

CHECK_MAX_ROUNDS = 3
CHECK_TIMEOUT_SECONDS = 60
CHECK_SCRIPT_NAME = "check_generated.py"

HTML_TAGS = {
    "a", "b", "body", "br", "caption", "col", "colgroup", "div", "em", "font",
    "frame", "frameset", "h1", "h2", "h3", "h4", "h5", "h6", "head", "hr",
    "html", "i", "img", "li", "ol", "p", "pre", "strong", "table", "tbody",
    "td", "tfoot", "th", "thead", "title", "tr", "u", "ul",
}
HTML_ATTRS = {
    "align", "valign", "bgcolor", "border", "cellpadding", "cellspacing",
    "colspan", "rowspan", "width", "height", "rules", "frame",
    "bordercolordark", "face", "color", "href", "src", "alt", "size", "span",
    "type", "start",
}
NON_VALUES = {"value", "цвет", "url", "значение", "число", "x", "n", "..."}

ANGLE_TAG = re.compile(r"<\s*/?\s*([A-Za-z][A-Za-z0-9]*)([^<>]*)>")
UPPER_TAG = re.compile(
    r"\b(THEAD|TFOOT|TBODY|COLGROUP|COL|CAPTION|FRAMESET|FRAME|TABLE|TR|TD|TH|"
    r"IMG|BODY|HTML|TITLE|FONT|H1|H2|H3|H4|H5|H6|HR|OL|UL|LI|BR)\b"
)
ATTR_VALUE = re.compile(
    r"\b([A-Za-z][A-Za-z0-9]*)\s*=\s*(\"[^\"]*\"|'[^']*'|[^\s,;()<>]+)"
)
ATTR_MENTION = re.compile(r"атрибут\w*\s+([A-Za-z][A-Za-z0-9]*)", re.IGNORECASE)
STATED_TEXT = re.compile(
    r"(?:текст[а-яё]*|заголовк[а-яё]*|название|надпись)\s+"
    r"(?:страницы\s+)?[«\"']([^»\"']{2,120})[»\"']",
    re.IGNORECASE,
)
CAPTION = re.compile(r"<caption[^>]*>(.*?)</caption>", re.IGNORECASE | re.DOTALL)
TAG_IN_TEXT = re.compile(r"<[^>]*>")

PHRASE_NAMES = {
    "nested_table": "nested table present",
    "merged_cells": "merged cells present (colspan or rowspan)",
    "h_align": "horizontal alignment attribute present",
    "v_align": "vertical alignment attribute present",
    "colors": "colour attribute present",
    "dimensions": "width or height attribute present",
    "links": "hyperlink present",
}
STYLE_NAMES = {
    "arial": "font Arial present",
    "yellow": "yellow colour present",
    "bold": "bold text present",
    "italic": "italic text present",
}

# A criterion of a Word/Excel lab is covered when the plan produced at least
# one real check of the kind this word names.
OFFICE_CRITERION_KINDS = (
    ("оглавлен", "doc_field"),
    ("содержани", "doc_field"),
    ("колонтитул", "doc_header"),
    ("колонтитул", "doc_blank_header"),
    ("номер страниц", "doc_field"),
    ("номера страниц", "doc_field"),
    ("номер", "doc_field"),
    ("нумерац", "doc_field"),
    ("ориентац", "doc_orientation"),
    ("альбомн", "doc_orientation"),
    ("многоуровнев", "doc_list"),
    ("маркированн", "doc_list"),
    ("нумерованн", "doc_list"),
    ("рисун", "doc_image"),
    ("изображен", "doc_image"),
    ("таблиц", "doc_table"),
    ("формул", "xlsx_formula"),
    ("расчет", "xlsx_formula"),
    ("диаграмм", "xlsx_chart"),
    ("гистограмм", "xlsx_chart"),
    ("кругов", "xlsx_chart"),
    ("формат", "xlsx_format"),
    ("денежн", "xlsx_format"),
    ("объедин", "xlsx_merged"),
    ("границ", "xlsx_border"),
    ("ширин", "xlsx_width"),
    ("лист", "xlsx_sheet"),
    ("полужирн", "xlsx_bold"),
    ("шрифт", "doc_font"),
    ("шрифт", "doc_size"),
    ("раздел", "doc_text"),
    ("введен", "doc_text"),
    ("заключен", "doc_text"),
    ("литератур", "doc_source"),
    ("источник", "doc_source"),
)


# ----------------------------------------------------------------------
# Fact extraction
# ----------------------------------------------------------------------


def _fact(kind: str, file: str | None, **extra: str) -> dict[str, Any]:
    item: dict[str, Any] = {"kind": kind, "file": file}
    item.update(extra)
    return item


def _add_attr(checks: list[dict[str, Any]], match: re.Match[str], owner: str | None) -> None:
    attr = match.group(1).lower()

    if attr not in HTML_ATTRS or attr in {"href", "src"}:
        return

    # A sentence may put a period right after the value: border=0.
    value = match.group(2).strip().strip("\"'").strip().rstrip(".,;:!?")

    if not value:
        return

    low = value.lower()

    if low in NON_VALUES or re.fullmatch(r"[а-яё]+", low):
        return

    checks.append(_fact("attr", owner, attr=attr, value=low))


def _extract_unit(
    text: str,
    owner: str | None,
    files: list[str],
    html_ok: bool,
) -> list[dict[str, Any]]:
    """Checks that one plan (or methodic) text unit states."""

    checks: list[dict[str, Any]] = []
    raw = text or ""
    lower = raw.lower()

    if not html_ok:
        return checks

    for match in ANGLE_TAG.finditer(raw):
        tag = match.group(1).lower()

        if tag in HTML_TAGS:
            checks.append(_fact("tag", owner, tag=tag))

        for attr_match in ATTR_VALUE.finditer(match.group(2)):
            _add_attr(checks, attr_match, owner)

    for match in UPPER_TAG.finditer(raw):
        checks.append(_fact("tag", owner, tag=match.group(1).lower()))

    for match in ATTR_VALUE.finditer(raw):
        _add_attr(checks, match, owner)

    for match in ATTR_MENTION.finditer(raw):
        attr = match.group(1).lower()

        if attr in HTML_ATTRS:
            checks.append(_fact("attr_present", owner, attr=attr))

    if "&nbsp" in lower:
        checks.append(_fact("entity", owner, value="&nbsp;"))

    if re.search(r"вложенн\w*\s+таблиц", lower):
        checks.append(_fact("phrase", owner, phrase="nested_table"))

    if re.search(r"объедин[её]нн\w*\s+ячейк", lower):
        checks.append(_fact("phrase", owner, phrase="merged_cells"))

    if "горизонтал" in lower and (
        "выравниван" in lower or re.search(r"\balign\b", lower)
    ):
        checks.append(_fact("phrase", owner, phrase="h_align"))

    if "вертикал" in lower and (
        "выравниван" in lower or re.search(r"\bvalign\b", lower)
    ):
        checks.append(_fact("phrase", owner, phrase="v_align"))

    if "цвет" in lower:
        checks.append(_fact("phrase", owner, phrase="colors"))

    if "размер" in lower:
        checks.append(_fact("phrase", owner, phrase="dimensions"))

    if "ссылк" in lower:
        checks.append(_fact("phrase", owner, phrase="links"))

        for name in files:
            if name.lower() in lower and name != owner:
                checks.append(_fact("link", owner, href=name))

    if "логотип" in lower:
        checks.append(_fact("tag", owner, tag="img"))

    for word, style in (
        ("arial", "arial"),
        ("желт", "yellow"),
        ("жирн", "bold"),
        ("курсив", "italic"),
    ):
        if word in lower:
            checks.append(_fact("style", owner, style=style))

    for match in STATED_TEXT.finditer(raw):
        value = " ".join(match.group(1).split())

        if len(value) >= 2:
            checks.append(_fact("text", owner, text=value))

    return checks


def _text_value_check(
    checks: list[dict[str, Any]],
    text: str,
    owner: str | None,
    files: list[str],
) -> None:
    """One exact text value: a cell text, a caption, a colour or a style."""

    text = " ".join(text.split()).strip()

    if len(text) < 2 or text.lower() in NON_VALUES:
        return

    if text.lower() in {name.lower() for name in files}:
        return  # a file name is covered by the file-exists check

    lower = text.lower()
    styles = [
        style
        for word, style in (
            ("arial", "arial"),
            ("желт", "yellow"),
            ("жирн", "bold"),
            ("курсив", "italic"),
        )
        if word in lower
    ]

    if styles:
        for style in styles:
            checks.append(_fact("style", owner, style=style))

        return

    if re.fullmatch(r"#[0-9a-fA-F]{6}", text):
        checks.append(_fact("raw", owner, value=lower))
        return

    if "&nbsp" in lower:
        checks.append(_fact("raw", owner, value="&nbsp;"))
        return

    checks.append(_fact("text", owner, text=text))


def _value_checks(
    checks: list[dict[str, Any]],
    value: Any,
    owner: str | None,
    files: list[str],
) -> None:
    """Checks for one exact value a plan step states (plan step 'values').

    A value can be a plain text, a colour, attribute=value pairs, or a code
    fragment copied from the methodic; tags, attributes and the text runs
    inside it all become checks.
    """

    text = " ".join(str(value).split()).strip()

    if not text:
        return

    tags = [
        match.group(1).lower()
        for match in ANGLE_TAG.finditer(text)
        if match.group(1).lower() in HTML_TAGS
    ]

    if not tags and text.lower() in {name.lower() for name in files}:
        return

    # "<P><P><P>" is only spacing copied from the methodic; it says nothing
    # about the page and would fail on a page with the same picture but
    # other blank-line markup.
    only_tags = re.fullmatch(r"(?:<[^<>]*>\s*)+", text) is not None

    if only_tags and len(tags) >= 2 and len(set(tags)) == 1 and not re.search(
        r"[A-Za-z]+\s*=", text
    ):
        return

    for tag in tags:
        checks.append(_fact("tag", owner, tag=tag))

    added = bool(tags)

    for match in ATTR_VALUE.finditer(text):
        before = len(checks)
        _add_attr(checks, match, owner)

        if len(checks) > before:
            added = True

    if "&nbsp" in text.lower():
        checks.append(_fact("raw", owner, value="&nbsp;"))
        added = True

    if tags:
        for run in re.split(r"<[^<>]*>", text):
            _text_value_check(checks, run, owner, files)

        return

    if added:
        return

    _text_value_check(checks, text, owner, files)


def _methodic_facts(
    methodic_text: str,
    files: list[str],
    html_ok: bool,
) -> list[dict[str, Any]]:
    """Concrete facts the methodic text states, checked across all pages."""

    if not html_ok or not methodic_text.strip():
        return []

    checks = _extract_unit(methodic_text, None, files, html_ok)

    for match in CAPTION.finditer(methodic_text):
        caption = " ".join(
            TAG_IN_TEXT.sub(" ", match.group(1)).split()
        ).strip()

        if len(caption) >= 2:
            checks.append(_fact("text", None, text=caption))

    return checks


def _docx_checks(file: str, parsed: dict[str, Any]) -> list[dict[str, Any]]:
    op = parsed["op"]
    checks: list[dict[str, Any]] = []

    if op == "heading":
        checks.append(_fact("doc_heading", file, level=parsed["level"], text=parsed["text"]))
    elif op in {"title_line", "paragraph", "bold", "italic", "bold_italic", "caption"}:
        checks.append(_fact("doc_text", file, text=parsed["text"]))
    elif op == "source":
        checks.append(_fact("doc_source", file, text=parsed["text"]))
    elif op == "table":
        rows = parsed["rows"]
        columns = max(len(row) for row in rows)
        checks.append(_fact("doc_table", file, rows=len(rows), cols=columns))

        for row in rows:
            for cell in row:
                if cell.strip():
                    checks.append(_fact("doc_text", file, text=cell))
    elif op == "image":
        checks.append(_fact("doc_image", file))
    elif op == "list":
        for item in parsed["items"]:
            checks.append(_fact("doc_list", file, level=parsed["level"], text=item))
    elif op == "bullets":
        for item in parsed["items"]:
            checks.append(_fact("doc_bullet", file, text=item))
    elif op == "numbered":
        for item in parsed["items"]:
            checks.append(_fact("doc_list", file, level=1, text=item))
    elif op == "orientation":
        checks.append(_fact("doc_orientation", file, value=parsed["value"]))
    elif op == "page_break":
        checks.append(_fact("doc_page_break", file))
    elif op == "toc":
        checks.append(_fact("doc_field", file, field="TOC"))
    elif op == "page_numbers":
        checks.append(_fact("doc_field", file, field="PAGE"))
    elif op == "header":
        if office_build.placeholder_fields(parsed["text"]):
            checks.append(_fact("doc_blank_header", file))
        else:
            checks.append(_fact("doc_header", file, text=parsed["text"]))
    elif op == "footer":
        if office_build.placeholder_fields(parsed["text"]):
            checks.append(_fact("doc_blank_footer", file))
        else:
            checks.append(_fact("doc_footer", file, text=parsed["text"]))
    elif op == "blank_header":
        checks.append(_fact("doc_blank_header", file))
    elif op == "blank_footer":
        checks.append(_fact("doc_blank_footer", file))
    elif op == "first_page_diff":
        checks.append(_fact("doc_first_page", file))
    elif op == "font":
        checks.append(_fact("doc_font", file, font=parsed["name"]))
    elif op == "size":
        checks.append(_fact("doc_size", file, pt=parsed["pt"]))
    elif op == "margin":
        checks.append(_fact("doc_margin", file, side=parsed["side"], cm=parsed["cm"]))
    elif op == "margins_all":
        for side in ("top", "bottom", "left", "right"):
            checks.append(_fact("doc_margin", file, side=side, cm=parsed["cm"]))

    return checks


def _xlsx_checks(
    file: str,
    parsed: dict[str, Any],
    sheet_state: dict[str, str | None],
) -> list[dict[str, Any]]:
    op = parsed["op"]
    checks: list[dict[str, Any]] = []

    if op == "sheet":
        sheet_state[file] = parsed["name"]
        checks.append(_fact("xlsx_sheet", file, sheet_name=parsed["name"]))
        return checks

    sheet = sheet_state.get(file)

    if op == "cell":
        checks.append(_fact("xlsx_cell", file, sheet=sheet, address=parsed["address"], text=parsed["text"]))
    elif op == "number":
        checks.append(_fact("xlsx_number", file, sheet=sheet, address=parsed["address"], value=parsed["value"]))
    elif op == "formula":
        checks.append(_fact("xlsx_formula", file, sheet=sheet, address=parsed["address"], formula=parsed["formula"]))
    elif op == "format":
        checks.append(_fact("xlsx_format", file, sheet=sheet, range=parsed["range"], code=parsed["code"]))
    elif op == "width":
        checks.append(
            _fact(
                "xlsx_width",
                file,
                sheet=sheet,
                first=parsed["first"],
                last=parsed["last"],
                value=parsed["value"],
            )
        )
    elif op == "merge":
        checks.append(_fact("xlsx_merged", file, sheet=sheet, range=parsed["range"]))
    elif op == "border":
        checks.append(_fact("xlsx_border", file, sheet=sheet, range=parsed["range"]))
    elif op == "bold":
        checks.append(_fact("xlsx_bold", file, sheet=sheet, range=parsed["range"]))
    elif op == "italic":
        checks.append(_fact("xlsx_italic", file, sheet=sheet, range=parsed["range"]))
    elif op == "wrap":
        checks.append(_fact("xlsx_wrap", file, sheet=sheet, range=parsed["range"]))
    elif op == "font_size":
        checks.append(_fact("xlsx_font_size", file, sheet=sheet, range=parsed["range"], pt=parsed["pt"]))
    elif op == "font_name":
        checks.append(_fact("xlsx_font_name", file, sheet=sheet, range=parsed["range"], font=parsed["name"]))
    elif op == "font_color":
        checks.append(
            _fact("xlsx_font_color", file, sheet=sheet, range=parsed["range"], colour="FF" + parsed["colour"])
        )
    elif op == "fill":
        checks.append(_fact("xlsx_fill", file, sheet=sheet, range=parsed["range"], colour="FF" + parsed["colour"]))
    elif op == "align":
        checks.append(
            _fact(
                "xlsx_align",
                file,
                sheet=sheet,
                range=parsed["range"],
                halign=parsed.get("align"),
                valign=parsed.get("valign"),
            )
        )
    elif op == "chart":
        chart = "bar" if parsed["chart"] == "bar_h" else parsed["chart"]
        checks.append(_fact("xlsx_chart", file, chart=chart, title=parsed.get("title")))
    elif op == "header":
        if office_build.placeholder_fields(parsed["text"]):
            checks.append(_fact("xlsx_blank_header", file, sheet=sheet))
        else:
            checks.append(_fact("xlsx_header", file, sheet=sheet, text=parsed["text"]))
    elif op == "footer":
        if office_build.placeholder_fields(parsed["text"]):
            checks.append(_fact("xlsx_blank_footer", file, sheet=sheet))
        else:
            checks.append(_fact("xlsx_footer", file, sheet=sheet, text=parsed["text"]))
    elif op == "blank_header":
        checks.append(_fact("xlsx_blank_header", file, sheet=sheet))
    elif op == "blank_footer":
        checks.append(_fact("xlsx_blank_footer", file, sheet=sheet))

    return checks


def _shift_office_checks(
    checks: list[dict[str, Any]],
    target: str,
    *,
    col_at: int | None = None,
    row_at: int | None = None,
) -> None:
    """Move the checks made before an insert to the shifted addresses."""

    from openpyxl.utils import column_index_from_string, get_column_letter

    def shift_address(text: str) -> str:
        match = re.fullmatch(
            r"([A-Z]{1,3})([0-9]{1,7})(?::([A-Z]{1,3})([0-9]{1,7}))?",
            str(text).strip().upper(),
        )

        if not match:
            return text

        def one(letters: str, digits: str) -> str:
            col = column_index_from_string(letters)
            row = int(digits)

            if col_at is not None and col >= col_at:
                col += 1

            if row_at is not None and row >= row_at:
                row += 1

            return get_column_letter(col) + str(row)

        if match.group(3):
            return one(match.group(1), match.group(2)) + ":" + one(match.group(3), match.group(4))

        return one(match.group(1), match.group(2))

    def shift_letter(text: str) -> str:
        if not re.fullmatch(r"[A-Z]{1,3}", str(text).strip().upper()):
            return text

        col = column_index_from_string(str(text).strip().upper())

        if col_at is not None and col >= col_at:
            col += 1

        return get_column_letter(col)

    for item in checks:
        if item.get("file") != target or not str(item.get("kind") or "").startswith("xlsx_"):
            continue

        for key in ("address", "range"):
            if isinstance(item.get(key), str) and item.get(key):
                item[key] = shift_address(item[key])

        if isinstance(item.get("formula"), str):
            item["formula"] = office_build.shift_formula(
                item["formula"], col_at=col_at, row_at=row_at
            )

        for key in ("first", "last"):
            if isinstance(item.get(key), str) and item.get(key):
                item[key] = shift_letter(item[key])

        if isinstance(item.get("name"), str):
            item["name"] = re.sub(
                r"![A-Z]{1,3}[0-9]{1,7}(?::[A-Z]{1,3}[0-9]{1,7})?",
                lambda match: "!" + shift_address(match.group(0)[1:]),
                item["name"],
            )


def _office_facts(
    plan: dict[str, Any],
    files: list[str],
    deliverable: str,
) -> list[dict[str, Any]]:
    """Checks for Word and Excel deliverables from the plan step values."""

    targets = [name for name in files if office_build.is_office(name)]

    if not targets:
        return []

    checks: list[dict[str, Any]] = []
    file_names = {name.lower() for name in files}
    sheet_state: dict[str, str | None] = {name: None for name in targets}
    steps = [step for step in plan.get("steps") or [] if isinstance(step, dict)]

    for step in steps:
        target = office_build.step_target(step, files, deliverable)

        if target is None or step.get("needs_person"):
            # A step left to a person is not built, so the machine does not
            # demand its values either; it is reported as NEEDS PERSON.
            continue

        for raw in step.get("values") or []:
            value = str(raw)

            if " ".join(value.split()).lower() in file_names:
                continue

            parsed = office_build.parse_value(value, target)

            if parsed is None:
                if office_build.is_docx(target) and value.strip():
                    checks.append(_fact("doc_text", target, text=" ".join(value.split())))

                continue

            if office_build.is_docx(target):
                checks += _docx_checks(target, parsed)
            elif parsed["op"] == "insert_cols":
                _shift_office_checks(
                    checks, target, col_at=office_build._col_index(parsed["col"])
                )
            elif parsed["op"] == "insert_rows":
                _shift_office_checks(checks, target, row_at=int(parsed["row"]))
            else:
                checks += _xlsx_checks(target, parsed, sheet_state)

    # The file and its name must never bring a personal placeholder back.
    for target in targets:
        kind = "doc_no_personal" if office_build.is_docx(target) else "xlsx_no_personal"
        checks.append(_fact(kind, target))

    return checks


def _dedupe(checks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    seen: set[str] = set()
    unique: list[dict[str, Any]] = []

    for item in checks:
        key = json.dumps(item, ensure_ascii=False, sort_keys=True)

        if key in seen:
            continue

        seen.add(key)
        unique.append(item)

    return unique


def _plan_files(plan: dict[str, Any]) -> list[str]:
    raw = plan.get("output_files") or []

    if not isinstance(raw, list):
        raise ValueError("plan.output_files must be a list of file names")

    files: list[str] = []

    for item in raw:
        name = str(item).strip()

        if (
            not name
            or name in {".", ".."}
            or "/" in name
            or "\\" in name
            or ":" in name
            or Path(name).name != name
            or any(ord(character) < 32 for character in name)
        ):
            raise ValueError(
                f"plan.output_files must hold plain file names, got: {item!r}"
            )

        if name not in files:
            files.append(name)

    return files


def _is_html(name: str) -> bool:
    return Path(name).suffix.lower() in {".htm", ".html", ".xhtml"}


def _criterion_unit(
    text: str,
    files: list[str],
    html_ok: bool,
) -> tuple[list[dict[str, Any]], list[str]]:
    """Checks for one criterion or task; its owner is the single file it names."""

    lower = text.lower()
    mentioned = sorted(
        (name for name in files if name.lower() in lower),
        key=lambda name: lower.find(name.lower()),
    )
    # The criterion or task is about the page it names first (for example
    # "links in the menu of table_5.htm to table_1.htm ..."); other names
    # after it are link targets.
    owner = mentioned[0] if mentioned else None
    checks = _extract_unit(text, owner, files, html_ok)

    if len(mentioned) == 1 and "таблиц" in lower:
        checks.append(_fact("tag", owner, tag="table"))

    return checks, mentioned


def build_facts(
    plan: dict[str, Any],
    methodic_text: str = "",
) -> dict[str, Any]:
    """Turn a plan (and the methodic text) into the facts the check uses."""

    plan = office_build.sanitize_plan(plan)
    files = _plan_files(plan)

    if not files:
        # A check with no files to look at would pass 0/0 and hide a broken plan.
        raise ValueError(
            "plan.output_files is empty: there is nothing for the check to verify"
        )

    deliverable = str(plan.get("deliverable") or "")
    html_files = [name for name in files if _is_html(name)]
    html_ok = bool(html_files) and deliverable in {"html_pages", ""}
    criteria_raw = plan.get("check_criteria") or []

    if not isinstance(criteria_raw, list):
        raise ValueError("plan.check_criteria must be a list of strings")

    criteria = [str(item) for item in criteria_raw if str(item).strip()]
    tasks = [str(item) for item in plan.get("tasks") or []]
    steps = list(plan.get("steps") or [])

    checks: list[dict[str, Any]] = []

    for text in criteria + tasks:
        checks += _criterion_unit(text, files, html_ok)[0]

    needs_person: list[str] = []

    for step in steps:
        if isinstance(step, dict):
            text = f"{step.get('action') or ''} {step.get('details') or ''}"
        else:
            text = str(step)

        lower = text.lower()
        # The step's own file is the one named first in the step text; other
        # names after it are usually link targets.
        mentioned = sorted(
            (name for name in files if name.lower() in lower),
            key=lambda name: lower.find(name.lower()),
        )
        owner = mentioned[0] if mentioned else None
        checks += _extract_unit(text, owner, files, html_ok)

        if isinstance(step, dict):
            if html_ok:
                for value in step.get("values") or []:
                    _value_checks(checks, value, owner, files)

            if step.get("needs_person"):
                needs_person.append(
                    f"{step.get('step', '?')}. {step.get('action') or ''}".strip()
                )

    checks += _methodic_facts(methodic_text, files, html_ok)
    checks += _office_facts(plan, files, deliverable)

    plan_text = "\n".join(criteria + tasks + [str(step) for step in steps])

    if html_ok and re.search(r"<\s*title|\bTITLE\b", plan_text):
        for name in html_files:
            checks.append(_fact("title", name))

    checks = _dedupe(checks)

    coverage: list[dict[str, Any]] = []
    office = bool([name for name in files if office_build.is_office(name)])
    kinds_present = {check["kind"] for check in checks}

    for text in criteria:
        lower = text.lower()
        own, mentioned = _criterion_unit(text, files, html_ok)
        is_file_criterion = bool(mentioned) and re.search(r"созда|файл", lower) is not None
        covered = bool(own) or is_file_criterion

        # A criterion about what a picture shows needs a person's eyes.
        if re.search(r"по\s+рисун|рисун\w*\s+на|картинк", lower):
            covered = False

        if office and not html_ok:
            wanted = [kind for word, kind in OFFICE_CRITERION_KINDS if word in lower]
            covered = (
                re.search(r"созда|файл|книг[аи] должен|документ должен", lower) is not None
                or (bool(wanted) and any(kind in kinds_present for kind in wanted))
            )

        coverage.append({"text": text, "checked": bool(covered)})

    return {
        "deliverable": deliverable,
        "files": files,
        "html_files": html_files,
        "checks": checks,
        "criteria": coverage,
        "needs_person": needs_person,
    }


def _check_name(check: dict[str, Any]) -> str:
    file = check.get("file")
    prefix = f"{file}: " if file else "output: "
    kind = check["kind"]

    if kind == "title":
        return f"{file}: <title> has text"
    if kind == "tag":
        return f"{prefix}element <{check['tag']}> present"
    if kind == "attr":
        return f"{prefix}attribute {check['attr']}={check['value']} present"
    if kind == "attr_present":
        return f"{prefix}attribute {check['attr']} present"
    if kind == "phrase":
        return prefix + PHRASE_NAMES[check["phrase"]]
    if kind == "style":
        return prefix + STYLE_NAMES[check["style"]]
    if kind == "entity":
        return f"{prefix}{check['value']} present"
    if kind == "text":
        return f"{prefix}text «{check['text']}» present"
    if kind == "raw":
        return f"{prefix}{check['value']} present"
    if kind == "link":
        return f"{prefix}link to {check['href']} present"

    if kind == "doc_text":
        return f"{prefix}text «{check['text']}» present"
    if kind == "doc_source":
        return f"{prefix}source «{check['text']}» present"
    if kind == "doc_heading":
        return f"{prefix}heading {check['level']} «{check['text']}» present"
    if kind == "doc_font":
        return f"{prefix}font {check['font']} used"
    if kind == "doc_size":
        return f"{prefix}font size {check['pt']} pt used"
    if kind == "doc_orientation":
        return f"{prefix}page orientation {check['value']}"
    if kind == "doc_page_break":
        return f"{prefix}page break present"
    if kind == "doc_field":
        return f"{prefix}field {check['field']} present"
    if kind == "doc_header":
        return f"{prefix}header has «{check['text']}»"
    if kind == "doc_footer":
        return f"{prefix}footer has «{check['text']}»"
    if kind == "doc_blank_header":
        return f"{prefix}header is blank (no personal placeholders)"
    if kind == "doc_blank_footer":
        return f"{prefix}footer is blank (no personal placeholders)"
    if kind == "doc_no_personal":
        return f"{prefix}no personal placeholders (Фамилия студента, № группы, Ф.И.О.) in the file or its name"
    if kind == "doc_first_page":
        return f"{prefix}title page has no header/footer"
    if kind == "doc_list":
        return f"{prefix}list level {check['level']} has «{check['text']}»"
    if kind == "doc_bullet":
        return f"{prefix}bullet item «{check['text']}» present"
    if kind == "doc_table":
        return f"{prefix}table {check['rows']}x{check['cols']} present"
    if kind == "doc_image":
        return f"{prefix}picture present"
    if kind == "doc_margin":
        return f"{prefix}{check['side']} margin {check['cm']} cm"

    if kind == "xlsx_sheet":
        return f"{prefix}sheet «{check['sheet_name']}» present"

    where = f"{check['sheet']}!" if check.get("sheet") else ""

    if kind == "xlsx_cell":
        return f"{prefix}cell {where}{check['address']} = «{check['text']}»"
    if kind == "xlsx_number":
        return f"{prefix}cell {where}{check['address']} = {check['value']}"
    if kind == "xlsx_formula":
        return f"{prefix}cell {where}{check['address']} formula {check['formula']}"
    if kind == "xlsx_format":
        return f"{prefix}{where}{check['range']} number format {check['code']}"
    if kind == "xlsx_width":
        return f"{prefix}{where}column width {check['first']}:{check['last']} = {check['value']}"
    if kind == "xlsx_merged":
        return f"{prefix}{where}{check['range']} merged"
    if kind == "xlsx_border":
        return f"{prefix}{where}{check['range']} has borders"
    if kind == "xlsx_bold":
        return f"{prefix}{where}{check['range']} bold"
    if kind == "xlsx_italic":
        return f"{prefix}{where}{check['range']} italic"
    if kind == "xlsx_wrap":
        return f"{prefix}{where}{check['range']} wrap text"
    if kind == "xlsx_font_size":
        return f"{prefix}{where}{check['range']} font size {check['pt']} pt"
    if kind == "xlsx_font_name":
        return f"{prefix}{where}{check['range']} font {check['font']}"
    if kind == "xlsx_font_color":
        return f"{prefix}{where}{check['range']} font colour {check['colour']}"
    if kind == "xlsx_fill":
        return f"{prefix}{where}{check['range']} fill {check['colour']}"
    if kind == "xlsx_align":
        return f"{prefix}{where}{check['range']} alignment"
    if kind == "xlsx_chart":
        title = f" «{check['title']}»" if check.get("title") else ""
        return f"{prefix}chart {check['chart']}{title} present"
    if kind == "xlsx_header":
        return f"{prefix}{where}header has «{check['text']}»"
    if kind == "xlsx_footer":
        return f"{prefix}{where}footer has «{check['text']}»"
    if kind == "xlsx_blank_header":
        return f"{prefix}{where}header is blank (no personal placeholders)"
    if kind == "xlsx_blank_footer":
        return f"{prefix}{where}footer is blank (no personal placeholders)"
    if kind == "xlsx_no_personal":
        return f"{prefix}no personal placeholders (Фамилия студента, № группы, Ф.И.О.) in the workbook or its name"

    raise ValueError(f"unknown check kind: {kind}")


SCRIPT_TEMPLATE = '''#!/usr/bin/env python
"""Generated check for job "__JOB_NAME__".

Written by agent/auto_check.py from the job plan. Do not edit by hand.
Run:  .venv/Scripts/python.exe jobs/__JOB_NAME__/check_generated.py [--output DIR] [--json]
Exit code 0 means every machine check passed; 1 means at least one failed.
A criterion a machine cannot check is printed as NOT CHECKED CRITERION.
"""
from __future__ import annotations

import json
import re
import sys
from html.parser import HTMLParser
from pathlib import Path

JOB = Path(__file__).resolve().parent
DEFAULT_OUTPUT = JOB / "output"
DELIVERABLE = __DELIVERABLE__
FILES = __FILES__
CHECKS = __CHECKS__
CRITERIA = __CRITERIA__
NEEDS_PERSON = __NEEDS_PERSON__
PLACEHOLDERS = ("TODO", "TBD", "FIXME", "XXX", "{{", "}}", "заполнить", "ЗАПОЛНИТЬ")
PERSONAL_FIELDS = (
    ("ФИО", re.compile(r"фамили\\w*\\s+(?:и\\s+имя\\s+)?студент|ф\\.\\s*и\\.\\s*о|(?<![а-яёa-z])фио(?![а-яёa-z])|и\\.\\s*о\\.\\s*фамили\\w*|фамилия\\s+и\\.\\s*о", re.IGNORECASE)),
    ("группа", re.compile(r"(?:№|номер)\\s*групп|_+\\s*групп|групп\\w*\\s*_+", re.IGNORECASE)),
    ("курс", re.compile(r"_+\\s*курс", re.IGNORECASE)),
)


def personal_placeholders(text):
    raw = str(text or "")
    found = []

    for name, pattern in PERSONAL_FIELDS:
        if pattern.search(raw) and name not in found:
            found.append(name)

    if not found and re.search(r"_{3,}", raw):
        found.append("данные")

    return found
VOID_TAGS = {
    "area", "base", "br", "col", "embed", "frame", "hr", "img", "input",
    "link", "meta", "param", "source", "track", "wbr",
}
HTML_SUFFIXES = {".htm", ".html", ".xhtml"}
OFFICE_SUFFIXES = {".docx", ".xlsx", ".xlsm"}


class Page(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.elements = []
        self.stack = []
        self.nested_table = False
        self.parts = []

    @staticmethod
    def _attrs(attrs):
        return {
            str(key).lower(): ("" if value is None else str(value))
            for key, value in attrs
        }

    def _open(self, tag, attrs):
        tag = str(tag).lower()

        if tag == "table" and any(item in ("td", "th") for item in self.stack):
            self.nested_table = True

        if tag not in VOID_TAGS:
            self.stack.append(tag)

        self.elements.append((tag, self._attrs(attrs)))

    def handle_starttag(self, tag, attrs):
        self._open(tag, attrs)

    def handle_startendtag(self, tag, attrs):
        tag = str(tag).lower()
        clean = self._attrs(attrs)

        if tag == "table" and any(item in ("td", "th") for item in self.stack):
            self.nested_table = True

        self.elements.append((tag, clean))

    def handle_endtag(self, tag):
        tag = str(tag).lower()

        if tag in self.stack:
            while self.stack:
                item = self.stack.pop()

                if item == tag:
                    break

    def handle_data(self, data):
        self.parts.append(data)


def load(path):
    try:
        raw_bytes = path.read_bytes()
    except OSError as exc:
        return {"error": "cannot read: " + str(exc)}

    if not raw_bytes.strip():
        return {"error": "file is empty"}

    suffix = path.suffix.lower()

    if suffix in OFFICE_SUFFIXES:
        record = {
            "raw": "",
            "lower": "",
            "text": "",
            "page": None,
            "parse_error": "",
            "content": "",
            "office": None,
            "error": "",
        }

        try:
            if suffix == ".docx":
                record["office"] = extract_docx(path)
            else:
                record["office"] = extract_xlsx(path)
        except Exception as exc:
            record["office_error"] = str(exc)

        return record

    text = None

    for encoding in ("utf-8-sig", "cp1251"):
        try:
            text = raw_bytes.decode(encoding)
            break
        except (UnicodeDecodeError, UnicodeError):
            continue

    if text is None:
        return {"error": "cannot decode the text (tried UTF-8 and CP1251)"}

    record = {
        "raw": text,
        "lower": text.lower(),
        "text": " ".join(text.split()),
        "page": None,
        "parse_error": "",
        "content": "",
    }

    if path.suffix.lower() in HTML_SUFFIXES:
        page = Page()

        try:
            page.feed(text)
            page.close()
        except Exception as exc:
            record["parse_error"] = str(exc)

        record["page"] = page
        record["content"] = re.sub(r"\\s+", " ", " ".join(page.parts)).strip()

    return record


def format_error(path, record):
    suffix = path.suffix.lower()

    if suffix in HTML_SUFFIXES:
        if record.get("parse_error"):
            return "HTML parse error: " + record["parse_error"][:120]

        page = record.get("page")

        if page is None:
            return "HTML was not parsed"

        tags = {tag for tag, _ in page.elements}

        if "html" not in tags:
            return "no <html> element"

        if "body" not in tags:
            return "no <body> element"

        return ""

    if suffix == ".py":
        try:
            compile(record["raw"], path.name, "exec")
        except SyntaxError as exc:
            return "Python syntax error: " + str(exc)

        return ""

    if suffix == ".docx":
        try:
            from docx import Document

            Document(str(path))
        except Exception as exc:
            return "cannot open the DOCX: " + str(exc)

        return ""

    if suffix in {".xlsx", ".xlsm"}:
        try:
            from openpyxl import load_workbook

            workbook = load_workbook(str(path), read_only=True)
            workbook.close()
        except Exception as exc:
            return "cannot open the XLSX: " + str(exc)

        return ""

    return ""


def pages(records, file):
    if file:
        record = records.get(file)
        return [record] if record and record.get("page") is not None else []

    return [
        record
        for record in records.values()
        if record.get("page") is not None
    ]


def _norm(text):
    return " ".join(str(text if text is not None else "").split()).lower()


def extract_docx(path):
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(str(path))
    parts = []
    paragraphs = []
    headings = []
    list_items = []
    fonts = set()
    sizes = set()

    def add_runs(par):
        for run in par.runs:
            if run.font.name:
                fonts.add(str(run.font.name).lower())
            if run.font.size is not None:
                sizes.add(round(float(run.font.size.pt), 1))

    for par in doc.paragraphs:
        text = par.text
        parts.append(text)
        add_runs(par)
        style = ""
        try:
            style = par.style.name if par.style is not None else ""
        except Exception:
            style = ""
        low_style = str(style).lower()
        level = 0
        if low_style.startswith("heading"):
            digits = "".join(ch for ch in low_style if ch.isdigit())
            level = int(digits) if digits else 1
            headings.append({"level": level, "text": _norm(text)})
            list_items.append({"text": _norm(text), "level": level, "style": low_style})
        elif low_style.startswith("list number"):
            digits = "".join(ch for ch in low_style if ch.isdigit())
            list_items.append({"text": _norm(text), "level": int(digits) if digits else 1, "style": low_style})
        elif low_style.startswith("list bullet"):
            list_items.append({"text": _norm(text), "level": 0, "style": low_style})
        paragraphs.append({
            "text": _norm(text),
            "style": low_style,
            "page_break": 'w:type="page"' in par._p.xml,
            "level": level,
        })

    tables = []

    for table in doc.tables:
        rows = []

        for row in table.rows:
            cells = []

            for cell in row.cells:
                cells.append(cell.text)
                parts.append(cell.text)

                for par in cell.paragraphs:
                    add_runs(par)

            rows.append(cells)

        tables.append(rows)

    sections = []
    header_text = []
    footer_text = []
    different_first = False
    xml_parts = [doc.element.body.xml]

    for section in doc.sections:
        h = " ".join(p.text for p in section.header.paragraphs)
        f = " ".join(p.text for p in section.footer.paragraphs)
        header_text.append(h)
        footer_text.append(f)
        parts.append(h)
        parts.append(f)

        for par in section.header.paragraphs:
            add_runs(par)

        for par in section.footer.paragraphs:
            add_runs(par)

        xml_parts.append(section.header._element.xml)
        xml_parts.append(section.footer._element.xml)
        width = float(section.page_width or 0)
        height = float(section.page_height or 0)
        margins = {}

        for side in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
            value = getattr(section, side)
            margins[side] = round(float(value.cm), 2) if value is not None else None

        flag = bool(section.different_first_page_header_footer)
        different_first = different_first or flag
        sections.append({"landscape": width > height, "different_first": flag, "margins": margins})

    for name in ("Normal", "Heading 1", "Heading 2", "Heading 3"):
        try:
            style = doc.styles[name]
        except Exception:
            continue

        if style.font.name:
            fonts.add(str(style.font.name).lower())

        if style.font.size is not None:
            sizes.add(round(float(style.font.size.pt), 1))

    fields = []

    for part in (doc.element.body,) + tuple(
        element
        for section in doc.sections
        for element in (section.header._element, section.footer._element)
    ):
        for node in part.iter(qn("w:instrText")):
            fields.append(node.text or "")

    images = sum(xml.count("r:embed=") for xml in xml_parts)
    page_break = any(item["page_break"] for item in paragraphs) or any(
        'w:type="page"' in xml for xml in xml_parts
    )

    return {
        "paragraphs": paragraphs,
        "headings": headings,
        "list_items": list_items,
        "tables": tables,
        "sections": sections,
        "fonts": sorted(fonts),
        "sizes": sorted(sizes),
        "fields": fields,
        "images": images,
        "text": _norm(" ".join(parts)),
        "header": _norm(" ".join(header_text)),
        "footer": _norm(" ".join(footer_text)),
        "page_break": page_break,
        "different_first": different_first,
    }


def extract_xlsx(path):
    from openpyxl import load_workbook

    workbook = load_workbook(str(path), data_only=False)
    sheets = {}

    for ws in workbook.worksheets:
        cells = {}
        max_row = min(ws.max_row or 0, 500)
        max_col = min(ws.max_column or 0, 100)

        for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
            for cell in row:
                value = cell.value
                fill = ""
                font_colour = ""

                try:
                    if cell.fill is not None and cell.fill.fill_type == "solid" and cell.fill.start_color is not None and cell.fill.start_color.rgb:
                        fill = str(cell.fill.start_color.rgb)
                except Exception:
                    fill = ""

                try:
                    if cell.font is not None and cell.font.color is not None and cell.font.color.rgb:
                        font_colour = str(cell.font.color.rgb)
                except Exception:
                    font_colour = ""

                font = cell.font
                align = cell.alignment
                bold = bool(font.bold) if font is not None else False
                italic = bool(font.italic) if font is not None else False
                wrap = bool(align.wrap_text) if align is not None else False
                halign = (align.horizontal or "") if align is not None else ""
                valign = (align.vertical or "") if align is not None else ""
                name = (font.name or "") if font is not None else ""
                size = float(font.size) if font is not None and font.size else 0.0
                has_border = any(
                    getattr(edge, "style", None)
                    for edge in (cell.border.left, cell.border.right, cell.border.top, cell.border.bottom)
                )

                if value is None and not (bold or italic or wrap or has_border or fill or halign or valign or font_colour or name):
                    continue

                formula = value if isinstance(value, str) and value.startswith("=") else ""
                cells[cell.coordinate] = {
                    "value": value,
                    "formula": formula,
                    "number_format": str(cell.number_format),
                    "bold": bold,
                    "italic": italic,
                    "wrap": wrap,
                    "halign": halign,
                    "valign": valign,
                    "font": name,
                    "size": round(size, 1),
                    "fill": fill,
                    "font_colour": font_colour,
                    "border": bool(has_border),
                }

        widths = {}

        for key, dim in ws.column_dimensions.items():
            if dim.width:
                widths[str(key).upper()] = float(dim.width)

        sheets[ws.title] = {
            "cells": cells,
            "merged": sorted(str(item).upper() for item in ws.merged_cells.ranges),
            "widths": widths,
            "header": _norm(ws.oddHeader.center.text or ""),
            "footer": _norm(ws.oddFooter.center.text or ""),
        }

    charts = []

    for sheet in getattr(workbook, "chartsheets", []):
        for chart in getattr(sheet, "_charts", []):
            title = ""

            try:
                if chart.title is not None:
                    title = "".join(
                        run.t for paragraph in chart.title.tx.rich.p for run in (paragraph.r or [])
                    )
            except Exception:
                title = ""

            charts.append({"type": type(chart).__name__, "title": _norm(title), "sheet": sheet.title})

    return {"sheets": sheets, "charts": charts}


def _area(area):
    match = re.fullmatch(r"([A-Z]{1,3})([0-9]{1,7})(?::([A-Z]{1,3})([0-9]{1,7}))?", str(area).upper())

    if not match:
        return []

    from openpyxl.utils import column_index_from_string, get_column_letter

    c1 = column_index_from_string(match.group(1))
    r1 = int(match.group(2))
    c2 = column_index_from_string(match.group(3)) if match.group(3) else c1
    r2 = int(match.group(4)) if match.group(4) else r1
    return [get_column_letter(c) + str(r) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def office_records(records, file):
    if file:
        record = records.get(file)
        return [record] if record and record.get("office") else []

    return [record for record in records.values() if record.get("office")]


def _sheet_views(books, sheet):
    views = []

    for book in books:
        if sheet in book["sheets"]:
            views.append(book["sheets"][sheet])
        elif not sheet:
            views.extend(book["sheets"].values())

    return views


def evaluate_office(check, records):
    kind = check["kind"]
    file = check.get("file")
    found = office_records(records, file)

    if not found:
        record = records.get(file) if file else None

        if record is not None and record.get("office_error"):
            return False, "cannot open the file: " + str(record["office_error"])[:160]

        return False, "file is missing or is not a readable Office file"

    if kind.startswith("doc_"):
        docs = [record["office"] for record in found if "paragraphs" in record["office"]]

        if not docs:
            return False, "not a Word document"

        if kind in ("doc_text", "doc_source"):
            want = _norm(check["text"])

            for doc in docs:
                if want in doc["text"]:
                    return True, ""

            return False, "source not found" if kind == "doc_source" else "text not found"

        if kind == "doc_heading":
            want = _norm(check["text"])
            level = int(check["level"])

            for doc in docs:
                if any(item["level"] == level and item["text"] == want for item in doc["headings"]):
                    return True, ""

            return False, "no heading level " + str(level)

        if kind == "doc_font":
            want = _norm(check["font"])

            for doc in docs:
                if want in doc["fonts"]:
                    return True, ""

            return False, "font not used"

        if kind == "doc_size":
            want = float(check["pt"])

            for doc in docs:
                if any(abs(size - want) < 0.6 for size in doc["sizes"]):
                    return True, ""

            return False, "font size not used"

        if kind == "doc_orientation":
            want = check["value"] == "landscape"

            for doc in docs:
                if any(bool(section["landscape"]) == want for section in doc["sections"]):
                    return True, ""

            return False, "no section with orientation " + str(check["value"])

        if kind == "doc_page_break":
            if any(doc["page_break"] for doc in docs):
                return True, ""

            return False, "no page break"

        if kind == "doc_field":
            want = str(check["field"]).upper()

            for doc in docs:
                if any(want in str(item).upper() for item in doc["fields"]):
                    return True, ""

            return False, "no " + want + " field"

        if kind == "doc_header":
            want = _norm(check["text"])

            if any(want in doc["header"] for doc in docs):
                return True, ""

            return False, "header text not found"

        if kind == "doc_footer":
            want = _norm(check["text"])

            if any(want in doc["footer"] for doc in docs):
                return True, ""

            return False, "footer text not found"

        if kind == "doc_blank_header":
            if all(not doc["header"] for doc in docs):
                return True, ""

            return False, "header is not blank"

        if kind == "doc_blank_footer":
            if all(not doc["footer"] for doc in docs):
                return True, ""

            return False, "footer is not blank"

        if kind == "doc_no_personal":
            haystack = " ".join([str(file or "")] + [doc["text"] for doc in docs])
            found = personal_placeholders(haystack)

            if found:
                return False, "personal placeholder left: " + ", ".join(found)

            return True, ""

        if kind == "doc_first_page":
            if any(doc["different_first"] for doc in docs):
                return True, ""

            return False, "first page is not different"

        if kind == "doc_list":
            want = _norm(check["text"])
            level = int(check["level"])

            for doc in docs:
                if any(item["level"] == level and item["text"] == want for item in doc["list_items"]):
                    return True, ""

            return False, "no list item at level " + str(level)

        if kind == "doc_bullet":
            want = _norm(check["text"])

            for doc in docs:
                if any(item["text"] == want and "bullet" in item["style"] for item in doc["list_items"]):
                    return True, ""

            return False, "no bullet item"

        if kind == "doc_table":
            rows = int(check["rows"])
            cols = int(check["cols"])

            for doc in docs:
                for table in doc["tables"]:
                    if len(table) == rows and max((len(row) for row in table), default=0) == cols:
                        return True, ""

            return False, "no table " + str(rows) + "x" + str(cols)

        if kind == "doc_image":
            if any(doc["images"] > 0 for doc in docs):
                return True, ""

            return False, "no picture"

        if kind == "doc_margin":
            want = float(check["cm"])
            side = check["side"]

            for doc in docs:
                for section in doc["sections"]:
                    value = section["margins"].get(side + "_margin")

                    if value is not None and abs(value - want) <= 0.15:
                        return True, ""

            return False, "margin is not " + str(check["cm"]) + " cm"

        return False, "unknown check kind: " + kind

    if kind.startswith("xlsx_"):
        books = [record["office"] for record in found if "sheets" in record["office"]]

        if not books:
            return False, "not an Excel workbook"

        sheet = check.get("sheet")

        if kind == "xlsx_sheet":
            if any(str(check["sheet_name"]) in book["sheets"] for book in books):
                return True, ""

            return False, "no such sheet"

        if kind == "xlsx_chart":
            families = {
                "bar": "BarChart",
                "pie": "PieChart",
                "doughnut": "DoughnutChart",
                "line": "LineChart",
                "area": "AreaChart",
            }
            class_name = families.get(check["chart"], check["chart"])
            title = _norm(check.get("title") or "")

            for book in books:
                for chart in book["charts"]:
                    if chart["type"] == class_name and (not title or title in chart["title"]):
                        return True, ""

            return False, "no chart of this type" + (" and title" if title else "")

        if kind == "xlsx_no_personal":
            parts = [str(file or "")]

            for book in books:
                parts.extend(str(name) for name in book["sheets"].keys())

                for view in book["sheets"].values():
                    parts.append(str(view.get("header") or ""))
                    parts.append(str(view.get("footer") or ""))

                    for cell in view["cells"].values():
                        value = cell.get("value")

                        if value is not None:
                            parts.append(str(value))

                for chart in book["charts"]:
                    parts.append(str(chart.get("title") or ""))

            found = personal_placeholders(" ".join(parts))

            if found:
                return False, "personal placeholder left: " + ", ".join(found)

            return True, ""

        views = _sheet_views(books, sheet)

        if not views:
            return False, "sheet not found"

        if kind in ("xlsx_blank_header", "xlsx_blank_footer"):
            key = "header" if kind == "xlsx_blank_header" else "footer"

            if any(not view[key] for view in views):
                return True, ""

            return False, key + " is not blank"

        if kind in ("xlsx_header", "xlsx_footer"):
            key = "header" if kind == "xlsx_header" else "footer"
            want = _norm(check["text"])

            if kind == "xlsx_footer" and want in {"дата", "текущая дата", "date"}:
                want = "&d"

            if any(want in view[key] for view in views):
                return True, ""

            return False, key + " text not found"

        if kind == "xlsx_merged":
            area = str(check["range"]).upper()

            if any(area in view["merged"] for view in views):
                return True, ""

            return False, "range is not merged"

        if kind == "xlsx_width":
            letters = _area(str(check["first"]) + "1:" + str(check["last"]) + "1")
            want = float(check["value"])

            for view in views:
                ok = True

                for coordinate in letters:
                    letter = "".join(ch for ch in coordinate if ch.isalpha())
                    value = view["widths"].get(letter)

                    if value is None or abs(value - want) > 0.6:
                        ok = False
                        break

                if ok and letters:
                    return True, ""

            return False, "column width differs"

        coords = _area(check.get("range") or check.get("address") or "")

        if not coords:
            return False, "bad cell address"

        if kind == "xlsx_cell":
            want = _norm(check["text"])

            for view in views:
                for coordinate in coords:
                    cell = view["cells"].get(coordinate)

                    if cell is not None and _norm(cell["value"]) == want:
                        return True, ""

            return False, "cell value differs"

        if kind == "xlsx_number":
            want = float(check["value"])

            for view in views:
                for coordinate in coords:
                    cell = view["cells"].get(coordinate)

                    try:
                        if cell is not None and abs(float(cell["value"]) - want) <= 1e-6:
                            return True, ""
                    except (TypeError, ValueError):
                        continue

            return False, "cell number differs"

        if kind == "xlsx_formula":
            want = str(check["formula"]).replace(" ", "").upper()

            for view in views:
                for coordinate in coords:
                    cell = view["cells"].get(coordinate)

                    if cell is not None and cell["formula"] and str(cell["formula"]).replace(" ", "").upper() == want:
                        return True, ""

            return False, "formula differs"

        def all_cells(predicate):
            for view in views:
                if all(predicate(view["cells"].get(coordinate) or {}) for coordinate in coords):
                    return True

            return False

        if kind == "xlsx_format":
            code = str(check["code"])

            if all_cells(lambda cell: str(cell.get("number_format", "")) == code):
                return True, ""

            return False, "number format is not " + code

        if kind == "xlsx_border":
            if all_cells(lambda cell: bool(cell.get("border"))):
                return True, ""

            return False, "no border on every cell of the range"

        if kind == "xlsx_bold":
            if all_cells(lambda cell: bool(cell.get("bold"))):
                return True, ""

            return False, "not bold"

        if kind == "xlsx_italic":
            if all_cells(lambda cell: bool(cell.get("italic"))):
                return True, ""

            return False, "not italic"

        if kind == "xlsx_wrap":
            if all_cells(lambda cell: bool(cell.get("wrap"))):
                return True, ""

            return False, "no wrap"

        if kind == "xlsx_font_size":
            want = float(check["pt"])

            if all_cells(lambda cell: abs(float(cell.get("size") or 0) - want) < 0.6):
                return True, ""

            return False, "font size differs"

        if kind == "xlsx_font_name":
            want = _norm(check["font"])

            if all_cells(lambda cell: _norm(cell.get("font")) == want):
                return True, ""

            return False, "font name differs"

        if kind == "xlsx_font_color":
            want = str(check["colour"])[-6:].upper()

            if all_cells(lambda cell: str(cell.get("font_colour", ""))[-6:].upper() == want):
                return True, ""

            return False, "font colour differs"

        if kind == "xlsx_fill":
            want = str(check["colour"])[-6:].upper()

            if all_cells(lambda cell: str(cell.get("fill", ""))[-6:].upper() == want):
                return True, ""

            return False, "fill colour differs"

        if kind == "xlsx_align":
            halign = check.get("halign")
            valign = check.get("valign")

            def aligned(cell):
                if halign and cell.get("halign") != halign:
                    return False

                if valign and cell.get("valign") != valign:
                    return False

                return True

            if all_cells(aligned):
                return True, ""

            return False, "alignment differs"

        return False, "unknown check kind: " + kind

    return False, "unknown check kind: " + kind


def evaluate(check, records):
    kind = check["kind"]

    if kind.startswith("doc_") or kind.startswith("xlsx_"):
        return evaluate_office(check, records)
    file = check.get("file")
    found = pages(records, file)

    if kind == "files_exist":
        return True, ""

    if not found:
        return False, "file is missing or is not an HTML page"

    if kind == "title":
        for record in found:
            if re.search(r"<title[^>]*>\\s*[^<\\s]", record["lower"]):
                return True, ""

        return False, "no <title> with text"

    if kind == "tag":
        tag = check["tag"].lower()

        for record in found:
            if any(item == tag for item, _ in record["page"].elements):
                return True, ""

        return False, "no <" + tag + "> element"

    if kind == "attr":
        attr = check["attr"].lower()
        want = str(check["value"]).strip().lower()

        for record in found:
            for _, attrs in record["page"].elements:
                if attr in attrs and attrs[attr].strip().strip("\\"'").lower() == want:
                    return True, ""

        return False, "no element with " + attr + "=" + str(check["value"])

    if kind == "attr_present":
        attr = check["attr"].lower()

        for record in found:
            for _, attrs in record["page"].elements:
                if attr in attrs and attrs[attr].strip() != "":
                    return True, ""

        return False, "no element with attribute " + attr

    if kind == "entity":
        want = str(check["value"]).lower()

        for record in found:
            if want in record["lower"]:
                return True, ""

        return False, str(check["value"]) + " not found"

    if kind == "phrase":
        phrase = check["phrase"]

        for record in found:
            page = record["page"]
            elements = page.elements

            if phrase == "nested_table" and page.nested_table:
                return True, ""

            if phrase == "merged_cells" and any(
                (attrs.get("colspan", "").strip().isdigit() and int(attrs["colspan"]) > 1)
                or (attrs.get("rowspan", "").strip().isdigit() and int(attrs["rowspan"]) > 1)
                for _, attrs in elements
            ):
                return True, ""

            if phrase == "h_align" and any("align" in attrs for _, attrs in elements):
                return True, ""

            if phrase == "v_align" and any(
                "valign" in attrs
                or "vertical-align" in attrs.get("style", "").lower()
                for _, attrs in elements
            ):
                return True, ""

            if phrase == "colors" and any(
                "bgcolor" in attrs
                or "color" in attrs
                or "color" in attrs.get("style", "").lower()
                for _, attrs in elements
            ):
                return True, ""

            if phrase == "dimensions" and any(
                "width" in attrs or "height" in attrs for _, attrs in elements
            ):
                return True, ""

            if phrase == "links" and any(
                tag == "a" and attrs.get("href", "").strip()
                for tag, attrs in elements
            ):
                return True, ""

        return False, "not found"

    if kind == "style":
        style = check["style"]

        for record in found:
            lower = record["lower"]

            if style == "arial" and "arial" in lower:
                return True, ""

            if style == "yellow" and (
                "yellow" in lower or "#ffff00" in lower or "#ff0" in lower
            ):
                return True, ""

            if style == "bold" and re.search(
                r"<b[\\s>]|<strong[\\s>]|font-weight\\s*:\\s*(bold|[6-9]00)", lower
            ):
                return True, ""

            if style == "italic" and re.search(
                r"<i[\\s>]|<em[\\s>]|font-style\\s*:\\s*italic", lower
            ):
                return True, ""

        return False, "not found"

    if kind == "raw":
        want = re.sub(r"\\s+", " ", str(check["value"])).strip().lower()

        for record in found:
            if want in re.sub(r"\\s+", " ", record["raw"]).lower():
                return True, ""

        return False, str(check["value"]) + " not found"

    if kind == "text":
        want = re.sub(r"\\s+", " ", str(check["text"])).strip().lower()

        for record in found:
            if want in record["content"].lower() or want in record["lower"]:
                return True, ""

        return False, "text not found"

    if kind == "link":
        href = str(check["href"]).strip().strip("/").lower()

        for record in found:
            for tag, attrs in record["page"].elements:
                if tag == "a" and attrs.get("href", "").strip().strip("/").lower() == href:
                    return True, ""

        return False, "no <a href=\\"" + str(check["href"]) + "\\">"

    return False, "unknown check kind: " + str(kind)


def main(argv):
    output = DEFAULT_OUTPUT
    as_json = "--json" in argv

    for index, arg in enumerate(argv):
        if arg == "--output" and index + 1 < len(argv):
            output = Path(argv[index + 1]).expanduser().resolve()

    results = []
    records = {}

    for name in FILES:
        path = output / name

        if not path.is_file():
            results.append(("FAIL", name + ": file exists and is not empty", "file is missing"))
            continue

        record = load(path)

        if record.get("error"):
            results.append(("FAIL", name + ": file exists and is not empty", record["error"]))
            continue

        results.append(("PASS", name + ": file exists and is not empty", ""))
        error = format_error(path, record)
        results.append(("FAIL" if error else "PASS", name + ": opens and parses", error))
        records[name] = record

        if any(marker in record["raw"] for marker in PLACEHOLDERS):
            found = next(marker for marker in PLACEHOLDERS if marker in record["raw"])
            results.append(("FAIL", name + ": no placeholder text", "found " + repr(found)))
        else:
            results.append(("PASS", name + ": no placeholder text", ""))

    for check in CHECKS:
        ok, detail = evaluate(check, records)
        results.append(("PASS" if ok else "FAIL", check["name"], detail))

    passed = sum(1 for status, _, _ in results if status == "PASS")
    failed = len(results) - passed
    not_checked = [item["text"] for item in CRITERIA if not item["checked"]]

    for status, name, detail in results:
        line = status + "  " + name

        if status == "FAIL" and detail:
            line += "  [" + str(detail)[:160] + "]"

        print(line)

    print()

    for item in CRITERIA:
        if item["checked"]:
            print("CHECKED CRITERION: " + item["text"])
        else:
            print("NOT CHECKED CRITERION (a person must check this): " + item["text"])

    if CRITERIA:
        print()

    for item in NEEDS_PERSON:
        print("NEEDS PERSON (a person must do this step): " + item)

    if NEEDS_PERSON:
        print()

    print(
        "TOTAL: "
        + str(passed)
        + "/"
        + str(len(results))
        + " passed, "
        + str(failed)
        + " failed, "
        + str(len(not_checked))
        + " criteria not checked"
    )
    result = "PASS" if failed == 0 else "FAIL"
    print("RESULT: " + result)

    if as_json:
        print(
            json.dumps(
                {
                    "result": result,
                    "passed": passed,
                    "total": len(results),
                    "failed": failed,
                    "not_checked": len(not_checked),
                    "failures": [
                        (name + ": " + str(detail)) if detail else name
                        for status, name, detail in results
                        if status == "FAIL"
                    ],
                    "not_checked_items": not_checked,
                    "needs_person_items": NEEDS_PERSON,
                    "criteria": CRITERIA,
                },
                ensure_ascii=False,
            )
        )

    return 0 if failed == 0 else 1


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    raise SystemExit(main(sys.argv[1:]))
'''


def build_script(plan: dict[str, Any], job_name: str, methodic_text: str = "") -> str:
    """The text of the generated check script for one plan."""

    facts = build_facts(plan, methodic_text)
    checks = []

    for check in facts["checks"]:
        item = dict(check)
        item["name"] = _check_name(item)
        checks.append(item)

    # Python literals, not JSON: the values are embedded in a Python file.
    replacements = {
        "__JOB_NAME__": re.sub(r"[^A-Za-z0-9_.-]+", "_", str(job_name)) or "job",
        "__DELIVERABLE__": repr(facts["deliverable"]),
        "__FILES__": pprint.pformat(facts["files"], width=100),
        "__CHECKS__": pprint.pformat(checks, width=100, sort_dicts=False),
        "__CRITERIA__": pprint.pformat(facts["criteria"], width=100, sort_dicts=False),
        "__NEEDS_PERSON__": pprint.pformat(
            facts.get("needs_person") or [], width=100
        ),
    }
    text = SCRIPT_TEMPLATE

    for key, value in replacements.items():
        text = text.replace(key, value)

    return text


def generate_check(job: Path, plan: dict[str, Any] | None = None) -> Path:
    """Write <job>/check_generated.py from <job>/plan.json; return its path."""

    job = Path(job).expanduser().resolve()
    plan_path = job / "plan.json"

    if plan is None:
        if not plan_path.is_file():
            raise FileNotFoundError(f"plan.json not found in the job folder: {job}")

        plan = json.loads(plan_path.read_text(encoding="utf-8"))

    if not isinstance(plan, dict):
        raise ValueError("plan.json must hold a JSON object")

    methodic_path = job / "methodic.txt"
    methodic_text = (
        methodic_path.read_text(encoding="utf-8") if methodic_path.is_file() else ""
    )

    # Lines read from rendered drawn pages are picture text: they never
    # produce checks, so a criterion that comes only from a picture stays
    # NOT CHECKED.
    from agent.methodic_plan import strip_vision_text

    methodic_text = strip_vision_text(methodic_text)
    script = build_script(plan, job.name, methodic_text)
    target = (job / CHECK_SCRIPT_NAME).resolve()

    if target.parent != job:
        raise ValueError(f"the check script must stay inside the job folder: {target}")

    target.write_text(script, encoding="utf-8")

    return target


def _last_json_object(text: str) -> dict[str, Any] | None:
    for line in reversed(text.splitlines()):
        line = line.strip()

        if not line.startswith("{"):
            continue

        try:
            data = json.loads(line)
        except json.JSONDecodeError:
            continue

        if isinstance(data, dict):
            return data

    return None


def run_check(
    job: Path,
    python: str | None = None,
    timeout: float = CHECK_TIMEOUT_SECONDS,
) -> dict[str, Any]:
    """Run <job>/check_generated.py and return its result as a dict.

    status is "pass", "fail" or "error". A crash, a timeout, a missing
    script or a broken reply is "error" with a message, never a pass.
    """

    job = Path(job).expanduser().resolve()
    script = job / CHECK_SCRIPT_NAME

    if not script.is_file():
        return {
            "status": "error",
            "error": f"{CHECK_SCRIPT_NAME} is missing in {job}",
            "passed": 0,
            "total": 0,
            "failed": 0,
            "not_checked": 0,
            "failures": [],
            "not_checked_items": [],
            "needs_person_items": [],
            "criteria": [],
        }

    environment = dict(os.environ)
    environment["PYTHONIOENCODING"] = "utf-8"

    try:
        proc = subprocess.run(
            [python or sys.executable, str(script), "--json"],
            cwd=str(job),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            env=environment,
        )
    except subprocess.TimeoutExpired:
        return {
            "status": "error",
            "error": f"the check script did not finish in {timeout} s",
            "passed": 0,
            "total": 0,
            "failed": 0,
            "not_checked": 0,
            "failures": [],
            "not_checked_items": [],
            "needs_person_items": [],
            "criteria": [],
        }
    except OSError as exc:
        return {
            "status": "error",
            "error": f"cannot start the check script: {exc}",
            "passed": 0,
            "total": 0,
            "failed": 0,
            "not_checked": 0,
            "failures": [],
            "not_checked_items": [],
            "needs_person_items": [],
            "criteria": [],
        }

    payload = _last_json_object(proc.stdout or "")
    base = {
        "passed": 0,
        "total": 0,
        "failed": 0,
        "not_checked": 0,
        "failures": [],
        "not_checked_items": [],
        "needs_person_items": [],
        "criteria": [],
    }

    if payload is None:
        detail = ((proc.stderr or "") + "\n" + (proc.stdout or "")).strip()[-800:]
        return {
            **base,
            "status": "error",
            "error": (
                f"the check script crashed (exit {proc.returncode}): {detail}"
            ),
        }

    result = payload.get("result")

    if result not in {"PASS", "FAIL"}:
        return {
            **base,
            "status": "error",
            "error": f"the check script printed an unknown result: {result!r}",
        }

    if (proc.returncode == 0) != (result == "PASS"):
        return {
            **base,
            "status": "error",
            "error": (
                f"the check script printed {result} but exited with "
                f"code {proc.returncode}"
            ),
        }

    return {
        "status": "pass" if result == "PASS" else "fail",
        "error": "",
        "passed": int(payload.get("passed") or 0),
        "total": int(payload.get("total") or 0),
        "failed": int(payload.get("failed") or 0),
        "not_checked": int(payload.get("not_checked") or 0),
        "failures": [str(item) for item in payload.get("failures") or []],
        "not_checked_items": [
            str(item) for item in payload.get("not_checked_items") or []
        ],
        "needs_person_items": [
            str(item) for item in payload.get("needs_person_items") or []
        ],
        "criteria": payload.get("criteria") or [],
    }
