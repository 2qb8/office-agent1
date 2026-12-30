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
            for value in step.get("values") or []:
                _value_checks(checks, value, owner, files)

            if step.get("needs_person"):
                needs_person.append(
                    f"{step.get('step', '?')}. {step.get('action') or ''}".strip()
                )

    checks += _methodic_facts(methodic_text, files, html_ok)

    plan_text = "\n".join(criteria + tasks + [str(step) for step in steps])

    if html_ok and re.search(r"<\s*title|\bTITLE\b", plan_text):
        for name in html_files:
            checks.append(_fact("title", name))

    checks = _dedupe(checks)

    coverage: list[dict[str, Any]] = []

    for text in criteria:
        lower = text.lower()
        own, mentioned = _criterion_unit(text, files, html_ok)
        covered = bool(own) or (
            bool(mentioned) and re.search(r"созда|файл", lower) is not None
        )

        # A criterion about what a picture shows needs a person's eyes.
        if re.search(r"по\s+рисун|рисун\w*\s+на|картинк", lower):
            covered = False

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
VOID_TAGS = {
    "area", "base", "br", "col", "embed", "frame", "hr", "img", "input",
    "link", "meta", "param", "source", "track", "wbr",
}
HTML_SUFFIXES = {".htm", ".html", ".xhtml"}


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


def evaluate(check, records):
    kind = check["kind"]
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
