"""Turn an assignment document into a finished, checked report.

The stages are separate on purpose: each one is small enough for the bundled
model, and each one leaves a record the next stage can check.

    read     the assignment: text, tasks, code listings, pictures
    do       write the code, compile it, run it; keep the real output
    compose  a report spec: sections and blocks, from the assignment and
             the evidence
    build    report.build renders the spec with real formatting
    check    report.check compares the docx with the spec and the files

Nothing in the report is invented. A console block holds the text the
program printed, a listing is the file that was compiled, and a picture is
one that came out of the assignment or a real screenshot. When the work
cannot run — no JDK, no server — the pipeline stops and says so instead of
writing a report about a run that never happened.
"""

from __future__ import annotations

import json
import os
import re
import shlex
import shutil
from collections.abc import Iterator
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table

from agent import ocr
from agent.registry import build_registry

CODE_STARTS = (
    "import ",
    "package ",
    "public ",
    "private ",
    "protected ",
    "class ",
    "static ",
    "final ",
    "@",
    "//",
    "/*",
    "*",
    "}",
)

TASK_LINE = re.compile(
    r"^(?:\d+[.)]|Шаг\s+\d+[.:)]?|Step\s+\d+[.:)]?)\s+\S",
    re.IGNORECASE,
)
BULLET_LINE = re.compile(r"^[–—-]\s+\S")
SECTION_HEADING = re.compile(
    r"^(?:\d+\.\s+)?(?:Задание|Краткая теория|Теория|"
    r"Теоретические сведения|Ход работы|Порядок выполнения|"
    r"Код и пояснения|Выводы|Команды приложения)"
    r"(?:\s+по\s+части\s*\d+)?\s*$",
    re.IGNORECASE,
)
TASK_SECTION = re.compile(
    r"^(?:\d+\.\s+)?(?:Задание|Цель работы)\s*$",
    re.IGNORECASE,
)
THEORY_HEADING = re.compile(
    r"^\d*\.?\s*(?:Краткая теория|Теория|Теоретические сведения)\s*$",
    re.IGNORECASE,
)
GENERIC_TITLE = re.compile(r"^Лабораторная работа(?:\s*№\s*[\d.]+)?$")
CLASS_NAME = re.compile(r"\bclass\s+([A-Za-z_][A-Za-z0-9_]*)")
PACKAGE_NAME = re.compile(r"\bpackage\s+([A-Za-z_][\w.]*)\s*;")
MAIN_METHOD = re.compile(r"\bstatic\s+void\s+main\s*\(")
JAVA_METHOD = re.compile(
    r"\w+\s*\([^;{}]*\)\s*(?:throws\s+[^;{}\n]+)?(?:\{|$)",
    re.MULTILINE,
)
CONNECTION_FAILURE = re.compile(
    r"The TCP/IP connection to the host|Connection refused|"
    r"Connection timed out|Communications link failure|"
    r"SQLServerException|Could not open a connection",
    re.IGNORECASE,
)

# A code listing in a DOCX methodic is usually set in a monospace font, so
# the font says it is code even when the line has no semicolon or indent.
MONOSPACE_FONTS = {
    "consolas",
    "courier",
    "courier new",
    "dejavu sans mono",
    "liberation mono",
    "lucida console",
    "menlo",
    "monaco",
    "pt mono",
    "source code pro",
}


# ----------------------------------------------------------------------
# Stage 1: read
# ----------------------------------------------------------------------


def _is_page_marker(line: str) -> bool:
    """A page break or the page number a PDF prints at the top."""

    text = line.strip()

    return text.startswith("--- страница") or (
        text.isdigit() and len(text) <= 3
    )


def _is_code_line(line: str) -> bool:
    text = line.strip()

    if not text:
        return False

    # A PDF keeps the code's indentation and starts prose at the margin, so
    # an indented line is code even when it ends with a bracket, as
    # "catch (Exception e)" does.
    if line[:1] in (" ", "\t"):
        return True

    if text.startswith(CODE_STARTS):
        return True

    return text.endswith((";", "{", "}"))


def _open_string(line: str) -> bool:
    """True when a line has an odd number of unescaped double quotes."""

    count = 0
    escaped = False

    for character in line:
        if escaped:
            escaped = False
            continue

        if character == "\\":
            escaped = True
            continue

        if character == '"':
            count += 1

    return count % 2 == 1


def _unwrap_strings(code: str) -> str:
    """Join a string literal that the PDF wrapped at the margin.

    A PDF breaks a long line wherever it runs out of width, even inside a
    string, and the compiler then sees an unclosed literal. Only a line with
    an odd number of quotes is joined, so ordinary code is left alone.
    """

    merged: list[str] = []

    for line in code.splitlines():
        if merged and _open_string(merged[-1]):
            merged[-1] = merged[-1].rstrip() + " " + line.strip()
        else:
            merged.append(line)

    return "\n".join(merged)


def _brace_balance(code: str) -> int | None:
    """Opening braces minus closing braces; None if a block closes twice.

    Strings, character literals and comments are ignored, so a brace in
    printed text does not count.
    """

    depth = 0
    index = 0
    length = len(code)

    while index < length:
        character = code[index]
        following = code[index + 1] if index + 1 < length else ""

        if character == "/" and following == "/":
            newline = code.find("\n", index)

            if newline == -1:
                break

            index = newline + 1
            continue

        if character == "/" and following == "*":
            end = code.find("*/", index + 2)

            if end == -1:
                break

            index = end + 2
            continue

        if character in ('"', "'"):
            index += 1

            while index < length and code[index] != character:
                if code[index] == "\\":
                    index += 1

                index += 1

            index += 1
            continue

        if character == "{":
            depth += 1
        elif character == "}":
            depth -= 1

            if depth < 0:
                return None

        index += 1

    return depth


def java_listings(
    text: str,
    require_close: bool = True,
) -> list[dict[str, Any]]:
    """Every Java class the assignment shows as text, in order.

    The code of a methodical PDF is often a screenshot; only what is real
    text can be compiled, so only that becomes a listing. A block must name
    a class and close its brace, which drops stray one-line snippets. A
    listing that opens more blocks than it closes gets the missing closing
    braces at its end, and the count is kept for the report note.
    """

    blocks: list[list[str]] = []
    current: list[str] = []

    for line in text.splitlines():
        if _is_page_marker(line):
            continue

        if _is_code_line(line):
            current.append(line.rstrip())
            continue

        if current and not line.strip():
            current.append("")
            continue

        if current:
            blocks.append(current)
            current = []

    if current:
        blocks.append(current)

    listings: list[dict[str, Any]] = []

    for block in blocks:
        code = _unwrap_strings("\n".join(block).strip("\n"))

        if "class " not in code or (require_close and "}" not in code):
            continue

        match = CLASS_NAME.search(code)

        if not match:
            continue

        # A methodic sometimes drops the last closing brace of a listing.
        # Close only unclosed blocks at the very end, and record how many,
        # so the report can say the file was completed, not copied as is.
        balance = _brace_balance(code)

        if balance is not None and balance > 0:
            added = balance
            code = code + "\n" + "\n".join("}" for _ in range(added))
        else:
            added = 0

        package = PACKAGE_NAME.search(code)

        listings.append(
            {
                "class": match.group(1),
                "code": code + "\n",
                "package": package.group(1) if package else "",
                "main": bool(MAIN_METHOD.search(code)),
                "added_closing_braces": added,
            }
        )

    return listings


def _title(pages: list[dict[str, Any]]) -> list[str]:
    """The assignment's first paragraph, joined back into one line.

    A PDF wraps a title over two or three lines, and the first page often
    starts with a page number, so the paragraphs are rebuilt before one is
    chosen.
    """

    fallback = ["Отчёт по лабораторной работе"]

    if not pages:
        return fallback

    paragraphs: list[str] = []
    current: list[str] = []

    for line in pages[0]["text"].splitlines():
        stripped = line.strip()

        if _is_page_marker(line):
            continue

        if not stripped:
            if current:
                paragraphs.append(" ".join(current))
                current = []

            continue

        current.append(stripped)

    if current:
        paragraphs.append(" ".join(current))

    for index, paragraph in enumerate(paragraphs):
        if len(paragraph) <= 3 or paragraph.isdigit():
            continue

        # A DOCX title is often split into "Лабораторная работа №N" and a
        # subtitle line; keep both lines when the first one is that generic.
        if GENERIC_TITLE.match(paragraph) and index + 1 < len(paragraphs):
            subtitle = paragraphs[index + 1]

            if len(subtitle) > 3 and not TASK_LINE.match(subtitle):
                return [paragraph, subtitle]

        return [paragraph]

    return fallback


def _task_spans(lines: list[str]) -> list[tuple[int, int, str]]:
    """Numbered task items with the wrapped lines that finish them.

    A PDF breaks a long item at the margin, so the next line is still the
    same item until the sentence ends. The span records the line range, so
    the theory reader can skip the whole item, not only its first line.
    """

    spans: list[tuple[int, int, str]] = []
    index = 0
    in_task_section = False

    while index < len(lines):
        stripped = lines[index].strip()

        if SECTION_HEADING.match(stripped):
            in_task_section = bool(TASK_SECTION.match(stripped))
            index += 1
            continue

        # A section heading is not a task; the dash bullets under "1.
        # Задание" are the tasks of a DOCX methodic written as a report.
        is_task = bool(TASK_LINE.match(stripped)) or (
            in_task_section and bool(BULLET_LINE.match(stripped))
        )

        if not is_task:
            index += 1
            continue

        start = index
        parts = [stripped]
        index += 1

        while index < len(lines) and not parts[-1].endswith((".", "!", "?")):
            following = lines[index].strip()

            if (
                not following
                or TASK_LINE.match(following)
                or BULLET_LINE.match(following)
                or SECTION_HEADING.match(following)
                or _is_page_marker(lines[index])
            ):
                break

            parts.append(following)
            index += 1

        spans.append((start, index, " ".join(parts)))

    return spans


def _tasks(text: str) -> list[str]:
    """The numbered task list of the assignment."""

    return [item for _, _, item in _task_spans(text.splitlines())]


def _trim(text: str, limit: int = 1200) -> str:
    """Cut a long paragraph at a sentence end, so theory stays readable."""

    if len(text) <= limit:
        return text

    cut = text[:limit]

    for mark in (". ", "! ", "? "):
        index = cut.rfind(mark)

        if index > 200:
            return cut[: index + 1]

    return cut.rstrip() + "…"


def _theory(text: str) -> list[str]:
    """The explanatory paragraphs, rebuilt from the PDF's wrapped lines.

    When the methodic has a theory section, only that section is read.
    Otherwise prose lines outside tasks and code are joined until a blank
    line. Headings, table rows and step titles are not theory.
    """

    lines = text.splitlines()

    def join_paragraphs(source: list[str], skip: set[int]) -> list[str]:
        paragraphs: list[str] = []
        current: list[str] = []

        def flush() -> None:
            if not current:
                return

            joined = " ".join(current).strip()
            current.clear()

            if (
                len(joined) >= 80
                and not TASK_LINE.match(joined)
                and not SECTION_HEADING.match(joined)
                and " | " not in joined
            ):
                paragraphs.append(_trim(joined))

        for number, line in enumerate(source):
            if len(paragraphs) >= 4:
                break

            stripped = line.strip()

            if _is_page_marker(line):
                continue

            if not stripped:
                flush()
                continue

            if (
                number in skip
                or TASK_LINE.match(stripped)
                or SECTION_HEADING.match(stripped)
                or _is_code_line(line)
                or " | " in stripped
            ):
                flush()
                continue

            current.append(stripped)

        flush()

        return paragraphs[:4]

    for index, line in enumerate(lines):
        if _is_page_marker(line) or not THEORY_HEADING.match(line.strip()):
            continue

        section: list[str] = []

        for following in lines[index + 1:]:
            stripped = following.strip()

            if (
                SECTION_HEADING.match(stripped)
                or TASK_LINE.match(stripped)
            ):
                break

            section.append(following)

        paragraphs = join_paragraphs(section, set())

        if paragraphs:
            return paragraphs

    task_lines = {
        number
        for start, end, _ in _task_spans(lines)
        for number in range(start, end)
    }

    return join_paragraphs(lines, task_lines)


def _paragraph_is_code(paragraph: Any) -> bool:
    """True when a DOCX paragraph is a code line: monospace or code-shaped."""

    fonts: set[str] = set()

    for run in paragraph.runs:
        if not run.text.strip():
            continue

        name = run.font.name

        if not name and paragraph.style is not None:
            name = paragraph.style.font.name

        if name:
            fonts.add(name.lower())

    if fonts and fonts.issubset(MONOSPACE_FONTS):
        return True

    lines = [line for line in paragraph.text.splitlines() if line.strip()]

    return bool(lines) and all(_is_code_line(line) for line in lines)


def _docx_paragraphs(document: Any) -> Iterator[Any]:
    """Body paragraphs and table-cell paragraphs, in document order."""

    for block in document.iter_inner_content():
        if isinstance(block, Table):
            for row in block.rows:
                for cell in row.cells:
                    yield from cell.paragraphs
        else:
            yield block


def _docx_text(document: Any) -> str:
    """The document's paragraphs as text, with code lines kept together.

    Prose paragraphs are separated by a blank line, as a PDF page reads;
    consecutive code paragraphs are joined by one newline, so a listing is
    read back as the code it was, not with an empty line between lines.
    Table rows stay in place as pipe-separated lines.
    """

    parts: list[str] = []
    previous_code = False

    for block in document.iter_inner_content():
        if isinstance(block, Table):
            for row in block.rows:
                cells = [cell.text.strip() for cell in row.cells]

                if not any(cells):
                    continue

                if parts:
                    parts.append("\n\n")

                parts.append(" | ".join(cells))
                previous_code = False

            continue

        text = block.text.rstrip()

        if not text.strip():
            continue

        is_code = _paragraph_is_code(block)

        if parts:
            parts.append(
                "\n" if is_code and previous_code else "\n\n"
            )

        parts.append(text)
        previous_code = is_code

    return "".join(parts)


def _docx_images(document: Any, job: Path) -> list[dict[str, Any]]:
    """Save the pictures inside a DOCX methodic beside the job's evidence.

    A DOCX has no fixed pages, so the page is the count of explicit page
    breaks before the picture. File names follow the PDF reader's.
    """

    directory = job / "evidence" / "assignment"
    directory.mkdir(parents=True, exist_ok=True)
    saved: list[dict[str, Any]] = []
    page = 1
    on_page = 0

    for paragraph in _docx_paragraphs(document):
        if paragraph.paragraph_format.page_break_before:
            page += 1
            on_page = 0

        for br in paragraph._p.iter(qn("w:br")):
            if br.get(qn("w:type")) == "page":
                page += 1
                on_page = 0

        for blip in paragraph._p.iter(qn("a:blip")):
            rel_id = blip.get(qn("r:embed"))

            if not rel_id or rel_id not in document.part.rels:
                continue

            part = document.part.rels[rel_id].target_part
            suffix = Path(str(part.partname)).suffix or ".png"
            on_page += 1
            target = directory / f"docx{page:02d}_{on_page}{suffix}"
            target.write_bytes(part.blob)
            saved.append(
                {
                    "page": page,
                    "path": str(target),
                    "bytes": len(part.blob),
                }
            )

    return saved


def _read_docx(
    path: Path,
    job: Path,
) -> tuple[str, list[dict[str, Any]]]:
    """Text and saved pictures of a DOCX assignment."""

    try:
        document = Document(str(path))
    except Exception as exc:
        raise RuntimeError(f"Failed to read DOCX: {exc}") from exc

    return _docx_text(document), _docx_images(document, job)


def _ocr_listing_ok(code: str) -> bool:
    """True when recognized text looks like a complete Java class."""

    lines = [line for line in code.splitlines() if line.strip()]

    return len(lines) >= 4 and bool(JAVA_METHOD.search(code))


def _same_code(first: str, second: str) -> bool:
    """True when two listings are the same code apart from whitespace."""

    return re.sub(r"\s+", "", first) == re.sub(r"\s+", "", second)


def _ocr_listings(
    images: list[dict[str, Any]],
    job: Path,
    text_listings: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[str]]:
    """Java listings found only in the assignment's pictures.

    A picture that shows a different version of a class already in the
    text is kept as a variant record, not added to the compiled listings.
    The report can then say that two versions exist.
    """

    found: list[dict[str, Any]] = []
    variants: list[dict[str, Any]] = []
    errors: list[str] = []
    by_class = {item["class"]: item for item in text_listings}
    seen = set(by_class)
    directory = job / "evidence" / "ocr"

    for image in images:
        raw_path = image.get("path")

        if not raw_path:
            continue

        path = Path(str(raw_path))

        if not path.is_file():
            continue

        try:
            text = ocr.recognize(path)
        except ocr.OcrUnavailable as exc:
            errors.append(str(exc))
            break
        except Exception as exc:
            errors.append(f"{path.name}: {exc}")
            continue

        if not text.strip():
            continue

        directory.mkdir(parents=True, exist_ok=True)
        (directory / f"{path.stem}.txt").write_text(text, encoding="utf-8")

        for listing in java_listings(text, require_close=False):
            name = listing["class"]

            if not _ocr_listing_ok(listing["code"]):
                continue

            listing["ocr"] = {
                "page": image.get("page"),
                "path": str(path),
            }

            if name in seen:
                original = by_class.get(name)

                if (
                    original is not None
                    and not _same_code(original["code"], listing["code"])
                ):
                    # A clipped screenshot is not compiled, but it is still
                    # recorded so the report can tell two versions apart.
                    listing["ocr_complete"] = not bool(
                        listing.get("added_closing_braces")
                    )
                    variants.append(listing)

                continue

            # java_listings closes an unclosed block at the end. For a
            # picture that means a partial or clipped screenshot, not a
            # complete class, so do not repair it.
            if listing.get("added_closing_braces"):
                continue

            found.append(listing)
            seen.add(name)

    return found, variants, errors


def read_assignment(path: Path, job: Path) -> dict[str, Any]:
    """Text, tasks, listings and pictures of one assignment (PDF or DOCX)."""

    path = Path(path).resolve()

    if not path.is_file():
        raise RuntimeError(f"Assignment not found: {path}")

    if path.suffix.lower() == ".docx":
        text, images = _read_docx(path, job)
        pages = [{"page": 1, "text": text}]
    else:
        registry = build_registry()
        pdf = registry.get("pdf")

        read = pdf.run("read", {"path": str(path)})

        if not read.success:
            raise RuntimeError(read.error or "Could not read the assignment")

        extracted = pdf.run(
            "images",
            {
                "path": str(path),
                "output_dir": str(job / "evidence" / "assignment"),
            },
        )

        text = read.data["text"]
        pages = read.data["pages"]
        images = extracted.data.get("images", []) if extracted.success else []

    listings = java_listings(text)
    ocr_listings, ocr_variants, ocr_errors = _ocr_listings(
        images,
        job,
        listings,
    )
    listings.extend(ocr_listings)

    return {
        "path": str(path),
        "title": _title(pages),
        "text": text,
        "tasks": _tasks(text),
        "theory": _theory(text),
        "listings": listings,
        "images": images,
        "ocr_errors": ocr_errors,
        "ocr_variants": ocr_variants,
    }


# ----------------------------------------------------------------------
# Stage 2: do
# ----------------------------------------------------------------------


def _looks_garbled(text: str) -> bool:
    """True when a console shows bytes the terminal could not decode."""

    return any(
        character == "\ufffd"
        or (ord(character) < 32 and character not in "\n\t")
        for character in text
    )


def _connection_failure(output: str) -> str | None:
    """The line that says a program could not reach its database server."""

    for line in output.splitlines():
        if not CONNECTION_FAILURE.search(line):
            continue

        text = " ".join(line.split())

        for marker in (". Verify ", " Verify "):
            cut = text.find(marker)

            if cut != -1:
                text = text[: cut + 1]
                break

        return text[:300]

    return None


def _java_tool(name: str) -> str | None:
    """javac/java from PATH, or from JAVA_HOME when it is set."""

    found = shutil.which(name)

    if found:
        return found

    home = os.environ.get("JAVA_HOME", "").strip()

    if home:
        candidate = Path(home) / "bin" / name

        if candidate.is_file():
            return str(candidate)

    return None


def _class_named(
    files: list[dict[str, Any]],
    word: str,
) -> dict[str, Any] | None:
    """The main class whose name ends with this word (Server, Client)."""

    candidates = [
        item
        for item in files
        if word in item["class"].lower() and item.get("main", True)
    ]
    exact = [
        item
        for item in candidates
        if item["class"].lower().endswith(word)
    ]

    pool = exact or candidates

    return pool[0] if pool else None


def _qualified(item: dict[str, Any]) -> str:
    package = item.get("package") or ""

    return f"{package}.{item['class']}" if package else item["class"]


def _assignment_kind(assignment: dict[str, Any]) -> str:
    """What kind of work the methodic asks for, from its own words."""

    text = str(assignment.get("text") or "").lower()

    if "datalens" in text or "yandex data" in text:
        return "datalens"

    if any(
        marker in text
        for marker in ("sql server", "jdbc", "postgresql", "база данных")
    ):
        return "sql"

    return "java"


DB_ENV = {
    "host": "REPORT_DB_HOST",
    "port": "REPORT_DB_PORT",
    "user": "REPORT_DB_USER",
    "password": "REPORT_DB_PASSWORD",
    "database": "REPORT_DB_DATABASE",
}
DB_ALIASES = {
    "server": "host",
    "servername": "host",
    "name": "database",
    "dbname": "database",
    "db": "database",
}


def load_db_settings(
    job: Path,
    db: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Connection settings from job.json, REPORT_DB_* and explicit values.

    Later sources win: job.json, then environment, then the caller's dict.
    """

    settings: dict[str, Any] = {}
    config_path = Path(job) / "job.json"

    if config_path.is_file():
        try:
            config = json.loads(config_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise RuntimeError(
                f"Could not read job settings {config_path}: {exc}"
            ) from exc

        if isinstance(config, dict) and isinstance(config.get("db"), dict):
            settings.update(config["db"])

    for key, variable in DB_ENV.items():
        value = os.environ.get(variable)

        if value is not None and str(value).strip():
            settings[key] = value.strip()

    if isinstance(db, dict):
        for key, value in db.items():
            if value is not None and str(value).strip():
                settings[key] = value

    normalized: dict[str, Any] = {}

    for key, value in settings.items():
        name = DB_ALIASES.get(str(key).lower(), str(key).lower())
        text = str(value).strip()

        if name in DB_ENV and text:
            normalized[name] = text

    if "port" in normalized:
        try:
            normalized["port"] = int(normalized["port"])
        except (TypeError, ValueError) as exc:
            raise RuntimeError(
                f"Database port must be a number: {normalized['port']}"
            ) from exc

    return normalized


def _java_string(value: str) -> str:
    """Escape a value for a Java string literal."""

    return (
        value.replace("\\", "\\\\")
        .replace('"', '\\"')
        .replace("\r", "\\r")
        .replace("\n", "\\n")
    )


def _apply_db_overrides(
    code: str,
    settings: dict[str, Any],
) -> tuple[str, list[str]]:
    """Replace connection values in the Java source, and say what changed."""

    applied: list[str] = []
    host = str(settings.get("host") or "")
    port = settings.get("port")
    user = str(settings.get("user") or "")
    password = str(settings.get("password") or "")
    database = str(settings.get("database") or "")

    def substitute(
        pattern: str,
        value: str,
        group: int,
    ) -> int:
        nonlocal code

        def replace(match: re.Match[str]) -> str:
            tail = "" if group == 0 else match.group(group)

            return match.group(1) + value + tail

        code, count = re.subn(pattern, replace, code)

        return count

    if host or port:
        def replace_url(match: re.Match[str]) -> str:
            current_host = _java_string(host) or match.group(2)
            current_port = (
                f":{port}"
                if port
                else (f":{match.group(3)}" if match.group(3) else "")
            )

            return match.group(1) + current_host + current_port

        updated, count = re.subn(
            r"(jdbc:sqlserver://)([^;/\"\s:]+)(?::(\d+))?",
            replace_url,
            code,
        )

        if count:
            code = updated

            if host:
                applied.append("host")

            if port:
                applied.append("port")

    if host and substitute(
        r'(setServerName\(\s*")[^"]*(")',
        _java_string(host),
        2,
    ):
        if "host" not in applied:
            applied.append("host")

    if port and substitute(
        r"(setPortNumber\(\s*)\d+(\s*\))",
        str(port),
        2,
    ):
        if "port" not in applied:
            applied.append("port")

    if user and substitute(
        r'(setUser\(\s*")[^"]*(")',
        _java_string(user),
        2,
    ):
        applied.append("user")

    if password and substitute(
        r'(setPassword\(\s*")[^"]*(")',
        _java_string(password),
        2,
    ):
        applied.append("password")

    if database:
        changed = substitute(
            r'(setDatabaseName\(\s*")[^"]*(")',
            _java_string(database),
            2,
        )

        changed += substitute(
            r"(?i)(databaseName=)[^;\"&\s]+",
            _java_string(database),
            0,
        )

        if changed:
            applied.append("database")

    return code, applied


def _no_listing_reason(assignment: dict[str, Any]) -> str | None:
    """Why there is nothing to compile, or None when listings exist."""

    if assignment.get("listings"):
        return None

    kind = _assignment_kind(assignment)

    if kind == "datalens":
        reason = (
            "This is a Yandex DataLens assignment (dashboards and "
            "charts), not a Java program. The pipeline cannot create "
            "DataLens objects and has no run to report."
        )
    elif kind == "sql":
        reason = (
            "The SQL assignment shows no complete Java class. Add the "
            "Java listing and, for SQL Server, put the JDBC driver jar "
            "in the job's lib/ folder."
        )
    elif assignment.get("images"):
        reason = (
            "The assignment shows no complete Java class as text or "
            "in its pictures."
        )
        errors = assignment.get("ocr_errors") or []

        if errors:
            reason += " " + errors[0]
        else:
            reason += (
                " A picture with code must be clear and show the "
                "whole class."
            )
    else:
        reason = "The assignment shows no Java code as text."

    return reason + " Nothing to compile."


def do_work(
    assignment: dict[str, Any],
    job: Path,
    allow_untrusted: bool = False,
    db: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Write, compile and run the assignment's Java classes.

    Returns the evidence: the files, the compile result and the real console
    output of the server and the client. Raises when the work cannot run.
    """

    registry = build_registry()
    code = registry.get("code")

    listings = assignment["listings"]
    blocker = _no_listing_reason(assignment)

    if blocker:
        raise RuntimeError(blocker)

    javac = _java_tool("javac")
    java = _java_tool("java")

    if not javac or not java:
        raise RuntimeError(
            "No JDK found: install one, or set JAVA_HOME to a JDK folder."
        )

    trusted = allow_untrusted or os.environ.get(
        "OFFICE_AGENT_ALLOW_UNTRUSTED", ""
    ).strip().lower() in {"1", "true", "yes"}

    if not trusted:
        raise RuntimeError(
            "The assignment contains Java code. Check the source, then "
            "confirm the run with --allow-code (or set "
            "OFFICE_AGENT_ALLOW_UNTRUSTED=1)."
        )

    db_settings = load_db_settings(job, db)
    db_applied: dict[str, dict[str, str]] = {}

    files: list[dict[str, Any]] = []

    for listing in listings:
        source_code = listing["code"]
        applied: list[str] = []

        if db_settings:
            source_code, applied = _apply_db_overrides(
                source_code,
                db_settings,
            )

        target = job / "work" / f"{listing['class']}.java"

        written = code.run(
            "write",
            {"path": str(target), "content": source_code},
        )

        if not written.success:
            raise RuntimeError(written.error or "Could not write the source")

        files.append(
            {
                "class": listing["class"],
                "path": str(target),
                "package": listing.get("package", ""),
                "main": bool(listing.get("main")),
            }
        )

        if applied:
            db_applied[listing["class"]] = {
                key: (
                    "***"
                    if key == "password"
                    else str(db_settings.get(key, ""))
                )
                for key in applied
            }

    (job / "classes").mkdir(parents=True, exist_ok=True)
    (job / "evidence").mkdir(parents=True, exist_ok=True)

    # The methodic says to put the JDBC driver jar on the classpath. Jars
    # in the job's lib/ folder join javac and java the same way.
    jars = sorted((job / "lib").glob("*.jar"))
    classpath = os.pathsep.join(
        ["classes"] + [str(jar.relative_to(job)) for jar in jars]
    )

    compile_command = [
        javac,
        "-encoding",
        "UTF-8",
        "-d",
        "classes",
    ] + (["-cp", classpath] if jars else []) + [item["path"] for item in files]
    compile_shown = " ".join(
        [Path(javac).name, "-encoding", "UTF-8", "-d", "classes"]
        + (["-cp", classpath] if jars else [])
        + [Path(item["path"]).name for item in files]
    )

    run_arguments = {"untrusted": True, "allow_untrusted": True}
    compiled = code.run(
        "run",
        {
            "command": compile_command,
            "cwd": str(job),
            "timeout": 120,
            **run_arguments,
        },
    )

    if not compiled.success:
        raise RuntimeError(
            "Compilation failed: "
            + (
                (compiled.data or {}).get("stderr")
                or compiled.error
                or ""
            )
        )

    evidence: dict[str, Any] = {
        "files": files,
        "compile": {
            "command": compile_shown,
            "exit_code": compiled.data["exit_code"],
            "log_path": compiled.data["log_path"],
        },
        "console": {},
        "console_paths": {},
        "console_commands": {},
        "runs": [],
        "db_applied": db_applied,
    }

    server = _class_named(files, "server")
    client = _class_named(files, "client")

    if not server or not client or server is client:
        mains = [item for item in files if item.get("main")]

        if not mains:
            return evidence

        for index, runnable in enumerate(mains):
            qualified = _qualified(runnable)
            shown = f"java -cp {classpath} {qualified}"
            ran = code.run(
                "run",
                {
                    "command": [java, "-cp", classpath, qualified],
                    "cwd": str(job),
                    "timeout": 120,
                    **run_arguments,
                },
            )
            data = ran.data or {}
            output = (
                (data.get("stdout") or "") + (data.get("stderr") or "")
            ).strip()

            key = "program" if index == 0 else f"program:{qualified}"
            output_path = (
                job / "evidence" / "program.out"
                if index == 0
                else job / "evidence" / f"program-{runnable['class']}.out"
            )

            if output:
                output_path.write_text(output + "\n", encoding="utf-8")
                evidence["console"][key] = output
                evidence["console_paths"][key] = str(output_path)

            evidence["console_commands"][key] = shown

            if index == 0:
                evidence["program"] = {
                    "class": qualified,
                    "command": shown,
                }

            evidence["runs"].append(
                {
                    "command": shown,
                    "exit_code": data.get("exit_code"),
                    "log_path": data.get("log_path"),
                }
            )

            failure = _connection_failure(output)

            if failure:
                raise RuntimeError(
                    f"The database server is unreachable: {failure} "
                    "Start the server or fix the connection address, "
                    "then run again."
                )

            if not ran.success:
                if data.get("exit_code") is None:
                    raise RuntimeError(ran.error or "The program did not run.")

                detail = " ".join(output.split())[:300]

                raise RuntimeError(
                    "The program exited with "
                    f"{data['exit_code']}: "
                    f"{detail or ran.error or 'no output'}"
                )

        return evidence

    # The server waits on accept(), so it runs in the background while the
    # client connects; both write their own output to evidence/.
    java_q = shlex.quote(java)
    cp_q = shlex.quote(classpath)
    server_q = shlex.quote(_qualified(server))
    client_q = shlex.quote(_qualified(client))
    client_shown = f"java -cp {classpath} {_qualified(client)}"
    server_shown = f"java -cp {classpath} {_qualified(server)}"

    command = (
        f"{java_q} -cp {cp_q} {server_q} "
        "> evidence/server.out 2>&1 & "
        "server_pid=$!; "
        "sleep 1; "
        f"{java_q} -cp {cp_q} {client_q} "
        "> evidence/client.out 2>&1; "
        "status=$?; "
        "sleep 0.5; "
        "kill $server_pid 2>/dev/null; "
        "wait $server_pid 2>/dev/null; "
        "exit $status"
    )

    ran = code.run(
        "run",
        {
            "command": command,
            "cwd": str(job),
            "timeout": 120,
            **run_arguments,
        },
    )
    ran_data = ran.data or {}

    evidence["pair"] = {
        "server": _qualified(server),
        "client": _qualified(client),
    }
    evidence["runs"].append(
        {
            "command": client_shown,
            "exit_code": ran_data.get("exit_code"),
            "log_path": ran_data.get("log_path"),
        }
    )

    for name, shown in (
        ("server", server_shown),
        ("client", client_shown),
    ):
        output_file = job / "evidence" / f"{name}.out"
        evidence["console_commands"][name] = shown

        if output_file.is_file():
            evidence["console_paths"][name] = str(output_file)
            evidence["console"][name] = output_file.read_text(
                encoding="utf-8",
                errors="replace",
            ).strip()

    failure = _connection_failure(
        "\n".join(evidence["console"].values())
    )

    if failure:
        raise RuntimeError(
            f"The database server is unreachable: {failure} "
            "Start the server or fix the connection address, "
            "then run again."
        )

    if not ran.success and not evidence["console"].get("client"):
        raise RuntimeError(
            "The programs did not run: "
            + (ran.error or "no output")
        )

    return evidence


# ----------------------------------------------------------------------
# Stage 3: compose
# ----------------------------------------------------------------------


PROSE_PROMPT = """\
You write Russian text for a checked laboratory report. You get only facts
from the methodic and the real run. Reply with ONE JSON object and nothing
else:

{
  "theory": ["..."],
  "explanations": ["..."],
  "conclusions": ["..."]
}

Rules:
- Use only facts from the brief, tasks, theory, class list, compile result
  and real console output. Never invent commands, numbers, messages, APIs or
  results.
- If the console output is empty, do not claim that a program printed
  anything.
- Quotes in guillemets must copy text from the console output exactly.
- In "conclusions" state the real compile result with "код возврата" and
  its number, and the real console result: quote the console line. If the
  console shows garbled bytes, say that there is an encoding error and the
  Cyrillic text is broken. Do not give only methodic theory.
- Each list has 1 to 4 short paragraphs. No placeholders, no markdown.
- Write in Russian.
"""


def _parse_prose_json(text: str) -> dict[str, Any]:
    cleaned = (text or "").strip()

    try:
        parsed = json.loads(cleaned)
    except json.JSONDecodeError:
        start = cleaned.find("{")

        if start < 0:
            return {}

        try:
            parsed, _ = json.JSONDecoder().raw_decode(cleaned[start:])
        except json.JSONDecodeError:
            return {}

    return parsed if isinstance(parsed, dict) else {}


def _has_compile_evidence(text: str, evidence: dict[str, Any]) -> bool:
    """True when the text names the real compiler exit code."""

    compile_info = evidence.get("compile") or {}

    if "exit_code" not in compile_info:
        return True

    exit_code = str(compile_info["exit_code"])
    pattern = (
        r"(?:код\s+возврата|код\s+выхода|exit\s+code)"
        r"[^.\n]{0,40}?(?<!\d)"
        + re.escape(exit_code)
        + r"(?!\d)"
    )

    return re.search(pattern, text.lower()) is not None


ENCODING_ERROR_MARKER = re.compile(
    r"(?<!без )\bискаж\w*"
    r"|\b(?:ошибк\w*|проблем\w*|неправильн\w*|неверн\w*"
    r"|некорректн\w*|сломан\w*|нарушен\w*)\b[^.\n]{0,40}?"
    r"\b(?:кодировк\w*|encoding)\b"
    r"|\b(?:кодировк\w*|encoding)\b[^.\n]{0,30}?"
    r"\b(?:ошибк\w*|проблем\w*|неправильн\w*|неверн\w*"
    r"|некорректн\w*|сломан\w*|нарушен\w*)\b"
    r"|\bencoding\s+(?:error|problem|issue)\b"
    r"|\b(?:wrong|broken|bad|invalid|garbled)\b[^.\n]{0,30}?"
    r"\bencoding\b"
    r"|\bgarbled\b",
    re.IGNORECASE,
)


def _has_console_evidence(text: str, evidence: dict[str, Any]) -> bool:
    """True when the text keeps every non-empty console result."""

    console = evidence.get("console") or {}
    outputs = [str(value) for value in console.values() if str(value).strip()]

    if not outputs:
        return True

    normalized = " ".join(text.lower().split())

    for output in outputs:
        if _looks_garbled(output):
            if ENCODING_ERROR_MARKER.search(normalized) is None:
                return False
        else:
            first_line = next(
                (line.strip() for line in output.splitlines() if line.strip()),
                "",
            )
            normalized_line = " ".join(first_line.lower().split())

            if normalized_line and normalized_line not in normalized:
                return False

    return True


def _conclusions_keep_run_result(
    text: str,
    evidence: dict[str, Any],
) -> bool:
    """True when model conclusions keep the real compile and console facts."""

    return _has_compile_evidence(text, evidence) and _has_console_evidence(
        text,
        evidence,
    )


def _generate_prose(
    assignment: dict[str, Any],
    evidence: dict[str, Any],
    llm: Any,
) -> dict[str, list[str]]:
    """Ask the configured model for grounded report text; else return {}."""

    if llm is None:
        return {}

    facts = {
        "title": assignment.get("title", []),
        "tasks": assignment.get("tasks", []),
        "theory_from_methodic": assignment.get("theory", []),
        "brief_excerpt": str(assignment.get("text") or "")[:6000],
        "classes": [
            item["class"] for item in evidence.get("files", [])
        ],
        "compile": evidence.get("compile", {}),
        "console": evidence.get("console", {}),
        "runs": evidence.get("runs", []),
    }
    messages = [
        {"role": "system", "content": PROSE_PROMPT},
        {
            "role": "user",
            "content": "FACTS (JSON):\n"
            + json.dumps(facts, ensure_ascii=False, indent=2, default=str),
        },
    ]

    try:
        response = llm.generate(
            messages,
            temperature=0.0,
            max_tokens=1200,
        )
    except Exception:
        return {}

    data = _parse_prose_json(response)
    known = (
        str(assignment.get("text") or "").lower()
        + "\n"
        + "\n".join(
            str(value) for value in evidence.get("console", {}).values()
        ).lower()
        + "\n"
        + " ".join(str(value) for value in assignment.get("title", [])).lower()
        + "\n"
        + " ".join(item["class"] for item in evidence.get("files", [])).lower()
    )
    result: dict[str, list[str]] = {}

    for key in ("theory", "explanations", "conclusions"):
        raw_items = data.get(key)

        if not isinstance(raw_items, list):
            continue

        cleaned_items: list[str] = []

        for item in raw_items:
            if not isinstance(item, str):
                continue

            text = " ".join(item.split())

            if not (20 <= len(text) <= 1500):
                continue

            upper = text.upper()

            if (
                any(marker in upper for marker in ("TODO", "TBD", "{{", "FIXME"))
                or "заполнить" in text.lower()
            ):
                continue

            quotes = re.findall(r"«([^»]+)»", text)

            if any(quote.lower() not in known for quote in quotes):
                continue

            cleaned_items.append(text)

        if key == "conclusions" and cleaned_items:
            if not _conclusions_keep_run_result(
                " ".join(cleaned_items),
                evidence,
            ):
                continue

        if cleaned_items:
            result[key] = cleaned_items[:4]

    return result


def _console_label(key: str) -> str:
    if key == "client":
        return "клиентской программы"

    if key == "server":
        return "серверной программы"

    if key == "program":
        return "программы"

    if key.startswith("program:"):
        return f"программы {key.split(':', 1)[1]}"

    return f"программы {key}"


def compose(
    assignment: dict[str, Any],
    evidence: dict[str, Any],
    llm: Any = None,
) -> dict[str, Any]:
    """The report spec: what the document says, from what really happened."""

    prose = _generate_prose(assignment, evidence, llm)
    sections: list[dict[str, Any]] = []

    tasks = assignment.get("tasks", [])

    sections.append(
        {
            "heading": "1. Задание",
            "blocks": [
                {"type": "paragraph", "text": task} for task in tasks
            ]
            or [
                {
                    "type": "paragraph",
                    "text": "Выполнить лабораторную работу по методичке.",
                }
            ],
        }
    )

    theory = prose.get("theory") or assignment.get("theory", [])

    sections.append(
        {
            "heading": "2. Краткая теория",
            "blocks": [
                {"type": "paragraph", "text": paragraph}
                for paragraph in theory
            ]
            or [
                {
                    "type": "paragraph",
                    "text": "Теория приведена в методичке к работе.",
                }
            ],
        }
    )

    work: list[dict[str, Any]] = []
    files = evidence.get("files", [])
    names = ", ".join(f"java/{item['class']}.java" for item in files)

    work.append(
        {
            "type": "paragraph",
            "text": f"Созданы файлы: {names}.",
        }
    )
    work.append(
        {
            "type": "paragraph",
            "text": (
                "Компиляция: "
                f"{evidence['compile']['command']}. "
                f"Код возврата {evidence['compile']['exit_code']}."
            ),
        }
    )

    db_applied = evidence.get("db_applied") or {}

    if db_applied:
        parts = []

        for class_name, values in db_applied.items():
            details = ", ".join(
                f"{key}={value}" for key, value in values.items()
            )
            parts.append(f"{class_name}: {details}")

        work.append(
            {
                "type": "paragraph",
                "text": (
                    "Параметры подключения к базе данных изменены через "
                    "настройки задания — " + "; ".join(parts) + ".",
                ),
            }
        )

    console = evidence.get("console") or {}
    console_paths = evidence.get("console_paths") or {}
    console_commands = evidence.get("console_commands") or {}
    pair_used = bool(evidence.get("pair"))
    client_output = console.get("client", "")
    server_output = console.get("server", "")

    # Only explain a byte bug when the output really contains broken bytes.
    sources = "\n".join(
        item.get("code", "")
        for item in assignment.get("listings", [])
    )
    uses_write_bytes = "writeBytes" in sources
    mentions_base64 = "base64" in str(
        assignment.get("text", "")
    ).lower()

    ordered_keys: list[str] = []

    for key in ("client", "server", "program"):
        if key in console:
            ordered_keys.append(key)

    ordered_keys.extend(
        sorted(key for key in console if key not in ordered_keys)
    )

    for key in ordered_keys:
        output = console.get(key, "")

        if not output:
            continue

        block: dict[str, Any] = {
            "type": "console",
            "text": output,
            "caption": f"Вывод {_console_label(key)}",
            "command": console_commands.get(
                key,
                f"java -cp classes {key}",
            ),
        }

        if console_paths.get(key):
            block["evidence_path"] = console_paths[key]

        work.append(block)

    garbled_key = next(
        (
            key
            for key in ordered_keys
            if _looks_garbled(console.get(key, ""))
        ),
        None,
    )

    if garbled_key:
        key = garbled_key
        if key == "client":
            subject = "В выводе клиента"
        elif key == "server":
            subject = "В выводе серверной программы"
        else:
            subject = "В выводе программы"
        explanation = (
            f"{subject} кириллица искажена: сервер отправляет строку "
            "методом writeBytes, поэтому байты приходят в кодировке "
            "платформы."
            if uses_write_bytes and key == "client"
            else f"{subject} кириллица искажена: байты приходят в "
            "кодировке, которую консоль не может прочитать."
        )

        if mentions_base64:
            explanation += (
                " В изменённом варианте из методички это исправлено "
                "кодированием Base64."
            )

        work.append({"type": "paragraph", "text": explanation})

    sections.append({"heading": "3. Ход работы", "blocks": work})

    listings_by_class = {
        item["class"]: item for item in assignment.get("listings", [])
    }
    variants_by_class = {
        item["class"]: item for item in assignment.get("ocr_variants", [])
    }
    code_blocks: list[dict[str, Any]] = []
    shown_images: set[str] = set()

    for item in files:
        listing = listings_by_class.get(item["class"], {})
        ocr_source = listing.get("ocr")
        added = listing.get("added_closing_braces", 0)

        if ocr_source:
            page = ocr_source.get("page")
            where = f" (страница {page})" if page else ""

            code_blocks.append(
                {
                    "type": "paragraph",
                    "text": (
                        f"Листинг java/{item['class']}.java распознан по "
                        f"снимку экрана из методички{where}; возможны "
                        "ошибки распознавания."
                    ),
                }
            )

        if added:
            count = (
                "одной закрывающей скобки"
                if added == 1
                else f"{added} закрывающих скобок"
            )
            verb = "она добавлена" if added == 1 else "они добавлены"

            code_blocks.append(
                {
                    "type": "paragraph",
                    "text": (
                        f"В листинге методички для класса {item['class']} "
                        f"не хватает {count}; при подготовке файла {verb} "
                        "в конец листинга."
                    ),
                }
            )

        variant = variants_by_class.get(item["class"])

        if variant:
            variant_page = (variant.get("ocr") or {}).get("page")
            where = (
                f" (страница {variant_page})" if variant_page else ""
            )

            what = (
                "показан фрагмент другого варианта класса"
                if variant.get("ocr_complete") is False
                else "показан другой вариант класса"
            )

            code_blocks.append(
                {
                    "type": "paragraph",
                    "text": (
                        f"В методичке на снимке экрана{where} {what} "
                        f"{item['class']}; для запуска взят листинг "
                        "из текста методички."
                    ),
                }
            )

        block = {
            "type": "code",
            "path": item["path"],
            "caption": f"java/{item['class']}.java",
        }

        if ocr_source:
            block["source"] = "ocr"
            block["source_page"] = ocr_source.get("page")

        code_blocks.append(block)

        image_source = ocr_source or ((variant or {}).get("ocr") or {})
        image_path = image_source.get("path")

        if image_path and image_path not in shown_images:
            if Path(str(image_path)).is_file():
                shown_images.add(str(image_path))
                caption = (
                    "Снимок экрана из методички с кодом"
                    if ocr_source
                    else "Снимок экрана из методички с вариантом кода"
                )

                if image_source.get("page"):
                    caption += f", страница {image_source['page']}"

                code_blocks.append(
                    {
                        "type": "image",
                        "path": str(image_path),
                        "width_cm": 15.0,
                        "caption": caption,
                    }
                )

    explanations = prose.get("explanations") or [
        (
            "Листинги записаны в work/ и скомпилированы командой "
            f"{evidence['compile']['command']}; код возврата "
            f"{evidence['compile']['exit_code']}."
        )
    ]

    for paragraph in explanations:
        code_blocks.append({"type": "paragraph", "text": paragraph})

    sections.append(
        {"heading": "4. Код и пояснения", "blocks": code_blocks}
    )

    conclusions = [
        (
            f"Программы {names} скомпилированы компилятором javac, "
            f"код возврата {evidence['compile']['exit_code']}."
        )
    ]

    if pair_used:
        if client_output:
            if _looks_garbled(client_output):
                conclusion = (
                    "Клиент подключился к серверу по TCP и получил строку, "
                    "но кириллица в консоли искажена кодировкой"
                    + (
                        ": сервер отправляет байты методом writeBytes."
                        if uses_write_bytes
                        else "."
                    )
                )

                if mentions_base64:
                    conclusion += (
                        " В изменённом варианте из методички это "
                        "исправлено кодированием Base64."
                    )

                conclusions.append(conclusion)
            else:
                first_line = client_output.splitlines()[0]

                conclusions.append(
                    "Клиент подключился к серверу по TCP и получил строку: "
                    f"«{first_line}»."
                )

        if server_output:
            first_line = server_output.splitlines()[0]
            conclusions.append(
                f"Сервер вывел: «{first_line}»."
            )
    else:
        for key in ordered_keys:
            output = console.get(key, "")

            if not output:
                continue

            first_line = output.splitlines()[0]

            if key == "program" and (evidence.get("program") or {}).get(
                "class"
            ):
                label = evidence["program"]["class"]
            elif key.startswith("program:"):
                label = key.split(":", 1)[1]
            else:
                label = key

            if _looks_garbled(output):
                conclusions.append(
                    f"Программа {label} вывела текст, в котором кириллица "
                    "искажена кодировкой"
                    + (
                        ": используется метод writeBytes."
                        if uses_write_bytes
                        else "."
                    )
                )
            else:
                conclusions.append(
                    f"Программа {label} запущена и вывела: "
                    f"«{first_line}»."
                )

    if prose.get("conclusions"):
        for paragraph in prose["conclusions"]:
            if paragraph not in conclusions:
                conclusions.append(paragraph)

    sections.append(
        {
            "heading": "5. Выводы",
            "blocks": [
                {"type": "paragraph", "text": line}
                for line in conclusions
            ],
        }
    )

    return {
        "title": assignment["title"],
        "setup": {"preset": "report"},
        "sections": sections,
    }


# ----------------------------------------------------------------------
# Stage 4: build and check
# ----------------------------------------------------------------------


def build_and_check(
    spec: dict[str, Any],
    output_path: Path,
) -> dict[str, Any]:
    """Render the spec, then read the docx back and compare it."""

    registry = build_registry()
    report = registry.get("report")

    built = report.run(
        "build",
        {"spec": spec, "output_path": str(output_path)},
    )

    if not built.success:
        raise RuntimeError(built.error or "Could not build the report")

    checked = report.run(
        "check",
        {"spec": spec, "path": str(output_path)},
    )

    return {
        "path": str(output_path),
        "built": built.data,
        "checked": checked.success,
        "failures": checked.data.get("failures", []),
    }


def run(
    assignment_path: Path,
    job: Path,
    output_path: Path,
    allow_untrusted: bool = False,
    db: dict[str, Any] | None = None,
    use_ai: bool | None = None,
) -> dict[str, Any]:
    """All four stages, in order."""

    assignment_path = Path(assignment_path).resolve()
    job = Path(job).resolve()
    output_path = Path(output_path).resolve()

    job.mkdir(parents=True, exist_ok=True)

    assignment = read_assignment(assignment_path, job)
    blocker = _no_listing_reason(assignment)

    if blocker:
        raise RuntimeError(blocker)

    llm = None

    if use_ai is not False:
        from agent.llm_factory import try_create_llm

        llm = try_create_llm()

        if use_ai is True and llm is None:
            raise RuntimeError(
                "No AI provider is configured: set one up with "
                "'python run.py ai setup' or pass --no-ai."
            )

    evidence = do_work(
        assignment,
        job,
        allow_untrusted=allow_untrusted,
        db=db,
    )

    spec = compose(assignment, evidence, llm=llm)

    spec_path = job / "report-spec.json"

    spec_path.write_text(
        json.dumps(spec, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    result = build_and_check(spec, output_path)
    result["spec_path"] = str(spec_path)
    result["assignment"] = {
        "title": assignment["title"],
        "tasks": len(assignment["tasks"]),
        "listings": [item["class"] for item in assignment["listings"]],
        "images": len(assignment["images"]),
    }
    result["evidence"] = {
        "files": [item["class"] for item in evidence["files"]],
        "compile_exit": evidence["compile"]["exit_code"],
        "console": sorted(evidence["console"]),
        "db_applied": evidence.get("db_applied", {}),
        "ocr_variants": [
            item["class"] for item in assignment.get("ocr_variants", [])
        ],
    }

    return result
