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

TASK_LINE = re.compile(r"^\d+\.\s+\S")
BULLET_LINE = re.compile(r"^[–—-]\s+\S")
SECTION_HEADING = re.compile(
    r"^\d+\.\s+(?:Задание|Краткая теория|Теория|Ход работы|"
    r"Код и пояснения|Выводы|Команды приложения)\s*$",
    re.IGNORECASE,
)
TASK_SECTION = re.compile(r"^\d+\.\s+Задание\s*$", re.IGNORECASE)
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


def java_listings(text: str) -> list[dict[str, Any]]:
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

        if "class " not in code or "}" not in code:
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


def _trim(text: str, limit: int = 800) -> str:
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

    A PDF breaks a paragraph at the margin, so single lines are too short
    to tell prose from a caption. Consecutive prose lines are joined until a
    blank line, a task item or code starts, and only real paragraphs are
    kept.
    """

    lines = text.splitlines()
    task_lines = {
        number
        for start, end, _ in _task_spans(lines)
        for number in range(start, end)
    }
    paragraphs: list[str] = []
    current: list[str] = []

    def flush() -> None:
        if not current:
            return

        joined = " ".join(current).strip()
        current.clear()

        if len(joined) >= 120 and not TASK_LINE.match(joined):
            paragraphs.append(_trim(joined))

    for number, line in enumerate(lines):
        stripped = line.strip()

        if _is_page_marker(line):
            continue

        if not stripped:
            flush()
            continue

        if number in task_lines or _is_code_line(stripped):
            flush()
            continue

        current.append(stripped)

        if len(paragraphs) == 2:
            break

    flush()

    return paragraphs[:2]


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


def _ocr_listings(
    images: list[dict[str, Any]],
    job: Path,
    known_classes: set[str],
) -> tuple[list[dict[str, Any]], list[str]]:
    """Java listings found only in the assignment's pictures."""

    found: list[dict[str, Any]] = []
    errors: list[str] = []
    seen = set(known_classes)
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

        for listing in java_listings(text):
            name = listing["class"]

            if name in seen:
                continue

            # java_listings closes an unclosed block at the end. For a
            # picture that means a partial or clipped screenshot, not a
            # complete class, so do not repair it.
            if listing.get("added_closing_braces"):
                continue

            if not _ocr_listing_ok(listing["code"]):
                continue

            listing["ocr"] = {
                "page": image.get("page"),
                "path": str(path),
            }
            found.append(listing)
            seen.add(name)

    return found, errors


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
    ocr_listings, ocr_errors = _ocr_listings(
        images,
        job,
        {item["class"] for item in listings},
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
    """The first class whose name contains this word (Server, Client)."""

    return next(
        (item for item in files if word in item["class"].lower()),
        None,
    )


def do_work(
    assignment: dict[str, Any],
    job: Path,
) -> dict[str, Any]:
    """Write, compile and run the assignment's Java classes.

    Returns the evidence: the files, the compile result and the real console
    output of the server and the client. Raises when the work cannot run.
    """

    registry = build_registry()
    code = registry.get("code")

    listings = assignment["listings"]

    if not listings:
        if assignment.get("images"):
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

        raise RuntimeError(reason + " Nothing to compile.")

    javac = _java_tool("javac")
    java = _java_tool("java")

    if not javac or not java:
        raise RuntimeError(
            "No JDK found: install one, or set JAVA_HOME to a JDK folder."
        )

    files: list[dict[str, Any]] = []

    for listing in listings:
        target = job / "work" / f"{listing['class']}.java"

        written = code.run(
            "write",
            {"path": str(target), "content": listing["code"]},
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

    (job / "classes").mkdir(parents=True, exist_ok=True)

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

    compiled = code.run(
        "run",
        {
            "command": compile_command,
            "cwd": str(job),
            "timeout": 120,
        },
    )

    if not compiled.success:
        raise RuntimeError(
            "Compilation failed: "
            + (compiled.data.get("stderr") or compiled.error or "")
        )

    evidence: dict[str, Any] = {
        "files": files,
        "compile": {
            "command": compile_shown,
            "exit_code": compiled.data["exit_code"],
            "log_path": compiled.data["log_path"],
        },
        "console": {},
        "runs": [],
    }

    server = _class_named(files, "server")
    client = _class_named(files, "client")

    if not server or not client:
        runnable = next((item for item in files if item["main"]), None)

        if not runnable:
            return evidence

        qualified = (
            f"{runnable['package']}.{runnable['class']}"
            if runnable["package"]
            else runnable["class"]
        )
        shown = f"java -cp {classpath} {qualified}"

        ran = code.run(
            "run",
            {
                "command": [java, "-cp", classpath, qualified],
                "cwd": str(job),
                "timeout": 120,
            },
        )
        data = ran.data or {}
        output = (
            (data.get("stdout") or "") + (data.get("stderr") or "")
        ).strip()

        if output:
            (job / "evidence" / "program.out").write_text(
                output + "\n",
                encoding="utf-8",
            )
            evidence["console"]["program"] = output

        evidence["program"] = {"class": qualified, "command": shown}
        evidence["runs"].append(
            {
                "command": shown,
                "exit_code": data.get("exit_code"),
                "log_path": data.get("log_path"),
            }
        )

        if not ran.success:
            if data.get("exit_code") is None:
                raise RuntimeError(ran.error or "The program did not run.")

            detail = " ".join(output.split())[:300]

            raise RuntimeError(
                "The program exited with "
                f"{data['exit_code']}: {detail or ran.error or 'no output'}"
            )

        failure = _connection_failure(output)

        if failure:
            raise RuntimeError(
                f"The database server is unreachable: {failure} "
                "Start the server or fix the connection address, "
                "then run again."
            )

        return evidence

    # The server waits on accept(), so it runs in the background while the
    # client connects; both write their own output to evidence/.
    command = (
        f"{java} -cp classes {server['class']} "
        "> evidence/server.out 2>&1 & "
        "echo $! > evidence/server.pid; "
        "sleep 1; "
        f"{java} -cp classes {client['class']} "
        "> evidence/client.out 2>&1; "
        "status=$?; "
        "sleep 0.5; "
        "kill $(cat evidence/server.pid) 2>/dev/null; "
        "exit $status"
    )

    ran = code.run(
        "run",
        {"command": command, "cwd": str(job), "timeout": 120},
    )

    evidence["runs"].append(
        {
            "command": f"{java} -cp classes {client['class']}",
            "exit_code": ran.data.get("exit_code"),
            "log_path": ran.data.get("log_path"),
        }
    )

    for name in ("server", "client"):
        output = job / "evidence" / f"{name}.out"

        if output.is_file():
            evidence["console"][name] = output.read_text(
                encoding="utf-8",
                errors="replace",
            ).strip()

    if not ran.success and not evidence["console"].get("client"):
        raise RuntimeError(
            "The programs did not run: "
            + (ran.error or "no output")
        )

    return evidence


# ----------------------------------------------------------------------
# Stage 3: compose
# ----------------------------------------------------------------------


def compose(
    assignment: dict[str, Any],
    evidence: dict[str, Any],
) -> dict[str, Any]:
    """The report spec: what the document says, from what really happened."""

    sections: list[dict[str, Any]] = []

    tasks = assignment["tasks"]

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

    theory = assignment["theory"]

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

    names = ", ".join(
        f"java/{item['class']}.java" for item in evidence["files"]
    )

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

    client = _class_named(evidence["files"], "client")
    server = _class_named(evidence["files"], "server")
    client_output = evidence["console"].get("client", "")
    garbled = _looks_garbled(client_output)

    # Only say what the brief and the code actually show: the byte bug and
    # its Base64 fix are true for the methodics that mention them, not all.
    sources = "\n".join(
        item["code"] for item in assignment.get("listings", [])
    )
    uses_write_bytes = "writeBytes" in sources
    mentions_base64 = "base64" in assignment.get("text", "").lower()

    if client_output:
        work.append(
            {
                "type": "console",
                "text": client_output,
                "command": (
                    "java -cp classes "
                    + (client["class"] if client else "Client")
                ),
                "caption": "Вывод клиентской программы",
            }
        )

    if garbled:
        explanation = (
            "В выводе клиента кириллица искажена: сервер отправляет строку "
            "методом writeBytes, поэтому байты приходят в кодировке "
            "платформы."
            if uses_write_bytes
            else "В выводе клиента кириллица искажена: байты приходят в "
            "кодировке, которую консоль не может прочитать."
        )

        if mentions_base64:
            explanation += (
                " В изменённом варианте из методички это исправлено "
                "кодированием Base64."
            )

        work.append({"type": "paragraph", "text": explanation})

    server_output = evidence["console"].get("server", "")

    if server_output:
        work.append(
            {
                "type": "console",
                "text": server_output,
                "command": (
                    "java -cp classes "
                    + (server["class"] if server else "Server")
                ),
                "caption": "Вывод серверной программы",
            }
        )

    program = evidence.get("program") or {}
    program_output = evidence["console"].get("program", "")

    if program_output:
        work.append(
            {
                "type": "console",
                "text": program_output,
                "command": program.get(
                    "command", "java -cp classes Program"
                ),
                "caption": "Вывод программы",
            }
        )

    for image in assignment["images"][:2]:
        work.append(
            {
                "type": "image",
                "path": image["path"],
                "width_cm": 15.0,
                "caption": (
                    "Снимок экрана из методички, "
                    f"страница {image['page']}"
                ),
            }
        )

    sections.append({"heading": "3. Ход работы", "blocks": work})

    listings_by_class = {
        item["class"]: item for item in assignment.get("listings", [])
    }
    code_blocks: list[dict[str, Any]] = []

    for item in evidence["files"]:
        listing = listings_by_class.get(item["class"], {})
        ocr_source = listing.get("ocr")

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

        added = listing.get("added_closing_braces", 0)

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

        code_blocks.append(
            {
                "type": "code",
                "path": item["path"],
                "caption": f"java/{item['class']}.java",
            }
        )

    sections.append(
        {"heading": "4. Код и пояснения", "blocks": code_blocks}
    )

    conclusions = [
        (
            f"Программы {names} скомпилированы компилятором javac, "
            f"код возврата {evidence['compile']['exit_code']}."
        )
    ]

    if client_output and garbled:
        conclusion = (
            "Клиент подключился к серверу по TCP и получил строку, но "
            "кириллица в консоли искажена кодировкой"
            + (
                ": сервер отправляет байты методом writeBytes."
                if uses_write_bytes
                else "."
            )
        )

        if mentions_base64:
            conclusion += (
                " В изменённом варианте из методички это исправлено "
                "кодированием Base64."
            )

        conclusions.append(conclusion)
    elif client_output:
        first_line = client_output.splitlines()[0]

        conclusions.append(
            "Клиент подключился к серверу по TCP и получил строку: "
            f"«{first_line}»."
        )

    if program_output:
        first_line = program_output.splitlines()[0]
        program_name = program.get("class", "Программа")

        conclusions.append(
            f"Программа {program_name} запущена и вывела: «{first_line}»."
        )

    if evidence["console"].get("server"):
        conclusions.append(
            "Сервер принял подключение, отправил данные и закрыл "
            "соединение."
        )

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
) -> dict[str, Any]:
    """All four stages, in order."""

    assignment_path = Path(assignment_path).resolve()
    job = Path(job).resolve()
    output_path = Path(output_path).resolve()

    job.mkdir(parents=True, exist_ok=True)

    assignment = read_assignment(assignment_path, job)
    evidence = do_work(assignment, job)
    spec = compose(assignment, evidence)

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
    }

    return result
