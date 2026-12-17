"""Read code from methodic screenshots with an offline OCR engine.

A methodic often shows the changed code only as a picture. The OCR engine
returns text boxes; this module turns them back into code lines: boxes on
the same row are joined, indentation is rebuilt from the left edge, and a
brace on its own line is set by the code around it, because the recognizer
often reads a closing brace as an opening one.

RapidOCR runs offline with bundled models and needs onnxruntime:

    pip install rapidocr onnxruntime
"""

from __future__ import annotations

import re
import statistics
from pathlib import Path
from typing import Any

OCR_INSTALL_HINT = (
    "Reading code from pictures needs OCR: "
    "pip install rapidocr onnxruntime"
)

FULLWIDTH = str.maketrans(
    {
        "｛": "{",
        "｝": "}",
        "（": "(",
        "）": ")",
    }
)

CODE_HEAD = re.compile(
    r"^(?:package|import|public|private|protected|class|interface|enum|record|@)\b"
)
REOPEN_WORD = re.compile(r"^\{\s+(?:else|catch|finally|while)\b")
CLASS_DECL = re.compile(r"\b(?:class|interface|enum|record)\s+[A-Za-z_]\w*")
PARAM_HINT = re.compile(
    r"(?<=[,(])\s*(?:out|in|src|bytes|port|host|len|offset|encoding|"
    r"charset|file|path|timeout|addr|backlog)\s*:\s*"
)
IDE_CHROME = re.compile(
    r"^(?:File\s+Edit\s+View\b|.*\bApache NetBeans IDE\b|"
    r"<default config>|Projects\s+[×x]|Source\s+Packages\b|Source History\b|"
    r"Output\s+[×x]|History\s*\d*$)"
    r"|\.java\s*[X×]\s*$",
    re.IGNORECASE,
)

_ENGINE: Any = None


class OcrUnavailable(RuntimeError):
    """The OCR engine is not installed or cannot start."""


def _engine() -> Any:
    global _ENGINE

    if _ENGINE is None:
        try:
            from rapidocr import RapidOCR
        except ImportError as exc:
            raise OcrUnavailable(OCR_INSTALL_HINT) from exc

        try:
            _ENGINE = RapidOCR(params={"Global.log_level": "error"})
        except Exception as exc:
            raise OcrUnavailable(
                f"{OCR_INSTALL_HINT} ({exc})"
            ) from exc

    return _ENGINE


def _expects_block(previous: str) -> bool:
    """True when the previous line asks for an opening brace on its own line."""

    text = previous.strip()

    if not text or text.endswith(("{", ";", "}")):
        return False

    if text.endswith(")"):
        return True

    if re.search(r"\b(?:else|try|finally|do|static)\s*$", text):
        return True

    return bool(re.search(r"\b(?:class|interface|enum|record)\b", text))


def _normalize_braces(text: str, previous: str) -> str:
    """Set a brace-only line by context; the OCR model confuses { and }."""

    stripped = text.strip().translate(FULLWIDTH)

    if stripped == "{":
        return "{" if _expects_block(previous) else "}"

    if stripped == "}":
        return "}"

    if REOPEN_WORD.match(stripped):
        return "}" + stripped[1:]

    return stripped


def _join_line(parts: list[dict[str, Any]], char_width: float) -> str:
    """Join the boxes of one row, keeping a space between separate words."""

    parts = sorted(parts, key=lambda item: item["x0"])
    text = ""
    last_x1: float | None = None

    for item in parts:
        if last_x1 is not None:
            gap = item["x0"] - last_x1

            if gap > max(1.5, char_width * 0.3):
                text += " "

        text += item["text"]
        last_x1 = item["x1"] if last_x1 is None else max(last_x1, item["x1"])

    return text.strip()


def rebuild(
    items: list[tuple[Any, str, float]],
    scale: float = 1.0,
) -> str:
    """Turn OCR boxes into indented code lines.

    Each item is ``(box, text, score)`` as RapidOCR returns it: ``box`` is
    four ``[x, y]`` corners. Coordinates are divided by ``scale``, so an
    image upscaled before OCR is handled in its original pixels.
    """

    parsed: list[dict[str, Any]] = []

    for box, text, score in items:
        text = str(text).strip()

        if not text:
            continue

        if len(text) == 1 and ord(text) >= 0x2E80 and text not in "｛｝":
            continue

        xs = [float(point[0]) / scale for point in box]
        ys = [float(point[1]) / scale for point in box]
        x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)

        if x1 <= x0:
            continue

        parsed.append(
            {
                "x0": x0,
                "y0": y0,
                "x1": x1,
                "y1": y1,
                "text": text,
            }
        )

    if not parsed:
        return ""

    # A digit-only box left of the code column is an IDE line number. A
    # number to the right of it can be real code, so the position matters.
    # In an IDE screenshot the project tree and the line-number gutter
    # sit left of the code column. Find the column from the first lines
    # that can only be code, then drop every box left of it.
    anchors = [
        item["x0"]
        for item in parsed
        if CODE_HEAD.match(item["text"])
    ]
    anchor_x = min(anchors) if anchors else None

    if anchor_x is not None:
        parsed = [
            item
            for item in parsed
            if item["x1"] > anchor_x - 2.0
        ]
    else:
        parsed = [
            item
            for item in parsed
            if not item["text"].isdigit()
        ]

    if not parsed:
        return ""

    ratios = [
        (item["x1"] - item["x0"]) / len(item["text"])
        for item in parsed
        if len(item["text"]) >= 4
    ]
    char_width = max(statistics.median(ratios) if ratios else 8.0, 1.0)

    parsed.sort(key=lambda item: ((item["y0"] + item["y1"]) / 2, item["x0"]))

    rows: list[dict[str, Any]] = []

    for item in parsed:
        center = (item["y0"] + item["y1"]) / 2
        height = item["y1"] - item["y0"]

        if rows:
            last = rows[-1]
            tolerance = max(4.0, 0.55 * max(height, last["height"]))

            if abs(center - last["center"]) <= tolerance:
                last["items"].append(item)
                count = len(last["items"])
                last["center"] = (last["center"] * (count - 1) + center) / count
                last["height"] = max(last["height"], height)
                continue

        rows.append(
            {
                "center": center,
                "height": height,
                "items": [item],
            }
        )

    lines: list[dict[str, Any]] = []

    for row in rows:
        parts = row["items"]
        text = _join_line(parts, char_width)

        if not text or IDE_CHROME.search(text):
            continue

        lines.append(
            {
                "x0": min(item["x0"] for item in parts),
                "y0": min(item["y0"] for item in parts),
                "text": text,
            }
        )

    previous = ""

    for index, line in enumerate(lines):
        line["text"] = _normalize_braces(line["text"], previous)

        cleaned = PARAM_HINT.sub("", line["text"])

        # NetBeans draws parameter hints inside the call text:
        # (port: SERVER_PORT) becomes (SERVER_PORT). Java has no named
        # arguments, so these names before a colon are not source code.
        following = (
            lines[index + 1]["text"].strip()
            if index + 1 < len(lines)
            else ""
        )

        # A class header with no brace is either read as "... f" at the
        # end or lost its brace; put the opening brace back unless the
        # line already has one or the next line is the Allman brace.
        if (
            CLASS_DECL.search(cleaned)
            and "{" not in cleaned
            and not cleaned.rstrip().endswith(";")
            and not following.startswith("{")
        ):
            cleaned = re.sub(r"\s+[fF£]$", "", cleaned).rstrip() + " {"

        line["text"] = cleaned
        previous = line["text"]

    if not lines:
        return ""

    anchors = [
        line["x0"]
        for line in lines
        if CODE_HEAD.match(line["text"])
    ]
    base_x = min(anchors) if anchors else min(line["x0"] for line in lines)

    gaps = [
        lines[index + 1]["y0"] - lines[index]["y0"]
        for index in range(len(lines) - 1)
        if lines[index + 1]["y0"] > lines[index]["y0"]
    ]
    line_gap = statistics.median(gaps) if gaps else 0.0

    output: list[str] = []

    for index, line in enumerate(lines):
        if (
            index
            and line_gap
            and line["y0"] - lines[index - 1]["y0"] > max(8.0, line_gap * 1.7)
        ):
            output.append("")

        spaces = max(
            0,
            min(60, int(round((line["x0"] - base_x) / char_width))),
        )
        output.append(" " * spaces + line["text"])

    return "\n".join(output) + ("\n" if output else "")


def recognize(image_path: Path) -> str:
    """Read one picture and return its text as code lines."""

    path = Path(image_path)

    if not path.is_file():
        raise RuntimeError(f"Image not found: {path}")

    from PIL import Image

    with Image.open(path) as image:
        if image.mode in ("RGBA", "LA"):
            picture = Image.new("RGB", image.size, "white")
            picture.paste(image, mask=image.split()[-1])
        else:
            picture = image.convert("RGB")

        width, height = picture.size

    if width < 80 or height < 40:
        return ""

    scale = 2.0 if max(width, height) <= 1000 else 1.0

    if scale != 1.0:
        picture = picture.resize(
            (int(width * scale), int(height * scale)),
            Image.Resampling.LANCZOS,
        )

    engine = _engine()

    try:
        result = engine(picture)
    except Exception as exc:
        raise RuntimeError(f"OCR failed on {path.name}: {exc}") from exc

    boxes = getattr(result, "boxes", None)
    texts = getattr(result, "txts", None) or []
    scores = getattr(result, "scores", None) or []

    if boxes is None or not texts:
        return ""

    box_list = boxes.tolist() if hasattr(boxes, "tolist") else list(boxes)

    if len(scores) != len(texts):
        scores = [1.0] * len(texts)

    return rebuild(
        list(zip(box_list, texts, scores)),
        scale=scale,
    )
