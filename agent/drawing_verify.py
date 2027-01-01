"""Prove that a Word drawing object really exists in the saved .docx file.

The check opens the file with python-docx and reads its XML: a WordArt,
text box, shape or equation is found only when the real XML element is there
and (for text objects) carries the expected text. The result has a plain
words proof for run.log and build.json.

Nothing here edits the file: it only reads the saved document.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

KINDS = ("wordart", "text_box", "shape", "formula")
WRAP_NAMES = {
    "wrapSquare",
    "wrapTight",
    "wrapThrough",
    "wrapTopAndBottom",
    "wrapNone",
    "wrap",
}
VML_SHAPE_NAMES = {
    "shape",
    "rect",
    "oval",
    "roundrect",
    "line",
    "group",
    "polyline",
    "curve",
    "arc",
}


def _local(tag: Any) -> str:
    return str(tag).rsplit("}", 1)[-1]


def _attr(element: Any, name: str) -> str:
    for key, value in element.attrib.items():
        if _local(key) == name:
            return str(value)
    return ""


def _norm(text: str) -> str:
    return " ".join(str(text or "").split())


def _text_of(element: Any) -> str:
    parts: list[str] = []

    for node in element.iter():
        if _local(node.tag) in {"t", "instrText"} and node.text:
            parts.append(str(node.text))

    return _norm("".join(parts)) if parts else _norm("".join(element.itertext()))


def _chain(element: Any, depth: int = 7) -> str:
    names: list[str] = []
    current = element

    while current is not None and len(names) < depth:
        names.append(_local(current.tag))
        current = current.getparent()

    return " > ".join(reversed(names))


def _ancestor(element: Any, names: set[str]) -> Any:
    current = element

    while current is not None:
        if _local(current.tag) in names:
            return current

        current = current.getparent()

    return None


def _wrap_of(element: Any) -> str:
    current = element

    while current is not None:
        for node in current.iter():
            name = _local(node.tag)

            if name in WRAP_NAMES:
                kind = _attr(node, "type")

                if name == "wrap" and kind:
                    return f"wrap({kind})"

                return name

        current = current.getparent()

    return ""


def _document(path: Path) -> Any:
    from docx import Document

    return Document(str(path))


def _wordart_items(document: Any) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    seen: set[int] = set()

    for node in document.element.body.iter():
        name = _local(node.tag)

        if name not in {"prstTxWarp", "textpath"}:
            continue

        holder = _ancestor(node, {"wsp", "shape", "txbxContent"})
        key = id(holder if holder is not None else node)

        if key in seen:
            continue

        seen.add(key)
        box = None

        if holder is not None:
            box = next(
                (n for n in holder.iter() if _local(n.tag) == "txbxContent"),
                None,
            )

        text = _text_of(box) if box is not None else ""
        items.append(
            {
                "text": text,
                "preset": _attr(node, "prst") or _attr(node, "string") or name,
                "xml": _chain(node),
                "anchor": _chain(_ancestor(node, {"anchor", "inline"})),
            }
        )

    return items


def _text_box_items(document: Any) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []

    for node in document.element.body.iter():
        if _local(node.tag) != "txbxContent":
            continue

        anchor = _ancestor(node, {"anchor", "inline"})
        items.append(
            {
                "text": _text_of(node),
                "xml": _chain(node),
                "anchor": _chain(anchor) if anchor is not None else "",
                "wrap": _wrap_of(node),
            }
        )

    return items


def _shape_items(document: Any) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    seen: set[int] = set()

    for node in document.element.body.iter():
        name = _local(node.tag)

        if name == "wsp" or name in VML_SHAPE_NAMES:
            # A VML shape inside a wps:wsp is the same drawn object.
            if name in VML_SHAPE_NAMES and _ancestor(node, {"wsp"}) is not None:
                continue

            if id(node) in seen:
                continue

            seen.add(id(node))
            box = next(
                (n for n in node.iter() if _local(n.tag) == "txbxContent"),
                None,
            )
            caption = ""

            for child in node.iter():
                if _local(child.tag) == "cNvPr":
                    caption = _attr(child, "name")
                    break

            if not caption and name in VML_SHAPE_NAMES:
                caption = _attr(node, "id")

            items.append(
                {
                    "name": caption,
                    "text": _text_of(box) if box is not None else "",
                    "xml": _chain(node),
                    "wrap": _wrap_of(node),
                }
            )

    return items


def _formula_items(document: Any) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []

    for node in document.element.body.iter():
        if _local(node.tag) != "oMath":
            continue

        items.append({"text": _text_of(node), "xml": _chain(node)})

    return items


def _collect(document: Any, kind: str) -> list[dict[str, Any]]:
    if kind == "wordart":
        return _wordart_items(document)
    if kind == "text_box":
        return _text_box_items(document)
    if kind == "shape":
        return _shape_items(document)
    if kind == "formula":
        return _formula_items(document)

    raise ValueError(f"unknown drawing kind: {kind}")


def _counts(document: Any) -> dict[str, int]:
    return {
        "wordart": len(_wordart_items(document)),
        "text_box": len(_text_box_items(document)),
        "shape": len(_shape_items(document)),
        "formula": len(_formula_items(document)),
    }


LABELS = {
    "wordart": "WordArt",
    "text_box": "text box",
    "shape": "shape",
    "formula": "equation",
}


def _matches(item: dict[str, Any], kind: str, text: str, shape_name: str) -> bool:
    if text:
        if _norm(item.get("text")) != _norm(text):
            return False

    if shape_name and kind == "shape":
        if _norm(item.get("name")) != _norm(shape_name):
            return False

    return True


ALIGNMENT_NAMES = {
    "left": "LEFT",
    "center": "CENTER",
    "centre": "CENTER",
    "right": "RIGHT",
    "justify": "JUSTIFY",
}


def verify_text_block(
    path: Path | str,
    text: str,
    *,
    style: str = "",
    alignment: str = "",
) -> dict[str, Any]:
    """Prove a whole text block is in the file with its block formatting."""

    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    path = Path(path).expanduser().resolve()
    result: dict[str, Any] = {
        "ok": False,
        "kind": "text_block",
        "file": path.name,
        "path": str(path),
        "expected_text": _norm(text),
        "style": style,
        "alignment": alignment,
        "found": 0,
        "proof": "",
        "lines": [],
    }

    if not path.is_file():
        result["proof"] = f"Text block NOT verified: file {path} is missing."
        return result

    expected_lines = [_norm(line) for line in str(text).splitlines() if _norm(line)]

    if not expected_lines:
        result["proof"] = "Text block NOT verified: expected text is empty."
        return result

    try:
        document = Document(str(path))
    except Exception as exc:
        result["proof"] = f"Text block NOT verified: cannot read the file: {exc}"
        return result

    paragraphs = [item for item in document.paragraphs if item.text.strip()]
    body_text = _norm(" ".join(item.text for item in paragraphs))
    position = -1
    missing: list[str] = []

    for line in expected_lines:
        found = body_text.find(line, position + 1)

        if found < 0:
            missing.append(line)
        else:
            position = found

    result["found"] = len(expected_lines) - len(missing)
    result["lines"] = expected_lines
    line_breaks = sum(
        1
        for node in document.element.body.iter()
        if _local(node.tag) == "br"
    )
    expected_alignment = ALIGNMENT_NAMES.get(str(alignment or "").lower())
    wanted_align = (
        getattr(WD_ALIGN_PARAGRAPH, expected_alignment)
        if expected_alignment
        else None
    )
    style_ok = True
    align_ok = True
    style_count = 0
    align_count = 0

    for item in paragraphs:
        name = item.style.name if item.style is not None else ""

        if style and name == style:
            style_count += 1
        elif style:
            style_ok = False

        if wanted_align is not None and item.alignment == wanted_align:
            align_count += 1
        elif wanted_align is not None:
            align_ok = False

    style_problem = bool(style) and not style_ok
    align_problem = wanted_align is not None and not align_ok
    result["paragraphs"] = len(paragraphs)
    result["line_breaks"] = line_breaks
    result["style_count"] = style_count
    result["align_count"] = align_count
    summary = (
        f"{result['found']} of {len(expected_lines)} line(s) in order; "
        f"{len(paragraphs)} paragraph(s); {line_breaks} line break(s) in XML"
    )

    if style:
        summary += f"; style {style} on {style_count} of {len(paragraphs)}"

    if wanted_align is not None:
        summary += (
            f"; alignment {alignment} on {align_count} of {len(paragraphs)}"
        )

    if missing or style_problem or align_problem:
        reason = []

        if missing:
            reason.append(f"missing lines: {missing[:2]}")

        if style_problem:
            reason.append(f"style {style} is not on every paragraph")

        if align_problem:
            reason.append(f"alignment {alignment} is not on every paragraph")

        result["proof"] = (
            f"Text block NOT FOUND in {path.name}: {summary}; "
            + "; ".join(reason)
            + "."
        )
        return result

    result["ok"] = True
    result["proof"] = f"Text block FOUND in {path.name}: {summary}."
    return result


def verify_drawing(
    path: Path | str,
    kind: str,
    *,
    text: str = "",
    shape_name: str = "",
) -> dict[str, Any]:
    """Open the saved file and prove the expected drawing object is in it."""

    path = Path(path).expanduser().resolve()
    kind = str(kind or "").strip().lower()
    result: dict[str, Any] = {
        "ok": False,
        "kind": kind,
        "file": path.name,
        "path": str(path),
        "expected_text": _norm(text),
        "shape_name": shape_name,
        "found": 0,
        "proof": "",
        "items": [],
    }

    if kind not in KINDS:
        result["proof"] = f"Cannot verify: unknown drawing kind «{kind}»."
        return result

    if not path.is_file():
        result["proof"] = f"{LABELS[kind]} NOT verified: file {path} is missing."
        return result

    try:
        document = _document(path)
        items = _collect(document, kind)
        counts = _counts(document)
    except Exception as exc:
        result["proof"] = (
            f"{LABELS[kind]} NOT verified: cannot read the file XML: {exc}"
        )
        return result

    matched = [
        item for item in items if _matches(item, kind, text, shape_name)
    ]
    result["found"] = len(matched)
    result["items"] = matched[:5]
    result["counts"] = counts
    label = LABELS[kind]
    wanted = ""

    if text:
        wanted += f" with text «{_norm(text)}»"

    if shape_name and kind == "shape":
        wanted += f" named «{shape_name}»"

    if matched:
        item = matched[0]
        if kind == "wordart":
            detail = (
                f"preset {item.get('preset')}; XML {item.get('xml')}"
            )
        elif kind == "shape":
            detail = (
                f"name «{item.get('name')}»; wrap {item.get('wrap') or 'none'}; "
                f"XML {item.get('xml')}"
            )
        else:
            detail = (
                f"wrap {item.get('wrap') or 'none'}; XML {item.get('xml')}"
            )

        result["ok"] = True
        result["proof"] = (
            f"{label} FOUND in {path.name}: {len(matched)} object(s){wanted}. "
            f"Proof from the saved file XML: {detail}."
        )
        return result

    result["proof"] = (
        f"{label} NOT found in {path.name}: 0 object(s){wanted}. "
        "The saved file XML has "
        f"{counts.get('wordart', 0)} WordArt, "
        f"{counts.get('text_box', 0)} text box, "
        f"{counts.get('shape', 0)} shape and "
        f"{counts.get('formula', 0)} equation object(s)."
    )
    return result
