"""Fixed Word action library for Lab 12 drawing kinds.

Every entry is a fixed key/menu sequence plus the text from the plan step.
No model call is made.  The positions and gallery tiles are screen fractions
measured on the real Word window (1400 x 788 screenshot).
"""

from __future__ import annotations

from typing import Any

KINDS = (
    "wordart",
    "text_block",
    "columns",
    "text_box",
    "shape_text",
    "formula",
)

# Shape gallery tiles (x, y screen fractions, screenshot 1400 x 788).
SHAPE_TILES = {
    "rect": (0.1811, 0.335),
    "round_rect": (0.1975, 0.335),
    "oval": (0.2132, 0.335),
    "right_arrow": (0.1643, 0.5666),
    "left_arrow": (0.1804, 0.5666),
    "up_arrow": (0.1961, 0.5666),
    "down_arrow": (0.2114, 0.5666),
}
SHAPE_PRESETS = {
    "rect": "rect",
    "round_rect": "roundRect",
    "oval": "ellipse",
    "right_arrow": "rightArrow",
    "left_arrow": "leftArrow",
    "up_arrow": "upArrow",
    "down_arrow": "downArrow",
}
# Simple Text Box gallery tile (double click inserts a wrapped text box).
TEXT_BOX_TILE = (0.677, 0.306)

DEFAULT_FONT = "Times New Roman"
DEFAULT_SIZE = 14
DEFAULT_LINE_SPACING = 1.5


def _key(*keys: str) -> dict[str, Any]:
    return {"action": "key", "keys": [str(item) for item in keys]}


def _wait(seconds: float) -> dict[str, Any]:
    return {"action": "wait", "seconds": float(seconds)}


def _click(x: float, y: float, count: int = 1) -> dict[str, Any]:
    return {"action": "click", "x": float(x), "y": float(y), "count": int(count)}


def _type(text: Any) -> dict[str, Any]:
    return {"action": "type", "text": str(text)}


def _reset() -> list[dict[str, Any]]:
    """Go to the Home tab so a stale ribbon context cannot eat Alt+N."""

    return [
        _click(0.055, 0.073),
        _wait(0.25),
    ]


def _open_actions() -> list[dict[str, Any]]:
    return [
        _key("win", "r"),
        _wait(1.0),
        _type("{file}"),
        _wait(0.5),
        _key("enter"),
        _wait(4.0),
    ]


def _close_actions() -> list[dict[str, Any]]:
    return [_key("ctrl", "s"), _wait(1.0), _key("alt", "f4"), _wait(1.0)]


def build(kind: str, spec: dict[str, Any], mapping: dict[str, str]) -> dict[str, Any]:
    """Return actions, verify spec, menu, keys and target for one kind."""

    kind = str(kind or "").lower()

    if kind not in KINDS:
        raise ValueError(f"unknown drawing kind: {kind}")

    actions: list[dict[str, Any]] = []
    menu = ""
    keys: list[str] = []
    target = str(spec.get("target") or "")
    verify: dict[str, Any] = {}

    if kind == "wordart":
        text = str(spec.get("text") or "").strip()

        if not text:
            raise ValueError("wordart needs text")

        actions = _reset() + [
            _key("alt", "n"),
            _wait(0.5),
            _key("w"),
            _wait(0.8),
            _key("Right"),
            _key("enter"),
            _wait(0.8),
            _type(text),
            _wait(0.4),
            _key("esc"),
            _wait(0.3),
            _key("esc"),
            _wait(0.3),
        ]
        menu = "Insert > WordArt: Alt+N, W, Right (style), Enter, text, Esc x2"
        keys = ["alt+n", "w", "Right", "enter", "esc"]
        verify = {"kind": "wordart", "text": text}
        target = target or f"WordArt «{text}»"

    elif kind == "text_block":
        text = str(spec.get("text") or "")

        if not text.strip():
            raise ValueError("text_block needs text")

        style = str(spec.get("style") or "").strip()
        alignment = str(spec.get("alignment") or "").strip()
        font = str(spec.get("font") or DEFAULT_FONT)
        size = spec.get("size") or DEFAULT_SIZE
        spacing = spec.get("line_spacing") or DEFAULT_LINE_SPACING

        try:
            size = int(size)
        except (TypeError, ValueError):
            raise ValueError("text_block size must be a number")

        try:
            spacing = float(spacing)
        except (TypeError, ValueError):
            raise ValueError("text_block line_spacing must be a number")

        actions = [_type(text), _wait(0.5), _key("ctrl", "a")]

        if style.lower() in {"heading 1", "heading1", "заголовок 1"}:
            actions += [_key("ctrl", "alt", "1")]

        if alignment.lower() in {"center", "centre", "по центру"}:
            actions += [_key("ctrl", "e")]
        elif alignment.lower() in {"right", "справа"}:
            actions += [_key("ctrl", "r")]
        elif alignment.lower() in {"justify", "по ширине"}:
            actions += [_key("ctrl", "j")]

        # Whole-block font and size with the Word Font dialog (Ctrl+D is one
        # command for the whole selection, not per line).
        actions += [
            _key("ctrl", "d"),
            _wait(0.7),
            _type(font),
            _wait(0.3),
            _key("tab"),
            _key("tab"),
            _type(str(size)),
            _key("enter"),
            _wait(0.6),
        ]

        if abs(spacing - 1.5) < 0.01:
            actions += [_key("ctrl", "5")]
        elif abs(spacing - 2.0) < 0.01:
            actions += [_key("ctrl", "2")]
        elif abs(spacing - 1.0) < 0.01:
            actions += [_key("ctrl", "1")]

        actions += [_key("Right"), _wait(0.4)]
        menu = (
            "One typed block; Ctrl+A; style/alignment keys; Ctrl+D font/size; "
            "Ctrl+5 line spacing"
        )
        keys = ["ctrl+a", "ctrl+d", "ctrl+5"]
        verify = {
            "kind": "text_block",
            "text": text,
            "style": style,
            "alignment": alignment,
            "font": font,
            "size": size,
            "line_spacing": spacing,
        }
        target = target or "Text block with whole-block formatting"

    elif kind == "columns":
        try:
            count = int(spec.get("count") or 2)
        except (TypeError, ValueError):
            raise ValueError("columns count must be a number")

        if count < 1 or count > 3:
            raise ValueError("columns count must be 1, 2 or 3")

        actions = [
            _key("ctrl", "a"),
            _key("alt", "p"),
            _wait(0.3),
            _key("j"),
            _wait(0.3),
        ]

        for _ in range(max(0, count - 1)):
            actions += [_key("down"), _wait(0.2)]

        actions += [_key("enter"), _wait(0.4), _key("Right"), _wait(0.3)]
        menu = "Layout > Columns: Alt+P, J, Down x count, Enter"
        keys = ["alt+p", "j", "enter"]
        verify = {"kind": "columns", "count": count}
        target = target or f"{count} column(s) for the selected part"

    elif kind == "text_box":
        text = str(spec.get("text") or "").strip()

        if not text:
            raise ValueError("text_box needs text")

        actions = _reset() + [
            _key("alt", "n"),
            _wait(0.3),
            _key("x"),
            _wait(0.8),
            # One click on the Simple Text Box tile inserts the box with its
            # sample text selected; typing replaces it.
            _click(TEXT_BOX_TILE[0], TEXT_BOX_TILE[1], 1),
            _wait(1.0),
            _type(text),
            _wait(0.4),
            _key("esc"),
            _wait(0.3),
            # Ctrl+End leaves the box and puts the cursor at the document end,
            # so the next step cannot type into the box.
            _key("ctrl", "end"),
            _wait(0.4),
        ]
        menu = (
            "Insert > Text Box > Simple Text Box (Alt+N, X, click tile), "
            "type, Esc, Ctrl+End"
        )
        keys = ["alt+n", "x"]
        wrap = str(spec.get("wrap") or "square")
        verify = {"kind": "text_box", "text": text, "wrap": wrap}
        target = target or f"Text box «{text}» with wrap {wrap}"

    elif kind == "shape_text":
        shapes = spec.get("shapes")

        if not isinstance(shapes, list) or not shapes:
            raise ValueError("shape_text needs a non-empty shapes list")

        normalized: list[dict[str, Any]] = []

        for index, raw in enumerate(shapes, start=1):
            if not isinstance(raw, dict):
                raise ValueError(f"shape {index} is not an object")

            shape_type = str(raw.get("type") or "rect")

            if shape_type not in SHAPE_TILES:
                raise ValueError(f"shape {index} has unknown type: {shape_type}")

            try:
                x = float(raw.get("x", 0.5))
                y = float(raw.get("y", 0.5))
            except (TypeError, ValueError):
                raise ValueError(f"shape {index} x and y must be numbers")

            if not (0.0 <= x <= 1.0 and 0.0 <= y <= 1.0):
                raise ValueError(f"shape {index} x and y must be in [0, 1]")

            text = str(raw.get("text") or "")
            tile_x, tile_y = SHAPE_TILES[shape_type]
            actions += _reset() + [
                _key("alt", "n"),
                _wait(0.3),
                _key("s"),
                _wait(0.25),
                _key("h"),
                _wait(0.45),
                _click(tile_x, tile_y),
                _wait(0.35),
                _click(x, y),
                _wait(0.6),
            ]

            if text:
                # F2 puts the keyboard focus inside the selected shape, so
                # the label can never go to the article paragraph.
                actions += [
                    _key("f2"),
                    _wait(0.4),
                    _type(text),
                    _wait(0.3),
                    _key("esc"),
                    _wait(0.2),
                ]

            actions += [_key("esc"), _wait(0.3)]
            normalized.append({"type": shape_type, "text": text})

        menu = (
            "Insert tab > Shapes gallery tile, click page point, type label"
        )
        keys = ["click Insert tab", "click Shapes", "click tile", "click point"]
        verify = {"kind": "shape_text", "shapes": normalized}
        target = target or f"{len(normalized)} shape(s) with text"

    elif kind == "formula":
        text = str(spec.get("text") or "").strip()

        if not text:
            raise ValueError("formula needs text")

        actions = [
            _key("alt", "n"),
            _wait(0.3),
            _key("e"),
            _wait(0.6),
            _key("enter"),
            _wait(0.6),
            _type(text),
            _wait(0.3),
            _key("space"),
            _wait(0.3),
            _key("esc"),
            _wait(0.3),
            _key("esc"),
            _wait(0.3),
            # Leave the equation context before the next ribbon action.
            _key("ctrl", "end"),
            _wait(0.4),
        ]
        menu = "Insert > Equation: Alt+N, E, Enter, type formula, Space, Esc x2, Ctrl+End"
        keys = ["alt+n", "e", "enter"]
        verify = {"kind": "formula", "text": text}
        target = target or f"Equation «{text}»"

    if spec.get("open"):
        actions = _open_actions() + actions

    if spec.get("save"):
        actions += [_key("ctrl", "s"), _wait(1.0)]

    if spec.get("close"):
        actions += [_key("alt", "f4"), _wait(1.0)]

    return {
        "actions": actions,
        "verify": verify,
        "menu": str(spec.get("menu") or menu),
        "keys": [str(item) for item in (spec.get("keys") or keys)],
        "target": target,
    }
