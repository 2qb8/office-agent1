"""Tests for the fixed Word action library for drawing kinds."""

from __future__ import annotations

import unittest

from agent import drawing_library


def actions_of(result: dict) -> list[dict]:
    return [
        item
        for item in result["actions"]
        if item["action"] not in {"wait"}
    ]


class DrawingLibraryTests(unittest.TestCase):
    def test_all_kinds_build_actions_without_models(self) -> None:
        specs = {
            "wordart": {"text": "Заголовок"},
            "text_block": {"text": "Строка 1\nСтрока 2", "style": "Normal",
                           "alignment": "justify"},
            "columns": {"count": 2},
            "text_box": {"text": "Надпись", "wrap": "square"},
            "shape_text": {"shapes": [
                {"type": "oval", "text": "Овал", "x": 0.5, "y": 0.5},
                {"type": "rect", "text": "Прямоугольник", "x": 0.3, "y": 0.3},
            ]},
            "formula": {"text": "S=πr^2"},
        }

        for kind, spec in specs.items():
            with self.subTest(kind=kind):
                result = drawing_library.build(kind, spec, {})

                self.assertTrue(result["actions"])
                self.assertTrue(result["menu"])
                self.assertTrue(result["verify"])
                self.assertEqual(result["verify"]["kind"], kind)

    def test_unknown_kind_is_rejected(self) -> None:
        with self.assertRaises(ValueError):
            drawing_library.build("photo", {}, {})

    def test_text_block_defaults_font_size_and_spacing(self) -> None:
        result = drawing_library.build(
            "text_block",
            {"text": "Строка", "style": "Normal", "alignment": "justify"},
            {},
        )
        verify = result["verify"]

        self.assertEqual(verify["font"], "Times New Roman")
        self.assertEqual(verify["size"], 14)
        self.assertEqual(verify["line_spacing"], 1.5)
        keys = [item["keys"] for item in actions_of(result) if item["action"] == "key"]
        self.assertIn(["ctrl", "d"], keys)
        self.assertIn(["ctrl", "5"], keys)

    def test_columns_press_down_once_for_two_columns(self) -> None:
        result = drawing_library.build("columns", {"count": 2}, {})
        keys = [item["keys"] for item in actions_of(result) if item["action"] == "key"]

        self.assertEqual(keys.count(["down"]), 1)
        self.assertEqual(result["verify"], {"kind": "columns", "count": 2})

    def test_text_box_clicks_tile_once_and_leaves_with_ctrl_end(self) -> None:
        result = drawing_library.build(
            "text_box", {"text": "Юбилей художника", "wrap": "square"}, {}
        )
        actions = actions_of(result)
        clicks = [item for item in actions if item["action"] == "click"]
        keys = [item["keys"] for item in actions if item["action"] == "key"]

        self.assertTrue(any(item["count"] == 1 for item in clicks))
        self.assertIn(["ctrl", "end"], keys)
        self.assertEqual(keys[-1], ["ctrl", "end"])
        self.assertEqual(result["verify"]["wrap"], "square")

    def test_every_shape_uses_f2_before_typing_its_label(self) -> None:
        result = drawing_library.build(
            "shape_text",
            {"shapes": [
                {"type": "rect", "text": "Первый", "x": 0.4, "y": 0.4},
                {"type": "oval", "text": "Второй", "x": 0.5, "y": 0.5},
            ]},
            {},
        )
        actions = result["actions"]

        for label in ("Первый", "Второй"):
            index = next(
                i for i, item in enumerate(actions)
                if item["action"] == "type" and item["text"] == label
            )
            self.assertEqual(actions[index - 1]["action"], "wait")
            self.assertIn({"action": "key", "keys": ["f2"]}, actions[:index])
            last_f2 = max(
                i for i, item in enumerate(actions[:index])
                if item.get("keys") == ["f2"]
            )
            between = [item for item in actions[last_f2:index] if item["action"] != "wait"]
            self.assertEqual(between, [{"action": "key", "keys": ["f2"]}])

        self.assertEqual(
            result["verify"]["shapes"],
            [
                {"type": "rect", "text": "Первый"},
                {"type": "oval", "text": "Второй"},
            ],
        )

    def test_open_save_close_flags_add_file_actions(self) -> None:
        result = drawing_library.build(
            "formula", {"text": "x+y", "open": True, "save": True, "close": True}, {}
        )
        actions = result["actions"]

        self.assertEqual(actions[:2][0]["keys"], ["win", "r"])
        self.assertIn({"action": "key", "keys": ["ctrl", "s"]}, actions)
        self.assertEqual(actions[-2]["keys"], ["alt", "f4"])

    def test_bad_counts_and_empty_text_are_rejected(self) -> None:
        with self.assertRaises(ValueError):
            drawing_library.build("columns", {"count": 5}, {})
        with self.assertRaises(ValueError):
            drawing_library.build("wordart", {"text": "  "}, {})
        with self.assertRaises(ValueError):
            drawing_library.build("shape_text", {"shapes": []}, {})
        with self.assertRaises(ValueError):
            drawing_library.build(
                "shape_text", {"shapes": [{"type": "star", "text": "x"}]}, {}
            )


if __name__ == "__main__":
    unittest.main()
