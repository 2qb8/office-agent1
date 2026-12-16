from __future__ import annotations

import unittest

from agent import ocr


def box(x0: float, y0: float, x1: float, y1: float) -> list[list[float]]:
    return [[x0, y0], [x1, y0], [x1, y1], [x0, y1]]


def item(
    x: float,
    y: float,
    text: str,
    width: float | None = None,
) -> tuple[list[list[float]], str, float]:
    if width is None:
        width = len(text) * 12.0

    return box(x, y, x + width, y + 18.0), text, 0.99


class RebuildTests(unittest.TestCase):
    def test_indentation_and_misread_braces_are_rebuilt(self):
        items = [
            item(18, 21, "package demo;"),
            item(18, 76, "import java.io.IOException;"),
            item(18, 131, "public class Hello {"),
            item(65, 161, "public static void main(String[] args) {"),
            item(113, 188, 'System.out.println("Hello, world!");'),
            item(114, 217, "int total = 2 + 3;"),
            item(113, 244, 'System.out.println("total=" + total);'),
            item(61, 271, "{"),
            item(15, 300, "{"),
        ]

        self.assertEqual(
            ocr.rebuild(items),
            "package demo;\n"
            "\n"
            "import java.io.IOException;\n"
            "\n"
            "public class Hello {\n"
            "    public static void main(String[] args) {\n"
            '        System.out.println("Hello, world!");\n'
            "        int total = 2 + 3;\n"
            '        System.out.println("total=" + total);\n'
            "    }\n"
            "}\n",
        )

    def test_line_numbers_are_dropped_and_split_words_are_joined(self):
        items = [
            item(5, 20, "1", width=8),
            item(18, 20, "package", width=80),
            item(110, 20, "demo;", width=60),
            item(18, 50, "public class Allman"),
            item(18, 75, "{"),
            item(66, 100, "void f()"),
            item(61, 125, "{"),
            item(61, 150, "}"),
            item(18, 175, "{"),
        ]

        self.assertEqual(
            ocr.rebuild(items),
            "package demo;\n"
            "public class Allman\n"
            "{\n"
            "    void f()\n"
            "    {\n"
            "    }\n"
            "}\n",
        )

    def test_a_number_inside_code_is_kept(self):
        items = [
            item(18, 20, "public class Numbers {"),
            item(66, 50, "int[] values = {"),
            item(114, 75, "1,"),
            item(114, 100, "2"),
            item(66, 125, "};"),
            item(18, 150, "}"),
        ]

        lines = ocr.rebuild(items).splitlines()

        self.assertIn("        2", lines)


if __name__ == "__main__":
    unittest.main()
