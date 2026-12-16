from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from PIL import Image

from agent import ocr
from agent.report_pipeline import (
    _connection_failure,
    _tasks,
    _theory,
    _title,
    build_and_check,
    compose,
    java_listings,
    read_assignment,
)

ASSIGNMENT_TEXT = """\
--- страница 1 ---
Лабораторная работа Тест

1. Написать программу.
2. Запустить её.

Клиент-серверная архитектура — это структура приложений, в которой
клиенты запрашивают ресурсы у сервера, а сервер отвечает на эти запросы.
Такой обмен поддерживает сетевая транзакция.

--- страница 2 ---
import java.io.IOException;

public class Hello {
  public static void main(String[] args) {
    System.out.println("hi");
  }
}
"""


class AssignmentParsingTests(unittest.TestCase):
    def test_java_listings_are_read(self):
        listings = java_listings(ASSIGNMENT_TEXT)

        self.assertEqual([item["class"] for item in listings], ["Hello"])
        self.assertIn("public class Hello {", listings[0]["code"])
        self.assertIn("System.out.println", listings[0]["code"])

    def test_tasks_are_read(self):
        self.assertEqual(
            _tasks(ASSIGNMENT_TEXT),
            ["1. Написать программу.", "2. Запустить её."],
        )

    def test_a_wrapped_task_is_joined(self):
        text = (
            "--- страница 1 ---\n"
            "1. Написать две программы – одна работает на сервере,\n"
            "вторая – на клиенте.\n"
            "2. Запустить обе.\n"
            "Следующий абзац уже не задача.\n"
        )

        self.assertEqual(
            _tasks(text),
            [
                "1. Написать две программы – одна работает на сервере, "
                "вторая – на клиенте.",
                "2. Запустить обе.",
            ],
        )

    def test_section_headings_are_not_tasks_but_their_bullets_are(self):
        text = (
            "1. Задание\n"
            "Выполнить упражнения:\n"
            "– создать базу данных;\n"
            "– создать таблицу.\n"
            "2. Краткая теория\n"
            "JDBC — набор классов Java для работы с базами данных.\n"
        )

        self.assertEqual(
            _tasks(text),
            ["– создать базу данных;", "– создать таблицу."],
        )

    def test_theory_paragraphs_are_joined(self):
        theory = _theory(ASSIGNMENT_TEXT)

        self.assertTrue(theory)
        self.assertIn("Клиент-серверная архитектура", theory[0])
        self.assertIn("сетевая транзакция", theory[0])

    def test_a_wrapped_string_is_joined(self):
        text = (
            "public class A {\n"
            "  void f() {\n"
            '    System.out.println("Привет\n'
            'мир");\n'
            "  }\n"
            "}\n"
        )

        listings = java_listings(text)

        self.assertEqual(len(listings), 1)
        self.assertIn('System.out.println("Привет мир");', listings[0]["code"])

    def test_a_listing_missing_a_closing_brace_is_completed_and_declared(self):
        text = (
            "public class A {\n"
            "  void f() {\n"
            "  }\n"
        )

        listings = java_listings(text)

        self.assertEqual(len(listings), 1)
        code = listings[0]["code"]

        self.assertEqual(code.count("{"), code.count("}"))
        self.assertTrue(code.endswith("  }\n}\n"))
        self.assertEqual(listings[0]["added_closing_braces"], 1)

    def test_a_balanced_listing_is_not_changed(self):
        listings = java_listings(
            'public class A {\n'
            '  void f() { System.out.println("{"); }\n'
            '}\n'
        )

        self.assertEqual(len(listings), 1)
        self.assertEqual(listings[0]["added_closing_braces"], 0)
        self.assertEqual(listings[0]["code"].count("}"), 2)

    def test_a_listing_with_a_stray_closing_brace_is_left_alone(self):
        listings = java_listings("}\npublic class A {\n  void f() {\n")

        self.assertEqual(len(listings), 1)
        self.assertEqual(listings[0]["added_closing_braces"], 0)
        self.assertEqual(
            listings[0]["code"],
            "}\npublic class A {\n  void f() {\n",
        )

    def test_a_connection_failure_line_is_reported(self):
        output = (
            "Пример соединения с базой данных SQL Server\n"
            "DS приготовлен\n"
            "Не удалось создать con   e=The TCP/IP connection to the host "
            "10.0.13.224, port 1433 has failed. Error: \"Connection refused "
            "(connect failed). Verify the connection properties."
        )

        detail = _connection_failure(output)

        self.assertIn("10.0.13.224", detail)
        self.assertIn("Connection refused", detail)
        self.assertNotIn("Verify", detail)
        self.assertIsNone(_connection_failure("Код: 1, Chai"))

    def test_title_ignores_a_page_number_line(self):
        pages = [
            {
                "page": 1,
                "text": (
                    "1 \n"
                    "Лабораторная работа Работа с SQL Server \n"
                    " \n"
                    "Текст.\n"
                ),
            }
        ]

        self.assertEqual(
            _title(pages),
            ["Лабораторная работа Работа с SQL Server"],
        )

    def test_title_is_the_first_paragraph(self):
        pages = [
            {
                "page": 1,
                "text": "1\n\nЛабораторная работа Тест\n\n1. Написать программу.\n",
            }
        ]

        self.assertEqual(_title(pages), ["Лабораторная работа Тест"])

    def test_a_generic_title_takes_the_subtitle_line(self):
        pages = [
            {
                "page": 1,
                "text": "Лабораторная работа №9\n\nРефлексия в Java\n",
            }
        ]

        self.assertEqual(
            _title(pages),
            ["Лабораторная работа №9", "Рефлексия в Java"],
        )


class ComposeTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)

    def tearDown(self):
        self._temp.cleanup()

    def test_compose_builds_a_report_that_checks(self):
        source = self.root / "work" / "Hello.java"
        source.parent.mkdir(parents=True, exist_ok=True)
        source.write_text(
            'public class Hello {\n  public static void main(String[] a) {\n'
            '    System.out.println("hi");\n  }\n}\n',
            encoding="utf-8",
        )

        assignment = {
            "title": ["Лабораторная работа Тест"],
            "tasks": ["1. Написать программу."],
            "theory": ["Клиент-серверная архитектура — это структура."],
            "images": [],
        }
        evidence = {
            "files": [{"class": "Hello", "path": str(source)}],
            "compile": {
                "command": "javac Hello.java",
                "exit_code": 0,
                "log_path": "",
            },
            "console": {"client": "Получены данные: hi"},
            "runs": [],
        }

        spec = compose(assignment, evidence)

        self.assertEqual(
            [section["heading"] for section in spec["sections"]],
            [
                "1. Задание",
                "2. Краткая теория",
                "3. Ход работы",
                "4. Код и пояснения",
                "5. Выводы",
            ],
        )

        output = self.root / "output" / "report.docx"
        result = build_and_check(spec, output)

        self.assertTrue(result["checked"], result["failures"])
        self.assertEqual(result["built"]["listings"], 2)

    def garbled_report(self, brief_text: str = "") -> str:
        source = self.root / "Hello.java"
        source.write_text("public class Hello {\n}\n", encoding="utf-8")

        assignment = {
            "title": ["Лабораторная работа Тест"],
            "text": brief_text,
            "tasks": [],
            "theory": [],
            "images": [],
            "listings": [
                {
                    "class": "Hello",
                    "code": 'out.writeBytes("Привет");\n',
                }
            ],
        }
        evidence = {
            "files": [{"class": "Hello", "path": str(source)}],
            "compile": {
                "command": "javac Hello.java",
                "exit_code": 0,
                "log_path": "",
            },
            "console": {"client": "Получены данные: \x14\x40==K5"},
            "runs": [],
        }

        spec = compose(assignment, evidence)

        return " ".join(
            block.get("text", "")
            for section in spec["sections"]
            for block in section["blocks"]
        )

    def test_a_garbled_console_is_explained(self):
        text = self.garbled_report()

        self.assertIn("кириллица искажена", text)
        self.assertIn("writeBytes", text)
        self.assertNotIn("Base64", text)

    def test_base64_is_named_only_when_the_brief_names_it(self):
        text = self.garbled_report("Изменённый вариант кодирует строку в Base64.")

        self.assertIn("Base64", text)

    def test_a_completed_listing_is_declared_in_the_report(self):
        source = self.root / "work" / "Hello.java"
        source.parent.mkdir(parents=True, exist_ok=True)
        source.write_text(
            'public class Hello {\n  public static void main(String[] a) {\n'
            '    System.out.println("hi");\n  }\n}\n',
            encoding="utf-8",
        )

        assignment = {
            "title": ["Лабораторная работа Тест"],
            "tasks": ["1. Написать программу."],
            "theory": [],
            "images": [],
            "listings": [
                {
                    "class": "Hello",
                    "code": source.read_text(encoding="utf-8"),
                    "added_closing_braces": 1,
                }
            ],
        }
        evidence = {
            "files": [{"class": "Hello", "path": str(source)}],
            "compile": {
                "command": "javac Hello.java",
                "exit_code": 0,
                "log_path": "",
            },
            "console": {},
            "runs": [],
        }

        spec = compose(assignment, evidence)
        blocks = spec["sections"][3]["blocks"]

        self.assertEqual(blocks[0]["type"], "paragraph")
        self.assertIn("закрывающей скобки", blocks[0]["text"])
        self.assertEqual(blocks[1]["type"], "code")


class DocxAssignmentTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"

    def tearDown(self):
        self._temp.cleanup()

    def make_docx(self) -> Path:
        picture = self.root / "screen.png"
        Image.new("RGB", (40, 20), "white").save(picture)

        document = Document()
        document.add_paragraph("Лабораторная работа Тест")
        document.add_paragraph("1. Написать программу.")
        document.add_paragraph(
            "Клиент-серверная архитектура — это структура приложений, в которой "
            "клиенты запрашивают ресурсы у сервера, а сервер отвечает на эти "
            "запросы."
        )

        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Поле"
        table.cell(0, 1).text = "Тип"
        table.cell(1, 0).text = "name"
        table.cell(1, 1).text = "String"

        for line in (
            "import java.io.IOException;",
            "public class Hello {",
            '  public static void main(String[] args) {',
            '    System.out.println("hi");',
            "  }",
            "}",
        ):
            paragraph = document.add_paragraph()
            run = paragraph.add_run(line)
            run.font.name = "Consolas"

        document.add_paragraph("Снимок:")
        document.add_picture(str(picture))
        document.add_page_break()
        document.add_picture(str(picture))

        path = self.root / "assignment.docx"
        document.save(path)

        return path

    def test_docx_gives_text_tasks_listings_and_pictures(self):
        assignment = read_assignment(self.make_docx(), self.job)

        self.assertEqual(assignment["title"], ["Лабораторная работа Тест"])

        text = assignment["text"]

        self.assertLess(
            text.index("Клиент-серверная архитектура"),
            text.index("Поле | Тип"),
        )
        self.assertLess(
            text.index("Поле | Тип"),
            text.index("public class Hello"),
        )
        self.assertEqual(assignment["tasks"], ["1. Написать программу."])
        self.assertTrue(assignment["theory"])
        self.assertIn("Клиент-серверная архитектура", assignment["theory"][0])

        self.assertEqual(
            [item["class"] for item in assignment["listings"]],
            ["Hello"],
        )
        code = assignment["listings"][0]["code"]

        self.assertIn("public class Hello {", code)
        self.assertIn('System.out.println("hi");', code)
        self.assertNotIn("\n\n", code.strip())

        self.assertEqual(
            [image["page"] for image in assignment["images"]],
            [1, 2],
        )

        first = Path(assignment["images"][0]["path"])

        self.assertTrue(first.is_file())
        self.assertTrue(first.read_bytes().startswith(b"\x89PNG"))

    def test_ocr_does_not_replace_a_listing_from_the_text(self):
        picture = self.root / "code.png"
        Image.new("RGB", (400, 200), "white").save(picture)

        document = Document()
        document.add_paragraph("Лабораторная работа Тест")
        document.add_paragraph("1. Написать программу.")

        for line in (
            "public class Hello {",
            "  public static void main(String[] args) {",
            '    System.out.println("from text");',
            "  }",
            "}",
        ):
            document.add_paragraph(line)

        document.add_picture(str(picture))
        path = self.root / "with-picture.docx"
        document.save(path)

        from_image = (
            'public class Hello {\n'
            '  public static void main(String[] args) {\n'
            '    System.out.println("from ocr");\n'
            "  }\n"
            "}\n"
        )

        with patch(
            "agent.report_pipeline.ocr.recognize",
            return_value=from_image,
        ):
            assignment = read_assignment(path, self.job)

        self.assertEqual(
            [item["class"] for item in assignment["listings"]],
            ["Hello"],
        )
        self.assertIn("from text", assignment["listings"][0]["code"])
        self.assertNotIn("ocr", assignment["listings"][0])


class OcrListingTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"

    def tearDown(self):
        self._temp.cleanup()

    def make_docx(self) -> Path:
        picture = self.root / "code.png"
        Image.new("RGB", (400, 200), "white").save(picture)

        document = Document()
        document.add_paragraph("Лабораторная работа Тест")
        document.add_paragraph("1. Написать программу.")
        document.add_paragraph(
            "Клиент-серверная архитектура — это структура приложений, в которой "
            "клиенты запрашивают ресурсы у сервера, а сервер отвечает на эти "
            "запросы."
        )
        document.add_picture(str(picture))

        path = self.root / "assignment.docx"
        document.save(path)

        return path

    def test_a_code_picture_becomes_a_listing(self):
        code = (
            "public class Shot {\n"
            "    public static void main(String[] args) {\n"
            '        System.out.println("shot");\n'
            "    }\n"
            "}\n"
        )

        with patch(
            "agent.report_pipeline.ocr.recognize",
            return_value=code,
        ):
            assignment = read_assignment(self.make_docx(), self.job)

        self.assertEqual(
            [item["class"] for item in assignment["listings"]],
            ["Shot"],
        )

        listing = assignment["listings"][0]
        source = listing["ocr"]

        self.assertEqual(source["page"], 1)
        self.assertTrue(Path(source["path"]).is_file())

        raw = self.job / "evidence" / "ocr" / (
            Path(source["path"]).stem + ".txt"
        )

        self.assertTrue(raw.is_file())
        self.assertEqual(raw.read_text(encoding="utf-8"), code)

        source_path = self.root / "work" / "Shot.java"
        source_path.parent.mkdir(parents=True, exist_ok=True)
        source_path.write_text(code, encoding="utf-8")

        spec = compose(
            assignment,
            {
                "files": [{"class": "Shot", "path": str(source_path)}],
                "compile": {
                    "command": "javac Shot.java",
                    "exit_code": 0,
                    "log_path": "",
                },
                "console": {},
                "runs": [],
            },
        )
        blocks = spec["sections"][3]["blocks"]

        self.assertIn("распознан", blocks[0]["text"])
        self.assertIn("страница 1", blocks[0]["text"])
        self.assertEqual(blocks[1]["type"], "code")

        result = build_and_check(spec, self.root / "output" / "report.docx")

        self.assertTrue(result["checked"], result["failures"])

    def test_a_broken_ocr_fragment_is_not_a_listing(self):
        broken = (
            "public class Shot {\n"
            "    public static void main(String[] args) {\n"
            '        System.out.println("shot");\n'
        )

        with patch(
            "agent.report_pipeline.ocr.recognize",
            return_value=broken,
        ):
            assignment = read_assignment(self.make_docx(), self.job)

        self.assertEqual(assignment["listings"], [])

    def test_missing_ocr_is_reported(self):
        with patch(
            "agent.report_pipeline.ocr.recognize",
            side_effect=ocr.OcrUnavailable("install OCR"),
        ):
            assignment = read_assignment(self.make_docx(), self.job)

        self.assertEqual(assignment["listings"], [])
        self.assertEqual(assignment["ocr_errors"], ["install OCR"])


if __name__ == "__main__":
    unittest.main()
