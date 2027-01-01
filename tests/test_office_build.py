"""Tests for the Word/Excel builders, their checks and the desk routing."""

from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image

from agent import auto_check, desk_agent, office_build
from tests.test_auto_check import FakeBridge, FakeVisionLLM, write_job

DOCX_NAME = "Лаб11.docx"
XLSX_NAME = "Лаб13.xlsx"

DOCX_VALUES = [
    "заполнить: Фамилия студента, № группы",
    "шрифт: Times New Roman",
    "размер: 12",
    "межстрочный интервал: 1.5",
    "поле слева: 3 см",
    "поле сверху: 2 см",
    "титул: МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
    "разрыв страницы",
    "заголовок 1: СОДЕРЖАНИЕ",
    "оглавление: да",
    "разрыв страницы",
    "заголовок 1: ВВЕДЕНИЕ",
    "абзац: Текст введения.",
    "жирный: Важная строка",
    "курсив: Курсивная строка",
    "выравнивание: по центру",
    "заголовок 1: Часть 1",
    "заголовок 2: Название 1 пункта",
    "список 1: Наименование организации",
    "список 1: Адрес",
    "список 2: Финансы",
    "список 3: Материальные затраты",
    "маркированный список: По основным средствам; По нематериальным активам",
    "таблица: Заголовок 1;Заголовок 2 | Ячейка 1;Ячейка 2",
    "колонтитул: Ф.И.О. студента, № группы",
    "номера страниц: да",
    "номер на титуле: нет",
    "ориентация: альбомная",
    "рисунок: pic.png",
    "подпись: Рисунок 1 - Иллюстрация",
    "ориентация: книжная",
    "заголовок 1: ЗАКЛЮЧЕНИЕ",
    "заголовок 1: ЛИТЕРАТУРА",
    "источник: Иванов И.И. Книга. 2020",
    "Простой текст без директивы",
    DOCX_NAME,
]

XLSX_VALUES = [
    "заполнить: Фамилия студента, № группы",
    "лист: Типы данных",
    "ячейка A1: Текст",
    "число B2: 15",
    "формула B5: =СУММ(B2:B4)",
    "формат B2: денежный",
    "ширина A: 20",
    "ширина B:C: 12",
    "объединить A3:C3",
    "границы A1:C4",
    "полужирный A1:C1",
    "курсив D1",
    "размер A1:C1: 14",
    "шрифт A1: Arial",
    "цвет шрифта D1: #FF0000",
    "перенос слов A1:C1",
    "выравнивание A1:C1: по центру",
    "заливка A1:C1: #FFFFCC",
    "верхний колонтитул: Иванов",
    "нижний колонтитул: дата",
    "лист: Зарплата",
    "ячейка A1: Оклад",
    "число B2: 35000",
    "число B3: 28000",
    "формула B4: =СУММ(B2:B3)",
    "лист: Графики",
    "ячейка A1: Филиал",
    "ячейка B1: Выручка",
    "ячейка A2: Центральный",
    "число B2: 25000",
    "ячейка A3: Октябрьский",
    "число B3: 33000",
    "диаграмма: гистограмма; данные B2:B3; категории A2:A3; заголовок Выручка филиалов",
    "диаграмма: круговая; данные B2:B3; заголовок Доли",
    XLSX_NAME,
]


def docx_plan(name: str = DOCX_NAME, values: list[str] | None = None) -> dict:
    return {
        "title": "Создание большого документа",
        "deliverable": "docx_report",
        "tasks": ["Создайте документ Word."],
        "output_files": [name],
        "check_criteria": [
            "Документ должен содержать автоматическое оглавление",
            "Верхний колонтитул с текстом «Ф.И.О. студента, № группы»",
            "Оформление должно быть аккуратным",
        ],
        "steps": [
            {
                "step": 1,
                "action": f"Создание документа {name}",
                "details": "Титульный лист, разделы, список, рисунок.",
                "values": list(DOCX_VALUES if values is None else values),
                "needs_person": False,
            }
        ],
    }


def xlsx_plan(name: str = XLSX_NAME, values: list[str] | None = None) -> dict:
    return {
        "title": "Таблицы в Excel",
        "deliverable": "xlsx_workbook",
        "tasks": ["Создайте книгу Excel."],
        "output_files": [name],
        "check_criteria": [
            "Наличие четырех листов: Типы данных, Автозаполнение, Зарплата, Графики",
            "Наличие формул и расчетов",
            "Наличие диаграмм",
        ],
        "steps": [
            {
                "step": 1,
                "action": f"Создание книги {name}",
                "details": "Листы, ячейки, формулы, диаграммы.",
                "values": list(XLSX_VALUES if values is None else values),
                "needs_person": False,
            }
        ],
    }


def write_office_job(job: Path, plan: dict) -> Path:
    job = write_job(job, plan)

    if office_build.is_docx(plan["output_files"][0]):
        (job / "inputs").mkdir(exist_ok=True)
        Image.new("RGB", (80, 60), (200, 30, 30)).save(job / "inputs" / "pic.png")

    return job


class DirectiveParserTests(unittest.TestCase):
    def test_docx_directives(self) -> None:
        cases = {
            "заголовок 2: Название 1 пункта": {"op": "heading", "level": 2, "text": "Название 1 пункта"},
            "титул: Барнаул 2022": {"op": "title_line", "text": "Барнаул 2022"},
            "шрифт: Times New Roman": {"op": "font", "name": "Times New Roman"},
            "размер: 14": {"op": "size", "pt": 14.0},
            "поле слева: 3 см": {"op": "margin", "side": "left", "cm": 3.0},
            "ориентация: альбомная": {"op": "orientation", "value": "landscape"},
            "оглавление: да": {"op": "toc"},
            "номера страниц: да": {"op": "page_numbers"},
            "номер на титуле: нет": {"op": "first_page_diff"},
            "колонтитул: Ф.И.О. студента, № группы": {"op": "header", "text": "Ф.И.О. студента, № группы"},
            "список 2: Финансы; Производство": {"op": "list", "level": 2, "items": ["Финансы", "Производство"]},
            "таблица: A;B | C;D": {"op": "table", "rows": [["A", "B"], ["C", "D"]]},
            "рисунок: image.png": {"op": "image", "path": "image.png"},
            "заполнить: Фамилия студента, № группы": {"op": "needs_fill", "text": "Фамилия студента, № группы"},
        }

        for value, expected in cases.items():
            with self.subTest(value=value):
                self.assertEqual(office_build.parse_docx_value(value), expected)

        self.assertIsNone(office_build.parse_docx_value("Просто текст"))
        self.assertEqual(office_build.parse_docx_value("разрыв страницы"), {"op": "page_break"})

    def test_xlsx_directives(self) -> None:
        cases = {
            "лист: Типы данных": {"op": "sheet", "name": "Типы данных"},
            "ячейка A1: Текст": {"op": "cell", "address": "A1", "text": "Текст"},
            "ячейка a1: Текст": {"op": "cell", "address": "A1", "text": "Текст"},
            "число B2: 15": {"op": "number", "address": "B2", "value": 15},
            "формула B5: =СУММ(B2:B4)": {"op": "formula", "address": "B5", "formula": "=СУММ(B2:B4)"},
            "формат B2: денежный": {"op": "format", "range": "B2", "code": "#,##0.00"},
            "ширина A:C: 12": {"op": "width", "first": "A", "last": "C", "value": 12.0},
            "объединить A3:C3": {"op": "merge", "range": "A3:C3"},
            "границы A1:C4": {"op": "border", "range": "A1:C4"},
            "полужирный A1:C1": {"op": "bold", "range": "A1:C1"},
            "размер A1:C1: 14": {"op": "font_size", "range": "A1:C1", "pt": 14.0},
            "шрифт A1: Arial": {"op": "font_name", "range": "A1", "name": "Arial"},
            "заливка A1:C1: #FFFFCC": {"op": "fill", "range": "A1:C1", "colour": "FFFFCC"},
            "выравнивание A1:C1: по центру": {"op": "align", "range": "A1:C1", "align": "center", "valign": None},
        }

        for value, expected in cases.items():
            with self.subTest(value=value):
                self.assertEqual(office_build.parse_xlsx_value(value), expected)

        chart = office_build.parse_xlsx_value(
            "диаграмма: гистограмма; данные B2:B6; категории A2:A6; заголовок Выручка"
        )
        self.assertEqual(
            chart,
            {
                "op": "chart",
                "chart": "bar",
                "data": "B2:B6",
                "categories": "A2:A6",
                "title": "Выручка",
            },
        )
        self.assertEqual(
            office_build.parse_xlsx_value("вставить столбец: перед B"),
            {"op": "insert_cols", "col": "B"},
        )
        self.assertEqual(
            office_build.parse_xlsx_value("вставить строку: перед 5"),
            {"op": "insert_rows", "row": 5},
        )
        self.assertEqual(
            office_build.parse_xlsx_value("вставить столбец перед A"),
            {"op": "insert_cols", "col": "A"},
        )
        self.assertIsNone(office_build.parse_xlsx_value("вставить столбец: перед 5"))
        self.assertIsNone(office_build.parse_xlsx_value("вставить столбец"))
        self.assertIsNone(office_build.parse_xlsx_value("ячейקה C4: Аванс"))
        self.assertIsNone(office_build.parse_xlsx_value("просто текст"))
        self.assertEqual(
            office_build.shift_formula("=B5+B5*$B$1/100", col_at=2),
            "=C5+C5*$C$1/100",
        )
        self.assertEqual(
            office_build.shift_formula("=СУММ(B2:B4)", row_at=2),
            "=СУММ(B3:B5)",
        )
        self.assertEqual(
            office_build.shift_formula("=B5*0.4", col_at=3),
            "=B5*0.4",
        )
        self.assertEqual(
            office_build.shift_formula("=LOG10(B2)+A1", col_at=2),
            "=LOG10(C2)+A1",
        )


class DocxBuilderTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def test_docx_builder_writes_every_directive(self) -> None:
        inputs = self.root / "inputs"
        inputs.mkdir()
        Image.new("RGB", (80, 60), (200, 30, 30)).save(inputs / "pic.png")
        job = write_office_job(self.root / "doc", docx_plan())

        result = office_build.build_job(job)

        self.assertEqual(result["route"], "python_builder")
        self.assertEqual(result["files"], [DOCX_NAME])
        self.assertEqual(result["built_steps"], [1])
        # Personal placeholders become blank lines and blank-field records.
        self.assertEqual(result["needs_fill"], [])
        self.assertEqual(result["blank_fields"], ["ФИО", "группа"])
        places = {
            (item["field"], item["where"])
            for item in result["blank_fields_where"]
        }
        self.assertIn(("ФИО", "страница 1 (титульный лист)"), places)
        self.assertIn(("группа", "страница 1 (титульный лист)"), places)
        self.assertIn(("ФИО", "верхний колонтитул"), places)
        self.assertIn(("группа", "верхний колонтитул"), places)
        self.assertTrue(
            all(item["file"] == DOCX_NAME for item in result["blank_fields_where"])
        )
        entry = result["steps"][0]
        self.assertEqual(entry["status"], "built")
        self.assertEqual(entry["notes"], [])
        self.assertEqual(
            [item["reason"] for item in entry["skipped"]], ["output file name"]
        )
        self.assertTrue((job / "build.json").is_file())

        doc = Document(str(job / "output" / DOCX_NAME))
        texts = [paragraph.text for paragraph in doc.paragraphs]
        styles = {p.text: p.style.name for p in doc.paragraphs}

        self.assertEqual(styles["СОДЕРЖАНИЕ"], "Heading 1")
        self.assertEqual(styles["Название 1 пункта"], "Heading 2")
        self.assertEqual(styles["ВВЕДЕНИЕ"], "Heading 1")
        self.assertEqual(styles["ЗАКЛЮЧЕНИЕ"], "Heading 1")
        self.assertIn("Текст введения.", texts)
        self.assertIn("Важная строка", texts)
        self.assertIn("Курсивная строка", texts)
        self.assertIn("Простой текст без директивы", texts)
        self.assertIn("Источник".replace("Источник", "Иванов И.И. Книга. 2020"), texts)
        self.assertIn("Рисунок 1 - Иллюстрация", texts)
        self.assertEqual(doc.styles["Normal"].font.name, "Times New Roman")
        self.assertEqual(doc.styles["Normal"].font.size.pt, 12)

        bold = next(p for p in doc.paragraphs if p.text == "Важная строка")
        self.assertTrue(bold.runs[0].bold)
        italic = next(p for p in doc.paragraphs if p.text == "Курсивная строка")
        self.assertTrue(italic.runs[0].italic)
        aligned = next(p for p in doc.paragraphs if p.text == "Курсивная строка")
        self.assertEqual(str(aligned.alignment).split()[0], "CENTER")

        list_styles = {
            p.text: p.style.name
            for p in doc.paragraphs
            if p.style.name.lower().startswith("list")
        }
        self.assertEqual(list_styles["Наименование организации"], "List Number")
        self.assertEqual(list_styles["Финансы"], "List Number 2")
        self.assertEqual(list_styles["Материальные затраты"], "List Number 3")
        self.assertEqual(list_styles["По основным средствам"], "List Bullet")

        self.assertEqual(len(doc.tables), 1)
        table = doc.tables[0]
        self.assertEqual(len(table.rows), 2)
        self.assertEqual(len(table.columns), 2)
        self.assertEqual(table.cell(1, 1).text, "Ячейка 2")

        sections = doc.sections
        self.assertGreaterEqual(len(sections), 3)
        self.assertAlmostEqual(sections[0].left_margin.cm, 3.0, places=1)
        self.assertAlmostEqual(sections[0].top_margin.cm, 2.0, places=1)
        self.assertTrue(sections[0].different_first_page_header_footer)
        # The header stays blank for the student; no placeholder words anywhere.
        self.assertEqual(sections[0].header.paragraphs[0].text, "")
        body_text = " ".join(texts) + " " + " ".join(
            paragraph.text
            for section in sections
            for paragraph in section.header.paragraphs
        )
        for word in ("Фамилия студента", "№ группы", "Ф.И.О.", "И. О. Фамилия"):
            self.assertNotIn(word, body_text)
        self.assertEqual(
            str(sections[0].orientation).split(".")[-1].split(" ")[0], "PORTRAIT"
        )
        self.assertEqual(
            str(sections[1].orientation).split(".")[-1].split(" ")[0], "LANDSCAPE"
        )
        self.assertEqual(
            str(sections[-1].orientation).split(".")[-1].split(" ")[0], "PORTRAIT"
        )

        xml = doc.element.body.xml
        self.assertIn("TOC", xml)
        self.assertIn('w:type="page"', xml)
        self.assertIn("PAGE", sections[0].footer._element.xml)
        self.assertEqual(len(doc.inline_shapes), 1)

    def test_missing_picture_is_a_note_not_silent(self) -> None:
        job = write_job(self.root / "nopic", docx_plan())
        values = ["заголовок 1: Введение", "рисунок: image.png"]

        result = office_build.build_job(job, docx_plan(values=values))

        entry = result["steps"][0]
        self.assertEqual(entry["status"], "failed")
        self.assertTrue(any("рисунок не найден" in note for note in entry["notes"]))
        self.assertEqual(entry["skipped"][0]["value"], "рисунок: image.png")
        self.assertEqual(entry["rejected"][0]["value"], "рисунок: image.png")
        self.assertIn("rejected values", entry["error"])
        self.assertIn("input", entry["rejected"][0]["reason"])
        self.assertEqual(entry["applied"], 1)
        self.assertEqual(result["built_steps"], [])
        self.assertTrue((job / "output" / DOCX_NAME).is_file())

    def test_picture_outside_inputs_is_refused(self) -> None:
        job = write_office_job(self.root / "outside", docx_plan())
        outside = self.root / "outside" / "output" / "pic.png"
        Image.new("RGB", (40, 30), (0, 0, 0)).save(outside)
        values = [
            "заголовок 1: Введение",
            r"рисунок: ..\output\pic.png",
            "рисунок: " + str(outside),
        ]

        result = office_build.build_job(job, docx_plan(values=values))

        entry = result["steps"][0]
        self.assertEqual(entry["applied"], 1)
        self.assertEqual(entry["status"], "failed")
        self.assertEqual(len(entry["rejected"]), 2)
        self.assertTrue(all("нужно только имя файла" in item["reason"] for item in entry["rejected"]))
        doc = Document(str(job / "output" / DOCX_NAME))
        self.assertEqual(len(doc.inline_shapes), 0)

    def test_unknown_word_directive_fails_the_step(self) -> None:
        job = write_job(self.root / "badword", docx_plan())
        values = ["заголовок 1: Введение", "ячейка A1: Текст", "абзац: Цель: изучить»"]

        result = office_build.build_job(job, docx_plan(values=values))

        entry = result["steps"][0]
        self.assertEqual(entry["status"], "failed")
        self.assertEqual(entry["applied"], 2)
        self.assertEqual(
            [item["value"] for item in entry["rejected"]],
            ["ячейка A1: Текст"],
        )
        self.assertEqual(entry["rejected"][0]["reason"], "unknown Word directive")
        self.assertIn("ячейка A1", result["steps"][0]["error"])

    def test_picture_from_the_input_folder_with_plain_name(self) -> None:
        job = write_job(self.root / "realpic", docx_plan())
        (job / "input").mkdir()
        Image.new("RGB", (60, 40), (0, 0, 255)).save(job / "input" / "picture_1.png")
        values = ["заголовок 1: Введение", "рисунок: picture_1.png"]

        result = office_build.build_job(job, docx_plan(values=values))

        self.assertEqual(result["steps"][0]["status"], "built")
        doc = Document(str(job / "output" / DOCX_NAME))
        self.assertEqual(len(doc.inline_shapes), 1)

    def test_plain_title_page_step_without_file_name_is_built(self) -> None:
        job = write_job(self.root / "titlepage", docx_plan())
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"] = [
            plan["steps"][0],
            {
                "step": 2,
                "action": "Оформление титульного листа",
                "details": "Текст по образцу со страницы 4.",
                "values": ["МИНИСТЕРСТВО НАУКИ", "Барнаул 2022"],
                "needs_person": False,
            },
        ]

        result = office_build.build_job(job, plan)

        self.assertEqual([entry["status"] for entry in result["steps"]], ["built", "built"])
        doc = Document(str(job / "output" / DOCX_NAME))
        self.assertIn("Барнаул 2022", [paragraph.text for paragraph in doc.paragraphs])

    def test_needs_person_step_is_skipped_and_reported(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": f"Добавить список литературы в {DOCX_NAME}",
                "details": "Рисунок не прочитан.",
                "values": ["абзац: Источник 1"],
                "needs_person": True,
            }
        )
        job = write_job(self.root / "person", plan)

        result = office_build.build_job(job, plan)

        self.assertEqual(result["steps"][1]["status"], "skipped")
        self.assertEqual(result["steps"][1]["reason"], "needs_person")
        self.assertEqual(result["built_steps"], [1])

    def test_step_without_file_name_uses_the_single_office_output(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"][0]["action"] = "Подготовка документа"
        plan["steps"][0]["details"] = "Собрать документ по методичке"

        self.assertEqual(
            office_build.step_target(plan["steps"][0], [DOCX_NAME], "docx_report"),
            DOCX_NAME,
        )
        self.assertEqual(
            office_build.step_target(plan["steps"][0], ["other.docx", DOCX_NAME], "docx_report"),
            None,
        )


class XlsxBuilderTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def test_xlsx_builder_writes_every_directive(self) -> None:
        job = write_job(self.root / "book", xlsx_plan())

        result = office_build.build_job(job)

        self.assertEqual(result["files"], [XLSX_NAME])
        entry = result["steps"][0]
        self.assertEqual(entry["status"], "built")
        self.assertEqual(entry["applied"], len(XLSX_VALUES) - 1)
        self.assertEqual(
            [item["value"] for item in entry["skipped"]],
            [XLSX_NAME],
        )
        self.assertEqual(entry["skipped"][0]["reason"], "output file name")
        self.assertEqual(result["needs_fill"], [])
        self.assertEqual(result["blank_fields"], ["ФИО", "группа"])
        places = {(item["field"], item["where"]) for item in result["blank_fields_where"]}
        self.assertIn(("ФИО", "книга Excel (место не указано)"), places)
        self.assertIn(("группа", "книга Excel (место не указано)"), places)

        workbook = load_workbook(str(job / "output" / XLSX_NAME))
        self.assertEqual(
            [ws.title for ws in workbook.worksheets],
            ["Типы данных", "Зарплата", "Графики"],
        )
        self.assertEqual(
            [ws.title for ws in workbook.chartsheets],
            ["Диаграмма 1", "Диаграмма 2"],
        )
        sheet = workbook["Типы данных"]
        self.assertEqual(sheet["A1"].value, "Текст")
        self.assertEqual(sheet["B2"].value, 15)
        self.assertEqual(sheet["B5"].value, "=СУММ(B2:B4)")
        self.assertEqual(sheet["B2"].number_format, "#,##0.00")
        self.assertAlmostEqual(sheet.column_dimensions["A"].width, 20.0, places=1)
        self.assertAlmostEqual(sheet.column_dimensions["B"].width, 12.0, places=1)
        self.assertAlmostEqual(sheet.column_dimensions["C"].width, 12.0, places=1)
        self.assertIn("A3:C3", [str(item) for item in sheet.merged_cells.ranges])
        self.assertTrue(sheet["A1"].font.bold)
        self.assertEqual(sheet["A1"].font.name, "Arial")
        self.assertEqual(sheet["A1"].font.size, 14)
        self.assertTrue(sheet["A1"].alignment.wrap_text)
        self.assertEqual(sheet["A1"].alignment.horizontal, "center")
        self.assertTrue(sheet["A1"].border.left.style)
        self.assertEqual(sheet["A1"].fill.start_color.rgb[-6:], "FFFFCC")
        self.assertTrue(sheet["D1"].font.italic)
        self.assertEqual(sheet["D1"].font.color.rgb[-6:], "FF0000")
        self.assertIn("Иванов", sheet.oddHeader.center.text)
        self.assertEqual(sheet.oddFooter.center.text, "&D")

        salary = workbook["Зарплата"]
        self.assertEqual(salary["B4"].value, "=СУММ(B2:B3)")

        charts = []
        for chartsheet in workbook.chartsheets:
            for chart in chartsheet._charts:
                charts.append(type(chart).__name__)
        self.assertEqual(charts, ["BarChart", "PieChart"])

    def test_rebuild_does_not_duplicate_document_content(self) -> None:
        job = write_office_job(self.root / "rebuild", docx_plan())

        office_build.build_job(job, docx_plan())
        first = Document(str(job / "output" / DOCX_NAME))
        office_build.build_job(job, docx_plan())
        second = Document(str(job / "output" / DOCX_NAME))

        self.assertEqual(
            [item.text for item in second.paragraphs],
            [item.text for item in first.paragraphs],
        )
        self.assertEqual(len(second.sections), len(first.sections))
        self.assertGreater(len(first.inline_shapes), 0)
        self.assertEqual(len(second.inline_shapes), len(first.inline_shapes))
        self.assertEqual(len(second.tables), len(first.tables))
        headings = [
            item.text
            for item in first.paragraphs
            if item.style.name.startswith("Heading")
        ]
        self.assertGreater(len(headings), 0)
        self.assertEqual(
            len(headings),
            len(
                [
                    item
                    for item in second.paragraphs
                    if item.style.name.startswith("Heading")
                ]
            ),
        )

    def test_rebuild_does_not_duplicate_workbook_sheets(self) -> None:
        plan = xlsx_plan()
        job = write_office_job(self.root / "rebuildx", plan)

        office_build.build_job(job, plan)
        first = load_workbook(job / "output" / XLSX_NAME)
        first_names = first.sheetnames
        first_charts = len(first.chartsheets)
        office_build.build_job(job, plan)
        second = load_workbook(job / "output" / XLSX_NAME)

        self.assertEqual(second.sheetnames, first_names)
        self.assertEqual(second.sheetnames.count("Зарплата"), 1)
        self.assertEqual(len(second.chartsheets), first_charts)
        self.assertGreater(first_charts, 0)

    def test_building_the_same_job_twice_keeps_every_sheet(self) -> None:
        job = write_office_job(self.root / "twice", xlsx_plan())

        office_build.build_job(job, xlsx_plan())
        result = office_build.build_job(job, xlsx_plan())

        self.assertEqual(result["files"], [XLSX_NAME])
        workbook = load_workbook(str(job / "output" / XLSX_NAME))
        self.assertEqual(
            [ws.title for ws in workbook.worksheets],
            ["Типы данных", "Зарплата", "Графики"],
        )
        self.assertEqual(workbook["Типы данных"]["A1"].value, "Текст")
        self.assertEqual(workbook["Зарплата"]["B4"].value, "=СУММ(B2:B3)")

    def test_typo_directive_is_recorded_not_silent(self) -> None:
        job = write_job(self.root / "typo", xlsx_plan())
        values = ["лист: Л", "ячейка A1: Оклад", "ячейקה C4: Аванс"]

        result = office_build.build_job(job, xlsx_plan(values=values))

        entry = result["steps"][0]
        self.assertEqual(entry["applied"], 2)
        self.assertEqual(entry["status"], "failed")
        self.assertEqual(
            [item["value"] for item in entry["rejected"]], ["ячейקה C4: Аванс"]
        )
        self.assertEqual(entry["rejected"][0]["reason"], "unknown Excel directive")
        self.assertIn("ячейקה C4", entry["error"])
        self.assertEqual(result["built_steps"], [])

    def test_plain_xlsx_value_fails_the_step(self) -> None:
        job = write_job(self.root / "plain", xlsx_plan())
        values = ["лист: Л", "ячейка A1: Оклад", "просто текст"]

        result = office_build.build_job(job, xlsx_plan(values=values))

        entry = result["steps"][0]
        self.assertEqual(entry["status"], "failed")
        self.assertEqual(entry["rejected"][0]["reason"], "not an Excel directive")
        self.assertIn("rejected values", entry["error"])

    def test_insert_column_and_row_shift_old_data_and_formulas(self) -> None:
        plan = xlsx_plan()
        plan["steps"] = [
            {
                "step": 1,
                "action": f"Создание книги {XLSX_NAME}",
                "details": "Данные",
                "values": [
                    "лист: Зарплата",
                    "ячейка A1: Фамилия",
                    "число B1: 15",
                    "ячейка A2: Антонов",
                    "число B2: 35000",
                    "формула C2: =B2*0.4",
                    "ширина A: 20",
                    "объединить A4:B4",
                ],
                "needs_person": False,
            },
            {
                "step": 2,
                "action": f"Вставка столбца и строки в {XLSX_NAME}",
                "details": "Новый столбец и строка",
                "values": [
                    "лист: Зарплата",
                    "вставить столбец: перед A",
                    "вставить строку: перед 2",
                    "ячейка A1: Номер п/п",
                    "число A2: 1",
                ],
                "needs_person": False,
            },
        ]
        plan["check_criteria"] = ["Наличие формул и расчетов"]
        job = write_job(self.root / "insert", plan)

        result = office_build.build_job(job, plan)

        self.assertEqual([e["status"] for e in result["steps"]], ["built", "built"])
        sheet = load_workbook(str(job / "output" / XLSX_NAME))["Зарплата"]
        self.assertEqual(sheet["A1"].value, "Номер п/п")
        self.assertEqual(sheet["A2"].value, 1)
        self.assertEqual(sheet["B1"].value, "Фамилия")
        self.assertEqual(sheet["C1"].value, 15)
        self.assertEqual(sheet["B3"].value, "Антонов")
        self.assertEqual(sheet["C3"].value, 35000)
        self.assertEqual(sheet["D3"].value, "=C3*0.4")
        self.assertAlmostEqual(sheet.column_dimensions["B"].width, 20.0, places=1)
        self.assertIn("B5:C5", [str(item) for item in sheet.merged_cells.ranges])


class OfficeCheckTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def build_and_check(self, name: str, plan: dict) -> tuple[Path, dict]:
        job = write_office_job(self.root / name, plan)
        office_build.build_job(job, plan)
        auto_check.generate_check(job)
        return job, auto_check.run_check(job)

    def test_docx_check_passes_and_reports_uncheckable_criterion(self) -> None:
        job, result = self.build_and_check("doc", docx_plan())

        self.assertEqual(result["status"], "pass", result["failures"])
        self.assertEqual(result["failed"], 0)
        self.assertEqual(result["not_checked"], 1)
        self.assertEqual(
            result["not_checked_items"], ["Оформление должно быть аккуратным"]
        )
        script = (job / "check_generated.py").read_text(encoding="utf-8")
        self.assertIn("heading 1 «ВВЕДЕНИЕ» present", script)
        self.assertIn("field TOC present", script)
        self.assertIn("field PAGE present", script)
        self.assertIn("page orientation landscape", script)
        self.assertIn("list level 3 has «Материальные затраты»", script)
        self.assertIn("table 2x2 present", script)
        self.assertIn("header is blank (no personal placeholders)", script)
        self.assertIn(
            "no personal placeholders (Фамилия студента, № группы, Ф.И.О.) in the file ",
            script,
        )
        self.assertIn("picture present", script)
        self.assertIn("font Times New Roman used", script)
        self.assertIn("font size 12.0 pt used", script)
        self.assertIn("left margin 3.0 cm", script)

    def test_docx_faults_are_caught(self) -> None:
        job, result = self.build_and_check("docfault", docx_plan())
        self.assertEqual(result["status"], "pass")

        path = job / "output" / DOCX_NAME

        def save_with_change(change) -> dict:
            doc = Document(str(path))
            change(doc)
            doc.save(str(path))
            return auto_check.run_check(job)

        def remove_heading(doc) -> None:
            for paragraph in doc.paragraphs:
                if paragraph.text == "ВВЕДЕНИЕ":
                    paragraph.style = doc.styles["Normal"]

        failed = save_with_change(remove_heading)
        self.assertEqual(failed["status"], "fail")
        self.assertTrue(
            any("heading 1 «ВВЕДЕНИЕ»" in item for item in failed["failures"]),
            failed["failures"],
        )

        def remove_toc(doc) -> None:
            for paragraph in doc.paragraphs:
                for run in list(paragraph.runs):
                    if "TOC" in run._r.xml:
                        run._r.getparent().remove(run._r)

        failed = save_with_change(remove_toc)
        self.assertTrue(
            any("field TOC" in item for item in failed["failures"]), failed["failures"]
        )

        def put_placeholder_in_header(doc) -> None:
            doc.sections[0].header.paragraphs[0].text = "Фамилия студента"

        failed = save_with_change(put_placeholder_in_header)
        self.assertTrue(
            any("personal placeholder left" in item for item in failed["failures"]),
            failed["failures"],
        )
        self.assertTrue(
            any("header is blank" in item for item in failed["failures"]),
            failed["failures"],
        )

        def put_placeholder_in_paragraph(doc) -> None:
            doc.add_paragraph("Выполнил студент Фамилия студента, № группы")

        failed = save_with_change(put_placeholder_in_paragraph)
        self.assertTrue(
            any("personal placeholder left" in item for item in failed["failures"]),
            failed["failures"],
        )

        def change_font(doc) -> None:
            for style_name in ("Normal", "Heading 1", "Heading 2", "Heading 3"):
                doc.styles[style_name].font.name = "Arial"

            paragraphs = list(doc.paragraphs)

            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        paragraphs.extend(cell.paragraphs)

            for paragraph in paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Arial"

        failed = save_with_change(change_font)
        self.assertTrue(
            any("font Times New Roman used" in item for item in failed["failures"]),
            failed["failures"],
        )

    def test_xlsx_check_passes_and_reports_criteria(self) -> None:
        job, result = self.build_and_check("book", xlsx_plan())

        self.assertEqual(result["status"], "pass", result["failures"])
        self.assertEqual(result["not_checked"], 0)
        script = (job / "check_generated.py").read_text(encoding="utf-8")
        self.assertIn("sheet «Зарплата» present", script)
        self.assertIn("cell Типы данных!A1 = «Текст»", script)
        self.assertIn("cell Типы данных!B2 = 15", script)
        self.assertIn("cell Типы данных!B5 formula =СУММ(B2:B4)", script)
        self.assertIn("number format #,##0.00", script)
        self.assertIn("merged", script)
        self.assertIn("has borders", script)
        self.assertIn("bold", script)
        self.assertIn("chart bar «Выручка филиалов» present", script)
        self.assertIn("chart pie", script)
        self.assertIn("footer has «дата»", script)

    def test_xlsx_faults_are_caught(self) -> None:
        job, result = self.build_and_check("bookfault", xlsx_plan())
        self.assertEqual(result["status"], "pass")

        path = job / "output" / XLSX_NAME

        def save_with_change(change) -> dict:
            workbook = load_workbook(str(path))
            change(workbook)
            workbook.save(str(path))
            return auto_check.run_check(job)

        failed = save_with_change(lambda wb: wb["Типы данных"].__setitem__("B5", "=СУММ(B2:B3)"))
        self.assertTrue(
            any("formula =СУММ(B2:B4)" in item for item in failed["failures"]),
            failed["failures"],
        )

        failed = save_with_change(lambda wb: wb.remove(wb["Зарплата"]))
        self.assertTrue(
            any("sheet «Зарплата»" in item for item in failed["failures"]),
            failed["failures"],
        )

        def change_format(wb) -> None:
            wb["Типы данных"]["B2"].number_format = "General"

        failed = save_with_change(change_format)
        self.assertTrue(
            any("number format #,##0.00" in item for item in failed["failures"]),
            failed["failures"],
        )

        def change_number(wb) -> None:
            wb["Типы данных"]["B2"] = 16

        failed = save_with_change(change_number)
        self.assertTrue(
            any("cell Типы данных!B2 = 15" in item for item in failed["failures"]),
            failed["failures"],
        )

        def unmerge(wb) -> None:
            wb["Типы данных"].unmerge_cells("A3:C3")

        failed = save_with_change(unmerge)
        self.assertTrue(
            any("A3:C3 merged" in item for item in failed["failures"]),
            failed["failures"],
        )

        def unstyle(wb) -> None:
            from openpyxl.styles import Font

            wb["Типы данных"]["A1"].font = Font(name="Calibri", size=11)

        failed = save_with_change(unstyle)
        self.assertTrue(
            any("bold" in item for item in failed["failures"]), failed["failures"]
        )

        def remove_charts(wb) -> None:
            for sheet in list(wb.chartsheets):
                wb.remove(sheet)

        failed = save_with_change(remove_charts)
        self.assertTrue(
            any("chart bar" in item for item in failed["failures"]),
            failed["failures"],
        )

    def insert_plan(self, second_values: list[str]) -> dict:
        plan = xlsx_plan()
        plan["check_criteria"] = ["Наличие формул и расчетов"]
        plan["steps"] = [
            {
                "step": 1,
                "action": f"Создание книги {XLSX_NAME}",
                "details": "Данные",
                "values": [
                    "лист: Зарплата",
                    "ячейка A1: Фамилия",
                    "число B1: 15",
                    "ячейка A2: Антонов",
                    "число B2: 35000",
                    "формула C2: =B2*0.4",
                ],
                "needs_person": False,
            },
            {
                "step": 2,
                "action": f"Вставка столбца в {XLSX_NAME}",
                "details": "Новый столбец",
                "values": [
                    "лист: Зарплата",
                    "вставить столбец: перед A",
                    "вставить строку: перед 2",
                    "ячейка A1: Номер п/п",
                    "число A2: 1",
                ]
                + second_values,
                "needs_person": False,
            },
        ]
        return plan

    def test_check_verifies_shifted_old_content(self) -> None:
        job, result = self.build_and_check("shifted", self.insert_plan([]))

        self.assertEqual(result["status"], "pass", result["failures"])
        script = (job / "check_generated.py").read_text(encoding="utf-8")
        self.assertIn("'address': 'B3'", script)
        self.assertIn("'text': 'Антонов'", script)
        self.assertIn("'value': 35000,", script)
        self.assertIn("'formula': '=C3*0.4'", script)

    def test_overwrite_after_insert_is_caught(self) -> None:
        # Writing the header over the shifted surname column loses the surname.
        plan = self.insert_plan(["ячейка B3: Фамилия"])
        _, result = self.build_and_check("overwrite", plan)

        self.assertEqual(result["status"], "fail")
        self.assertTrue(
            any("B3" in item and "Антонов" in item for item in result["failures"]),
            result["failures"],
        )

    def test_literature_criterion_is_not_covered_by_a_person_step(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение", "абзац: Текст введения."])
        plan["check_criteria"] = [
            "Документ должен содержать введение и список литературы",
            "Список литературы содержит не менее пяти источников",
        ]
        plan["steps"].append(
            {
                "step": 2,
                "action": f"Формирование списка литературы в {DOCX_NAME}",
                "details": "Методичка не даёт реальных источников.",
                "values": [
                    "заполнить: список литературы (5 источников)",
                ],
                "needs_person": True,
            }
        )
        _, result = self.build_and_check("nosource", plan)

        self.assertEqual(result["status"], "pass", result["failures"])
        self.assertGreaterEqual(result["not_checked"], 1)
        self.assertTrue(
            any("литературы" in item for item in result["not_checked_items"]),
            result["not_checked_items"],
        )

    def test_real_source_directive_covers_the_literature_criterion(self) -> None:
        plan = docx_plan(
            values=[
                "заголовок 1: Введение",
                "заголовок 1: Литература",
                "источник: Иванов И.И. Большие документы. 2020",
            ]
        )
        plan["check_criteria"] = ["Список литературы содержит не менее пяти источников"]
        _, result = self.build_and_check("source", plan)

        self.assertEqual(result["status"], "pass", result["failures"])
        self.assertEqual(result["not_checked"], 0)
        self.assertTrue(result["criteria"][0]["checked"])

    def test_needs_person_step_values_are_not_demanded_by_the_check(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": f"Добавить литературу в {DOCX_NAME}",
                "details": "Страница не прочитана.",
                "values": ["абзац: Источник 1"],
                "needs_person": True,
            }
        )
        job, result = self.build_and_check("person", plan)

        self.assertEqual(result["status"], "pass", result["failures"])
        self.assertEqual(
            result["needs_person_items"], ["2. Добавить литературу в " + DOCX_NAME]
        )
        script = (job / "check_generated.py").read_text(encoding="utf-8")
        self.assertNotIn("Источник 1", script)


def report_reply(file_name: str) -> str:
    return json.dumps(
        {
            "task_intro": [
                f"Я выполнил лабораторную работу и получил файл {file_name}."
            ],
            "tasks": [f"Создать файл {file_name} по заданию."],
            "theory": [
                "Стили и заголовки задают единое оформление всего документа сразу.",
                "Разделы документа позволяют менять ориентацию отдельной страницы.",
            ],
            "work": [f"Я собрал файл {file_name} по шагам плана и проверил его."],
            "section4_intro": [
                "Я задал стили, заголовки, таблицу и параметры страницы."
            ],
            "conclusions": [
                f"Я получил готовый файл {file_name} и проверил его."
            ],
        },
        ensure_ascii=False,
    )


class ReportFakeLLM:
    """A text model fake: answers report prompts with a grounded reply."""

    def __init__(self, file_name: str, replies=None) -> None:
        self.file_name = file_name
        self.replies = list(replies) if replies is not None else None
        self.calls: list = []
        self.provider = "fake"
        self.model = "fake-text"

    def generate(self, messages, **kwargs) -> str:
        self.calls.append(messages)

        if self.replies is not None:
            index = min(len(self.calls) - 1, len(self.replies) - 1)
            return self.replies[index]

        return report_reply(self.file_name)


class StepRoutingTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def step(self, action: str, details: str, needs_person: bool = False) -> dict:
        return {
            "step": 2,
            "action": action,
            "details": details,
            "values": ["абзац: Текст"],
            "needs_person": needs_person,
        }

    def test_word_drawing_step_goes_to_deskdive(self) -> None:
        # The lab 12 step 2 kept as needs_person before: now DeskDive.
        plan = docx_plan()
        step = self.step(
            "Выполнение задания 1",
            "Применить двухколоночный набор, заливку, объект Word Art, "
            "надписи, рисованные объекты (овал), группировку и обтекание «вокруг рамки».",
        )
        decision = office_build.route_step(step, plan["output_files"], "docx_report")

        self.assertEqual(decision["route"], "deskdive")
        self.assertIn("WordArt", decision["features"])
        self.assertIn("две колонки", decision["features"])
        self.assertIn("нужны средства Word", decision["reason"])
        self.assertIn("WordArt", decision["reason"])

    def test_planner_needs_person_drawing_step_is_routed_to_deskdive(self) -> None:
        files = [DOCX_NAME]

        for details in (
            "Начертить схемы из рисунков 2 и 3 инструментами рисования Word.",
            "Нарисовать блок-схему основных составляющих ПК.",
            "Записать две формулы с помощью редактора формул.",
        ):
            with self.subTest(details=details):
                step = self.step("Выполнение задания", details, needs_person=True)
                decision = office_build.route_step(step, files, "docx_report")
                self.assertEqual(decision["route"], "deskdive")

    def test_literature_step_stays_with_a_person(self) -> None:
        plan = docx_plan()
        step = self.step(
            f"Добавить список литературы в {DOCX_NAME}",
            "Выбрать реальные источники по теме работы.",
            needs_person=True,
        )
        decision = office_build.route_step(step, plan["output_files"], "docx_report")

        self.assertEqual(decision["route"], "person")
        self.assertIn("источник", decision["reason"])
        self.assertIn("решает человек", decision["reason"])

    def test_topic_words_do_not_route_a_plain_builder_step(self) -> None:
        plan = docx_plan()
        step = self.step(
            "Подготовка рабочего окружения",
            "Создать рабочий документ Word по теме графических объектов и формул.",
        )
        decision = office_build.route_step(step, plan["output_files"], "docx_report")

        self.assertEqual(decision["route"], "python_builder")

    def test_excel_formula_step_stays_with_the_builder(self) -> None:
        plan = xlsx_plan()
        step = self.step(
            "Ввод формул",
            "Ввести формулы и построить диаграммы в Excel.",
        )
        decision = office_build.route_step(
            step, plan["output_files"], "xlsx_workbook"
        )

        self.assertEqual(decision["route"], "python_builder")

    def test_build_job_marks_deskdive_and_person_steps_with_plain_reasons(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": "Выполнение задания 1",
                "details": "Вставить объект WordArt и фигуры, две колонки.",
                "values": ["Задание 1"],
                "needs_person": False,
            }
        )
        plan["steps"].append(
            {
                "step": 3,
                "action": f"Добавить список литературы в {DOCX_NAME}",
                "details": "Выбрать реальные источники.",
                "values": [],
                "needs_person": True,
            }
        )
        job = write_job(self.root / "routes", plan)

        result = office_build.build_job(job, plan)
        by_step = {entry["step"]: entry for entry in result["steps"]}

        self.assertEqual(by_step[1]["status"], "built")
        self.assertEqual(by_step[2]["status"], "deskdive")
        self.assertEqual(by_step[2]["route"], "deskdive")
        self.assertEqual(by_step[2]["reason"], "real_app_tools")
        self.assertIn("WordArt", by_step[2]["why"])
        self.assertIsNone(by_step[2].get("applied"))
        self.assertEqual(by_step[3]["status"], "skipped")
        self.assertEqual(by_step[3]["reason"], "needs_person")
        self.assertIn("человек", by_step[3]["why"])
        self.assertEqual(result["deskdive_steps"], [2])
        self.assertIn("2", result["deskdive_reasons"])
        self.assertIn("3", result["person_reasons"])
        self.assertEqual(result["built_steps"], [1])
        # The routed step was not typed by the builder into the file.
        doc = Document(str(job / "output" / DOCX_NAME))
        texts = [paragraph.text for paragraph in doc.paragraphs]
        self.assertIn("Введение", texts)
        self.assertNotIn("Задание 1", texts)

    def test_deskdive_goal_names_the_output_file_and_step_texts(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": "Выполнение задания 1",
                "details": "Вставить объект WordArt.",
                "values": ["Задание 1", "Текст статьи"],
                "needs_person": False,
            }
        )
        job = write_job(self.root / "goal", plan)
        result = office_build.build_job(job, plan)
        routed = [e for e in result["steps"] if e["status"] == "deskdive"]

        goal = office_build.deskdive_goal(job, plan, routed)

        self.assertIn(str((job / "output" / DOCX_NAME).resolve()), goal)
        self.assertIn("не удаляй", goal)
        self.assertIn("Шаг 2. Выполнение задания 1", goal)
        self.assertIn("- Текст статьи", goal)
        self.assertIn("Ctrl+S", goal)


class ExactActionPathTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def make_plan(self, picture: str = "picture_1.png") -> dict:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": f"Заголовок WordArt в {DOCX_NAME}",
                "details": "Вставить объект WordArt и ввести текст заголовка.",
                "values": [],
                "needs_person": False,
                "deskdive": {
                    "picture": picture,
                    "target": "WordArt «Графические объекты в MS Word»",
                    "menu": "Insert > WordArt (Alt, N, W)",
                    "keys": ["alt+n", "w", "enter"],
                    "actions": [
                        {"action": "key", "keys": ["alt", "n"]},
                        {"action": "key", "keys": ["w"]},
                        {"action": "type", "text": "Графические объекты в MS Word"},
                        {"action": "type", "text": "{file}"},
                        {"action": "wait", "seconds": 0.5},
                    ],
                    "verify": {
                        "kind": "wordart",
                        "text": "Графические объекты в MS Word",
                    },
                },
            }
        )
        return plan

    def make_job(self, plan: dict) -> Path:
        job = write_office_job(self.root / "exact", plan)
        (job / "input").mkdir(exist_ok=True)
        Image.new("RGB", (40, 60), (240, 240, 240)).save(
            job / "input" / "picture_1.png"
        )
        return job

    def test_exact_action_path_routes_and_copies_the_input_picture(self) -> None:
        plan = self.make_plan()
        job = self.make_job(plan)

        result = office_build.build_job(job, plan)
        entry = {item["step"]: item for item in result["steps"]}[2]

        self.assertEqual(entry["status"], "deskdive")
        self.assertIn("точный путь действий Word", entry["why"])
        self.assertIn("точные действия Word", entry["features"])
        spec = entry["deskdive"]
        self.assertEqual(spec["picture_source"], "input/picture_1.png")
        self.assertEqual(spec["picture_path"], "deskdive/step-2/picture_1.png")
        copied = job / "deskdive" / "step-2" / "picture_1.png"
        self.assertTrue(copied.is_file())
        self.assertEqual(spec["menu"], "Insert > WordArt (Alt, N, W)")
        self.assertEqual(spec["keys"], ["alt+n", "w", "enter"])
        output = str((job / "output" / DOCX_NAME).resolve())
        self.assertEqual(spec["actions"][3]["text"], output)
        self.assertEqual(spec["actions"][0], {"action": "key", "keys": ["alt", "n"]})
        self.assertEqual(spec["verify"], {"kind": "wordart", "text": "Графические объекты в MS Word"})
        routed = [item for item in result["steps"] if item["status"] == "deskdive"]
        goal = office_build.deskdive_goal(job, plan, routed)
        self.assertIn("Insert > WordArt (Alt, N, W)", goal)
        self.assertIn("alt+n, w, enter", goal)
        self.assertIn("WordArt «Графические объекты в MS Word»", goal)
        self.assertIn(str(copied.resolve()), goal)

    def test_missing_input_picture_fails_the_step_without_inventing_one(self) -> None:
        plan = self.make_plan(picture="nothing_here.png")
        job = self.make_job(plan)

        result = office_build.build_job(job, plan)
        entry = {item["step"]: item for item in result["steps"]}[2]

        self.assertEqual(entry["status"], "failed")
        self.assertIn("nothing_here.png not found", entry["error"])
        self.assertIn("never invented", entry["error"])
        self.assertNotIn("deskdive", entry)
        self.assertFalse(list((job / "deskdive").glob("**/nothing_here.png")))


class DeskRoutingTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def run_loop(self, job: Path, llm, bridge, max_steps: int = 6) -> dict:
        return desk_agent.run_desk_task(
            job, "Сделай работу", max_steps=max_steps, bridge=bridge, llm=llm
        )

    def test_office_plan_is_built_without_screen_or_model_calls(self) -> None:
        for name, plan, builder in (
            ("docroute", docx_plan(), "docx"),
            ("xlroute", xlsx_plan(), "xlsx"),
        ):
            with self.subTest(builder=builder):
                job = write_office_job(self.root / name, plan)
                (job / "methodic.txt").write_text(
                    "--- Страница 1 ---\nСоздайте файл работы по заданию.\n",
                    encoding="utf-8",
                )
                plan = dict(plan)
                plan["source"] = {
                    "methodic": (
                        "Лаб 11 Word_большие документы.pdf"
                        if builder == "docx"
                        else "Лаб 13 Excel.pdf"
                    )
                }
                (job / "plan.json").write_text(
                    json.dumps(plan, ensure_ascii=False), encoding="utf-8"
                )
                llm = ReportFakeLLM(plan["output_files"][0])
                bridge = FakeBridge()

                result = self.run_loop(job, llm, bridge)

                self.assertTrue(result["ok"], result.get("error"))
                self.assertEqual(result["status"], "done")
                # One model call only: the report text. No screen model calls.
                self.assertEqual(len(llm.calls), 1)
                self.assertEqual(bridge.started, 0)
                self.assertEqual(len(bridge.acts), 0)
                self.assertEqual(result["build"]["route"], "python_builder")
                self.assertEqual(
                    result["build"]["files"], [plan["output_files"][0]]
                )
                self.assertEqual(
                    result["history"][0]["route"], "python_builder"
                )
                actions = [item["action"]["action"] for item in result["history"]]
                self.assertEqual(actions[-2:], ["check", "report"])
                self.assertEqual(result["check"]["rounds"][0]["status"], "pass")
                self.assertEqual(result["check"]["final"]["status"], "done")
                self.assertEqual(result["report"]["status"], "done")
                self.assertIn("рисунки в отчёт не включены", result["report"]["figures_note"])
                self.assertTrue((job / "output" / "report.docx").is_file())
                self.assertTrue((job / "report-source.json").is_file())

                report = json.loads(
                    (job / "report.json").read_text(encoding="utf-8")
                )
                self.assertEqual(report["build"]["route"], "python_builder")
                self.assertEqual(report["report"]["status"], "done")
                self.assertEqual(report["report"]["failures"], [])
                self.assertEqual(report["blank_fields"], ["ФИО", "группа"])
                self.assertEqual(report["build"]["needs_fill"], [])
                places = {
                    (item["field"], item["where"])
                    for item in report["blank_fields_where"]
                }
                if builder == "xlsx":
                    self.assertIn(("ФИО", "книга Excel (место не указано)"), places)
                else:
                    self.assertIn(("ФИО", "верхний колонтитул"), places)
                self.assertTrue(
                    all(
                        item["file"] == plan["output_files"][0]
                        for item in report["blank_fields_where"]
                    )
                )
                log = (job / "run.log").read_text(encoding="utf-8")
                self.assertIn("Build: route=python_builder", log)
                self.assertIn("BLANK FIELDS: ФИО, группа", log)
                self.assertIn(
                    f"BLANK FIELD: ФИО — {plan['output_files'][0]}: ", log
                )
                self.assertIn("Report: status=done", log)
                self.assertIn("Report figures: omitted", log)

    def test_report_failure_ends_with_report_failed(self) -> None:
        job = write_office_job(self.root / "reportfail", docx_plan())
        (job / "methodic.txt").write_text(
            "--- Страница 1 ---\nСоздайте файл работы по заданию.\n", encoding="utf-8"
        )
        llm = ReportFakeLLM(DOCX_NAME, replies=["не JSON", "снова не JSON"])
        bridge = FakeBridge()

        result = self.run_loop(job, llm, bridge)

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "report_failed")
        self.assertIn("The report failed", result["error"])
        self.assertIn("not valid JSON", result["error"])
        self.assertEqual(result["check"]["rounds"][0]["status"], "pass")
        self.assertEqual(result["report"]["status"], "report_failed")
        self.assertEqual(len(llm.calls), 2)
        self.assertFalse((job / "output" / "report.docx").exists())
        self.assertTrue((job / "output" / DOCX_NAME).is_file())
        report = json.loads((job / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["status"], "report_failed")
        log = (job / "run.log").read_text(encoding="utf-8")
        self.assertIn("Report: status=report_failed", log)
        self.assertIn("Report error:", log)

    def test_build_failure_is_reported_not_silent(self) -> None:
        job = write_job(self.root / "buildfail", docx_plan())
        llm = FakeVisionLLM('{"action":"done","summary":"ok"}')
        bridge = FakeBridge()

        with unittest.mock.patch.object(
            office_build, "build_job", side_effect=RuntimeError("disk full")
        ):
            result = self.run_loop(job, llm, bridge)

        self.assertEqual(result["build"]["error"], "disk full")
        self.assertTrue(any(not item["ok"] for item in result["history"]))
        self.assertEqual(result["status"], "build_failed")
        self.assertIn("disk full", result["error"])
        report = json.loads((job / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["build"]["error"], "disk full")

    def test_build_failure_with_a_deskdive_step_fails_before_the_loop(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": "Выполнение задания 1",
                "details": "Вставить объект WordArt и фигуры.",
                "values": ["Задание 1"],
                "needs_person": False,
            }
        )
        job = write_job(self.root / "buildfaildesk", plan)
        (job / "methodic.txt").write_text(
            "--- Страница 1 ---\nСоздайте файл работы по заданию.\n",
            encoding="utf-8",
        )
        llm = FakeVisionLLM('{"action":"done","summary":"ok"}')
        bridge = FakeBridge()

        with unittest.mock.patch.object(
            office_build, "build_job", side_effect=RuntimeError("file is locked")
        ):
            result = self.run_loop(job, llm, bridge)

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "build_failed")
        self.assertIn("file is locked", result["error"])
        self.assertEqual(bridge.started, 0)
        self.assertEqual(llm.calls, [])

    def test_office_plan_with_screen_step_continues_to_the_loop(self) -> None:
        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": "Открыть документ в Word и проверить вручную",
                "details": "Убедиться, что оглавление обновляется по F9.",
                "values": [],
                "needs_person": False,
            }
        )
        job = write_job(self.root / "mixed", plan)
        llm = FakeVisionLLM('{"action":"done","summary":"ok"}')
        bridge = FakeBridge()

        result = self.run_loop(job, llm, bridge)

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(len(llm.calls), 1)
        self.assertEqual(bridge.started, 1)
        self.assertEqual(result["build"]["route"], "python_builder")
        actions = [item["action"]["action"] for item in result["history"]]
        self.assertEqual(actions[0], "build")
        self.assertIn("done", actions)


if __name__ == "__main__":
    unittest.main()
