"""Tests for the blank personal-data rule.

Personal placeholders («Фамилия студента», «№ группы», «Ф.И.О.», «И. О. Фамилия»,
underscore lines) never reach the built files, the file names, the report text
or the check: they become empty lines / empty headers and blank-field records.
The check fails if a placeholder comes back.
"""

from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

from agent import auto_check, methodic_plan, office_build, report_source
from scripts import job_report
from tests.test_office_build import (
    DOCX_NAME,
    XLSX_NAME,
    docx_plan,
    write_office_job,
    xlsx_plan,
)
from tests.test_report_source import FakeTextLLM, prepare_job, valid_reply_text


def docx_text(path: Path) -> str:
    document = Document(str(path))
    chunks = [paragraph.text for paragraph in document.paragraphs]

    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)

    for section in document.sections:
        chunks.extend(p.text for p in section.header.paragraphs)
        chunks.extend(p.text for p in section.footer.paragraphs)

    return "\n".join(chunks)


class PlaceholderDetectionTests(unittest.TestCase):
    def test_placeholder_fields(self) -> None:
        cases = {
            "Фамилия студента": ["ФИО"],
            "Ф.И.О. студента, № группы": ["ФИО", "группа"],
            "Фамилия студента, № группы": ["ФИО", "группа"],
            "И. О. Фамилия": ["ФИО"],
            "___курса, ____________ группы": ["группа", "курс"],
            "________________20____ г.": ["дата"],
            "Оценка__________________": ["оценка"],
            "________________________": ["данные"],
            "номер группы 12": ["группа"],
            "ФИО": ["ФИО"],
        }

        for text, expected in cases.items():
            with self.subTest(text=text):
                self.assertEqual(office_build.placeholder_fields(text), expected)

    def test_normal_words_are_not_placeholders(self) -> None:
        for text in (
            "ячейка A4: Фамилия",
            "Фамилия",
            "для группы первого курса",
            "Иванов И.И.",
            "Петров П.П. Книга. 2020",
            "Фамилия и должность сотрудника",
        ):
            with self.subTest(text=text):
                self.assertEqual(office_build.placeholder_fields(text), [])

    def test_file_names_lose_the_placeholders(self) -> None:
        self.assertEqual(
            office_build.clean_file_name("Лаб11 Фамилия студента № группы.docx"),
            "Лаб11.docx",
        )
        self.assertEqual(
            office_build.clean_file_name("Лаб13 Фамилия студента № группы.xlsx"),
            "Лаб13.xlsx",
        )
        self.assertEqual(
            office_build.clean_file_name("Отчёт Ф.И.О. студента, № группы.docx"),
            "Отчёт.docx",
        )
        self.assertEqual(office_build.clean_file_name("Лаб11.docx"), "Лаб11.docx")

    def test_values_become_blank_directives(self) -> None:
        cases = {
            "заполнить: Фамилия студента, № группы": "пропуск: ФИО, группа",
            "колонтитул: Ф.И.О. студента, № группы": "колонтитул-пропуск: ФИО, группа",
            "верхний колонтитул: Фамилия студента": "колонтитул-пропуск: ФИО",
            "нижний колонтитул: № группы": "нижний колонтитул-пропуск: группа",
            "___курса, ____________ группы": "пропуск: группа, курс",
            "И. О. Фамилия": "пропуск: ФИО",
            "титул: И. О. Фамилия": "пропуск: ФИО",
            "ячейка A1: Фамилия студента": "пустая ячейка A1: ФИО",
            "заполнить: список литературы (5 источников)": "заполнить: список литературы (5 источников)",
            "ячейка A4: Фамилия": "ячейка A4: Фамилия",
            "пропуск: ФИО, группа": "пропуск: ФИО, группа",
        }

        for value, expected in cases.items():
            with self.subTest(value=value):
                self.assertEqual(office_build.sanitize_value(value), expected)
                # Sanitizing twice must not lose a field.
                self.assertEqual(
                    office_build.sanitize_value(
                        office_build.sanitize_value(value)
                    ),
                    expected,
                )

    def test_plan_criteria_actions_and_details_are_clean(self) -> None:
        plan = docx_plan(name="Лаб11 Фамилия студента № группы.docx")
        plan["check_criteria"] = [
            "верхний колонтитул содержит текст «Ф.И.О. студента, № группы»",
        ]
        plan["steps"][0]["action"] = "Создание документа Лаб11 Фамилия студента № группы.docx"
        plan["steps"][0]["details"] = "Титульный лист с «И. О. Фамилия» и колонтитул."

        clean = office_build.sanitize_plan(plan)

        self.assertEqual(clean["output_files"], [DOCX_NAME])
        self.assertEqual(
            clean["check_criteria"],
            ["верхний колонтитул содержит текст «имя и группа»"],
        )
        self.assertIn(DOCX_NAME, clean["steps"][0]["action"])
        for key in ("action", "details"):
            self.assertEqual(
                office_build.placeholder_fields(clean["steps"][0][key]), []
            )
        dumped = json.dumps(clean, ensure_ascii=False)

        for token in ("Фамилия студента", "Ф.И.О.", "№ группы", "И. О. Фамилия", "___"):
            self.assertNotIn(token, dumped)

        # The original plan is not changed by the sanitizer.
        self.assertEqual(
            plan["output_files"], ["Лаб11 Фамилия студента № группы.docx"]
        )


class BlankBuildTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def test_placeholder_in_title_line_leaves_an_empty_line(self) -> None:
        values = [
            "титул: МИНИСТЕРСТВО НАУКИ",
            "титул: И. О. Фамилия",
            "___курса, ____________ группы",
            "абзац: Текст после титульного листа.",
            "колонтитул: Ф.И.О. студента, № группы",
            DOCX_NAME,
        ]
        plan = docx_plan(values=values)
        job = write_office_job(self.root / "title", plan)

        result = office_build.build_job(job, plan)

        self.assertEqual(result["files"], [DOCX_NAME])
        self.assertEqual(result["needs_fill"], [])
        self.assertEqual(result["blank_fields"], ["ФИО", "группа", "курс"])
        places = [
            (item["field"], item["where"]) for item in result["blank_fields_where"]
        ]
        self.assertIn(("ФИО", "страница 1 (титульный лист)"), places)
        self.assertIn(("группа", "страница 1 (титульный лист)"), places)
        self.assertIn(("курс", "страница 1 (титульный лист)"), places)
        self.assertIn(("ФИО", "верхний колонтитул"), places)
        self.assertIn(("группа", "верхний колонтитул"), places)

        path = job / "output" / DOCX_NAME
        document = Document(str(path))
        texts = [paragraph.text for paragraph in document.paragraphs]

        self.assertIn("МИНИСТЕРСТВО НАУКИ", texts)
        self.assertIn("Текст после титульного листа.", texts)
        # Two blank lines: the name line and the course/group line.
        self.assertEqual(texts.count(""), 2)
        self.assertEqual(document.sections[0].header.paragraphs[0].text, "")
        self.assertEqual(office_build.placeholder_fields(docx_text(path)), [])
        self.assertNotIn("_", docx_text(path))
        self.assertNotIn("И. О. Фамилия", docx_text(path))

    def test_placeholder_in_excel_header_and_cell(self) -> None:
        values = [
            "лист: Зарплата",
            "ячейка A1: Фамилия",
            "ячейка A2: Фамилия студента",
            "верхний колонтитул: Фамилия студента",
            "число B2: 15",
            XLSX_NAME,
        ]
        plan = xlsx_plan(values=values)
        job = write_office_job(self.root / "xl", plan)

        result = office_build.build_job(job, plan)

        self.assertEqual(result["files"], [XLSX_NAME])
        self.assertEqual(result["needs_fill"], [])
        self.assertEqual(result["blank_fields"], ["ФИО"])
        places = {item["where"] for item in result["blank_fields_where"]}
        self.assertIn("лист «Зарплата», ячейка A2", places)
        self.assertIn("верхний колонтитул", places)

        workbook = load_workbook(str(job / "output" / XLSX_NAME))
        sheet = workbook["Зарплата"]
        self.assertEqual(sheet["A1"].value, "Фамилия")
        self.assertIsNone(sheet["A2"].value)
        self.assertEqual(sheet.oddHeader.center.text or "", "")

    def test_blank_directive_in_a_person_step_says_where_to_fill(self) -> None:
        plan = xlsx_plan()
        plan["steps"].append(
            {
                "step": 2,
                "action": "Настроить колонтитул",
                "details": "Колонтитул с именем студента.",
                "values": ["верхний колонтитул: Фамилия студента"],
                "needs_person": True,
            }
        )
        job = write_office_job(self.root / "person", plan)

        result = office_build.build_job(job, plan)

        places = [
            (item["field"], item["where"]) for item in result["blank_fields_where"]
        ]
        self.assertIn(
            ("ФИО", "шаг 2 (оставлен человеку): верхний колонтитул"), places
        )
        self.assertEqual(result["needs_fill"], [])
        self.assertEqual(result["steps"][1]["status"], "skipped")

    def test_placeholder_in_file_name_becomes_a_clean_name(self) -> None:
        plan = docx_plan(name="Лаб11 Фамилия студента № группы.docx")
        job = write_office_job(self.root / "name", plan)

        result = office_build.build_job(job, plan)

        self.assertEqual(result["files"], [DOCX_NAME])
        self.assertEqual(
            sorted(path.name for path in (job / "output").iterdir()),
            [DOCX_NAME],
        )
        self.assertTrue((job / "output" / DOCX_NAME).is_file())

        auto_check.generate_check(job)
        verdict = auto_check.run_check(job)

        self.assertEqual(verdict["status"], "pass", verdict["failures"])
        script = (job / "check_generated.py").read_text(encoding="utf-8")
        self.assertIn("FILES = ['Лаб11.docx']", script)
        self.assertNotIn("Лаб11 Фамилия", script)


class CheckCatchesReturnTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def make_docx(self, name: str = "doc") -> tuple[Path, dict]:
        plan = docx_plan()
        job = write_office_job(self.root / name, plan)
        office_build.build_job(job, plan)
        auto_check.generate_check(job)
        verdict = auto_check.run_check(job)
        self.assertEqual(verdict["status"], "pass", verdict["failures"])
        return job, verdict

    def make_xlsx(self, name: str = "book") -> tuple[Path, dict]:
        plan = xlsx_plan()
        job = write_office_job(self.root / name, plan)
        office_build.build_job(job, plan)
        auto_check.generate_check(job)
        verdict = auto_check.run_check(job)
        self.assertEqual(verdict["status"], "pass", verdict["failures"])
        return job, verdict

    def test_check_has_blank_header_and_placeholder_checks(self) -> None:
        job, verdict = self.make_docx()

        self.assertEqual(verdict["failed"], 0)
        script = (job / "check_generated.py").read_text(encoding="utf-8")
        self.assertIn("header is blank (no personal placeholders)", script)
        self.assertIn("no personal placeholders", script)

        job, verdict = self.make_xlsx("bookcheck")
        script = (job / "check_generated.py").read_text(encoding="utf-8")
        self.assertIn("no personal placeholders", script)
        self.assertNotIn("header has «Фамилия студента»", script)

    def test_placeholder_back_in_docx_paragraph_fails(self) -> None:
        job, _ = self.make_docx("para")
        path = job / "output" / DOCX_NAME
        document = Document(str(path))
        document.add_paragraph("Выполнил: Фамилия студента, № группы")
        document.save(str(path))

        verdict = auto_check.run_check(job)

        self.assertEqual(verdict["status"], "fail")
        self.assertTrue(
            any("personal placeholder left" in item for item in verdict["failures"]),
            verdict["failures"],
        )

    def test_placeholder_back_in_docx_header_fails(self) -> None:
        job, _ = self.make_docx("head")
        path = job / "output" / DOCX_NAME
        document = Document(str(path))
        document.sections[0].header.paragraphs[0].text = "Ф.И.О. студента, № группы"
        document.save(str(path))

        verdict = auto_check.run_check(job)

        self.assertEqual(verdict["status"], "fail")
        self.assertTrue(
            any("header is blank" in item for item in verdict["failures"]),
            verdict["failures"],
        )
        self.assertTrue(
            any("personal placeholder left" in item for item in verdict["failures"]),
            verdict["failures"],
        )

    def test_underscore_placeholder_in_docx_title_line_fails(self) -> None:
        job, _ = self.make_docx("under")
        path = job / "output" / DOCX_NAME
        document = Document(str(path))
        document.add_paragraph("___курса, ____________ группы")
        document.save(str(path))

        verdict = auto_check.run_check(job)

        self.assertEqual(verdict["status"], "fail")
        self.assertTrue(
            any("personal placeholder left" in item for item in verdict["failures"]),
            verdict["failures"],
        )

    def test_placeholder_back_in_xlsx_cell_or_header_fails(self) -> None:
        job, _ = self.make_xlsx("xcell")
        path = job / "output" / XLSX_NAME
        workbook = load_workbook(str(path))
        workbook["Зарплата"]["D9"] = "Фамилия студента"
        workbook.save(str(path))

        verdict = auto_check.run_check(job)

        self.assertEqual(verdict["status"], "fail")
        self.assertTrue(
            any("personal placeholder left" in item for item in verdict["failures"]),
            verdict["failures"],
        )

        workbook = load_workbook(str(path))
        workbook["Зарплата"]["D9"] = None
        workbook["Зарплата"].oddHeader.center.text = "Ф.И.О. студента"
        workbook.save(str(path))

        verdict = auto_check.run_check(job)

        self.assertEqual(verdict["status"], "fail")
        self.assertTrue(
            any("personal placeholder left" in item for item in verdict["failures"]),
            verdict["failures"],
        )

    def test_placeholder_file_name_on_disk_fails(self) -> None:
        job, _ = self.make_docx("fname")
        path = job / "output" / DOCX_NAME
        path.rename(job / "output" / "Лаб11 Фамилия студента № группы.docx")

        verdict = auto_check.run_check(job)

        self.assertEqual(verdict["status"], "fail")
        self.assertTrue(
            any("file exists" in item for item in verdict["failures"]),
            verdict["failures"],
        )

    def test_raw_placeholder_plan_gives_clean_check_files(self) -> None:
        plan = docx_plan(name="Лаб11 Фамилия студента № группы.docx")
        facts = auto_check.build_facts(plan)

        self.assertEqual(facts["files"], [DOCX_NAME])
        self.assertNotIn(
            "Фамилия студента", json.dumps(facts, ensure_ascii=False)
        )


class ReportTextTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def test_reply_with_placeholder_is_rejected(self) -> None:
        job, _ = prepare_job(self.root)
        facts = report_source.collect_facts(job)
        source = report_source.parse_reply(valid_reply_text(DOCX_NAME))
        source["conclusions"] = [
            "Результатом работы стал файл Лаб11 Фамилия студента № группы.docx."
        ]

        with self.assertRaises(ValueError) as caught:
            report_source.validate_source(source, facts)

        self.assertIn("personal placeholder", str(caught.exception))

    def test_reply_with_header_placeholder_is_rejected(self) -> None:
        job, _ = prepare_job(self.root)
        facts = report_source.collect_facts(job)
        source = report_source.parse_reply(valid_reply_text(DOCX_NAME))
        source["section4_intro"] = [
            "Верхний колонтитул «Ф.И.О. студента, № группы» задан по заданию."
        ]

        with self.assertRaises(ValueError) as caught:
            report_source.validate_source(source, facts)

        self.assertIn("personal placeholder", str(caught.exception))

    def test_report_with_placeholder_text_fails_the_model_loop(self) -> None:
        job, _ = prepare_job(self.root, "pbad")
        reply = json.loads(valid_reply_text(DOCX_NAME))
        reply["conclusions"] = [
            "Результатом работы стал файл Лаб11 Фамилия студента № группы.docx."
        ]
        llm = FakeTextLLM([json.dumps(reply, ensure_ascii=False)] * 2)

        info = report_source.finish_report(job, llm=llm)

        self.assertEqual(info["status"], "report_failed")
        self.assertIn("personal placeholder", info["error"])
        self.assertFalse((job / "output" / "report.docx").exists())

    def test_report_check_catches_placeholder_in_text_and_table(self) -> None:
        job, _ = prepare_job(self.root, "pcheck")
        info = report_source.finish_report(
            job, llm=FakeTextLLM(valid_reply_text(DOCX_NAME))
        )
        self.assertEqual(info["status"], "done", info.get("error"))
        spec = json.loads((job / "report-spec.json").read_text(encoding="utf-8"))
        path = job / "output" / "report.docx"

        document = Document(str(path))
        self.assertEqual(job_report.check_report(spec, path), [])

        self.assertEqual(
            office_build.placeholder_fields(
                "\n".join(p.text for p in document.paragraphs)
            ),
            [],
        )
        document.add_paragraph("Выполнил студент Фамилия студента, № группы.")
        document.save(str(path))

        failures = job_report.check_report(spec, path)

        self.assertTrue(
            any("personal placeholder left in the report text" in item for item in failures),
            failures,
        )

    def test_report_check_catches_placeholder_in_table_cell(self) -> None:
        job, _ = prepare_job(self.root, "ptable")
        info = report_source.finish_report(
            job, llm=FakeTextLLM(valid_reply_text(DOCX_NAME))
        )
        self.assertEqual(info["status"], "done", info.get("error"))
        spec = json.loads((job / "report-spec.json").read_text(encoding="utf-8"))
        path = job / "output" / "report.docx"

        document = Document(str(path))
        self.assertGreaterEqual(len(document.tables), 1)
        document.tables[0].cell(0, 0).text = "Фамилия студента"
        document.save(str(path))

        failures = job_report.check_report(spec, path)

        self.assertTrue(
            any("personal placeholder left in the report text" in item for item in failures),
            failures,
        )


class PlanValidationTests(unittest.TestCase):
    def test_validate_plan_cleans_placeholders(self) -> None:
        plan = docx_plan(name="Лаб11 Фамилия студента № группы.docx")
        plan["check_criteria"] = [
            "Верхний колонтитул с текстом «Ф.И.О. студента, № группы»",
            "Документ должен содержать автоматическое оглавление",
        ]
        plan["steps"][0]["values"] = [
            "заполнить: Фамилия студента, № группы",
            "колонтитул: Ф.И.О. студента, № группы",
            "абзац: Обычный текст.",
            "Лаб11 Фамилия студента № группы.docx",
        ]

        result = methodic_plan.validate_plan(plan)

        self.assertEqual(result["output_files"], [DOCX_NAME])
        self.assertEqual(
            result["steps"][0]["values"],
            [
                "пропуск: ФИО, группа",
                "колонтитул-пропуск: ФИО, группа",
                "абзац: Обычный текст.",
                DOCX_NAME,
            ],
        )
        self.assertEqual(
            result["check_criteria"][0],
            "Верхний колонтитул с текстом «имя и группа»",
        )
        dumped = json.dumps(result, ensure_ascii=False)

        for token in ("Фамилия студента", "Ф.И.О.", "№ группы", "___"):
            self.assertNotIn(token, dumped)


if __name__ == "__main__":
    unittest.main()
