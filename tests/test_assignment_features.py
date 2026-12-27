from __future__ import annotations

import io
import json
import os
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from docx import Document
from PIL import Image

from agent import desktop
from agent.registry import build_registry
from agent.report_pipeline import (
    _apply_db_overrides,
    _tasks,
    _theory,
    build_and_check,
    compose,
    do_work,
    load_db_settings,
    read_assignment,
)
from run import main


HELLO_CODE = (
    "public class Hello {\n"
    "  public static void main(String[] args) {\n"
    '    System.out.println("hi");\n'
    "  }\n"
    "}\n"
)


def spec_text(spec: dict) -> str:
    return "\n".join(
        block.get("text", "")
        for section in spec["sections"]
        for block in section["blocks"]
    )


class ParsingTests(unittest.TestCase):
    def test_step_lines_are_tasks(self):
        text = (
            "Лабораторная работа №4.1\n\n"
            "Шаг 1. Создайте подключение к файлу\n\n"
            "Шаг 2. Создайте датасет\n"
        )

        self.assertEqual(
            _tasks(text),
            [
                "Шаг 1. Создайте подключение к файлу",
                "Шаг 2. Создайте датасет",
            ],
        )

    def test_theory_reads_only_the_theory_section(self):
        paragraph = (
            "Поток — это последовательность исполнения внутри процесса. "
            "У программы есть главный поток, и дополнительные потоки "
            "работают одновременно и обмениваются данными через общую "
            "память."
        )
        text = (
            "1. Задание\n"
            "Шаг 1. Написать программу.\n\n"
            f"1. Теория\n\n{paragraph}\n\n{paragraph}\n\n{paragraph}\n\n"
            "2. Ход работы\n"
            "Служебный текст, который не должен попасть в теорию.\n"
        )

        theory = _theory(text)

        self.assertEqual(len(theory), 3)
        self.assertTrue(all("Поток" in item for item in theory))
        self.assertNotIn("Служебный текст", " ".join(theory))


class PipelineBehaviourTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"

    def tearDown(self):
        self._temp.cleanup()

    def make_evidence(self, output: str = "total = 4") -> dict:
        source = self.root / "work" / "Hello.java"
        source.parent.mkdir(parents=True, exist_ok=True)
        source.write_text(HELLO_CODE, encoding="utf-8")
        output_file = self.job / "evidence" / "program.out"
        output_file.parent.mkdir(parents=True, exist_ok=True)
        output_file.write_text(output + "\n", encoding="utf-8")
        command = "java -cp classes Hello"

        return {
            "files": [
                {
                    "class": "Hello",
                    "path": str(source),
                    "package": "",
                    "main": True,
                }
            ],
            "compile": {
                "command": "javac -encoding UTF-8 -d classes Hello.java",
                "exit_code": 0,
                "log_path": "",
            },
            "console": {"program": output},
            "console_paths": {"program": str(output_file)},
            "console_commands": {"program": command},
            "program": {"class": "Hello", "command": command},
            "runs": [{"command": command, "exit_code": 0}],
            "db_applied": {},
        }

    def make_assignment(self, **extra) -> dict:
        value = {
            "title": ["Лабораторная работа Тест"],
            "text": "Лабораторная работа. Написать и запустить программу.",
            "tasks": ["1. Написать программу."],
            "theory": ["Краткая теория из методички о программе и её запуске."],
            "images": [],
            "listings": [{"class": "Hello", "code": HELLO_CODE}],
        }
        value.update(extra)
        return value

    def test_datalens_assignment_stops_with_its_own_reason(self):
        assignment = {
            "listings": [],
            "images": [{"path": "diagram.png", "page": 2}],
            "text": "Лабораторная работа в Yandex DataLens. Шаг 1. Создайте чарт.",
        }

        with self.assertRaisesRegex(RuntimeError, "DataLens"):
            do_work(assignment, self.job)

    def test_code_needs_confirmation_before_running(self):
        assignment = {
            "listings": [
                {
                    "class": "Hello",
                    "code": HELLO_CODE,
                    "package": "",
                    "main": True,
                }
            ],
            "images": [],
            "text": "public class Hello",
        }

        with patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            with patch.dict(
                os.environ,
                {"OFFICE_AGENT_ALLOW_UNTRUSTED": ""},
            ):
                with self.assertRaisesRegex(RuntimeError, "--allow-code"):
                    do_work(assignment, self.job)

    def test_job_settings_and_db_overrides(self):
        self.job.mkdir(parents=True, exist_ok=True)
        (self.job / "job.json").write_text(
            json.dumps(
                {
                    "db": {
                        "host": "old-host",
                        "port": "1433",
                        "password": "secret",
                    }
                }
            ),
            encoding="utf-8",
        )

        with patch.dict(
            os.environ,
            {
                "REPORT_DB_HOST": "env-host",
                "REPORT_DB_DATABASE": "env-db",
            },
        ):
            settings = load_db_settings(self.job, {"host": "cli-host"})

        self.assertEqual(settings["host"], "cli-host")
        self.assertEqual(settings["port"], 1433)
        self.assertEqual(settings["database"], "env-db")
        self.assertEqual(settings["password"], "secret")

        code = (
            'ds.setUser("stud");\n'
            'ds.setPassword("stud");\n'
            'ds.setServerName("10.0.13.224");\n'
            "ds.setPortNumber(1433);\n"
            'ds.setDatabaseName("northwind");\n'
            'String url = "jdbc:sqlserver://10.0.13.224:1433;'
            'databaseName=northwind;encrypt=false";\n'
        )
        replaced, applied = _apply_db_overrides(
            code,
            {
                "host": "db.local",
                "port": 1444,
                "user": "new-user",
                "password": "new-pass",
                "database": "new-db",
            },
        )

        self.assertEqual(
            applied,
            ["host", "port", "user", "password", "database"],
        )
        self.assertIn('setServerName("db.local")', replaced)
        self.assertIn("setPortNumber(1444)", replaced)
        self.assertIn('setUser("new-user")', replaced)
        self.assertIn('setPassword("new-pass")', replaced)
        self.assertIn('setDatabaseName("new-db")', replaced)
        self.assertIn(
            "jdbc:sqlserver://db.local:1444;databaseName=new-db",
            replaced,
        )

    def test_db_override_escapes_java_string_values(self):
        code = (
            'ds.setPassword("stud");\n'
            'ds.setDatabaseName("northwind");\n'
        )
        replaced, applied = _apply_db_overrides(
            code,
            {"password": 'p"a\\ss', "database": "northwind"},
        )

        self.assertEqual(applied, ["password", "database"])
        self.assertIn('ds.setPassword("p\\"a\\\\ss");', replaced)

    def test_standalone_report_does_not_claim_a_socket(self):
        spec = compose(self.make_assignment(), self.make_evidence())
        text = spec_text(spec)

        self.assertNotIn("TCP", text)
        self.assertIn("Программа Hello запущена и вывела: «total = 4».", text)

    def test_model_prose_is_used_when_grounded(self):
        class StubLLM:
            def generate(self, prompt, **kwargs):
                return json.dumps(
                    {
                        "theory": [
                            "Теория написана моделью по тексту методички."
                        ],
                        "explanations": [
                            "Пояснение к листингу: программа считает сумму."
                        ],
                        "conclusions": [
                            "Программа Hello скомпилирована javac, код возврата 0. "
                            "Программа Hello вывела: «total = 4»."
                        ],
                    },
                    ensure_ascii=False,
                )

        spec = compose(
            self.make_assignment(),
            self.make_evidence(),
            llm=StubLLM(),
        )
        text = spec_text(spec)

        self.assertIn("Теория написана моделью", text)
        self.assertIn("Пояснение к листингу", text)
        self.assertIn("Программа Hello вывела: «total = 4».", text)
        self.assertIn(
            "Программы java/Hello.java скомпилированы компилятором javac, "
            "код возврата 0.",
            text,
        )

    def test_model_conclusions_must_keep_the_real_run_result(self):
        replies = {
            "generic": (
                "Серверная Java-программа открывает сокет с порта 50001 и "
                "ожидает клиента на server.accept()."
            ),
            "no compile code": (
                "Программа Hello запущена и вывела строку «total = 4»."
            ),
            "no console result": (
                "Программа Hello скомпилирована, код возврата 0."
            ),
        }

        for name, conclusion in replies.items():
            with self.subTest(name=name):
                class StubLLM:
                    def generate(self, prompt, **kwargs):
                        return json.dumps(
                            {
                                "theory": [
                                    "Теория написана моделью по тексту методички."
                                ],
                                "conclusions": [conclusion],
                            },
                            ensure_ascii=False,
                        )

                spec = compose(
                    self.make_assignment(),
                    self.make_evidence(),
                    llm=StubLLM(),
                )
                conclusions = [
                    block["text"]
                    for section in spec["sections"]
                    if section["heading"] == "5. Выводы"
                    for block in section["blocks"]
                ]
                text = "\n".join(conclusions)

                self.assertNotIn(conclusion, text)
                self.assertIn("код возврата 0", text)
                self.assertIn("«total = 4»", text)

    def test_model_writebytes_alone_does_not_explain_garbled_console(self):
        conclusion = (
            "Программа Hello скомпилирована, код возврата 0. "
            "Сервер отправляет строку методом writeBytes."
        )

        class StubLLM:
            def generate(self, prompt, **kwargs):
                return json.dumps(
                    {
                        "theory": [
                            "Теория написана моделью по тексту методички."
                        ],
                        "conclusions": [conclusion],
                    },
                    ensure_ascii=False,
                )

        spec = compose(
            self.make_assignment(),
            self.make_evidence("\x140==K5 A A5@25@0"),
            llm=StubLLM(),
        )
        conclusions = [
            block["text"]
            for section in spec["sections"]
            if section["heading"] == "5. Выводы"
            for block in section["blocks"]
        ]
        text = "\n".join(conclusions)

        self.assertNotIn(conclusion, text)
        self.assertIn("код возврата 0", text)
        self.assertIn("искажена кодировкой", text)

    def test_model_plain_encoding_word_does_not_explain_garbled_console(self):
        conclusion = (
            "Программа Hello скомпилирована, код возврата 0. "
            "Вывод программы использует кодировку UTF-8."
        )

        class StubLLM:
            def generate(self, prompt, **kwargs):
                return json.dumps(
                    {
                        "theory": [
                            "Теория написана моделью по тексту методички."
                        ],
                        "conclusions": [conclusion],
                    },
                    ensure_ascii=False,
                )

        spec = compose(
            self.make_assignment(),
            self.make_evidence("\x140==K5 A A5@25@0"),
            llm=StubLLM(),
        )
        conclusions = [
            block["text"]
            for section in spec["sections"]
            if section["heading"] == "5. Выводы"
            for block in section["blocks"]
        ]

        self.assertNotIn(conclusion, "\n".join(conclusions))

    def test_model_conclusions_can_describe_an_encoding_error(self):
        conclusion = (
            "Программа Hello скомпилирована, код возврата 0. "
            "В выводе программы ошибка кодировки: кириллица "
            "отображается неверно."
        )

        class StubLLM:
            def generate(self, prompt, **kwargs):
                return json.dumps(
                    {
                        "theory": [
                            "Теория написана моделью по тексту методички."
                        ],
                        "conclusions": [conclusion],
                    },
                    ensure_ascii=False,
                )

        spec = compose(
            self.make_assignment(),
            self.make_evidence("\x140==K5 A A5@25@0"),
            llm=StubLLM(),
        )
        text = spec_text(spec)

        self.assertIn(conclusion, text)
        self.assertIn("код возврата 0", text)

    def test_model_quotes_outside_the_evidence_are_rejected(self):
        class StubLLM:
            def generate(self, prompt, **kwargs):
                return json.dumps(
                    {
                        "theory": [
                            "TODO заполнить теоретическую часть работы."
                        ],
                        "conclusions": [
                            "Программа вывела: «чужой текст, которого не было»."
                        ],
                    },
                    ensure_ascii=False,
                )

        spec = compose(
            self.make_assignment(),
            self.make_evidence(),
            llm=StubLLM(),
        )
        text = spec_text(spec)

        self.assertNotIn("TODO", text)
        self.assertNotIn("чужой текст", text)
        self.assertIn("total = 4", text)


class OcrVariantTests(unittest.TestCase):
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
        for line in HELLO_CODE.splitlines():
            document.add_paragraph(line)
        document.add_picture(str(picture))
        path = self.root / "assignment.docx"
        document.save(path)
        return path

    def test_a_different_picture_version_is_recorded_and_declared(self):
        changed = HELLO_CODE.replace('"hi"', '"from ocr"')

        with patch(
            "agent.report_pipeline.ocr.recognize",
            return_value=changed,
        ):
            assignment = read_assignment(self.make_docx(), self.job)

        self.assertEqual(
            [item["class"] for item in assignment["listings"]],
            ["Hello"],
        )
        self.assertIn('"hi"', assignment["listings"][0]["code"])
        self.assertNotIn("from ocr", assignment["listings"][0]["code"])
        self.assertEqual(
            [item["class"] for item in assignment["ocr_variants"]],
            ["Hello"],
        )
        self.assertTrue(assignment["ocr_variants"][0]["ocr_complete"])

        source = self.root / "work" / "Hello.java"
        source.parent.mkdir(parents=True, exist_ok=True)
        source.write_text(HELLO_CODE, encoding="utf-8")
        spec = compose(
            assignment,
            {
                "files": [
                    {
                        "class": "Hello",
                        "path": str(source),
                        "package": "",
                        "main": True,
                    }
                ],
                "compile": {
                    "command": "javac Hello.java",
                    "exit_code": 0,
                    "log_path": "",
                },
                "console": {},
                "runs": [],
            },
        )

        self.assertIn("другой вариант класса Hello", spec_text(spec))

        third = spec["sections"][2]["blocks"]
        self.assertFalse(
            any(block["type"] == "image" for block in third)
        )

        fourth = spec["sections"][3]["blocks"]
        images = [
            block for block in fourth if block["type"] == "image"
        ]
        self.assertEqual(len(images), 1)
        self.assertIn("вариантом кода", images[0]["caption"])

        result = build_and_check(spec, self.root / "output" / "report.docx")

        self.assertTrue(result["checked"], result["failures"])

    def test_a_clipped_picture_version_is_marked_incomplete(self):
        clipped = (
            "public class Hello {\n"
            "  public static void main(String[] args) {\n"
            '    System.out.println("from ocr");\n'
        )

        with patch(
            "agent.report_pipeline.ocr.recognize",
            return_value=clipped,
        ):
            assignment = read_assignment(self.make_docx(), self.job)

        self.assertEqual(
            [item["class"] for item in assignment["listings"]],
            ["Hello"],
        )
        self.assertEqual(len(assignment["ocr_variants"]), 1)
        self.assertFalse(assignment["ocr_variants"][0]["ocr_complete"])


class ReportCheckTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.tool = build_registry().get("report")

    def tearDown(self):
        self._temp.cleanup()

    def test_a_changed_middle_code_line_fails_the_check(self):
        source = self.root / "Hello.java"
        lines = [
            "public class Hello {",
            "  void f() {",
            "    int a = 1;",
            "    int b = 2;",
            "    int c = 3;",
            "    int d = 4;",
            "    int e = 5;",
            "    int f = 6;",
            "    int g = 7;",
            "  }",
            "}",
        ]
        source.write_text("\n".join(lines) + "\n", encoding="utf-8")
        spec = {
            "title": ["Лабораторная работа"],
            "sections": [
                {
                    "heading": "1. Задание",
                    "blocks": [
                        {
                            "type": "code",
                            "path": str(source),
                            "caption": "Hello.java",
                        }
                    ],
                }
            ],
        }
        output = self.root / "output" / "report.docx"
        self.assertTrue(
            self.tool.run(
                "build",
                {"spec": spec, "output_path": str(output)},
            ).success
        )

        document = Document(output)

        for paragraph in document.paragraphs:
            if paragraph.text.strip() == "int b = 2;":
                paragraph.text = "int b = 999;"
                break

        document.save(output)

        result = self.tool.run(
            "check",
            {"spec": spec, "path": str(output)},
        )

        self.assertFalse(result.success)
        self.assertTrue(
            any("listing does not match" in item for item in result.data["failures"])
        )

    def test_console_must_match_its_evidence_file(self):
        evidence = self.root / "program.out"
        evidence.write_text("real output\n", encoding="utf-8")
        spec = {
            "title": ["Лабораторная работа"],
            "sections": [
                {
                    "heading": "1. Ход работы",
                    "blocks": [
                        {
                            "type": "console",
                            "text": "real output",
                            "caption": "Вывод программы",
                            "evidence_path": str(evidence),
                        }
                    ],
                }
            ],
        }
        output = self.root / "output" / "report.docx"
        self.assertTrue(
            self.tool.run(
                "build",
                {"spec": spec, "output_path": str(output)},
            ).success
        )

        evidence.write_text("other output\n", encoding="utf-8")

        result = self.tool.run(
            "check",
            {"spec": spec, "path": str(output)},
        )

        self.assertFalse(result.success)
        self.assertTrue(
            any("evidence" in item for item in result.data["failures"])
        )

    def test_an_image_listing_needs_its_ocr_note(self):
        source = self.root / "Hello.java"
        source.write_text(HELLO_CODE, encoding="utf-8")
        spec = {
            "title": ["Лабораторная работа"],
            "sections": [
                {
                    "heading": "4. Код и пояснения",
                    "blocks": [
                        {
                            "type": "code",
                            "path": str(source),
                            "caption": "java/Hello.java",
                            "source": "ocr",
                            "source_page": 2,
                        }
                    ],
                }
            ],
        }
        output = self.root / "output" / "report.docx"
        self.assertTrue(
            self.tool.run(
                "build",
                {"spec": spec, "output_path": str(output)},
            ).success
        )

        result = self.tool.run(
            "check",
            {"spec": spec, "path": str(output)},
        )

        self.assertFalse(result.success)
        self.assertTrue(
            any("OCR note" in item for item in result.data["failures"])
        )

    def test_a_changed_title_fails_the_check(self):
        spec = {
            "title": ["Лабораторная работа"],
            "sections": [
                {
                    "heading": "1. Задание",
                    "blocks": [{"type": "paragraph", "text": "Текст."}],
                }
            ],
        }
        output = self.root / "output" / "report.docx"
        self.assertTrue(
            self.tool.run(
                "build",
                {"spec": spec, "output_path": str(output)},
            ).success
        )

        document = Document(output)
        document.paragraphs[0].text = "Другое название"
        document.save(output)

        result = self.tool.run(
            "check",
            {"spec": spec, "path": str(output)},
        )

        self.assertFalse(result.success)
        self.assertTrue(
            any("title" in item for item in result.data["failures"])
        )


class IntegrationTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)

    def tearDown(self):
        self._temp.cleanup()

    def test_code_run_refuses_untrusted_code_without_confirmation(self):
        code = build_registry().get("code")
        cwd = self.root / "job"
        cwd.mkdir()

        with patch.dict(os.environ, {"OFFICE_AGENT_ALLOW_UNTRUSTED": ""}):
            refused = code.run(
                "run",
                {
                    "command": [sys.executable, "-c", "print('ok')"],
                    "cwd": str(cwd),
                    "untrusted": True,
                },
            )

        self.assertFalse(refused.success)
        self.assertIn("Refusing to run untrusted code", refused.error)

        allowed = code.run(
            "run",
            {
                "command": [sys.executable, "-c", "print('ok')"],
                "cwd": str(cwd),
                "untrusted": True,
                "allow_untrusted": True,
            },
        )

        self.assertTrue(allowed.success)
        self.assertIn("ok", allowed.data["stdout"])

    def test_code_run_hides_agent_secrets_from_child(self):
        code = build_registry().get("code")
        cwd = self.root / "job"
        cwd.mkdir()

        with patch.dict(
            os.environ,
            {
                "LLM_API_KEY": "secret-one",
                "OPENAI_API_KEY": "secret-two",
            },
        ):
            result = code.run(
                "run",
                {
                    "command": [
                        sys.executable,
                        "-c",
                        (
                            "import os; print(os.environ.get('LLM_API_KEY',''), "
                            "os.environ.get('OPENAI_API_KEY',''))"
                        ),
                    ],
                    "cwd": str(cwd),
                },
            )

        self.assertTrue(result.success)
        self.assertEqual(result.data["stdout"].strip(), "")
        self.assertNotIn("secret", result.data["stdout"])

    def test_report_tool_runs_the_assignment_pipeline(self):
        tool = build_registry().get("report")
        assignment = self.root / "methodic.pdf"
        assignment.write_bytes(b"%PDF-1.4")
        job = self.root / "job"
        output = job / "output" / "report.docx"
        fake = {
            "path": str(output),
            "checked": True,
            "failures": [],
            "assignment": {
                "title": ["Лабораторная работа"],
                "tasks": 1,
                "listings": ["Hello"],
                "images": 0,
            },
            "evidence": {
                "files": ["Hello"],
                "compile_exit": 0,
                "console": [],
            },
        }

        with patch("agent.report_pipeline.run", return_value=fake) as mocked:
            result = tool.run(
                "from_assignment",
                {
                    "assignment": str(assignment),
                    "job": str(job),
                    "output_path": str(output),
                    "allow_untrusted": True,
                    "db": {"host": "db.local"},
                    "use_ai": False,
                },
            )

        self.assertTrue(result.success, result.error)
        self.assertTrue(result.data["checked"])
        call = mocked.call_args
        self.assertEqual(call.args[0], assignment.resolve())
        self.assertEqual(call.args[1], job.resolve())
        self.assertEqual(call.args[2], output.resolve())
        self.assertTrue(call.kwargs["allow_untrusted"])
        self.assertEqual(call.kwargs["db"], {"host": "db.local"})
        self.assertFalse(call.kwargs["use_ai"])

    def test_desktop_recognizes_a_methodic_and_runs_the_pipeline(self):
        methodic = self.root / "Лаб. работа.docx"
        document = Document()
        document.add_paragraph("Лабораторная работа №1")
        document.add_paragraph("Шаг 1. Написать программу Hello.")
        document.save(methodic)

        self.assertTrue(desktop.looks_like_methodic(methodic))

        instruction = self.root / "instruction.docx"
        document.save(instruction)
        self.assertFalse(desktop.looks_like_methodic(instruction))

        output = self.root / "output" / "report.docx"
        fake = {
            "path": str(output),
            "checked": True,
            "failures": [],
            "assignment": {
                "title": ["Лабораторная работа №1"],
                "tasks": 1,
                "listings": ["Hello"],
                "images": 0,
            },
            "evidence": {
                "files": ["Hello"],
                "compile_exit": 0,
                "console": [],
            },
        }

        with patch("agent.report_pipeline.run", return_value=fake) as mocked:
            kind, state, outputs = desktop.run_instruction(methodic)

        self.assertEqual(kind, "done")
        self.assertEqual(state.completed_steps, ["report"])
        self.assertEqual(outputs, [str(output)])
        self.assertTrue(mocked.call_args.kwargs["allow_untrusted"])

    def test_cli_report_rejects_a_missing_methodic(self):
        buffer = io.StringIO()

        with redirect_stdout(buffer):
            code = main(["report", str(self.root / "missing.pdf")])

        self.assertEqual(code, 1)
        self.assertIn("FATAL ERROR", buffer.getvalue())

    def test_code_run_caps_a_large_output(self):
        from tools.code import MAX_OUTPUT

        code = build_registry().get("code")
        cwd = self.root / "job"
        cwd.mkdir()

        result = code.run(
            "run",
            {
                "command": [
                    sys.executable,
                    "-c",
                    "print('x' * 250000)",
                ],
                "cwd": str(cwd),
            },
        )

        self.assertTrue(result.success)
        self.assertTrue(result.data["truncated"])
        self.assertEqual(len(result.data["stdout"]), MAX_OUTPUT)
        self.assertIn(
            "output truncated",
            Path(result.data["log_path"]).read_text(encoding="utf-8"),
        )

    def test_code_run_stops_a_timed_out_command(self):
        code = build_registry().get("code")
        cwd = self.root / "job"
        cwd.mkdir()

        result = code.run(
            "run",
            {
                "command": [
                    sys.executable,
                    "-c",
                    "import time; print('start', flush=True); time.sleep(30)",
                ],
                "cwd": str(cwd),
                "timeout": 1,
            },
        )

        self.assertFalse(result.success)
        self.assertTrue(result.data["timed_out"])
        self.assertIsNone(result.data["exit_code"])
        self.assertIn("timed out after 1s", result.error)
        self.assertIn("start", result.data["stdout"])


class JavaWorkflowTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"
        self.calls: list[tuple[str, dict]] = []

    def tearDown(self):
        self._temp.cleanup()

    def fake_registry(self, job: Path, pair: bool = False):
        recorded = self.calls

        class FakeCode:
            def run(self, action, arguments):
                from agent.models import ToolResult

                recorded.append((action, arguments))

                if action == "write":
                    path = Path(arguments["path"])
                    path.parent.mkdir(parents=True, exist_ok=True)
                    path.write_text(arguments["content"], encoding="utf-8")
                    return ToolResult(success=True, data={"path": str(path)})

                if action == "run":
                    command = arguments["command"]

                    if isinstance(command, list):
                        return ToolResult(
                            success=True,
                            data={
                                "stdout": "compiled\n" if "-d" in command else "hi\n",
                                "stderr": "",
                                "exit_code": 0,
                                "log_path": "log",
                            },
                        )

                    if pair:
                        (job / "evidence").mkdir(parents=True, exist_ok=True)
                        (job / "evidence" / "server.out").write_text(
                            "server ready\n",
                            encoding="utf-8",
                        )
                        (job / "evidence" / "client.out").write_text(
                            "client got hi\n",
                            encoding="utf-8",
                        )

                    return ToolResult(
                        success=True,
                        data={
                            "stdout": "hi\n",
                            "stderr": "",
                            "exit_code": 0,
                            "log_path": "log",
                        },
                    )

                raise AssertionError(action)

        class FakeRegistry:
            def get(self, name):
                return FakeCode()

        return FakeRegistry()

    def test_all_main_classes_run_with_package_and_jars(self):
        listing = {
            "class": "App",
            "code": "public class App { public static void main(String[] a) {} }",
            "package": "demo",
            "main": True,
        }
        other = {
            "class": "Helper",
            "code": "public class Helper {}",
            "package": "demo",
            "main": False,
        }
        second = {
            "class": "Tool",
            "code": "public class Tool { public static void main(String[] a) {} }",
            "package": "",
            "main": True,
        }
        self.job.mkdir(parents=True)
        (self.job / "lib").mkdir()
        (self.job / "lib" / "driver.jar").write_bytes(b"jar")
        assignment = {
            "listings": [listing, other, second],
            "images": [],
            "text": "public class App",
        }

        with patch(
            "agent.report_pipeline.build_registry",
            return_value=self.fake_registry(self.job),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            evidence = do_work(
                assignment,
                self.job,
                allow_untrusted=True,
            )

        compile_call = [
            args
            for action, args in self.calls
            if action == "run" and isinstance(args["command"], list)
        ]
        self.assertTrue(compile_call)
        self.assertIn("-cp", compile_call[0]["command"])
        self.assertIn("driver.jar", " ".join(compile_call[0]["command"]))

        run_commands = [
            args["command"]
            for action, args in self.calls
            if action == "run" and isinstance(args["command"], list)
        ][1:]
        self.assertEqual(len(run_commands), 2)
        self.assertIn("demo.App", run_commands[0])
        self.assertIn("Tool", run_commands[1])
        self.assertIn("program", evidence["console"])
        self.assertIn("program:Tool", evidence["console"])
        self.assertIn("driver.jar", evidence["compile"]["command"])

    def test_server_client_pair_uses_jars_and_package_names(self):
        server = {
            "class": "ChatServer",
            "code": "public class ChatServer { public static void main(String[] a) {} }",
            "package": "chat",
            "main": True,
        }
        client = {
            "class": "ChatClient",
            "code": "public class ChatClient { public static void main(String[] a) {} }",
            "package": "chat",
            "main": True,
        }
        self.job.mkdir(parents=True)
        (self.job / "lib").mkdir()
        (self.job / "lib" / "driver.jar").write_bytes(b"jar")
        assignment = {
            "listings": [server, client],
            "images": [],
            "text": "public class ChatServer",
        }

        with patch(
            "agent.report_pipeline.build_registry",
            return_value=self.fake_registry(self.job, pair=True),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            evidence = do_work(
                assignment,
                self.job,
                allow_untrusted=True,
            )

        shell_call = [
            args["command"]
            for action, args in self.calls
            if action == "run" and isinstance(args["command"], str)
        ]
        self.assertEqual(len(shell_call), 1)
        self.assertIn("driver.jar", shell_call[0])
        self.assertIn("chat.ChatServer", shell_call[0])
        self.assertIn("chat.ChatClient", shell_call[0])
        self.assertEqual(
            evidence["console_commands"]["client"],
            "java -cp "
            + os.pathsep.join(
                ["classes", os.path.join("lib", "driver.jar")]
            )
            + " chat.ChatClient",
        )
        self.assertEqual(evidence["console"]["server"], "server ready")
        self.assertEqual(evidence["console"]["client"], "client got hi")
        self.assertEqual(
            evidence["pair"],
            {"server": "chat.ChatServer", "client": "chat.ChatClient"},
        )


if __name__ == "__main__":
    unittest.main()
