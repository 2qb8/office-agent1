from __future__ import annotations

import base64
import io
import json
import os
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook, load_workbook

from agent import cost, field_writer, prompts, report_engine, router
from agent.models import ToolResult
from agent.recipe_pipeline import (
    MAX_REPAIR_ROUNDS,
    build_input_profile,
    load_cached_spec,
    pick_recipe_offline,
    run_recipe_job,
    run_repair_loop,
    save_cached_spec,
    validate_spec_paths,
)
from agent.recipes import (
    RecipeError,
    load_recipe,
    load_recipes,
    recipe_summary,
    recipes_dir,
    validate_recipe,
    validate_spec,
)
from run import main


PNG_BYTES = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8"
    "z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)

HELLO_CODE = (
    "public class Hello {\n"
    "  public static void main(String[] args) {\n"
    '    System.out.println("hi");\n'
    "  }\n"
    "}\n"
)

THEORY = (
    "Клиент-серверная архитектура — это структура приложений, в которой "
    "клиенты запрашивают ресурсы у сервера, а сервер отвечает на эти "
    "запросы. Такой обмен поддерживает сетевая транзакция."
)


def make_methodic(path: Path, extra: str | None = None) -> None:
    document = Document()
    document.add_paragraph("Лабораторная работа Тест")
    document.add_paragraph("1. Написать программу на Java.")
    document.add_paragraph(THEORY)

    for line in HELLO_CODE.splitlines():
        document.add_paragraph(line)

    if extra:
        document.add_paragraph(extra)

    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(path)


class FakeCode:
    def __init__(self) -> None:
        self.calls: list[tuple[str, dict]] = []

    def run(self, action: str, arguments: dict) -> ToolResult:
        self.calls.append((action, arguments))

        if action == "write":
            path = Path(arguments["path"])
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(arguments["content"], encoding="utf-8")
            return ToolResult(success=True, data={"path": str(path)})

        if action == "run":
            command = arguments["command"]
            compiled = isinstance(command, list) and "-d" in command
            return ToolResult(
                success=True,
                data={
                    "stdout": "compiled\n" if compiled else "hi\n",
                    "stderr": "",
                    "exit_code": 0,
                    "log_path": "log",
                },
            )

        raise AssertionError(action)


class FakeRegistry:
    def __init__(self, code: FakeCode) -> None:
        self.code = code

    def get(self, name: str):
        return self.code


class ScriptedLLM:
    """Answers the recipe picker, planner, field writer and repair prompts."""

    def __init__(
        self,
        recipe: str = "lab_report_from_methodic",
        spec: dict | None = None,
        field_text: str = "Программа Hello скомпилирована, код возврата 0. Программа вывела: «hi».",
        missing_facts: list[str] | None = None,
        repair: dict | None = None,
        usage: dict | None = None,
        provider: str | None = None,
        model: str | None = None,
        route: str | None = None,
    ) -> None:
        self.recipe = recipe
        self.spec = spec
        self.field_text = field_text
        self.missing_facts = missing_facts or []
        self.repair = repair
        self.usage = usage
        self.provider = provider
        self.model = model
        self.route = route
        self.last_usage: dict | None = None
        self.calls: list[str] = []

    def generate(self, messages, **kwargs):
        self.last_usage = dict(self.usage) if self.usage is not None else None
        system = messages[0]["content"]
        self.calls.append(system)

        if "You choose one recipe" in system:
            return json.dumps(
                {
                    "recipe": self.recipe,
                    "missing_inputs": [],
                    "reason": "test pick",
                }
            )

        if "You build the spec" in system:
            spec = self.spec

            if spec is None:
                spec = {
                    "assignment": "inputs/methodic.docx",
                    "output": "output/report.docx",
                    "title": [],
                    "allow_untrusted": False,
                    "db": {},
                    "text_fields": {"conclusion": ""},
                }

            return json.dumps(spec)

        if "You write one text field" in system:
            return json.dumps(
                {
                    "text": self.field_text,
                    "missing_facts": self.missing_facts,
                }
            )

        if "You repair a spec" in system:
            if self.repair is None:
                return json.dumps(
                    {"status": "needs_human", "reason": "test stop"}
                )

            if callable(self.repair):
                return self.repair(messages)

            return json.dumps(self.repair)

        raise AssertionError(system[:80])

    def count(self, fragment: str) -> int:
        return sum(1 for item in self.calls if fragment in item)


# ----------------------------------------------------------------------
# Recipe schema
# ----------------------------------------------------------------------


class RecipeTests(unittest.TestCase):
    def test_all_starter_recipes_load_and_examples_validate(self):
        recipes = load_recipes()

        self.assertEqual(
            [recipe.name for recipe in recipes],
            [
                "docx_edit_format",
                "lab_report_from_methodic",
                "xlsx_data_task",
            ],
        )

        for recipe in recipes:
            self.assertTrue(recipe.description)
            self.assertTrue(recipe.when_it_fits)
            self.assertTrue(recipe.required_inputs)
            self.assertTrue(recipe.build_steps)
            self.assertTrue(recipe.checks)
            self.assertIsInstance(recipe.prompt_version, dict)

            for field in recipe.fields:
                self.assertGreater(field["word_limit"], 0)

            self.assertEqual(
                validate_spec(recipe, recipe.example_spec),
                [],
                recipe.name,
            )

            for prompt_name, version in recipe.prompt_version.items():
                prompts.load_prompt(prompt_name, version)

    def test_recipe_schema_rejects_missing_required_field(self):
        data = json.loads(
            (recipes_dir() / "lab_report_from_methodic.json").read_text(
                encoding="utf-8"
            )
        )
        del data["checks"]

        problems = validate_recipe(data)

        self.assertTrue(
            any("checks" in problem for problem in problems),
            problems,
        )

    def test_recipe_schema_rejects_bad_check_and_empty_steps(self):
        data = json.loads(
            (recipes_dir() / "lab_report_from_methodic.json").read_text(
                encoding="utf-8"
            )
        )
        data["checks"] = ["magic"]
        data["build_steps"] = []

        problems = validate_recipe(data)

        self.assertTrue(any("checks[0]" in item for item in problems), problems)
        self.assertTrue(any("build_steps" in item for item in problems), problems)

    def test_spec_schema_rejects_unknown_field_and_bad_paths(self):
        recipe = load_recipe("lab_report_from_methodic")

        problems = validate_spec(
            recipe,
            {
                "assignment": "../outside.docx",
                "output": "report.docx",
                "invented": True,
            },
        )

        joined = "\n".join(problems)

        self.assertIn("unknown field 'invented'", joined)
        self.assertIn("$.assignment", joined)
        self.assertIn("$.output", joined)

    def test_spec_schema_rejects_missing_required_fields(self):
        recipe = load_recipe("lab_report_from_methodic")
        problems = validate_spec(recipe, {"assignment": "inputs/a.docx"})

        self.assertTrue(
            any("'output'" in problem for problem in problems),
            problems,
        )

    def test_docx_edit_spec_rejects_outside_paths_and_unknown_fields(self):
        recipe = load_recipe("docx_edit_format")
        spec = json.loads(json.dumps(recipe.example_spec))
        spec["source"] = "other/doc.docx"
        spec["images"][0]["path"] = "output/picture.png"
        spec["steps"] = []

        problems = validate_spec(recipe, spec)
        joined = "\n".join(problems)

        self.assertIn("$.source", joined)
        self.assertIn("$.images[0].path", joined)
        self.assertIn("unknown field 'steps'", joined)

    def test_xlsx_spec_rejects_docx_output_and_bad_cell_address(self):
        recipe = load_recipe("xlsx_data_task")
        spec = json.loads(json.dumps(recipe.example_spec))
        spec["output"] = "output/note.docx"
        spec["sheets"][0]["cells"] = [{"cell": "bad", "value": 1}]
        spec["sheets"][0]["invented"] = True

        problems = validate_spec(recipe, spec)
        joined = "\n".join(problems)

        self.assertIn("$.output", joined)
        self.assertIn("$.sheets[0].cells[0].cell", joined)
        self.assertIn("unknown field 'invented'", joined)

    def test_recipe_summary_names_inputs(self):
        summary = recipe_summary(load_recipe("lab_report_from_methodic"))

        self.assertIn("lab_report_from_methodic", summary)
        self.assertIn("methodic", summary)
        self.assertIn(".pdf", summary)


# ----------------------------------------------------------------------
# Prompt loading
# ----------------------------------------------------------------------


class PromptTests(unittest.TestCase):
    def test_all_prompt_files_load_with_three_sections(self):
        for name in ("recipe_picker", "planner", "field_writer", "repair"):
            prompt = prompts.load_prompt(name, "v1")

            self.assertTrue(prompt.system.strip())
            self.assertTrue(prompt.template.strip())
            self.assertTrue(prompt.settings.strip())
            self.assertEqual(prompt.name, name)
            self.assertEqual(prompt.version, "v1")
            self.assertIn("temperature", prompt.settings.lower())

    def test_template_renders_values_and_rejects_missing(self):
        prompt = prompts.load_prompt("recipe_picker", "v1")
        rendered = prompt.render(
            {
                "brief_summary": "Lab report",
                "file_list": "inputs/methodic.docx",
                "recipe_list": "- lab_report_from_methodic",
            }
        )

        self.assertIn("Lab report", rendered)
        self.assertIn("inputs/methodic.docx", rendered)
        self.assertNotIn("{{", rendered)

        with self.assertRaises(prompts.PromptError):
            prompt.render({"brief_summary": "Lab report"})

    def test_missing_prompt_version_is_an_error(self):
        with self.assertRaises(prompts.PromptError):
            prompts.load_prompt("planner", "v99")

    def test_settings_parse_to_a_mapping(self):
        prompt = prompts.load_prompt("recipe_picker", "v1")
        settings = prompts.parse_settings(prompt.settings)

        self.assertEqual(settings.get("temperature"), "0")


# ----------------------------------------------------------------------
# Router order
# ----------------------------------------------------------------------


class RouterTests(unittest.TestCase):
    def names(self, env, ollama=False):
        return [
            route.name
            for route in router.route_candidates(
                env,
                probe_ollama=lambda url: ollama,
            )
        ]

    def test_order_is_free_first_ending_with_chatbot(self):
        self.assertEqual(
            self.names({}),
            [
                "bundled",
                "ollama",
                "gemini",
                "openrouter-free",
                "chatbot",
            ],
        )

    def test_bundled_qwen_is_first_when_enabled(self):
        env = {
            "OFFICE_AGENT_BUNDLED_MODEL": "1",
            "LLM_PROVIDER": "gemini",
            "LLM_API_KEY": "key",
        }
        route = router.select_route(env, probe_ollama=lambda url: True)

        self.assertEqual(route.name, "bundled")

    def test_ollama_is_second_when_listening(self):
        env = {"LLM_PROVIDER": "gemini", "LLM_API_KEY": "key"}
        route = router.select_route(env, probe_ollama=lambda url: True)

        self.assertEqual(route.name, "ollama")

    def test_ollama_configured_is_ready_without_probe(self):
        env = {"LLM_PROVIDER": "ollama"}
        route = router.select_route(env, probe_ollama=lambda url: False)

        self.assertEqual(route.name, "ollama")

    def test_gemini_free_is_next(self):
        env = {"LLM_PROVIDER": "gemini", "LLM_API_KEY": "key"}
        route = router.select_route(env, probe_ollama=lambda url: False)

        self.assertEqual(route.name, "gemini")

    def test_openrouter_needs_a_free_model(self):
        paid = {
            "LLM_PROVIDER": "openrouter",
            "LLM_API_KEY": "key",
            "LLM_MODEL": "google/gemini-2.0-flash-001",
        }
        free = {
            "LLM_PROVIDER": "openrouter",
            "LLM_API_KEY": "key",
            "LLM_MODEL": "some/model:free",
        }

        self.assertEqual(
            router.select_route(paid, probe_ollama=lambda url: False).name,
            "chatbot",
        )
        self.assertEqual(
            router.select_route(free, probe_ollama=lambda url: False).name,
            "openrouter-free",
        )

    def test_paid_provider_is_never_the_default(self):
        env = {
            "LLM_PROVIDER": "openai",
            "LLM_API_KEY": "key",
            "LLM_MODEL": "gpt-4o-mini",
        }

        self.assertEqual(
            router.select_route(env, probe_ollama=lambda url: False).name,
            "chatbot",
        )

        route = router.select_route({}, probe_ollama=lambda url: False)
        self.assertEqual(route.name, "chatbot")
        self.assertIsNone(router.create_route_llm(route, {}))

    def test_describe_lists_every_route_in_order(self):
        text = router.describe_routes({}, probe_ollama=lambda url: False)

        self.assertIn("bundled", text)
        self.assertIn("chatbot", text)
        self.assertLess(text.index("bundled"), text.index("ollama"))
        self.assertLess(text.index("gemini"), text.index("chatbot"))


# ----------------------------------------------------------------------
# Field writer grounding
# ----------------------------------------------------------------------


class OneReplyLLM:
    def __init__(self, reply: str) -> None:
        self.reply = reply
        self.calls = 0

    def generate(self, messages, **kwargs):
        self.calls += 1
        return self.reply


class FieldWriterTests(unittest.TestCase):
    def field(self, word_limit: int = 20) -> dict:
        return {
            "name": "conclusion",
            "description": "Short conclusion about the real run.",
            "word_limit": word_limit,
        }

    def extracts(self) -> str:
        return "compile exit code 0; console printed hi"

    def test_grounded_field_is_accepted(self):
        llm = OneReplyLLM(
            json.dumps(
                {
                    "text": "Код возврата 0. Программа вывела: «hi».",
                    "missing_facts": [],
                }
            )
        )
        result = field_writer.write_field(
            llm,
            self.field(),
            "Сделать отчёт",
            self.extracts(),
        )

        self.assertTrue(result["accepted"])
        self.assertEqual(result["status"], "ok")
        self.assertEqual(llm.calls, 1)
        self.assertIn("«hi»", result["text"])

    def test_number_not_in_extracts_is_rejected(self):
        llm = OneReplyLLM(
            json.dumps({"text": "Код возврата 7.", "missing_facts": []})
        )
        result = field_writer.write_field(
            llm,
            self.field(),
            "brief",
            self.extracts(),
        )

        self.assertFalse(result["accepted"])
        self.assertEqual(result["status"], "rejected")
        self.assertTrue(
            any("number 7" in item for item in result["reasons"]),
            result["reasons"],
        )

    def test_quote_not_in_extracts_is_rejected(self):
        llm = OneReplyLLM(
            json.dumps(
                {
                    "text": "Код возврата 0. Программа вывела: «bye».",
                    "missing_facts": [],
                }
            )
        )
        result = field_writer.write_field(
            llm,
            self.field(),
            "brief",
            self.extracts(),
        )

        self.assertFalse(result["accepted"])
        self.assertTrue(
            any("«bye»" in item for item in result["reasons"]),
            result["reasons"],
        )

    def test_word_limit_is_enforced(self):
        llm = OneReplyLLM(
            json.dumps(
                {
                    "text": "Код возврата 0 и ещё много лишних слов здесь.",
                    "missing_facts": [],
                }
            )
        )
        result = field_writer.write_field(
            llm,
            self.field(word_limit=3),
            "brief",
            self.extracts(),
        )

        self.assertFalse(result["accepted"])
        self.assertTrue(
            any("limit is 3" in item for item in result["reasons"]),
            result["reasons"],
        )

    def test_placeholder_is_rejected(self):
        llm = OneReplyLLM(
            json.dumps({"text": "TODO код возврата 0", "missing_facts": []})
        )
        result = field_writer.write_field(
            llm,
            self.field(),
            "brief",
            self.extracts(),
        )

        self.assertFalse(result["accepted"])
        self.assertTrue(
            any("placeholder" in item for item in result["reasons"]),
            result["reasons"],
        )

    def test_missing_facts_are_reported_with_accepted_text(self):
        llm = OneReplyLLM(
            json.dumps(
                {
                    "text": "Код возврата 0.",
                    "missing_facts": ["дата запуска"],
                }
            )
        )
        result = field_writer.write_field(
            llm,
            self.field(),
            "brief",
            self.extracts(),
        )

        self.assertTrue(result["accepted"])
        self.assertEqual(result["missing_facts"], ["дата запуска"])

    def test_no_model_skips_without_a_call(self):
        result = field_writer.write_field(
            None,
            self.field(),
            "brief",
            self.extracts(),
        )

        self.assertFalse(result["accepted"])
        self.assertEqual(result["status"], "skipped")
        self.assertTrue(result["reasons"])

    def test_field_without_free_text_skips_the_model(self):
        class Boom:
            def generate(self, *args, **kwargs):
                raise AssertionError("model must not be called")

        field = dict(self.field(), free_text=False)
        result = field_writer.write_field(
            Boom(),
            field,
            "brief",
            self.extracts(),
        )

        self.assertEqual(result["status"], "skipped")

    def test_non_json_reply_is_rejected(self):
        result = field_writer.write_field(
            OneReplyLLM("not json"),
            self.field(),
            "brief",
            self.extracts(),
        )

        self.assertFalse(result["accepted"])
        self.assertEqual(result["status"], "rejected")


# ----------------------------------------------------------------------
# Repair loop limits
# ----------------------------------------------------------------------


class RepairLoopTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"
        make_methodic(self.job / "inputs" / "methodic.docx")
        self.recipe = load_recipe("lab_report_from_methodic")
        self.spec = {
            "assignment": "inputs/methodic.docx",
            "output": "output/report.docx",
            "title": [],
            "allow_untrusted": False,
            "db": {},
            "text_fields": {"conclusion": ""},
        }
        self.profile = build_input_profile(self.job)

    def tearDown(self):
        self._temp.cleanup()

    def test_repair_is_called_at_most_two_times(self):
        llm = ScriptedLLM(
            repair={"status": "fixed", "spec": self.spec, "changed": ["steps"]}
        )
        builds = []

        def build_and_check(spec):
            builds.append(spec)
            return {"ok": False, "failures": ["layout: wrong margin"]}

        result = run_repair_loop(
            self.recipe,
            self.spec,
            self.job,
            self.profile,
            llm,
            build_and_check,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["repair_rounds"], MAX_REPAIR_ROUNDS)
        self.assertEqual(llm.count("You repair a spec"), 2)
        self.assertEqual(len(builds), 3)
        self.assertIn("layout: wrong margin", result["failures"])

    def test_needs_human_stops_after_one_round(self):
        llm = ScriptedLLM(
            repair={"status": "needs_human", "reason": "cannot fix"}
        )

        def build_and_check(spec):
            return {"ok": False, "failures": ["metadata: wrong author"]}

        result = run_repair_loop(
            self.recipe,
            self.spec,
            self.job,
            self.profile,
            llm,
            build_and_check,
        )

        self.assertEqual(result["status"], "needs_human")
        self.assertEqual(result["reason"], "cannot fix")
        self.assertEqual(result["repair_rounds"], 1)
        self.assertEqual(llm.count("You repair a spec"), 1)

    def test_a_fixed_spec_passes_on_the_next_build(self):
        fixed = dict(self.spec, title=["Исправленный отчёт"])
        llm = ScriptedLLM(
            repair={"status": "fixed", "spec": fixed, "changed": ["title"]}
        )
        builds = []

        def build_and_check(spec):
            builds.append(spec)
            if spec.get("title"):
                return {"ok": True, "failures": [], "checks": []}
            return {"ok": False, "failures": ["required_sections: missing"]}

        result = run_repair_loop(
            self.recipe,
            self.spec,
            self.job,
            self.profile,
            llm,
            build_and_check,
        )

        self.assertTrue(result["ok"])
        self.assertEqual(result["repair_rounds"], 1)
        self.assertEqual(result["spec"]["title"], ["Исправленный отчёт"])
        self.assertEqual(len(builds), 2)

    def test_invalid_repaired_spec_is_rejected_and_not_built(self):
        bad = {"assignment": "inputs/methodic.docx"}
        llm = ScriptedLLM(
            repair={"status": "fixed", "spec": bad, "changed": ["output"]}
        )
        builds = []

        def build_and_check(spec):
            builds.append(spec)
            return {"ok": False, "failures": ["spec_match: bad"]}

        result = run_repair_loop(
            self.recipe,
            self.spec,
            self.job,
            self.profile,
            llm,
            build_and_check,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["repair_rounds"], 2)
        self.assertEqual(len(builds), 1)
        self.assertTrue(result["repair_errors"])

    def test_stopped_build_is_not_repaired(self):
        llm = ScriptedLLM(
            repair={"status": "fixed", "spec": self.spec, "changed": []}
        )
        builds = []

        def build_and_check(spec):
            builds.append(spec)
            return {
                "ok": False,
                "stopped": True,
                "status": "stopped",
                "error": "No JDK found",
                "failures": ["No JDK found"],
            }

        result = run_repair_loop(
            self.recipe,
            self.spec,
            self.job,
            self.profile,
            llm,
            build_and_check,
        )

        self.assertEqual(result["status"], "stopped")
        self.assertEqual(result["repair_rounds"], 0)
        self.assertEqual(llm.count("You repair a spec"), 0)
        self.assertEqual(len(builds), 1)


# ----------------------------------------------------------------------
# Spec cache
# ----------------------------------------------------------------------


class SpecCacheTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"
        make_methodic(self.job / "inputs" / "methodic.docx")
        self.recipe = load_recipe("lab_report_from_methodic")
        self.spec = {
            "assignment": "inputs/methodic.docx",
            "output": "output/report.docx",
            "title": [],
            "allow_untrusted": False,
            "db": {},
            "text_fields": {"conclusion": ""},
        }
        self.profile = build_input_profile(self.job)

    def tearDown(self):
        self._temp.cleanup()

    def test_saved_spec_loads_and_invalidates_on_profile_change(self):
        save_cached_spec(
            self.job,
            self.recipe,
            self.profile,
            self.spec,
            {"conclusion": "Код возврата 0."},
            [{"field": "conclusion", "status": "ok"}],
        )

        cached = load_cached_spec(self.job, self.profile)

        self.assertIsNotNone(cached)
        self.assertEqual(cached["recipe"].name, "lab_report_from_methodic")
        self.assertEqual(cached["fields"], {"conclusion": "Код возврата 0."})
        self.assertEqual(
            cached["spec"]["text_fields"],
            {"conclusion": "Код возврата 0."},
        )

        changed = json.loads(json.dumps(self.profile))
        changed["files"][0]["digest"] = "changed"
        self.assertIsNone(load_cached_spec(self.job, changed))
        self.assertIsNone(
            load_cached_spec(self.job, self.profile, "docx_edit_format")
        )

    def test_cache_is_ignored_when_prompt_version_changes(self):
        save_cached_spec(
            self.job,
            self.recipe,
            self.profile,
            self.spec,
            {},
            [],
        )
        path = self.job / "recipe-spec-cache.json"
        data = json.loads(path.read_text(encoding="utf-8"))
        data["prompt_version"]["planner"] = "v2"
        path.write_text(json.dumps(data), encoding="utf-8")

        self.assertIsNone(load_cached_spec(self.job, self.profile))

    def run_first(self):
        code = FakeCode()
        llm = ScriptedLLM()

        with patch(
            "agent.report_pipeline.build_registry",
            return_value=FakeRegistry(code),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            return run_recipe_job(
                self.job,
                brief="Сделать отчёт по методичке",
                llm=llm,
                allow_untrusted=True,
            )

    def test_second_run_reuses_cache_without_a_model_call(self):
        first = self.run_first()

        self.assertTrue(first["ok"], first.get("failures"))
        self.assertFalse(first["from_cache"])
        self.assertTrue(Path(first["cache_path"]).is_file())

        class Boom:
            def generate(self, *args, **kwargs):
                raise AssertionError("model must not be called on a cache hit")

        with patch(
            "agent.report_pipeline.build_registry",
            return_value=FakeRegistry(FakeCode()),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            second = run_recipe_job(
                self.job,
                brief="Сделать отчёт по методичке",
                llm=Boom(),
                allow_untrusted=True,
            )

        self.assertTrue(second["ok"], second.get("failures"))
        self.assertTrue(second["from_cache"])
        self.assertEqual(second["model_route"], "cache")
        self.assertEqual(second["fields"], first["fields"])

    def test_changed_input_invalidates_the_cache(self):
        first = self.run_first()
        self.assertTrue(first["ok"])

        make_methodic(
            self.job / "inputs" / "methodic.docx",
            extra="2. Запустить программу и показать результат.",
        )
        llm = ScriptedLLM()

        with patch(
            "agent.report_pipeline.build_registry",
            return_value=FakeRegistry(FakeCode()),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            second = run_recipe_job(
                self.job,
                brief="Сделать отчёт по методичке",
                llm=llm,
                allow_untrusted=True,
            )

        self.assertTrue(second["ok"], second.get("failures"))
        self.assertFalse(second["from_cache"])
        self.assertEqual(llm.count("You build the spec"), 1)


# ----------------------------------------------------------------------
# Lab report recipe end to end
# ----------------------------------------------------------------------


class LabReportRecipeTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"
        self.methodic = self.job / "inputs" / "methodic.docx"
        make_methodic(self.methodic)
        self.code = FakeCode()

    def tearDown(self):
        self._temp.cleanup()

    def run_job(self, llm, **kwargs):
        with patch(
            "agent.report_pipeline.build_registry",
            return_value=FakeRegistry(self.code),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            return run_recipe_job(
                self.job,
                brief="Сделать отчёт по методичке",
                llm=llm,
                allow_untrusted=True,
                **kwargs,
            )

    def test_lab_report_builds_and_passes_all_checks(self):
        llm = ScriptedLLM()
        result = self.run_job(llm)

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertEqual(result["status"], "ok")
        self.assertTrue(result["checked"])
        self.assertEqual(result["recipe"], "lab_report_from_methodic")
        self.assertEqual(llm.count("You choose one recipe"), 1)
        self.assertEqual(llm.count("You build the spec"), 1)
        self.assertEqual(llm.count("You write one text field"), 1)

        output = Path(result["output"])
        self.assertTrue(output.is_file())
        self.assertEqual(output.name, "report.docx")

        check_names = {item["name"] for item in result["checks"]}
        self.assertEqual(
            check_names,
            {
                "spec_match",
                "required_sections",
                "caption_numbering",
                "metadata",
                "layout",
                "evidence",
            },
        )
        self.assertTrue(all(item["ok"] for item in result["checks"]))

        document = Document(output)
        text = "\n".join(p.text for p in document.paragraphs if p.text.strip())
        headings = [p.text.strip() for p in document.paragraphs if p.text.strip()]

        for heading in (
            "1. Задание",
            "2. Краткая теория",
            "3. Ход работы",
            "4. Код и пояснения",
            "5. Выводы",
        ):
            self.assertIn(heading, headings)

        # TOC field and page number field are in the document.
        self.assertIn('TOC \\o "1-3"', document.element.body.xml)
        self.assertIn("PAGE", document.sections[0].footer._element.xml)

        # Metadata stamping: author sandseed and Microsoft Office Word.
        with zipfile.ZipFile(output) as archive:
            core = archive.read("docProps/core.xml").decode("utf-8")
            app = archive.read("docProps/app.xml").decode("utf-8")
            settings = archive.read("word/settings.xml").decode("utf-8")

        self.assertIn("<dc:creator>sandseed</dc:creator>", core)
        self.assertIn(
            "<cp:lastModifiedBy>sandseed</cp:lastModifiedBy>", core
        )
        self.assertIn(
            "<Application>Microsoft Office Word</Application>", app
        )
        self.assertIn("updateFields", settings)

        # Evidence: real compile exit code and real console line.
        self.assertIn("код возврата 0", text.lower())
        self.assertIn("«hi»", text)

        # The field writer's grounded conclusion is in the report.
        self.assertIn("conclusion", result["fields"])
        self.assertIn(result["fields"]["conclusion"], text)

        self.assertTrue(Path(result["cache_path"]).is_file())

    def test_field_text_that_drops_evidence_is_rejected(self):
        llm = ScriptedLLM(
            field_text="Работа выполнена, программа запущена и проверена."
        )
        result = self.run_job(llm)

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertNotIn("conclusion", result["fields"])

        field = result["field_results"][0]
        self.assertFalse(field["accepted"])
        self.assertEqual(field["status"], "rejected")
        self.assertTrue(
            any("drops the real compile or console" in item for item in field["reasons"]),
            field["reasons"],
        )

        document = Document(result["output"])
        text = "\n".join(p.text for p in document.paragraphs if p.text.strip())

        self.assertNotIn("Работа выполнена", text)
        # Deterministic conclusions still keep the real run evidence.
        self.assertIn("код возврата 0", text.lower())
        self.assertIn("«hi»", text)

    def test_planner_written_text_field_is_ignored(self):
        spec = {
            "assignment": "inputs/methodic.docx",
            "output": "output/report.docx",
            "title": [],
            "allow_untrusted": False,
            "db": {},
            "text_fields": {
                "conclusion": "Этот текст придумал планировщик."
            },
        }
        llm = ScriptedLLM(spec=spec)
        result = self.run_job(llm)

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertEqual(result["ignored_text_fields"], ["conclusion"])

        document = Document(result["output"])
        text = "\n".join(p.text for p in document.paragraphs if p.text.strip())

        self.assertNotIn("придумал планировщик", text)
        self.assertIn("код возврата 0", result["fields"]["conclusion"])

    def test_invalid_planner_spec_stops_before_work(self):
        bad = {
            "assignment": "inputs/methodic.docx",
            "output": "output/report.docx",
            "invented_field": True,
        }

        with patch(
            "agent.report_pipeline.do_work",
            side_effect=AssertionError("work must not run"),
        ):
            result = self.run_job(ScriptedLLM(spec=bad))

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "invalid_spec")
        self.assertIn("invented_field", result["error"])

    def test_escaping_path_is_rejected_before_work(self):
        spec = {
            "assignment": "inputs/../../secret.docx",
            "output": "output/report.docx",
            "title": [],
            "allow_untrusted": False,
            "db": {},
            "text_fields": {"conclusion": ""},
        }

        with patch(
            "agent.report_pipeline.do_work",
            side_effect=AssertionError("work must not run"),
        ):
            result = self.run_job(ScriptedLLM(spec=spec))

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "invalid_spec")
        self.assertIn("leaves the job folder", result["error"])

    def test_output_outside_output_folder_is_rejected(self):
        spec = {
            "assignment": "inputs/methodic.docx",
            "output": "inputs/report.docx",
            "title": [],
            "allow_untrusted": False,
            "db": {},
            "text_fields": {"conclusion": ""},
        }
        result = self.run_job(ScriptedLLM(spec=spec))

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "invalid_spec")

    def test_missing_required_input_has_clear_status(self):
        (self.job / "inputs" / "methodic.docx").unlink()
        result = run_recipe_job(
            self.job,
            brief="Сделать отчёт по методичке",
            recipe="lab_report_from_methodic",
            use_ai=False,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "missing_inputs")
        self.assertIn("methodic", result["error"])

    def test_unconfirmed_code_stops_with_a_clear_error(self):
        with patch.dict(os.environ, {"OFFICE_AGENT_ALLOW_UNTRUSTED": ""}):
            with patch(
                "agent.report_pipeline.build_registry",
                return_value=FakeRegistry(self.code),
            ), patch(
                "agent.report_pipeline._java_tool",
                side_effect=lambda name: f"/usr/bin/{name}",
            ):
                result = run_recipe_job(
                    self.job,
                    brief="Сделать отчёт по методичке",
                    llm=ScriptedLLM(),
                    allow_untrusted=False,
                )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "stopped")
        self.assertIn("--allow-code", result["error"])
        self.assertFalse((self.job / "output" / "report.docx").exists())

    def test_offline_run_builds_report_without_any_model(self):
        with patch(
            "agent.report_pipeline.build_registry",
            return_value=FakeRegistry(self.code),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ):
            result = run_recipe_job(
                self.job,
                brief="Сделать отчёт по методичке",
                use_ai=False,
                allow_untrusted=True,
            )

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertEqual(result["status"], "ok")
        self.assertEqual(result["model_route"], "off")
        self.assertEqual(result["recipe"], "lab_report_from_methodic")
        self.assertEqual(result["field_results"][0]["status"], "skipped")
        self.assertIn("no model", result["field_results"][0]["reasons"][0])

        document = Document(result["output"])
        text = "\n".join(p.text for p in document.paragraphs if p.text.strip())
        self.assertIn("код возврата 0", text.lower())

    def test_repair_prompt_is_used_when_a_check_fails(self):
        llm = ScriptedLLM(
            repair=lambda messages: json.dumps(
                {
                    "status": "fixed",
                    "spec": json.loads(
                        messages[1]["content"]
                        .split("Spec:\n", 1)[1]
                        .split("\n\nFailed checks:", 1)[0]
                    ),
                    "changed": [],
                }
            )
        )
        original = report_engine.check_document
        calls = {"count": 0}

        def flaky_check(*args, **kwargs):
            calls["count"] += 1
            result = original(*args, **kwargs)
            if calls["count"] == 1:
                return {
                    "ok": False,
                    "checks": [
                        {"name": "layout", "ok": False, "messages": ["test"]}
                    ],
                    "failures": ["layout: test failure"],
                }
            return result

        with patch(
            "agent.report_pipeline.build_registry",
            return_value=FakeRegistry(self.code),
        ), patch(
            "agent.report_pipeline._java_tool",
            side_effect=lambda name: f"/usr/bin/{name}",
        ), patch(
            "agent.recipe_pipeline.report_engine.check_document",
            side_effect=flaky_check,
        ):
            result = run_recipe_job(
                self.job,
                brief="Сделать отчёт по методичке",
                llm=llm,
                allow_untrusted=True,
            )

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertEqual(result["repair_rounds"], 1)
        self.assertEqual(llm.count("You repair a spec"), 1)


# ----------------------------------------------------------------------
# Tool recipes and metadata stamping
# ----------------------------------------------------------------------


class ToolRecipeTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"
        (self.job / "inputs").mkdir(parents=True)

    def tearDown(self):
        self._temp.cleanup()

    def _make_image(self) -> Path:
        image = self.job / "inputs" / "picture.png"
        image.write_bytes(PNG_BYTES)
        return image

    def test_docx_edit_recipe_applies_all_requested_edits_and_checks(self):
        source = self.job / "inputs" / "doc.docx"
        document = Document()
        document.add_paragraph("Привет, {{name}}!")
        document.add_paragraph("Постоянный текст")
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Поле"
        table.cell(0, 1).text = "Значение"
        table.cell(1, 0).text = "Старое"
        table.cell(1, 1).text = "1"
        document.save(source)
        before = source.read_bytes()
        self._make_image()

        spec = {
            "source": "inputs/doc.docx",
            "output": "output/edited.docx",
            "replacements": {"{{name}}": "Иван"},
            "header": {
                "text": "Отчёт",
                "footer": "Office Agent",
                "page_numbers": True,
            },
            "images": [
                {
                    "path": "inputs/picture.png",
                    "caption": "Схема",
                    "width_inches": 2,
                }
            ],
            "tables": [
                {
                    "action": "set_cell",
                    "table": 1,
                    "row": 2,
                    "column": 1,
                    "text": "Новое",
                },
                {
                    "action": "append_row",
                    "table": 1,
                    "values": ["Итог", "100"],
                },
                {
                    "action": "add",
                    "headers": ["Поле", "Значение"],
                    "rows": [["Итог", "100"]],
                    "caption": "Итоги",
                },
            ],
            "formatting": {
                "font": "Times New Roman",
                "size": 14,
                "line_spacing": 1.5,
                "alignment": "justify",
                "margins_cm": {
                    "left": 3,
                    "right": 1.5,
                    "top": 2,
                    "bottom": 2,
                },
            },
            "toc": True,
            "text_fields": {"summary": ""},
        }
        field_text = "Документ отредактирован, добавлены рисунок и таблица."
        llm = ScriptedLLM(
            recipe="docx_edit_format",
            spec=spec,
            field_text=field_text,
        )
        result = run_recipe_job(
            self.job,
            brief="Отредактировать документ",
            recipe="docx_edit_format",
            llm=llm,
        )

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertTrue(result["checked"])
        self.assertEqual(result["repair_rounds"], 0)
        self.assertEqual(result["recipe"], "docx_edit_format")

        output = Path(result["output"])
        self.assertTrue(output.is_file())
        self.assertEqual(source.read_bytes(), before)

        edited = Document(output)
        paragraphs = [p.text for p in edited.paragraphs]

        self.assertEqual(paragraphs[0], "Привет, Иван!")
        self.assertEqual(paragraphs[1], "Постоянный текст")
        self.assertEqual(edited.tables[0].cell(1, 0).text, "Новое")
        self.assertEqual(
            [cell.text for cell in edited.tables[0].rows[-1].cells],
            ["Итог", "100"],
        )
        self.assertEqual(
            [cell.text for cell in edited.tables[1].rows[0].cells],
            ["Поле", "Значение"],
        )
        self.assertEqual(
            [cell.text for cell in edited.tables[1].rows[1].cells],
            ["Итог", "100"],
        )
        self.assertTrue(
            any(
                line.startswith("Рисунок 1.") and "Схема" in line
                for line in paragraphs
            ),
            paragraphs,
        )
        self.assertTrue(
            any(
                line.startswith("Таблица 1 —") and "Итоги" in line
                for line in paragraphs
            ),
            paragraphs,
        )
        self.assertIn("Содержание", paragraphs)
        self.assertIn("TOC \\o", edited.element.body.xml)
        self.assertEqual(len(edited.inline_shapes), 1)

        section = edited.sections[0]
        self.assertIn(
            "Отчёт",
            "\n".join(p.text for p in section.header.paragraphs),
        )
        self.assertIn(
            "Office Agent",
            "\n".join(p.text for p in section.footer.paragraphs),
        )
        self.assertIn("PAGE", section.footer._element.xml)

        normal = edited.styles["Normal"]
        self.assertEqual(normal.font.name, "Times New Roman")
        self.assertAlmostEqual(normal.font.size.pt, 14.0, places=1)
        self.assertEqual(normal.paragraph_format.line_spacing, 1.5)
        self.assertAlmostEqual(section.left_margin.cm, 3.0, places=1)
        self.assertAlmostEqual(section.right_margin.cm, 1.5, places=1)
        self.assertAlmostEqual(section.top_margin.cm, 2.0, places=1)
        self.assertAlmostEqual(section.bottom_margin.cm, 2.0, places=1)

        metadata = report_engine.read_office_metadata(output)
        self.assertEqual(metadata["author"], "sandseed")
        self.assertEqual(metadata["last_modified_by"], "sandseed")
        self.assertEqual(metadata["application"], "Microsoft Office Word")
        self.assertEqual(result["fields"]["summary"], field_text)

    def test_docx_edit_stops_when_requested_text_is_missing(self):
        source = self.job / "inputs" / "doc.docx"
        document = Document()
        document.add_paragraph("Привет")
        document.save(source)

        spec = {
            "source": "inputs/doc.docx",
            "output": "output/edited.docx",
            "replacements": {"{{missing}}": "X"},
            "text_fields": {"summary": ""},
        }
        result = run_recipe_job(
            self.job,
            brief="Заменить текст",
            recipe="docx_edit_format",
            llm=ScriptedLLM(recipe="docx_edit_format", spec=spec),
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "stopped")
        self.assertIn("replacement text was not found", result["error"])
        self.assertFalse((self.job / "output" / "edited.docx").exists())

    def test_docx_edit_checks_detect_formatting_and_unrequested_changes(self):
        source = self.job / "inputs" / "doc.docx"
        document = Document()
        document.add_paragraph("Оригинал")
        document.save(source)

        spec = {
            "source": "inputs/doc.docx",
            "output": "output/edited.docx",
            "text_fields": {"summary": ""},
        }
        built = report_engine.build_docx_edit(spec, self.job)
        path = Path(built["path"])
        evidence = {
            "document": {
                "source_paragraphs": built["source_paragraphs"],
                "source_shapes": built["source_shapes"],
            }
        }

        problems = report_engine._check_docx_formatting(
            {"formatting": {"font": "Arial"}}, path
        )

        self.assertTrue(
            any("body font" in item for item in problems), problems
        )
        self.assertEqual(
            report_engine._check_docx_preservation(spec, path, evidence), []
        )

        changed = Document(path)
        changed.paragraphs[0].text = "Изменено"
        changed.save(path)

        problems = report_engine._check_docx_preservation(
            spec, path, evidence
        )

        self.assertTrue(
            any("source paragraph 1 changed" in item for item in problems),
            problems,
        )

    def test_docx_edit_paths_must_stay_in_inputs_and_output(self):
        source = self.job / "inputs" / "doc.docx"
        document = Document()
        document.add_paragraph("{{name}}")
        document.save(source)
        before = source.read_bytes()

        recipe = load_recipe("docx_edit_format")

        with self.assertRaises(RecipeError):
            validate_spec_paths(
                recipe,
                {
                    "source": "inputs/doc.docx",
                    "output": "inputs/doc.docx",
                },
                self.job,
            )

        with self.assertRaises(RecipeError):
            validate_spec_paths(
                recipe,
                {
                    "source": "inputs/doc.docx",
                    "output": "output/edited.docx",
                    "images": [{"path": "inputs/missing.png"}],
                },
                self.job,
            )

        self.assertEqual(source.read_bytes(), before)
        self.assertIn(
            "{{name}}",
            Document(source).paragraphs[0].text,
        )

    def test_xlsx_data_recipe_builds_from_csv_with_formulas_and_metadata(self):
        source = self.job / "inputs" / "sales.csv"
        source.write_text(
            "Region,Revenue\nNorth,100\nSouth,50\n", encoding="utf-8"
        )
        before = source.read_bytes()

        spec = {
            "source": "inputs/sales.csv",
            "output": "output/summary.xlsx",
            "mode": "build",
            "source_sheet": "Data",
            "sheets": [
                {
                    "name": "Data",
                    "action": "create",
                    "headers": ["Region", "Revenue"],
                    "rows": [["North", 100], ["South", 50]],
                    "header_bold": True,
                    "column_widths": {"A": 16, "B": 12},
                },
                {
                    "name": "Summary",
                    "action": "create",
                    "headers": ["Metric", "Value"],
                    "rows": [
                        ["Total", "=SUM(Data!B2:B3)"],
                        ["Average", "=AVERAGE(Data!B2:B3)"],
                    ],
                    "cells": [
                        {"cell": "D1", "value": "=COUNTA(Data!A2:A3)"}
                    ],
                    "header_bold": True,
                    "column_widths": {"A": 16, "B": 12},
                },
            ],
            "text_fields": {"summary": ""},
        }
        field_text = "Книга содержит 2 листа, 4 строки и 3 формулы."
        llm = ScriptedLLM(
            recipe="xlsx_data_task",
            spec=spec,
            field_text=field_text,
        )
        result = run_recipe_job(
            self.job,
            brief="Сумма выручки по регионам",
            recipe="xlsx_data_task",
            llm=llm,
        )

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertTrue(result["checked"])
        self.assertEqual(result["repair_rounds"], 0)
        self.assertEqual(result["recipe"], "xlsx_data_task")
        self.assertEqual(source.read_bytes(), before)

        output = Path(result["output"])
        self.assertTrue(output.is_file())

        workbook = load_workbook(output, data_only=False)
        self.assertEqual(workbook.sheetnames, ["Data", "Summary"])
        self.assertEqual(workbook["Data"]["A1"].value, "Region")
        self.assertEqual(workbook["Data"]["B2"].value, 100)
        self.assertEqual(workbook["Data"]["B3"].value, 50)
        self.assertTrue(workbook["Data"]["A1"].font.bold)
        self.assertEqual(workbook["Data"]["A1"].fill.fill_type, "solid")
        self.assertAlmostEqual(
            workbook["Data"].column_dimensions["A"].width, 16, places=1
        )

        total = workbook["Summary"]["B2"]
        self.assertEqual(total.value, "=SUM(Data!B2:B3)")
        self.assertEqual(total.data_type, "f")
        self.assertEqual(
            workbook["Summary"]["B3"].value, "=AVERAGE(Data!B2:B3)"
        )
        self.assertEqual(workbook["Summary"]["B3"].data_type, "f")
        self.assertEqual(
            workbook["Summary"]["D1"].value, "=COUNTA(Data!A2:A3)"
        )
        self.assertEqual(workbook["Summary"]["D1"].data_type, "f")
        workbook.close()

        metadata = report_engine.read_office_metadata(output)
        self.assertEqual(metadata["author"], "sandseed")
        self.assertEqual(metadata["last_modified_by"], "sandseed")
        self.assertEqual(metadata["application"], "Microsoft Office Excel")
        self.assertEqual(result["fields"]["summary"], field_text)

    def test_xlsx_edit_copies_source_renames_updates_and_adds_rows(self):
        source = self.job / "inputs" / "book.xlsx"
        workbook = Workbook()
        sales = workbook.active
        sales.title = "Sales"
        sales.append(["Region", "Revenue"])
        sales.append(["North", 100])
        sales.append(["South", 50])
        notes = workbook.create_sheet("Notes")
        notes.append(["Keep me"])
        workbook.save(source)
        before = source.read_bytes()

        spec = {
            "source": "inputs/book.xlsx",
            "output": "output/book_edited.xlsx",
            "mode": "edit",
            "rename_sheets": {"Sales": "Data"},
            "sheets": [
                {
                    "name": "Data",
                    "action": "update",
                    "cells": [
                        {"cell": "C1", "value": "Double"},
                        {"cell": "C2", "value": "=B2*2"},
                    ],
                    "rows": [["West", 75]],
                    "header_bold": True,
                },
                {
                    "name": "Totals",
                    "action": "create",
                    "headers": ["Metric", "Value"],
                    "rows": [
                        ["Total", "=SUM(Data!B2:B4)"],
                        ["Double total", "=SUM(Data!C2:C4)"],
                    ],
                    "header_bold": True,
                    "column_widths": {"A": 18, "B": 12},
                },
            ],
            "text_fields": {"summary": ""},
        }
        field_text = "Книга обновлена: 3 листа, 3 строки и 3 формулы."
        llm = ScriptedLLM(
            recipe="xlsx_data_task",
            spec=spec,
            field_text=field_text,
        )
        result = run_recipe_job(
            self.job,
            brief="Обновить книгу продаж",
            recipe="xlsx_data_task",
            llm=llm,
        )

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertTrue(result["checked"])
        self.assertEqual(result["recipe"], "xlsx_data_task")
        self.assertEqual(source.read_bytes(), before)

        output = Path(result["output"])
        edited = load_workbook(output, data_only=False)

        self.assertEqual(edited.sheetnames, ["Data", "Notes", "Totals"])
        self.assertEqual(edited["Data"]["A2"].value, "North")
        self.assertEqual(edited["Data"]["B2"].value, 100)
        self.assertEqual(edited["Data"]["C1"].value, "Double")
        self.assertEqual(edited["Data"]["C2"].value, "=B2*2")
        self.assertEqual(edited["Data"]["C2"].data_type, "f")
        self.assertEqual(edited["Data"]["A4"].value, "West")
        self.assertEqual(edited["Data"]["B4"].value, 75)
        self.assertTrue(edited["Data"]["A1"].font.bold)
        self.assertEqual(edited["Notes"]["A1"].value, "Keep me")
        self.assertEqual(edited["Totals"]["B2"].value, "=SUM(Data!B2:B4)")
        self.assertEqual(edited["Totals"]["B2"].data_type, "f")
        self.assertAlmostEqual(
            edited["Totals"].column_dimensions["A"].width, 18, places=1
        )
        edited.close()

        metadata = report_engine.read_office_metadata(output)
        self.assertEqual(metadata["author"], "sandseed")
        self.assertEqual(metadata["application"], "Microsoft Office Excel")
        self.assertEqual(result["fields"]["summary"], field_text)

    def test_xlsx_formula_check_rejects_precomputed_text(self):
        (self.job / "inputs" / "sales.csv").write_text(
            "Region,Revenue\nNorth,100\nSouth,50\n", encoding="utf-8"
        )
        spec = {
            "source": "inputs/sales.csv",
            "output": "output/summary.xlsx",
            "mode": "build",
            "sheets": [
                {
                    "name": "Summary",
                    "action": "create",
                    "headers": ["Region", "Revenue"],
                    "rows": [
                        ["North", 100],
                        ["South", 50],
                        ["Total", "=SUM(B2:B3)"],
                    ],
                    "header_bold": True,
                }
            ],
            "text_fields": {"summary": ""},
        }
        recipe = load_recipe("xlsx_data_task")
        built = report_engine.build_xlsx_task(spec, self.job)
        output = Path(built["path"])
        evidence = {
            "files": [{"path": str(output)}],
            "xlsx": {
                "sheets": built["sheets"],
                "cells": built["cells"],
                "headers": built["headers"],
                "widths": built["widths"],
            },
        }

        workbook = load_workbook(output)
        workbook["Summary"]["B4"] = 150
        workbook.save(output)
        workbook.close()

        checked = report_engine.check_document(
            recipe, spec, output, evidence=evidence
        )

        self.assertFalse(checked["ok"])
        self.assertTrue(
            any(
                "must hold a real formula" in failure
                for failure in checked["failures"]
            ),
            checked["failures"],
        )

    def test_cli_recipe_runs_both_recipes_from_cached_specs(self):
        source = self.job / "inputs" / "doc.docx"
        document = Document()
        document.add_paragraph("Привет, {{name}}!")
        document.save(source)
        docx_spec = {
            "source": "inputs/doc.docx",
            "output": "output/edited.docx",
            "replacements": {"{{name}}": "Иван"},
            "text_fields": {"summary": ""},
        }
        first = run_recipe_job(
            self.job,
            brief="Заменить имя",
            recipe="docx_edit_format",
            llm=ScriptedLLM(
                recipe="docx_edit_format",
                spec=docx_spec,
                field_text="Имя заменено.",
            ),
        )
        self.assertTrue(first["ok"], first.get("failures"))

        buffer = io.StringIO()

        with redirect_stdout(buffer):
            code = main(
                [
                    "recipe",
                    str(self.job),
                    "--recipe",
                    "docx_edit_format",
                    "--no-ai",
                ]
            )

        self.assertEqual(code, 0, buffer.getvalue())
        self.assertIn("Status: ok", buffer.getvalue())
        self.assertIn("Recipe: docx_edit_format", buffer.getvalue())

        job2 = self.root / "job2"
        (job2 / "inputs").mkdir(parents=True)
        (job2 / "inputs" / "sales.csv").write_text(
            "Region,Revenue\nNorth,100\n", encoding="utf-8"
        )
        xlsx_spec = {
            "source": "inputs/sales.csv",
            "output": "output/summary.xlsx",
            "mode": "build",
            "sheets": [
                {
                    "name": "Summary",
                    "action": "create",
                    "headers": ["Region", "Revenue"],
                    "rows": [["North", 100], ["Total", "=SUM(B2:B2)"]],
                    "header_bold": True,
                }
            ],
            "text_fields": {"summary": ""},
        }
        first = run_recipe_job(
            job2,
            brief="Сумма",
            recipe="xlsx_data_task",
            llm=ScriptedLLM(
                recipe="xlsx_data_task",
                spec=xlsx_spec,
                field_text="Книга собрана.",
            ),
        )
        self.assertTrue(first["ok"], first.get("failures"))

        buffer = io.StringIO()

        with redirect_stdout(buffer):
            code = main(
                [
                    "recipe",
                    str(job2),
                    "--recipe",
                    "xlsx_data_task",
                    "--no-ai",
                ]
            )

        self.assertEqual(code, 0, buffer.getvalue())
        self.assertIn("Status: ok", buffer.getvalue())
        self.assertIn("Recipe: xlsx_data_task", buffer.getvalue())

    def test_offline_picker_matches_a_methodic(self):
        make_methodic(self.job / "inputs" / "methodic.docx")
        profile = build_input_profile(self.job)
        picked = pick_recipe_offline(
            load_recipes(),
            profile,
            "Сделать отчёт по методичке",
        )

        self.assertEqual(picked["recipe"], "lab_report_from_methodic")

    def test_cli_recipe_command_reports_status(self):
        buffer = io.StringIO()
        fake = {
            "ok": True,
            "status": "ok",
            "recipe": "lab_report_from_methodic",
            "output": str(self.job / "output" / "report.docx"),
            "fields": {"conclusion": "Код возврата 0."},
            "missing_facts": [],
            "from_cache": True,
            "failures": [],
        }

        with patch(
            "agent.recipe_pipeline.run_recipe_job",
            return_value=fake,
        ), redirect_stdout(buffer):
            code = main(["recipe", str(self.job), "--no-ai"])

        text = buffer.getvalue()

        self.assertEqual(code, 0)
        self.assertIn("Status: ok", text)
        self.assertIn("lab_report_from_methodic", text)
        self.assertIn("reused from the job cache", text)


class _KnownUsageLLM:
    """A tiny model that sends back provider usage counts."""

    def __init__(
        self,
        reply: str = "abcd",
        usage: dict | None = None,
        model: str = "gpt-4o-mini",
    ) -> None:
        self.reply = reply
        self.usage = usage
        self.model = model
        self.last_usage = None
        self.last_model = None

    def generate(self, prompt, **kwargs):
        self.last_usage = dict(self.usage) if self.usage is not None else None
        return self.reply


class _SilentLLM:
    """A tiny model whose provider sends no usage counts."""

    def __init__(self, reply: str = "abcd") -> None:
        self.reply = reply

    def generate(self, prompt, **kwargs):
        return self.reply


class ModelCostTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"
        (self.job / "inputs").mkdir(parents=True)
        (self.job / "inputs" / "sales.csv").write_text(
            "Region,Revenue\nNorth,100\nSouth,50\n", encoding="utf-8"
        )

    def tearDown(self):
        self._temp.cleanup()

    def _spec(self) -> dict:
        return {
            "source": "inputs/sales.csv",
            "output": "output/summary.xlsx",
            "mode": "build",
            "source_sheet": "Data",
            "sheets": [
                {
                    "name": "Data",
                    "action": "create",
                    "headers": ["Region", "Revenue"],
                    "rows": [["North", 100], ["South", 50]],
                },
                {
                    "name": "Summary",
                    "action": "create",
                    "headers": ["Metric", "Value"],
                    "rows": [["Total", "=SUM(Data!B2:B3)"]],
                },
            ],
            "text_fields": {"summary": ""},
        }

    def _run(self, llm):
        return run_recipe_job(
            self.job,
            brief="Sum revenue by region",
            recipe="xlsx_data_task",
            llm=llm,
        )

    def test_price_table_has_a_date_and_paid_providers(self):
        prices = cost.load_prices()

        self.assertTrue(prices.get("date"))

        for provider in ("openai", "gemini", "openrouter"):
            self.assertIn(provider, prices.get("providers", {}))

        for route in ("bundled", "ollama", "gemini", "openrouter-free"):
            self.assertIn(route, prices.get("free_routes", {}))

    def test_provider_counts_are_used_and_reported(self):
        llm = ScriptedLLM(
            recipe="xlsx_data_task",
            spec=self._spec(),
            field_text="Two sheets, one formula.",
            usage={"prompt_tokens": 2000, "completion_tokens": 1000},
            provider="openai",
            model="gpt-4o-mini",
        )
        result = self._run(llm)

        self.assertTrue(result["ok"], result.get("failures"))
        calls = result["model_calls"]

        self.assertEqual(len(calls), 2)

        for call in calls:
            self.assertEqual(call["route"], "injected")
            self.assertEqual(call["provider"], "openai")
            self.assertEqual(call["model"], "gpt-4o-mini")
            self.assertEqual(call["prompt_tokens"], 2000)
            self.assertEqual(call["completion_tokens"], 1000)
            self.assertFalse(call["tokens_estimated"])
            self.assertFalse(call["free"])
            self.assertAlmostEqual(call["cost_usd"], 0.0009, places=8)

        summary = result["model_cost"]

        self.assertEqual(summary["calls"], 2)
        self.assertEqual(summary["prompt_tokens"], 4000)
        self.assertEqual(summary["completion_tokens"], 2000)
        self.assertFalse(summary["tokens_estimated"])
        self.assertAlmostEqual(summary["cost_usd"], 0.0018, places=8)
        self.assertEqual(summary["text"], "about $0.0018 (2 calls)")

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )

        self.assertEqual(report["status"], "ok")
        self.assertTrue(report["checks"])
        self.assertEqual(report["model_cost"]["text"], summary["text"])
        self.assertEqual(len(report["model_calls"]), 2)

        log = (self.job / "run.log").read_text(encoding="utf-8")

        self.assertIn("Status: ok", log)
        self.assertIn("Check spec_match: OK", log)
        self.assertIn("Model cost: about $0.0018 (2 calls)", log)
        self.assertIn("provider=openai", log)

    def test_missing_provider_counts_are_estimated_from_text(self):
        tracker = cost.CostTracker()
        llm = cost.TrackingLLM(
            _SilentLLM(reply="abcd" * 10),
            tracker,
            route="injected",
            provider="openai",
            model="gpt-4o-mini",
        )

        self.assertEqual(llm.generate("hello"), "abcd" * 10)

        call = tracker.calls[0]

        self.assertTrue(call["tokens_estimated"])
        self.assertEqual(call["prompt_tokens"], 2)  # 5 characters / 4
        self.assertEqual(call["completion_tokens"], 10)  # 40 characters / 4
        self.assertIn("tokens estimated from text length", call["note"])
        self.assertAlmostEqual(
            call["cost_usd"],
            2 / 1_000_000 * 0.15 + 10 / 1_000_000 * 0.60,
            places=9,
        )

        summary = tracker.total()

        self.assertTrue(summary["tokens_estimated"])
        self.assertIn("tokens estimated", summary["text"])

    def test_recipe_run_marks_estimated_tokens_without_provider_counts(self):
        llm = ScriptedLLM(
            recipe="xlsx_data_task",
            spec=self._spec(),
            field_text="Two sheets, one formula.",
            provider="openai",
            model="gpt-4o-mini",
        )
        result = self._run(llm)

        self.assertTrue(result["ok"], result.get("failures"))
        summary = result["model_cost"]

        self.assertTrue(summary["tokens_estimated"])
        self.assertGreater(summary["prompt_tokens"], 0)
        self.assertGreater(summary["completion_tokens"], 0)
        self.assertIn("tokens estimated", summary["text"])
        self.assertIn("tokens estimated", result["model_calls"][0]["note"])

    def test_all_free_routes_are_marked_free(self):
        expected = {
            "bundled": "bundled Qwen 3B",
            "ollama": "Ollama",
            "gemini": "Gemini free tier",
            "openrouter-free": "OpenRouter :free",
        }

        for route, label in expected.items():
            tracker = cost.CostTracker()
            inner = _KnownUsageLLM(
                reply="ok",
                usage={"prompt_tokens": 100, "completion_tokens": 50},
                model=f"model-{route}" if route != "openrouter-free" else "x:free",
            )
            llm = cost.TrackingLLM(
                inner,
                tracker,
                route=route,
                provider=cost.default_provider(route),
                model=inner.model,
            )
            llm.generate("hi")

            call = tracker.calls[0]
            summary = tracker.total()

            self.assertTrue(call["free"], route)
            self.assertEqual(call["cost_usd"], 0.0, route)
            self.assertIn("free route", call["note"], route)
            self.assertTrue(summary["free"], route)
            self.assertEqual(summary["cost_usd"], 0.0, route)
            self.assertEqual(
                summary["text"], f"free ({label}, 1 call)"
            )

    def test_bundled_recipe_run_shows_free_with_label_and_call_count(self):
        llm = ScriptedLLM(
            recipe="xlsx_data_task",
            spec=self._spec(),
            field_text="Two sheets, one formula.",
            usage={"prompt_tokens": 20, "completion_tokens": 10},
            provider="bundled",
            model="bundled",
            route="bundled",
        )
        result = self._run(llm)

        self.assertTrue(result["ok"], result.get("failures"))
        self.assertTrue(result["model_cost"]["free"])
        self.assertEqual(
            result["model_cost"]["text"],
            "free (bundled Qwen 3B, 2 calls)",
        )

        log = (self.job / "run.log").read_text(encoding="utf-8")

        self.assertIn(
            "Model cost: free (bundled Qwen 3B, 2 calls)", log
        )

    def test_paid_model_without_a_price_is_not_given_a_made_up_cost(self):
        tracker = cost.CostTracker()
        inner = _KnownUsageLLM(
            reply="ok",
            usage={"prompt_tokens": 1000, "completion_tokens": 500},
            model="unknown-model",
        )
        llm = cost.TrackingLLM(
            inner,
            tracker,
            route="injected",
            provider="openai",
            model="unknown-model",
        )
        llm.generate("hi")

        call = tracker.calls[0]
        summary = tracker.total()

        self.assertIsNone(call["cost_usd"])
        self.assertIn("no price in the table", call["note"])
        self.assertIsNone(summary["cost_usd"])
        self.assertIn("no price for unknown-model", summary["text"])


if __name__ == "__main__":
    unittest.main()
