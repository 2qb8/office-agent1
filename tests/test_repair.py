"""A failed step goes back to the planner, at most twice, then the run resumes."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

from docx import Document
from openpyxl import Workbook

from agent.llm import LLM
from agent.registry import build_registry
from agent.runtime import (
    MAX_REPAIRS,
    AgentRuntime,
    PlanValidationError,
    _is_repairable,
    _requested_groups,
)


BRIEF = (
    "Build the totals from inputs/sales.xlsx, worksheet Sales, and write\n"
    "the rows to output/rows.txt."
)

SPEC_WITH_A_WRONG_SHEET = """\
title: Totals
steps:
  - id: read
    tool: excel
    action: read_table
    arguments:
      path: inputs/sales.xlsx
      sheet: Report
"""


def plan_with(sheet: str, prefix: bool = False) -> dict:
    """A plan that reads one sheet; ``prefix`` adds a step before it."""

    steps = []

    if prefix:
        steps.append(
            {
                "id": "start",
                "description": "Start the log",
                "tool": "text",
                "action": "write",
                "arguments": {
                    "output_path": "output/run.txt",
                    "content": "one\n",
                    "mode": "append",
                },
            }
        )

    steps.append(
        {
            "id": "read",
            "description": "Read the sheet",
            "tool": "excel",
            "action": "read_table",
            "arguments": {
                "path": "inputs/sales.xlsx",
                "sheet": sheet,
            },
        }
    )

    steps.append(
        {
            "id": "write",
            "description": "Write the rows",
            "tool": "text",
            "action": "write",
            "arguments": {
                "output_path": "output/rows.txt",
                "headers": "$read.headers",
                "rows": "$read.rows",
            },
        }
    )

    return {"goal": "Totals", "steps": steps}


BROKEN_FILE_PLAN = {
    "goal": "Read a broken workbook",
    "steps": [
        {
            "id": "read",
            "description": "Read the broken file",
            "tool": "excel",
            "action": "read_table",
            "arguments": {
                "path": "inputs/broken.xlsx",
                "sheet": "Sales",
            },
        }
    ],
}


class ScriptedLLM(LLM):
    """Answers with the payloads in order, then repeats the last one."""

    model = "scripted"

    def __init__(self, *payloads) -> None:
        self.payloads = list(payloads)
        self.prompts: list = []

    def generate(self, prompt, temperature=0.0, max_tokens=None):
        self.prompts.append(prompt)

        index = min(len(self.prompts) - 1, len(self.payloads) - 1)

        return json.dumps(self.payloads[index])

    def text_at(self, index: int) -> str:
        """Everything that was sent in one call, flattened."""

        prompt = self.prompts[index]

        if isinstance(prompt, str):
            return prompt

        return "\n".join(
            str(message.get("content", "")) for message in prompt
        )


class RepairTestCase(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.addCleanup(self._temp.cleanup)

        self.job = Path(self._temp.name) / "job"
        self.job.mkdir(parents=True)

        document = Document()

        for line in BRIEF.splitlines():
            document.add_paragraph(line)

        document.save(self.job / "instruction.docx")

        (self.job / "inputs").mkdir()

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Sales"
        sheet.append(["Region", "Units"])
        sheet.append(["LatAm", 32])
        workbook.save(self.job / "inputs" / "sales.xlsx")

    def run_job(self, llm) -> tuple[AgentRuntime, object]:
        runtime = AgentRuntime(self.job, build_registry())

        with mock.patch(
            "agent.runtime.try_create_llm",
            return_value=llm,
        ):
            with redirect_stdout(io.StringIO()):
                state = runtime.run()

        return runtime, state

    def write_brief(self, text: str) -> None:
        document = Document()

        for line in text.splitlines():
            document.add_paragraph(line)

        document.save(self.job / "instruction.docx")

    def saved_plan(self) -> dict:
        return json.loads(
            (self.job / "plan.json").read_text(encoding="utf-8")
        )

    def log(self) -> str:
        return (self.job / "run.log").read_text(encoding="utf-8")


GROUPED_BRIEF = (
    "Total the units per region from inputs/sales.xlsx, worksheet Sales,\n"
    "and write the totals to output/totals.txt."
)

RUSSIAN_GROUPED_BRIEF = (
    "Сумма по клиентам из inputs/sales.xlsx, лист Sales,\n"
    "запиши итоги в output/totals.txt."
)

RUSSIAN_UNGROUPED_BRIEF = (
    "Отчёт по продажам: сложи единицы из inputs/sales.xlsx, лист Sales,\n"
    "и запиши итог в output/totals.txt."
)


def aggregate_plan(group_by: bool = True) -> dict:
    """A plan that sums Units, grouped on request, and writes the totals."""

    arguments = {
        "headers": "$read.headers",
        "rows": "$read.rows",
        "column": "Units",
        "op": "sum",
    }

    if group_by:
        arguments["group_by"] = "Region"

    return {
        "goal": "Totals per region",
        "steps": [
            {
                "id": "read",
                "description": "Read the sheet",
                "tool": "excel",
                "action": "read_table",
                "arguments": {
                    "path": "inputs/sales.xlsx",
                    "sheet": "Sales",
                },
            },
            {
                "id": "totals",
                "description": "Total the units per region",
                "tool": "table",
                "action": "aggregate",
                "arguments": arguments,
            },
            {
                "id": "write",
                "description": "Write the totals",
                "tool": "text",
                "action": "write",
                "arguments": {
                    "output_path": "output/totals.txt",
                    "headers": "$totals.headers",
                    "rows": "$totals.rows",
                },
            },
        ],
    }


PLAN_WITH_UNKNOWN_ACTION = {
    "goal": "Totals",
    "steps": [
        {
            "id": "read",
            "description": "Read the sheet",
            "tool": "excel",
            "action": "read_table",
            "arguments": {"path": "inputs/sales.xlsx", "sheet": "Sales"},
        },
        {
            "id": "append",
            "description": "Add the rows to the text file",
            "tool": "text",
            "action": "append_elements",
            "arguments": {
                "output_path": "output/rows.txt",
                "headers": "$read.headers",
                "rows": "$read.rows",
            },
        },
    ],
}

PLAN_THAT_WRITES_THE_ROWS = {
    "goal": "Totals",
    "steps": [
        PLAN_WITH_UNKNOWN_ACTION["steps"][0],
        {
            "id": "write",
            "description": "Write the rows to the text file",
            "tool": "text",
            "action": "write",
            "arguments": {
                "output_path": "output/rows.txt",
                "headers": "$read.headers",
                "rows": "$read.rows",
            },
        },
    ],
}


class RejectedPlanTests(RepairTestCase):
    """A rejected plan is not retried, and here is why it is not.

    Measured on both bundled models: the revision repeated the same mistake,
    so the attempt cost about 110s and changed nothing. See
    docs/bundled-eval-validation-repair.md.
    """

    def test_a_rejected_plan_costs_exactly_one_call(self):
        llm = ScriptedLLM(PLAN_WITH_UNKNOWN_ACTION, PLAN_THAT_WRITES_THE_ROWS)

        runtime = AgentRuntime(self.job, build_registry())

        with mock.patch(
            "agent.runtime.try_create_llm",
            return_value=llm,
        ):
            with redirect_stdout(io.StringIO()):
                with self.assertRaises(PlanValidationError) as caught:
                    runtime.run()

        # The good second plan is never asked for.
        self.assertEqual(len(llm.prompts), 1)
        self.assertIn("unknown action", str(caught.exception))
        self.assertEqual(runtime.revisions, [])
        self.assertFalse((self.job / "output" / "rows.txt").exists())

    def test_a_spec_is_not_revised(self):
        (self.job / "instruction.txt").write_text(
            "title: Totals\n"
            "steps:\n"
            "  - id: append\n"
            "    tool: text\n"
            "    action: append_elements\n"
            "    arguments: {output_path: output/rows.txt}\n",
            encoding="utf-8",
        )

        runtime = AgentRuntime(self.job, build_registry())

        with mock.patch(
            "agent.runtime.try_create_llm",
            return_value=ScriptedLLM(PLAN_THAT_WRITES_THE_ROWS),
        ):
            with redirect_stdout(io.StringIO()):
                with self.assertRaises(PlanValidationError):
                    runtime.plan()


class RepairableErrorTests(unittest.TestCase):
    def test_wrong_file_type_and_unknown_actions_are_repairable(self):
        for message in (
            "Output must be DOCX: /tmp/job/output/note.md",
            "Expected .xlsx or .xlsm file, got: .csv",
            "Unknown action 'text.append_elements'",
            "step 'a' uses unknown action 'word.send_document'",
            "no such action",
            "Failed to filter rows: Unknown comparison 'is'.",
            "Failed to aggregate rows: Unknown aggregation 'empty'.",
        ):
            self.assertTrue(_is_repairable(message), message)

    def test_a_disk_error_is_not_repairable(self):
        self.assertFalse(_is_repairable("No space left on device"))


class UngroupedAggregateTests(RepairTestCase):
    """An aggregate that groups nothing is a plan the brief cannot accept.

    3B planned this on the invoice brief: five rows summed into one, the
    total right and the table the wrong shape. Inserting a step cannot fix
    it, so the step is failed with a message and sent to the repair loop.
    """

    def test_a_grouped_brief_sends_an_ungrouped_aggregate_back(self):
        self.write_brief(GROUPED_BRIEF)

        llm = ScriptedLLM(
            aggregate_plan(group_by=False),
            aggregate_plan(group_by=True),
        )

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "success")

        # One plan, one revision.
        self.assertEqual(len(llm.prompts), 2)

        request = llm.text_at(1)

        self.assertIn("FAILED STEP: totals", request)
        self.assertIn("no group_by", request)
        self.assertIn("one row per group", request)

        saved = self.saved_plan()

        self.assertEqual(len(saved["revisions"]), 1)
        self.assertEqual(saved["revisions"][0]["step"], "totals")
        self.assertIn("no group_by", saved["revisions"][0]["error"])
        self.assertEqual(saved["steps"][1]["arguments"]["group_by"], "Region")

        text = (self.job / "output" / "totals.txt").read_text(encoding="utf-8")

        self.assertIn("Region", text)
        self.assertIn("Repair attempt 1/2", self.log())

    def test_a_brief_that_asks_for_no_groups_is_left_alone(self):
        llm = ScriptedLLM(aggregate_plan(group_by=False))

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "success")
        self.assertEqual(len(llm.prompts), 1)
        self.assertEqual(self.saved_plan()["revisions"], [])
        self.assertTrue((self.job / "output" / "totals.txt").is_file())

    def test_a_by_that_is_not_a_grouping_is_left_alone(self):
        # "signed off by the manager" says nothing about groups: the one-row
        # total is the plan the brief asked for.
        self.write_brief(
            "Sum the units from inputs/sales.xlsx, worksheet Sales, and write\n"
            "the total to output/totals.txt, signed off by the manager."
        )

        llm = ScriptedLLM(aggregate_plan(group_by=False))

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "success")
        self.assertEqual(len(llm.prompts), 1)
        self.assertEqual(self.saved_plan()["revisions"], [])
        self.assertTrue((self.job / "output" / "totals.txt").is_file())

    def test_a_russian_brief_asking_for_groups_turns_it_back(self):
        self.write_brief(RUSSIAN_GROUPED_BRIEF)

        llm = ScriptedLLM(
            aggregate_plan(group_by=False),
            aggregate_plan(group_by=True),
        )

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "success")
        self.assertEqual(len(llm.prompts), 2)
        self.assertIn("no group_by", llm.text_at(1))
        self.assertIn("one row per group", llm.text_at(1))

        saved = self.saved_plan()

        self.assertEqual(len(saved["revisions"]), 1)
        self.assertEqual(saved["steps"][1]["arguments"]["group_by"], "Region")

    def test_a_russian_po_that_is_not_a_grouping_is_left_alone(self):
        # "Отчёт по продажам" says what the job is about, not that it needs
        # one row per group: the single total is the plan the brief asked for.
        self.write_brief(RUSSIAN_UNGROUPED_BRIEF)

        llm = ScriptedLLM(aggregate_plan(group_by=False))

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "success")
        self.assertEqual(len(llm.prompts), 1)
        self.assertEqual(self.saved_plan()["revisions"], [])
        self.assertTrue((self.job / "output" / "totals.txt").is_file())

    def test_a_revision_that_groups_nothing_again_stops(self):
        self.write_brief(GROUPED_BRIEF)

        llm = ScriptedLLM(aggregate_plan(group_by=False))

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "failed")

        # The revision repeated the ungrouped aggregate, so the second
        # identical call is not made.
        self.assertEqual(len(llm.prompts), 2)
        self.assertEqual(len(self.saved_plan()["revisions"]), 1)
        self.assertIn("with the same error", self.log())


class RequestedGroupsTests(unittest.TestCase):
    """Which "by" and "по" ask for one row per group, in both languages."""

    def test_english_groupings_are_read(self):
        self.assertTrue(_requested_groups("Totals by client"))
        self.assertTrue(_requested_groups("grouped by region"))
        self.assertTrue(_requested_groups("one row per client"))
        self.assertTrue(_requested_groups("a total for each item"))
        self.assertFalse(_requested_groups("total the units, signed off by the manager"))
        self.assertFalse(_requested_groups("sorted by date"))

    def test_russian_groupings_are_read(self):
        self.assertTrue(_requested_groups("Сумма по клиентам"))
        self.assertTrue(_requested_groups("Итоги по регионам"))
        self.assertTrue(_requested_groups("Количество по статусам"))
        self.assertTrue(_requested_groups("Выручка по каждому клиенту"))
        self.assertTrue(_requested_groups("В разрезе регионов"))
        self.assertFalse(_requested_groups("Отчёт по продажам, подписан менеджером"))
        self.assertFalse(_requested_groups("Отсортируй по дате"))

    def test_a_russian_total_followed_by_po_is_not_a_grouping(self):
        # The total is not directly before "по": both sentences want one
        # total, and a group must not be invented for them.
        self.assertFalse(_requested_groups("Сумма отчёта по продажам"))
        self.assertFalse(_requested_groups("Сумма, посчитанная по правилам"))


class RepairTests(RepairTestCase):
    def test_a_wrong_sheet_is_repaired_and_the_run_finishes(self):
        llm = ScriptedLLM(plan_with("Report"), plan_with("Sales"))

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "success")
        self.assertTrue((self.job / "output" / "rows.txt").is_file())

        # One plan, one revision.
        self.assertEqual(len(llm.prompts), 2)

        revision_request = llm.text_at(1)

        self.assertIn("FAILED STEP: read", revision_request)
        self.assertIn("Worksheet not found", revision_request)
        self.assertIn("BRIEF", revision_request)

        saved = self.saved_plan()

        self.assertEqual(saved["source"], "api")
        self.assertEqual(len(saved["revisions"]), 1)

        revision = saved["revisions"][0]

        self.assertEqual(revision["step"], "read")
        self.assertIn("Worksheet not found", revision["error"])
        self.assertEqual(
            [step["id"] for step in revision["replaced"]],
            ["read", "write"],
        )
        self.assertEqual(saved["steps"][0]["arguments"]["sheet"], "Sales")

        self.assertIn("Repair attempt 1/2", self.log())

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )

        self.assertEqual(len(report["revisions"]), 1)

    def test_the_run_stops_after_two_repairs(self):
        llm = ScriptedLLM(
            plan_with("Report"),
            plan_with("Report one"),
            plan_with("Report two"),
        )

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "failed")
        self.assertEqual(len(llm.prompts), 1 + MAX_REPAIRS)
        self.assertIn("Repair attempt 2/2", self.log())

        saved = self.saved_plan()

        self.assertEqual(len(saved["revisions"]), MAX_REPAIRS)
        self.assertEqual(
            [revision["attempt"] for revision in saved["revisions"]],
            [1, 2],
        )
        self.assertFalse((self.job / "output" / "rows.txt").exists())

    def test_a_repeated_failure_stops_the_repairs(self):
        llm = ScriptedLLM(plan_with("Report"))

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "failed")

        # The revision repeated the same wrong sheet, so the second identical
        # call is not made.
        self.assertEqual(len(llm.prompts), 2)
        self.assertEqual(len(self.saved_plan()["revisions"]), 1)
        self.assertIn("with the same error", self.log())
        self.assertNotIn("Repair attempt 2/2", self.log())

    def test_a_broken_file_is_not_a_planning_mistake(self):
        (self.job / "inputs" / "broken.xlsx").write_bytes(b"not a zip")

        llm = ScriptedLLM(BROKEN_FILE_PLAN, plan_with("Sales"))

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "failed")
        self.assertEqual(
            len(llm.prompts),
            1,
            "a corrupt workbook should not be sent back to the planner",
        )
        self.assertIn("Not repairing", self.log())
        self.assertEqual(self.saved_plan()["revisions"], [])

    def test_a_spec_plan_is_never_repaired(self):
        document = Document()

        for line in SPEC_WITH_A_WRONG_SHEET.strip().splitlines():
            document.add_paragraph(line)

        document.save(self.job / "instruction.docx")

        runtime = AgentRuntime(self.job, build_registry())

        with mock.patch(
            "agent.runtime.try_create_llm",
            side_effect=AssertionError("a spec must not be redesigned"),
        ):
            with redirect_stdout(io.StringIO()):
                state = runtime.run()

        self.assertEqual(state.status.value, "failed")
        self.assertIn("not made by a model", self.log())

    def test_a_step_that_already_ran_is_not_run_again(self):
        llm = ScriptedLLM(
            plan_with("Report", prefix=True),
            plan_with("Sales", prefix=True),
        )

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "success")

        # The first step appended once: resuming did not repeat it.
        self.assertEqual(
            (self.job / "output" / "run.txt").read_text(encoding="utf-8"),
            "one\n",
        )

    def test_a_revision_that_rewrites_earlier_steps_is_refused(self):
        wrong = plan_with("Report", prefix=True)

        fixed = plan_with("Sales", prefix=True)
        fixed["steps"][0]["id"] = "begin"

        llm = ScriptedLLM(wrong, fixed)

        runtime, state = self.run_job(llm)

        self.assertEqual(state.status.value, "failed")
        self.assertIn("changed steps that already ran", self.log())
        self.assertEqual(self.saved_plan()["revisions"], [])
        self.assertEqual(
            (self.job / "output" / "run.txt").read_text(encoding="utf-8"),
            "one\n",
        )


if __name__ == "__main__":
    unittest.main()
