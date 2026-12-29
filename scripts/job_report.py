"""Build and check a Russian lab report DOCX from a finished job folder.

    python scripts/job_report.py --job jobs/first-lab

The script reads ``report-source.json`` in the job folder: the report title,
the prose of the five standard sections, the figures with their captions and
the listing files. The run facts (steps, model calls, wall time) come from
``report.json`` and ``start_epoch.txt``; the check result comes from
``check_result.txt``; file sizes and listings come from ``output/``.

It writes ``report-spec.json``, builds ``report.docx`` with the report preset
through ``agent.report_engine``, then checks the DOCX: the spec match, the
sections in order, caption numbering, metadata, layout, the embedded figures
and the absence of placeholders. Exit code 1 means a check failed.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from types import SimpleNamespace
from typing import Any

ROOT = Path(__file__).resolve().parent.parent

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from docx import Document  # noqa: E402

from agent import report_engine  # noqa: E402
from tools.report import PLACEHOLDERS, ReportTool  # noqa: E402

SECTIONS = [
    "1. Задание",
    "2. Краткая теория",
    "3. Ход работы",
    "4. Код и пояснения",
    "5. Выводы",
]


def parse_check(path: Path) -> dict[str, Any]:
    """Read the TOTAL and per-file lines of check_result.txt."""

    text = path.read_text(encoding="utf-8")
    total = re.search(
        r"TOTAL:\s*(\d+)/(\d+)\s+passed,\s*(\d+)\s+failed", text
    )

    if not total:
        raise ValueError(f"no TOTAL line in {path}")

    files: dict[str, dict[str, int]] = {}

    for name, passed, failed in re.findall(
        r"^\s+(\S+):\s+(\d+)\s+pass\s*/\s*(\d+)\s+fail\s*$", text, re.M
    ):
        files[name] = {"pass": int(passed), "fail": int(failed)}

    return {
        "passed": int(total.group(1)),
        "total": int(total.group(2)),
        "failed": int(total.group(3)),
        "files": files,
    }


def job_facts(job: Path) -> dict[str, Any]:
    """Real facts of the run, used in the report prose."""

    report = json.loads((job / "report.json").read_text(encoding="utf-8"))
    cost = report.get("model_cost") or {}
    check = parse_check(job / "check_result.txt")
    wall_seconds = None

    if (job / "start_epoch.txt").is_file():
        start = int((job / "start_epoch.txt").read_text().strip())
        end = int((job / "report.json").stat().st_mtime)
        wall_seconds = end - start

    wall = None

    if wall_seconds is not None:
        wall = (
            f"{wall_seconds // 60} мин {wall_seconds % 60:02d} с "
            f"({wall_seconds} с)"
        )

    return {
        "status": report.get("status", ""),
        "steps": report.get("steps", 0),
        "max_steps": report.get("max_steps", 0),
        "screenshots": report.get("screenshots", 0),
        "calls": cost.get("calls", 0),
        "model_text": cost.get("text", ""),
        "wall": wall,
        "wall_seconds": wall_seconds,
        "check": check,
        "check_total": (
            f"{check['passed']}/{check['total']} "
            f"(ошибок: {check['failed']})"
        ),
    }


def fill(value: Any, facts: dict[str, Any]) -> Any:
    """Replace {steps}, {wall}, {calls}, {check_total} with real facts."""

    if isinstance(value, str):
        for key in ("steps", "screenshots", "calls", "model_text", "wall", "check_total"):
            value = value.replace("{" + key + "}", str(facts.get(key, "")))
        return value
    if isinstance(value, list):
        return [fill(item, facts) for item in value]
    if isinstance(value, dict):
        return {key: fill(item, facts) for key, item in value.items()}
    return value


def wrap_markup(text: str, width: int = 100) -> list[str]:
    """Wrap one-line HTML at tag boundaries; joining must give the source."""

    source = text.strip()
    parts = [part.strip() for part in source.replace("><", ">\n<").splitlines()]
    parts = [part for part in parts if part]
    lines: list[str] = []
    current = ""

    for part in parts:
        if current and len(current) + len(part) > width:
            lines.append(current)
            current = part
        else:
            current += part

    if current:
        lines.append(current)

    if "".join(lines) != source:
        raise ValueError("listing wrap changed the source text")

    return lines


def figure_blocks(job: Path, items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Image blocks with absolute paths; fail if a picture is missing."""

    blocks: list[dict[str, Any]] = []

    for item in items:
        path = (job / item["path"]).resolve()

        if not path.is_file():
            raise ValueError(f"figure not found: {item['path']}")

        block: dict[str, Any] = {
            "type": "image",
            "path": str(path),
            "caption": item["caption"],
        }

        if item.get("width_cm") is not None:
            block["width_cm"] = float(item["width_cm"])

        blocks.append(block)

    return blocks


def paragraphs(items: list[str]) -> list[dict[str, Any]]:
    return [{"type": "paragraph", "text": text} for text in items or []]


def build_spec(job: Path, config: dict[str, Any], facts: dict[str, Any]) -> dict[str, Any]:
    """Turn report-source.json and the job files into a report spec."""

    output = job / "output"
    check = facts["check"]
    sections: list[dict[str, Any]] = []

    task_blocks = paragraphs(config.get("task_intro", []))

    if config.get("tasks"):
        task_blocks.append({"type": "bullet_list", "items": config["tasks"]})

    sections.append({"heading": SECTIONS[0], "blocks": task_blocks})
    sections.append(
        {"heading": SECTIONS[1], "blocks": paragraphs(config.get("theory", []))}
    )

    work_blocks = paragraphs(config.get("work", []))
    work_blocks += figure_blocks(job, config.get("run_figures", []))

    if config.get("include_results_table", True):
        rows = []

        for entry in config.get("listings", []):
            name = Path(entry["path"]).name
            size = (output / name).stat().st_size
            counts = check["files"].get(name, {})
            passed = counts.get("pass", 0)
            failed = counts.get("fail", 0)
            rows.append([name, size, f"{passed} pass / {failed} fail"])

        work_blocks.append(
            {
                "type": "table",
                "headers": ["Файл", "Размер, байт", "Проверки check_lab7.py"],
                "rows": rows,
                "caption": config.get(
                    "results_caption", "Результаты проверки файлов"
                ),
                "bold_header": True,
            }
        )

    work_blocks += figure_blocks(job, config.get("result_figures", []))
    sections.append({"heading": SECTIONS[2], "blocks": work_blocks})

    code_blocks = paragraphs(config.get("code_intro", []))

    for entry in config.get("listings", []):
        path = (job / entry["path"]).resolve()

        if not path.is_file():
            raise ValueError(f"listing not found: {entry['path']}")

        if entry.get("note"):
            code_blocks.append({"type": "paragraph", "text": entry["note"]})

        source = path.read_text(encoding="utf-8-sig")
        lines = wrap_markup(source)
        code_blocks.append(
            {
                "type": "code",
                "path": str(path),
                "lines": lines,
                "caption": entry["caption"],
            }
        )

    sections.append({"heading": SECTIONS[3], "blocks": code_blocks})
    sections.append(
        {"heading": SECTIONS[4], "blocks": paragraphs(config.get("conclusions", []))}
    )

    return {
        "title": config["title"],
        "setup": {"preset": "report"},
        "sections": fill(sections, facts),
    }


def check_report(
    job: Path,
    spec: dict[str, Any],
    output_path: Path,
) -> list[str]:
    """Check the DOCX against the spec, the layout and the job files."""

    failures: list[str] = []
    checked = ReportTool().run("check", {"spec": spec, "path": str(output_path)})

    if not checked.success:
        details = checked.data.get("failures") or [checked.error or "spec check failed"]
        failures += [f"spec: {item}" for item in details]

    recipe = SimpleNamespace(
        checks=["required_sections", "caption_numbering", "metadata", "layout"],
        required_sections=SECTIONS,
    )
    engine = report_engine.check_document(
        recipe, spec, output_path, inner_spec=spec
    )
    failures += [f"engine: {item}" for item in engine["failures"]]

    document = Document(output_path)
    blocks = [block for section in spec["sections"] for block in section["blocks"]]
    images = [block for block in blocks if block["type"] == "image"]
    listings = [block for block in blocks if block["type"] == "code"]

    if len(document.inline_shapes) != len(images):
        failures.append(
            f"embedded figures: {len(document.inline_shapes)}, expected {len(images)}"
        )

    figure_captions = [
        paragraph.text.strip()
        for paragraph in document.paragraphs
        if paragraph.text.strip().startswith("Рисунок ")
    ]

    if len(figure_captions) != len(images):
        failures.append(
            f"figure captions: {len(figure_captions)}, expected {len(images)}"
        )

    for image in images:
        if image["caption"] not in " ".join(figure_captions):
            failures.append(f"figure caption not found: {image['caption']}")

    for listing in listings:
        source = Path(listing["path"]).read_text(encoding="utf-8-sig").strip()

        if "".join(listing["lines"]) != source:
            failures.append(f"listing differs from its source: {Path(listing['path']).name}")

    text = "\n".join(paragraph.text for paragraph in document.paragraphs)

    for placeholder in PLACEHOLDERS:
        if placeholder in text:
            failures.append(f"placeholder left in the text: {placeholder}")

    return failures


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--job", type=Path, required=True, help="Finished job folder.")
    parser.add_argument(
        "--config",
        type=Path,
        default=None,
        help="Report content; default: <job>/report-source.json.",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=None,
        help="Report path; default: from the config, else output/report.docx.",
    )
    parser.add_argument(
        "--allow-failed-check",
        action="store_true",
        help="Build even when check_result.txt has failed checks.",
    )
    arguments = parser.parse_args()

    job = arguments.job.expanduser().resolve()
    config_path = (
        arguments.config.expanduser().resolve()
        if arguments.config
        else job / "report-source.json"
    )

    if not config_path.is_file():
        print(f"Report config not found: {config_path}", file=sys.stderr)
        return 2

    config = json.loads(config_path.read_text(encoding="utf-8"))
    facts = job_facts(job)

    if facts["check"]["failed"] and not arguments.allow_failed_check:
        print(
            "The lab check has failures: "
            + facts["check_total"]
            + ". Fix the files first or pass --allow-failed-check.",
            file=sys.stderr,
        )
        return 2

    output_path = (
        arguments.out.expanduser().resolve()
        if arguments.out
        else job / config.get("output", "output/report.docx")
    )

    spec = build_spec(job, config, facts)
    spec_path = job / "report-spec.json"
    spec_path.write_text(
        json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    built = report_engine.build_report_docx(spec, output_path)
    failures = check_report(job, spec, output_path)

    print(
        f"Built {output_path}: {built['sections']} section(s), "
        f"{built['figures']} figure(s), {built['tables']} table(s), "
        f"{built['listings']} listing(s), {built['size_bytes']} bytes"
    )
    print(
        "Run facts: "
        f"steps={facts['steps']}, screenshots={facts['screenshots']}, "
        f"calls={facts['calls']}, wall={facts['wall_seconds']} s, "
        f"check={facts['check_total']}"
    )

    if failures:
        print(f"Report check: FAIL ({len(failures)} problem(s))")

        for failure in failures:
            print(f"  - {failure}")

        return 1

    print(
        "Report check: PASS (sections, captions, metadata, layout, "
        f"{built['figures']} embedded figure(s), {built['listings']} listing(s), "
        "no placeholders)"
    )

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
