"""Build and check a Russian lab report DOCX from a finished job folder.

    python scripts/job_report.py --job jobs/first-lab

The script reads ``report-source.json`` in the job folder: the report title,
the prose of the five standard sections, the figures with their captions and
the listing files. The run facts (steps, model calls, wall time) come from
``report.json`` and ``start_epoch.txt``; the check result comes from
``check_result.txt``; file sizes and listings come from ``output/``.

A figure marked ``"crop": true`` is cropped to its non-white content before it
goes into the report: the builder writes the cropped copy to
``output/figures/<name>.png`` and embeds that copy. The source render stays
untouched.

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
from PIL import Image, ImageChops  # noqa: E402

from agent import docbuild, office_build, report_engine, report_source  # noqa: E402
from tools.report import PLACEHOLDERS, ReportTool  # noqa: E402

SECTIONS = [
    "1. Задание",
    "2. Краткая теория",
    "3. Ход работы",
    "4. Код и пояснения",
    "5. Выводы",
]

FIGURE_PAD = 14
WHITE_THRESHOLD = 12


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


def check_from_report(report: dict[str, Any]) -> dict[str, Any]:
    """Check totals from report.json when check_result.txt is absent."""

    check = report.get("check") or {}
    rounds = check.get("rounds") or []
    last = rounds[-1] if rounds else {}
    passed = int(last.get("passed") or 0)
    total = int(last.get("total") or 0)
    failed = int(last.get("failed") or 0)
    files: dict[str, dict[str, int]] = {}

    for name in (report.get("build") or {}).get("files") or []:
        files[str(name)] = {"pass": passed, "fail": failed}

    return {
        "passed": passed,
        "total": total,
        "failed": failed,
        "files": files,
    }


def job_facts(job: Path) -> dict[str, Any]:
    """Real facts of the run, used in the report prose."""

    report = json.loads((job / "report.json").read_text(encoding="utf-8"))
    cost = report.get("model_cost") or {}

    if (job / "check_result.txt").is_file():
        check = parse_check(job / "check_result.txt")
    else:
        check = check_from_report(report)

        if not check["total"]:
            raise ValueError(
                "no check result in report.json or check_result.txt"
            )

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
            replacement = facts.get(key)
            value = value.replace(
                "{" + key + "}", "" if replacement is None else str(replacement)
            )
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


def content_box(
    image: Image.Image,
    pad: int = FIGURE_PAD,
    threshold: int = WHITE_THRESHOLD,
) -> tuple[int, int, int, int]:
    """Box around the non-white pixels, grown by pad and clipped to the image.

    A pixel counts as content when one of its colour channels differs from
    white by more than the threshold. This catches pale cell backgrounds
    that a brightness-only test would miss.
    """

    white = Image.new("RGB", image.size, (255, 255, 255))
    red, green, blue = ImageChops.difference(image, white).split()
    peak = ImageChops.lighter(ImageChops.lighter(red, green), blue)
    mask = peak.point(lambda value: 255 if value > threshold else 0)
    box = mask.getbbox()

    if box is None:
        raise ValueError("figure is blank: no content on the white background")

    left, top, right, bottom = box
    return (
        max(0, left - pad),
        max(0, top - pad),
        min(image.width, right + pad),
        min(image.height, bottom + pad),
    )


def crop_figure(source: Path, target: Path, pad: int = FIGURE_PAD) -> dict[str, int]:
    """Crop white margins around the content of a PNG; write the copy to target."""

    with Image.open(source) as opened:
        if opened.format != "PNG":
            raise ValueError(f"crop supports PNG figures only: {source.name}")

        if "A" in opened.getbands() or "transparency" in opened.info:
            rgba = opened.convert("RGBA")
            flat = Image.new("RGB", rgba.size, (255, 255, 255))
            flat.paste(rgba, mask=rgba.split()[-1])
            image = flat
        else:
            image = opened.convert("RGB")

    cropped = image.crop(content_box(image, pad))
    target.parent.mkdir(parents=True, exist_ok=True)
    cropped.save(target, format="PNG", optimize=True)

    return {
        "source_width": image.width,
        "source_height": image.height,
        "width": cropped.width,
        "height": cropped.height,
    }


def inside_job(job: Path, raw: Any, label: str) -> Path:
    """Resolve a config path inside the job folder; reject anything outside."""

    if not isinstance(raw, str) or not raw.strip():
        raise ValueError(f"{label} path is missing")

    path = (job / raw).resolve()

    try:
        path.relative_to(job)
    except ValueError:
        raise ValueError(f"{label} path must stay inside the job folder: {raw}") from None

    return path


def figure_blocks(
    job: Path,
    output: Path,
    items: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Image blocks with absolute paths; fail if a picture is missing or blank."""

    blocks: list[dict[str, Any]] = []

    for item in items:
        caption = item.get("caption")

        if not isinstance(caption, str) or not caption.strip():
            raise ValueError(f"figure has no caption: {item.get('path', '?')}")

        path = inside_job(job, item.get("path"), "figure")

        if not path.is_file():
            raise ValueError(f"figure not found: {item['path']}")

        if item.get("crop"):
            pad = int(item.get("crop_pad", FIGURE_PAD))
            path = output / "figures" / path.name
            crop_figure(job / item["path"], path, pad)

        block: dict[str, Any] = {
            "type": "image",
            "path": str(path),
            "caption": caption,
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

    office_mode = config.get("section4_kind") == "files"
    work_blocks = paragraphs(config.get("work", []))
    work_blocks += figure_blocks(job, output, config.get("run_figures", []))

    if config.get("include_results_table", True):
        rows = []
        entries = list(config.get("listings", []))

        if office_mode:
            entries = [
                {"path": "output/" + str(item["file"])}
                for item in config.get("file_structure", [])
            ]

        for entry in entries:
            name = Path(entry["path"]).name
            size = (output / name).stat().st_size
            counts = check["files"].get(name, {})
            passed = counts.get("pass", 0)
            failed = counts.get("fail", 0)
            rows.append([name, size, f"{passed} pass / {failed} fail"])

        work_blocks.append(
            {
                "type": "table",
                "headers": config.get("results_headers")
                or ["Файл", "Размер, байт", "Проверки check_lab7.py"],
                "rows": rows,
                "caption": config.get(
                    "results_caption", "Результаты проверки файлов"
                ),
                "bold_header": True,
            }
        )

    work_blocks += figure_blocks(job, output, config.get("result_figures", []))
    sections.append({"heading": SECTIONS[2], "blocks": work_blocks})

    code_blocks = paragraphs(config.get("code_intro", []))
    section4_heading = config.get("section4_heading") or SECTIONS[3]

    if office_mode:
        structure_rows = [
            [
                str(item.get("file")),
                str(item.get("contents")),
                str(item.get("size", "")),
            ]
            for item in config.get("file_structure") or []
        ]

        if structure_rows:
            code_blocks.append(
                {
                    "type": "table",
                    "headers": ["Файл", "Что содержит", "Размер, байт"],
                    "rows": structure_rows,
                    "caption": config.get("structure_caption", "Структура файла"),
                    "bold_header": True,
                }
            )
    else:
        for entry in config.get("listings", []):
            path = inside_job(job, entry.get("path"), "listing")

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

    sections.append({"heading": section4_heading, "blocks": code_blocks})
    sections.append(
        {"heading": SECTIONS[4], "blocks": paragraphs(config.get("conclusions", []))}
    )

    spec = {
        "title": config["title"],
        "setup": {"preset": "report"},
        "sections": fill(sections, facts),
    }

    leftover = sorted(
        {
            match
            for text in spec_texts(spec)
            for match in re.findall(r"\{[A-Za-z_][A-Za-z0-9_]*\}", text)
        }
    )

    if leftover:
        raise ValueError(
            "unknown placeholders in the report text: " + ", ".join(leftover)
        )

    return spec


def spec_texts(spec: dict[str, Any]):
    """Prose strings of a spec: title, labels, captions and cell texts.

    Source code blocks are skipped: braces in HTML or CSS are not placeholders.
    """

    yield from (str(line) for line in spec.get("title", []))

    for section in spec.get("sections", []):
        if section.get("heading"):
            yield str(section["heading"])

        for block in section.get("blocks", []):
            if block.get("type") == "code":
                continue

            for key in ("text", "caption", "headers", "rows", "items"):
                value = block.get(key)

                if isinstance(value, str):
                    yield value
                elif isinstance(value, list):
                    for item in value:
                        if isinstance(item, list):
                            yield from (str(cell) for cell in item)
                        else:
                            yield str(item)


STRUCTURE_COUNTS = (
    ("columns", "колонок в разделе"),
    ("text_boxes", "текстовых полей"),
    ("wordart", "объектов WordArt"),
    ("shapes", "фигур и графических объектов"),
    ("formulas", "формул"),
    ("tables", "таблиц"),
)


def spec_features(spec: dict[str, Any]) -> dict[str, int]:
    """Feature counts from the structure table of a report spec."""

    features: dict[str, int] = {}

    for section in spec.get("sections", []):
        for block in section.get("blocks", []):
            if block.get("type") != "table":
                continue

            for row in block.get("rows", []):
                for cell in row:
                    text = str(cell)

                    for key, label in STRUCTURE_COUNTS:
                        for match in re.finditer(label + r":\s*(\d+)", text):
                            value = int(match.group(1))

                            if key == "columns":
                                features[key] = max(
                                    int(features.get(key) or 0), value
                                )
                            else:
                                features[key] = (
                                    int(features.get(key) or 0) + value
                                )

    return features


def spec_claim_text(spec: dict[str, Any]) -> str:
    """Report prose that makes claims: no theory, no task list, no tables."""

    parts: list[str] = []

    for section in spec.get("sections", []):
        heading = str(section.get("heading") or "")

        if heading.startswith("2."):
            continue

        for block in section.get("blocks", []):
            kind = block.get("type")

            if kind == "paragraph":
                parts.append(str(block.get("text") or ""))
            elif kind == "bullet_list" and not heading.startswith("1."):
                parts.extend(str(item) for item in block.get("items") or [])

    return "\n".join(parts)


def check_report(spec: dict[str, Any], output_path: Path) -> list[str]:
    """Check the DOCX against the spec, the layout and the job files."""

    failures: list[str] = []
    checked = ReportTool().run("check", {"spec": spec, "path": str(output_path)})

    if not checked.success:
        details = checked.data.get("failures") or [checked.error or "spec check failed"]
        failures += [f"spec: {item}" for item in details]

    section4 = next(
        (
            str(section["heading"])
            for section in spec.get("sections", [])
            if str(section.get("heading") or "").startswith("4.")
        ),
        SECTIONS[3],
    )
    recipe = SimpleNamespace(
        checks=["required_sections", "caption_numbering", "metadata", "layout"],
        required_sections=SECTIONS[:3] + [section4] + SECTIONS[4:],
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
    expected_captions = [
        docbuild.caption_line("figure", number, image["caption"])
        for number, image in enumerate(images, start=1)
    ]

    if len(figure_captions) != len(images):
        failures.append(
            f"figure captions: {len(figure_captions)}, expected {len(images)}"
        )
    elif figure_captions != expected_captions:
        for number, (actual, expected) in enumerate(
            zip(figure_captions, expected_captions), start=1
        ):
            if actual != expected:
                failures.append(
                    f"figure caption {number} is '{actual}', expected '{expected}'"
                )

    for listing in listings:
        source = Path(listing["path"]).read_text(encoding="utf-8-sig").strip()

        if "".join(listing["lines"]) != source:
            failures.append(f"listing differs from its source: {Path(listing['path']).name}")

    chunks = [paragraph.text for paragraph in document.paragraphs]

    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)

    for section in document.sections:
        chunks.extend(paragraph.text for paragraph in section.header.paragraphs)
        chunks.extend(paragraph.text for paragraph in section.footer.paragraphs)

    text = "\n".join(chunks)

    for placeholder in PLACEHOLDERS:
        if placeholder in text:
            failures.append(f"placeholder left in the text: {placeholder}")

    blank_names = office_build.placeholder_fields(text)

    if blank_names:
        failures.append(
            "personal placeholder left in the report text: "
            + ", ".join(blank_names)
        )

    # The report text must not claim a feature (two columns, WordArt, text
    # boxes, shapes, formulas) that the real file structure does not show.
    features = spec_features(spec)

    for problem in report_source.claim_problems(
        spec_claim_text(spec), features
    ):
        failures.append("claim: " + problem)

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

    try:
        config = json.loads(config_path.read_text(encoding="utf-8"))
        facts = job_facts(job)
    except (OSError, ValueError) as exc:
        print(f"Cannot read the job files: {exc}", file=sys.stderr)
        return 2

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

    try:
        spec = build_spec(job, config, facts)
    except (OSError, ValueError) as exc:
        print(f"Cannot build the report spec: {exc}", file=sys.stderr)
        return 2

    spec_path = job / "report-spec.json"
    spec_path.write_text(
        json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    try:
        built = report_engine.build_report_docx(spec, output_path)
        failures = check_report(spec, output_path)
    except (OSError, ValueError) as exc:
        print(f"Cannot build the report: {exc}", file=sys.stderr)
        return 1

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
