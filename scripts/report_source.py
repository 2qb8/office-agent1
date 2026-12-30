"""Write the report text with the AI model and build report.docx.

    python scripts/report_source.py --job jobs/plan-lab11

The job folder must already hold the real facts: methodic.txt, plan.json,
build.json and report.json with the check result. The model writes
report-source.json (the Russian text of the five sections); the script then
builds report.docx and runs the report check. It does not run the lab work.
Exit code 0 means the report was built and passed its check.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from agent import report_source  # noqa: E402


def _save_report_info(job: Path, info: dict) -> None:
    path = job / "report.json"

    if not path.is_file():
        return

    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return

    if isinstance(data, dict):
        data["report"] = info
        path.write_text(
            json.dumps(data, ensure_ascii=False, indent=2, default=str) + "\n",
            encoding="utf-8",
        )


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--job", type=Path, required=True, help="Job folder.")
    parser.add_argument(
        "--attempts",
        type=int,
        default=2,
        help="Model attempts when the reply is not valid (default: 2).",
    )
    arguments = parser.parse_args()
    job = arguments.job.expanduser().resolve()

    info = report_source.finish_report(job, attempts=arguments.attempts)
    _save_report_info(job, info)

    print(f"Report source: {info.get('source')}")
    print(
        f"Model: {info.get('provider') or '-'} / {info.get('model') or '-'}; "
        f"figures: {info.get('figures', 0)}"
    )

    if info.get("figures_note"):
        print(f"Figures note: {info['figures_note']}")

    print(
        f"Report check: {info.get('passed')}/{info.get('total')} "
        f"(failed: {info.get('failed')})"
    )

    if info.get("status") != "done":
        print(f"Report: FAILED - {info.get('error')}", file=sys.stderr)

        for failure in info.get("failures") or []:
            print(f"  - {failure}", file=sys.stderr)

        return 1

    print(
        f"Report: {info.get('path')} "
        f"({info.get('size_bytes')} bytes, tables: {info.get('tables')})"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
