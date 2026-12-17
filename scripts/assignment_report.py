"""Make a report from an assignment document.

    python scripts/assignment_report.py \
        --assignment "Лабораторная работа ....pdf" \
        --job jobs/socket-lab \
        --out jobs/socket-lab/output/report.docx

The stages are the ones in agent/report_pipeline.py: read the assignment,
do the work, compose the report, build it, check it. The work really runs:
the Java classes from the assignment are compiled and started, and the
console blocks hold their real output. When the work cannot run, the script
stops with the reason and writes nothing.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from agent.report_pipeline import run  # noqa: E402


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--assignment",
        type=Path,
        required=True,
        help="The assignment PDF or DOCX.",
    )
    parser.add_argument(
        "--job",
        type=Path,
        default=None,
        help="Job folder for the sources, evidence and spec.",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=None,
        help="Where to write the report DOCX.",
    )
    parser.add_argument(
        "--allow-code",
        action="store_true",
        help=(
            "Confirm that the assignment's Java code may run on this "
            "machine."
        ),
    )
    parser.add_argument(
        "--no-ai",
        action="store_true",
        help="Do not use the configured model for report prose.",
    )
    parser.add_argument("--db-host", default=None)
    parser.add_argument("--db-port", default=None)
    parser.add_argument("--db-user", default=None)
    parser.add_argument("--db-password", default=None)
    parser.add_argument("--db-name", default=None)

    arguments = parser.parse_args()

    assignment = arguments.assignment.expanduser().resolve()

    if not assignment.is_file():
        print(f"Assignment not found: {assignment}", file=sys.stderr)
        return 2

    job = (
        arguments.job.expanduser().resolve()
        if arguments.job
        else ROOT / "jobs" / assignment.stem[:40]
    )
    output = (
        arguments.out.expanduser().resolve()
        if arguments.out
        else job / "output" / "report.docx"
    )

    print(f"assignment: {assignment.name}", flush=True)
    print(f"job:        {job}", flush=True)

    db = {
        "host": arguments.db_host,
        "port": arguments.db_port,
        "user": arguments.db_user,
        "password": arguments.db_password,
        "database": arguments.db_name,
    }

    try:
        result = run(
            assignment,
            job,
            output,
            allow_untrusted=arguments.allow_code,
            db=db,
            use_ai=False if arguments.no_ai else None,
        )
    except RuntimeError as error:
        print(f"stopped: {error}", file=sys.stderr)
        return 1

    print(f"spec:       {result['spec_path']}", flush=True)
    print(
        "assignment: "
        f"{result['assignment']['tasks']} task(s), "
        f"listings {', '.join(result['assignment']['listings']) or 'none'}, "
        f"{result['assignment']['images']} picture(s)",
        flush=True,
    )
    print(
        "evidence:   "
        f"compiled {', '.join(result['evidence']['files'])}, "
        f"exit {result['evidence']['compile_exit']}, "
        f"console {', '.join(result['evidence']['console']) or 'none'}",
        flush=True,
    )
    print(f"report:     {result['path']}", flush=True)
    print(
        "check:      "
        + (
            "matches the spec"
            if result["checked"]
            else "; ".join(result["failures"])
        ),
        flush=True,
    )

    return 0 if result["checked"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
