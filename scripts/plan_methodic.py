"""Read a lab methodic PDF and write a work plan with the AI model.

    python scripts/plan_methodic.py --methodic "path/to/methodic.pdf" --job jobs/plan-lab7

Writes into the job folder: methodic.txt (the text the reader got from the
PDF), plan.json (the validated plan and its source) and goal.txt (the goal
for the desk loop). The model comes from the same router as the agent.
This script does not run the desk job.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from agent import methodic_plan  # noqa: E402


def redact_secret(message: str) -> str:
    """Hide the configured API key if a provider error echoes it."""

    try:
        from agent import ai_config

        key = ai_config.resolve().api_key.strip()
    except Exception:
        key = ""

    if key and len(key) >= 8:
        message = message.replace(key, "***")

    return message


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--methodic", type=Path, required=True, help="Methodic PDF.")
    parser.add_argument("--job", type=Path, required=True, help="Job folder to write.")
    parser.add_argument(
        "--attempts",
        type=int,
        default=2,
        help="Model attempts when the reply is not valid (default: 2).",
    )
    arguments = parser.parse_args()

    try:
        result = methodic_plan.create_job_plan(
            arguments.methodic.expanduser(),
            arguments.job.expanduser().resolve(),
            attempts=arguments.attempts,
        )
    except Exception as exc:
        print("ERROR: " + redact_secret(str(exc)), file=sys.stderr)
        return 1

    plan = result["plan"]
    methodic = result["methodic"]
    empty = ", ".join(str(number) for number in methodic["empty_pages"]) or "none"
    needs = (
        ", ".join(str(number) for number in methodic["needs_person_pages"])
        or "none"
    )

    print(
        f"Methodic: {methodic['name']} ({methodic['pages']} page(s), "
        f"pages without text: {empty})"
    )
    print(
        f"Pictures: {methodic['images']} sent to the vision model "
        f"(vision: {'yes' if result['vision'] else 'no'}), "
        f"pages needing a person: {needs}"
    )
    print(
        "Picture files in input/: "
        + (", ".join(result.get("pictures") or []) or "none")
    )

    for note in result.get("picture_notes") or []:
        print(f"Picture rule: step {note} -> needs_person")
    print(f"Model: {result['provider']} / {result['model']}")
    for step in plan["steps"]:
        if step.get("needs_person"):
            print(f"Needs person: step {step['step']} - {step['action']}")
    print(f"Title: {plan['title']}")
    print(
        f"Deliverable: {plan['deliverable']} "
        f"({methodic_plan.DELIVERABLES[plan['deliverable']]})"
    )
    print(
        f"Tasks: {len(plan['tasks'])}, output files: {len(plan['output_files'])}, "
        f"check criteria: {len(plan['check_criteria'])}, steps: {len(plan['steps'])}"
    )
    print("Wrote: " + ", ".join(result["paths"].values()))

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
