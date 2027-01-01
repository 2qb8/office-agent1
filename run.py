from __future__ import annotations

import argparse
import getpass
import os
import sys
from pathlib import Path

from agent import __version__
from agent.registry import build_registry
from agent.runtime import AgentRuntime
from agent.spec import SPEC_TEMPLATE

__all__ = ["build_registry", "main"]


# ----------------------------------------------------------------------
# Commands
# ----------------------------------------------------------------------


def command_run(
    job_directory: str,
    use_ai: bool | None = None,
) -> int:
    job_path = Path(job_directory)

    try:
        runtime = AgentRuntime(
            job_path,
            build_registry(),
        )

        state = runtime.run(use_ai=use_ai)

    except Exception as exc:
        print()
        print(f"FATAL ERROR: {exc}")
        return 1

    outputs = runtime.output_files(state)

    print()

    if outputs:
        print("Generated files:")

        for path in outputs:
            print(f"  {path}")

        print()

    print(f"Job status: {state.status.value}")

    if state.failed_steps:
        failed = state.failed_steps[-1]

        print(f"Failed steps: {', '.join(state.failed_steps)}")
        print(f"Log: {runtime.job_path / 'run.log'}")

        result = state.results.get(failed)

        if result and result.error:
            print(f"Reason: {result.error}")

        return 1

    return 0


def command_init(
    job_directory: str,
    title: str | None = None,
    spec: bool = False,
) -> int:
    from docx import Document

    job_path = Path(job_directory).resolve()

    instruction_path = job_path / "instruction.docx"

    if instruction_path.exists():
        print(f"Instruction already exists: {instruction_path}")
        print("Delete it first if you want to start over.")
        return 1

    for name in ("inputs", "output", "evidence"):
        (job_path / name).mkdir(parents=True, exist_ok=True)

    document = Document()

    document.add_heading(
        title or f"Job: {job_path.name}",
        level=1,
    )

    if spec:
        document.add_paragraph(
            "Edit the YAML block below to describe every step by hand, "
            "then save the file."
        )

        document.add_paragraph(
            f"Run it with: python run.py {job_path.name}"
        )

        document.add_paragraph("```yaml")

        for line in SPEC_TEMPLATE.strip().splitlines():
            document.add_paragraph(line)

        document.add_paragraph("```")
    else:
        document.add_paragraph(
            "Describe the job below the way you would explain it to a "
            "colleague: what the finished files should be, which inputs "
            "to use, and the rules that matter. Replace these lines."
        )

        document.add_paragraph("What I need:")

        for line in (
            "the finished file, for example output/summary.xlsx",
            "every other file the job should produce",
        ):
            document.add_paragraph(line, style="List Bullet")

        document.add_paragraph(
            f"Run it with: python run.py {job_path.name}"
        )

    document.save(instruction_path)

    print(f"Created job: {job_path}")
    print(f"  instruction: {instruction_path}")
    print("  inputs:      inputs/  (the rest of the packet: reference and source files)")
    print("  outputs:     output/")
    print()
    print("Next: edit the instruction, then run:")
    print(f"  python run.py {job_directory}")

    return 0


def command_report(arguments: argparse.Namespace) -> int:
    """Read a methodic PDF or DOCX and build a checked lab report."""

    from agent.report_pipeline import run as run_assignment

    assignment = Path(arguments.assignment).expanduser().resolve()

    if not assignment.is_file():
        print(f"FATAL ERROR: Assignment not found: {assignment}")
        return 1

    job = (
        Path(arguments.job).expanduser().resolve()
        if arguments.job
        else Path.cwd() / "jobs" / assignment.stem[:40]
    )
    output = (
        Path(arguments.out).expanduser().resolve()
        if arguments.out
        else job / "output" / "report.docx"
    )
    db = {
        "host": arguments.db_host,
        "port": arguments.db_port,
        "user": arguments.db_user,
        "password": arguments.db_password,
        "database": arguments.db_name,
    }

    try:
        result = run_assignment(
            assignment,
            job,
            output,
            allow_untrusted=arguments.allow_code,
            db=db,
            use_ai=False if arguments.no_ai else None,
        )
    except RuntimeError as error:
        print(f"FATAL ERROR: {error}")
        return 1

    print(f"Report: {result['path']}")
    print(
        "Check:  "
        + (
            "matches the spec"
            if result["checked"]
            else "; ".join(result["failures"])
        )
    )

    return 0 if result["checked"] else 1


def command_recipe(arguments: argparse.Namespace) -> int:
    """Run the recipe-first pipeline on a job folder."""

    from agent.recipe_pipeline import run_recipe_job

    result = run_recipe_job(
        Path(arguments.job),
        brief=Path(arguments.brief) if arguments.brief else None,
        recipe=arguments.recipe,
        use_ai=False if arguments.no_ai else None,
        allow_untrusted=arguments.allow_code,
    )

    if result.get("output"):
        print(f"Output: {result['output']}")

    if result.get("recipe"):
        print(f"Recipe: {result['recipe']}")

    print(f"Status: {result['status']}")

    if result.get("from_cache"):
        print("Spec:    reused from the job cache (no model call)")

    if result.get("fields"):
        for name, value in result["fields"].items():
            print(f"Field {name}: {value}")

    for fact in result.get("missing_facts") or []:
        print(f"Missing fact: {fact}")

    failures = result.get("failures") or []

    if failures:
        print("Check:  " + "; ".join(failures))
    elif result.get("error"):
        print(f"Error:  {result['error']}")

    if result.get("request_path"):
        print(f"Request: {result['request_path']}")

    return 0 if result["ok"] else 1


def command_tools() -> int:
    registry = build_registry()

    for name in registry.list_tools():
        tool = registry.get(name)

        print(f"{name}")

        for action in getattr(tool, "actions", ()):
            print(f"  {action}")

    return 0


def command_ai(arguments: argparse.Namespace) -> int:
    from agent import ai_config

    if arguments.action == "setup":
        return ai_setup(arguments)

    if arguments.action == "test":
        return ai_test()

    print(ai_config.describe())

    return 0


def ai_setup(arguments: argparse.Namespace) -> int:
    from agent import ai_config
    from agent.llm_factory import PROVIDERS

    interactive = sys.stdin.isatty()

    provider = arguments.provider

    if provider is None:
        if not interactive:
            print(
                "Interactive setup needs a terminal.\n"
                "Use flags instead, for example:\n"
                "  python run.py ai setup --provider ollama\n"
                "  LLM_API_KEY=... python run.py ai setup "
                "--provider openai"
            )
            return 1

        provider = choose_provider()

    if provider not in PROVIDERS:
        print(
            f"Unknown provider '{provider}'. Choose one of: "
            f"{', '.join(sorted(PROVIDERS))}"
        )
        return 1

    preset = PROVIDERS[provider]

    base_url = arguments.base_url or (
        prompt("Endpoint", preset.base_url) if interactive else ""
    )
    model = arguments.model or (
        prompt("Model", preset.model) if interactive else ""
    )

    base_url = base_url.strip() or preset.base_url
    model = model.strip() or preset.model

    if not base_url or not model:
        print(
            "Provider 'custom' needs --base-url and --model, "
            "for example:\n"
            "  python run.py ai setup --provider custom "
            "--base-url http://localhost:8080/v1 --model my-model"
        )
        return 1

    api_key = os.environ.get("LLM_API_KEY", "").strip()

    if preset.requires_key:
        if not api_key:
            if not interactive:
                print(
                    "Set LLM_API_KEY in the environment and rerun, or "
                    "run this command in a terminal."
                )
                return 1

            api_key = getpass.getpass(
                f"{preset.label} API key (not echoed): "
            ).strip()

            if not api_key:
                print("No API key entered; nothing written.")
                return 1
        else:
            print("Using LLM_API_KEY from the environment.")
    else:
        # Local endpoints need no credentials; never copy an ambient
        # cloud key into a configuration that does not use it.
        api_key = ""

        print(f"{preset.label} needs no API key.")

    values = {
        "LLM_PROVIDER": provider,
        "LLM_BASE_URL": base_url,
        "LLM_MODEL": model,
        "LLM_API_KEY": api_key,
    }

    path = ai_config.write_config(values)

    # Make the status output below reflect what was just written.
    os.environ.update(values)

    print(f"Saved AI configuration to {path}")
    print()
    print(ai_config.describe())

    if arguments.no_test:
        return 0

    config = ai_config.AiConfig(
        provider=provider,
        base_url=base_url.rstrip("/"),
        model=model,
        api_key=api_key,
    )

    check = ai_config.test_connection(config)

    print()

    if check.ok:
        print(f"Connection OK (model replied: {check.summary})")
        return 0

    print(f"Connection failed: {check.summary}")
    return 1


def ai_test() -> int:
    from agent import ai_config

    if not ai_config.configured():
        print("The AI planner is not configured.")
        print()
        print(ai_config.describe())
        return 1

    print("Contacting the AI endpoint...")

    check = ai_config.test_connection(ai_config.resolve())

    if check.ok:
        print(f"Connection OK (model replied: {check.summary})")
        return 0

    print(f"Connection failed: {check.summary}")
    return 1


def command_desk(arguments: argparse.Namespace) -> int:
    """Drive the Windows desktop through DeskDive (MCP over stdio)."""

    from agent import deskdive, router

    if arguments.set_path:
        try:
            target = deskdive.save_deskdive_path(arguments.set_path)
        except ValueError as exc:
            print(f"ERROR: {exc}")
            return 1

        print(f"Saved DeskDive path in {target}")
        print(f"DeskDive path: {deskdive.deskdive_path()}")
        return 0

    job = (
        Path(arguments.job).expanduser().resolve()
        if arguments.job
        else Path.cwd() / "jobs" / "desk"
    )
    env = None

    if arguments.deskdive_path:
        env = dict(os.environ)
        env[deskdive.DESKDIVE_ENV] = arguments.deskdive_path

    if arguments.status:
        path = arguments.deskdive_path or deskdive.deskdive_path(env)
        found = deskdive.deskdive_exists(path, env)
        print(f"DeskDive path: {path} ({'found' if found else 'missing'})")
        print(router.describe_vision_routes(env))
        return 0

    # The MCP process uses the job folder as its working directory.
    try:
        (job / "evidence" / "desktop").mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        print(f"ERROR: could not create the job folder '{job}': {exc}")
        return 1

    if arguments.stop:
        bridge = deskdive.DeskDiveBridge(
            job=job,
            env=env,
            path=arguments.deskdive_path,
        )

        try:
            bridge.start()
            bridge.session_stop()
            print("DeskDive session stopped.")
            return 0
        except deskdive.DeskDiveError as exc:
            print(f"ERROR: {exc}")
            return 1
        finally:
            bridge.close()

    if arguments.goal:
        from agent.desk_agent import run_desk_task

        result = run_desk_task(
            job,
            arguments.goal,
            max_steps=arguments.max_steps,
            env=env,
            use_ai=False if arguments.no_ai else None,
            report=not arguments.no_report,
        )

        print(f"Status: {result['status']}")
        print(f"Steps:  {result['steps']}/{result['max_steps']}")
        print(f"Screenshots: {result['screenshots']}")

        if result.get("model_cost", {}).get("text"):
            print(f"Model cost: {result['model_cost']['text']}")

        if result.get("output"):
            print(f"Last screenshot: {result['output']}")

        if result.get("summary"):
            print(f"Summary: {result['summary']}")

        if result.get("question"):
            print(f"Question: {result['question']}")

        if result.get("error"):
            print(f"Error: {result['error']}")

        return 0 if result["ok"] else 1

    # Default: start a session and show one observation as text.
    from agent.desk_agent import screen_summary

    bridge = deskdive.DeskDiveBridge(
        job=job,
        env=env,
        path=arguments.deskdive_path,
    )

    try:
        bridge.start()
        bridge.session_start("observe screen")
        observation = bridge.observe(max_size=[1024, 640])
        print(screen_summary(observation.get("meta")))

        if observation.get("image_path"):
            print(f"Screenshot: {observation['image_path']}")

        print(
            "Image bytes (base64): "
            f"{len(observation.get('image_base64') or '')}"
        )
        return 0
    except deskdive.DeskDiveError as exc:
        print(f"ERROR: {exc}")
        return 1
    finally:
        if bridge.started:
            try:
                bridge.session_stop()
            except Exception:
                pass
        bridge.close()


def choose_provider() -> str:
    from agent.llm_factory import PROVIDERS

    names = sorted(PROVIDERS)

    print("Choose an AI provider:")

    for index, name in enumerate(names, start=1):
        preset = PROVIDERS[name]

        suffix = "" if preset.requires_key else "  (no key needed)"

        print(f"  {index}. {name:<10} {preset.label}{suffix}")

    while True:
        answer = input("Provider [1]: ").strip() or "1"

        if answer in PROVIDERS:
            return answer

        if answer.isdigit() and 1 <= int(answer) <= len(names):
            return names[int(answer) - 1]

        print("Enter a number from the list, or a provider name.")


def prompt(label: str, default: str) -> str:
    answer = input(f"{label} [{default}]: ").strip()

    return answer or default


# ----------------------------------------------------------------------
# Parser
# ----------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="office-agent",
        description=(
            "Office automation agent: a DOCX instruction in, "
            "DOCX/TXT/XLSX files out."
        ),
    )

    subparsers = parser.add_subparsers(dest="command")

    run_parser = subparsers.add_parser(
        "run",
        help="Run a job directory",
    )
    run_parser.add_argument("job_directory")

    ai_group = run_parser.add_mutually_exclusive_group()
    ai_group.add_argument(
        "--ai",
        dest="use_ai",
        action="store_true",
        help="Always plan with the configured AI model",
    )
    ai_group.add_argument(
        "--no-ai",
        dest="use_ai",
        action="store_false",
        help="Never ask the model; the brief must contain a job spec",
    )
    run_parser.set_defaults(use_ai=None)

    init_parser = subparsers.add_parser(
        "init",
        help="Create a new job directory with an instruction template",
    )
    init_parser.add_argument("job_directory")
    init_parser.add_argument("--title", default=None)
    init_parser.add_argument(
        "--spec",
        action="store_true",
        help="Start from a YAML job spec instead of a prose brief",
    )

    ai_parser = subparsers.add_parser(
        "ai",
        help="Configure or check the AI planner",
    )
    ai_parser.add_argument(
        "action",
        nargs="?",
        choices=["setup", "test"],
        default=None,
    )
    ai_parser.add_argument("--provider", default=None)
    ai_parser.add_argument("--base-url", dest="base_url", default=None)
    ai_parser.add_argument("--model", default=None)
    ai_parser.add_argument(
        "--no-test",
        dest="no_test",
        action="store_true",
        help="Save the configuration without testing the connection",
    )

    report_parser = subparsers.add_parser(
        "report",
        help="Build a checked lab report from a methodic PDF or DOCX",
    )
    report_parser.add_argument("assignment")
    report_parser.add_argument("--job", default=None)
    report_parser.add_argument("--out", default=None)
    report_parser.add_argument(
        "--allow-code",
        action="store_true",
        help=(
            "Confirm that the assignment's Java code may run on this "
            "machine."
        ),
    )
    report_parser.add_argument(
        "--no-ai",
        action="store_true",
        help="Do not use the configured model for report prose.",
    )
    report_parser.add_argument("--db-host", default=None)
    report_parser.add_argument("--db-port", default=None)
    report_parser.add_argument("--db-user", default=None)
    report_parser.add_argument("--db-password", default=None)
    report_parser.add_argument("--db-name", default=None)

    recipe_parser = subparsers.add_parser(
        "recipe",
        help="Build office files from a shipped recipe",
    )
    recipe_parser.add_argument("job")
    recipe_parser.add_argument("--recipe", default=None)
    recipe_parser.add_argument("--brief", default=None)
    recipe_parser.add_argument(
        "--allow-code",
        action="store_true",
        help="Confirm that the assignment's code may run on this machine.",
    )
    recipe_parser.add_argument(
        "--no-ai",
        action="store_true",
        help="Do not call a model; use only local rules and cached specs.",
    )

    desk_parser = subparsers.add_parser(
        "desk",
        help="Drive the Windows desktop through DeskDive (MCP stdio)",
    )
    desk_parser.add_argument("--job", default=None)
    desk_parser.add_argument(
        "--goal",
        default=None,
        help="Run the see-think-act loop for this goal",
    )
    desk_parser.add_argument(
        "--observe",
        action="store_true",
        help="Start a session and print one observation as text (default)",
    )
    desk_parser.add_argument(
        "--status",
        action="store_true",
        help="Show the DeskDive path and vision routes",
    )
    desk_parser.add_argument(
        "--stop",
        action="store_true",
        help="Stop the current DeskDive session",
    )
    desk_parser.add_argument(
        "--max-steps",
        dest="max_steps",
        type=int,
        default=12,
    )
    desk_parser.add_argument(
        "--no-ai",
        dest="no_ai",
        action="store_true",
        help="Do not call a vision model",
    )
    desk_parser.add_argument(
        "--no-report",
        dest="no_report",
        action="store_true",
        help="Passed the lab check but do not write report.docx",
    )
    desk_parser.add_argument(
        "--set-path",
        dest="set_path",
        default=None,
        help="Save the DeskDive executable path",
    )
    desk_parser.add_argument(
        "--deskdive-path",
        dest="deskdive_path",
        default=None,
        help="Use this DeskDive executable for this run",
    )

    subparsers.add_parser(
        "tools",
        help="List tools and their actions",
    )

    parser.add_argument(
        "--version",
        action="version",
        version=f"office-agent {__version__}",
    )

    return parser


def launch_gui() -> int:
    """Open the desktop window (what a double-clicked executable does)."""

    try:
        from gui import main as gui_main
    except Exception as exc:
        print(
            "The desktop window is unavailable "
            f"({exc}).\nUse: office-agent run <job-folder>"
        )
        return 1

    return gui_main()


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)

    if not argv:
        return launch_gui()

    # Backwards compatible: "python run.py <job-directory>".
    # Options such as --version or --help stay on the main parser.
    if (
        argv
        and not argv[0].startswith("-")
        and argv[0]
        not in {
            "run",
            "init",
            "report",
            "recipe",
            "tools",
            "ai",
            "desk",
        }
    ):
        argv.insert(0, "run")

    parser = build_parser()
    arguments = parser.parse_args(argv)

    if arguments.command == "run":
        return command_run(
            arguments.job_directory,
            arguments.use_ai,
        )

    if arguments.command == "init":
        return command_init(
            arguments.job_directory,
            arguments.title,
            arguments.spec,
        )

    if arguments.command == "ai":
        return command_ai(arguments)

    if arguments.command == "report":
        return command_report(arguments)

    if arguments.command == "recipe":
        return command_recipe(arguments)

    if arguments.command == "desk":
        return command_desk(arguments)

    if arguments.command == "tools":
        return command_tools()

    parser.print_help()
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
