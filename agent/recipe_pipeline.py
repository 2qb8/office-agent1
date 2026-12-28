"""Recipe-first, local-first pipeline for office tasks.

Flow for one job folder:

    brief + inputs
      -> local profile (text, tables, OCR code, pictures)
      -> recipe picker (model, or a local match when no model is ready)
      -> planner returns one JSON spec (validated before anything runs)
      -> local builder runs real steps and keeps evidence
      -> field writer fills marked text fields, one small call per field
      -> build and checks (spec, sections, captions, metadata, layout, evidence)
      -> repair prompt on failure, at most two rounds
      -> cache the successful spec in the job; a rerun needs no model

All paths stay inside the job folder, inputs/ is never written, and a
missing fact or a stopped step is reported instead of invented.
"""

from __future__ import annotations

import hashlib
import json
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Mapping

from agent import cost, field_writer, prompts, report_engine, router
from agent.dataflow import ResolutionError, resolve_arguments
from agent.docbuild import clean_text
from agent.job import find_instruction_file
from agent.profile import JOB_FILES, profile_packet
from agent.recipes import (
    Recipe,
    RecipeError,
    field_definitions,
    load_recipe,
    load_recipes,
    mark_model_fields_empty,
    recipe_document,
    recipe_summary,
    require_valid_spec,
    validate_spec,
)
from agent.registry import build_registry
from agent.spec import resolve_job_paths

CACHE_NAME = "recipe-spec-cache.json"
REQUEST_NAME = "recipe-plan-request.md"
CACHE_VERSION = 1
MAX_REPAIR_ROUNDS = 2

METHODIC_SUFFIXES = {".docx", ".pdf"}
DOCX_OUTPUT_SUFFIXES = {".docx", ".xlsx"}

WRITE_IN_PLACE = {
    ("word", "append_elements"),
    ("word", "replace_text"),
    ("word", "set_metadata"),
    ("word", "append_image"),
    ("excel", "append_rows"),
    ("excel", "set_cell"),
    ("excel", "set_range_values"),
    ("excel", "merge_cells"),
    ("excel", "format_header"),
    ("excel", "autofit"),
    ("excel", "add_image"),
    ("excel", "set_metadata"),
    ("text", "write"),
    ("word", "create_document"),
    ("excel", "create_workbook"),
}

PATH_KEYS = {"path", "output_path", "destination_path", "spec_path"}


# ----------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------


def _json_dump(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, indent=2, default=str)


def _parse_json(text: str) -> Any:
    """Parse JSON from a model reply, tolerating fences and leading prose."""

    cleaned = str(text or "").strip()

    if not cleaned:
        raise ValueError("the model returned an empty reply")

    fence = re.search(r"```[A-Za-z0-9_+-]*\s*(.*?)```", cleaned, re.DOTALL)

    candidates = [cleaned]

    if fence:
        candidates.insert(0, fence.group(1).strip())

    start = cleaned.find("{")

    if start >= 0:
        candidates.append(cleaned[start:])

    for candidate in candidates:
        try:
            return json.loads(candidate)
        except json.JSONDecodeError:
            continue

    raise ValueError("the model did not return JSON")


def _call_json(
    llm: Any,
    prompt: prompts.Prompt,
    values: dict[str, Any],
    temperature: float,
    max_tokens: int,
) -> Any:
    user = prompt.render(values)
    messages = [
        {"role": "system", "content": prompt.system},
        {"role": "user", "content": user},
    ]
    reply = llm.generate(
        messages,
        temperature=temperature,
        max_tokens=max_tokens,
    )

    return _parse_json(reply)


def detect_language(*texts: str) -> str:
    joined = " ".join(str(item or "") for item in texts)

    if re.search(r"[А-Яа-яЁё]", joined):
        return "ru"

    return "en"


def _resolve_in_job(
    job: Path,
    raw: Any,
    what: str,
    *,
    write: bool = False,
    under: str | None = None,
) -> Path:
    """Resolve a relative path and keep it inside the job folder."""

    text = str(raw or "").strip()

    if not text:
        raise RecipeError(f"{what}: path is empty")

    if "$" in text:
        raise RecipeError(f"{what}: path is not a literal path: {text}")

    path = Path(text)

    if path.is_absolute():
        raise RecipeError(
            f"{what}: paths inside the job must be relative, got {text}"
        )

    job_root = Path(job).resolve()
    resolved = (job_root / path).resolve()

    try:
        relative = resolved.relative_to(job_root).as_posix()
    except ValueError:
        raise RecipeError(
            f"{what}: path leaves the job folder: {text}"
        ) from None

    if write:
        top = relative.split("/", 1)[0]

        if top not in {"output", "evidence"}:
            raise RecipeError(
                f"{what}: output must go to output/ or evidence/, got {text}"
            )

    if under is not None:
        prefix = under.rstrip("/") + "/"

        if not relative.startswith(prefix):
            raise RecipeError(
                f"{what}: path must be under {under}/, got {text}"
            )

    return resolved


def validate_spec_paths(recipe: Recipe, spec: dict[str, Any], job: Path) -> None:
    """Reject paths outside the job or writes to inputs before any run."""

    if recipe.name == "lab_report_from_methodic":
        assignment = _resolve_in_job(
            job,
            spec.get("assignment"),
            "assignment",
            under="inputs",
        )

        if not assignment.is_file():
            raise RecipeError(f"assignment not found: {spec.get('assignment')}")

        _resolve_in_job(
            job,
            spec.get("output"),
            "output",
            write=True,
            under="output",
        )

        return

    if "source" in spec:
        source = _resolve_in_job(
            job,
            spec.get("source"),
            "source",
            under="inputs",
        )

        if not source.is_file():
            raise RecipeError(f"source file not found: {spec.get('source')}")

    _resolve_in_job(
        job,
        spec.get("output"),
        "output",
        write=True,
        under="output",
    )

    if recipe.name == "docx_edit_format":
        for index, image in enumerate(spec.get("images") or [], start=1):
            image_path = _resolve_in_job(
                job,
                image.get("path"),
                f"images[{index}] path",
                under="inputs",
            )

            if not image_path.is_file():
                raise RecipeError(
                    f"images[{index}] file not found: {image.get('path')}"
                )

    for index, step in enumerate(spec.get("steps") or [], start=1):
        step_id = str(step.get("id") or f"step_{index}")
        tool = str(step.get("tool") or "")
        action = str(step.get("action") or "")
        arguments = step.get("arguments") or {}

        if not isinstance(arguments, dict):
            continue

        for key in PATH_KEYS:
            if key not in arguments:
                continue

            value = arguments[key]

            if not isinstance(value, str):
                continue

            if value.strip().startswith("$"):
                continue

            is_write = key in {"output_path", "destination_path"} or (
                key == "path" and (tool, action) in WRITE_IN_PLACE
            )
            target = _resolve_in_job(
                job,
                value,
                f"step '{step_id}' {key}",
                write=is_write,
            )

            if not is_write and not target.exists():
                relative = target.relative_to(Path(job).resolve()).as_posix()
                top = relative.split("/", 1)[0]

                if top not in {"output", "evidence"}:
                    raise RecipeError(
                        f"step '{step_id}': file not found: {value}"
                    )

            if (tool, action) in WRITE_IN_PLACE and key == "path":
                try:
                    target.relative_to((Path(job).resolve() / "inputs"))
                except ValueError:
                    pass
                else:
                    raise RecipeError(
                        f"step '{step_id}': inputs/ must never be modified "
                        f"(path {value})"
                    )


# ----------------------------------------------------------------------
# Local profile
# ----------------------------------------------------------------------


def _file_digest(path: Path) -> str:
    digest = hashlib.sha256()

    try:
        with path.open("rb") as handle:
            for block in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(block)
    except OSError:
        return ""

    return digest.hexdigest()


def _candidate_input_files(job: Path, brief_path: Path | None) -> list[Path]:
    job = Path(job).resolve()
    found: list[Path] = []
    inputs = job / "inputs"

    if inputs.is_dir():
        found.extend(
            path
            for path in sorted(inputs.rglob("*"))
            if path.is_file()
            and not path.name.startswith(".")
            and not path.name.startswith("~$")
        )

    for path in sorted(job.iterdir()):
        if not path.is_file() or path in found:
            continue

        if path.name.startswith(".") or path.name in JOB_FILES:
            continue

        if path.name in {CACHE_NAME, REQUEST_NAME}:
            continue

        if brief_path is not None and path.resolve() == brief_path.resolve():
            continue

        found.append(path)

    return found


def build_input_profile(
    job: Path,
    brief_path: Path | None = None,
) -> dict[str, Any]:
    """Deterministic profile: text/tables from profile_packet, plus OCR code
    and pictures from any methodic DOCX/PDF under inputs/."""

    job = Path(job).resolve()
    profile = profile_packet(job, brief_path)

    # Our own cache files are not packet content, so they never change the
    # profile fingerprint between a first run and a cached rerun.
    own_files = {CACHE_NAME, REQUEST_NAME}
    profile["files"] = [
        entry
        for entry in profile.get("files", [])
        if str(entry.get("path") or "") not in own_files
        and Path(str(entry.get("path") or "")).name not in own_files
    ]
    profile["totals"]["files"] = len(profile["files"])

    known = {entry.get("path") for entry in profile.get("files", [])}

    for path in _candidate_input_files(job, brief_path):
        try:
            relative = path.resolve().relative_to(job).as_posix()
        except ValueError:
            continue

        if relative in known:
            continue

        profile["files"].append(
            {
                "path": relative,
                "name": path.name,
                "type": "pdf" if path.suffix.lower() == ".pdf" else "other",
                "bytes": path.stat().st_size,
                "digest": _file_digest(path),
            }
        )
        known.add(relative)

    methodics: list[dict[str, Any]] = []
    from agent import report_pipeline

    for entry in list(profile.get("files", [])):
        relative = str(entry.get("path") or "")
        suffix = Path(relative).suffix.lower()
        path = job / relative

        if suffix not in METHODIC_SUFFIXES or not path.is_file():
            continue

        try:
            assignment = report_pipeline.read_assignment(path, job)
        except Exception as exc:
            methodics.append(
                {
                    "path": relative,
                    "error": f"could not read as a methodic: {exc}",
                }
            )
            continue

        tasks = assignment.get("tasks", [])
        listings = assignment.get("listings", [])

        if not tasks and not listings:
            continue

        methodics.append(
            {
                "path": relative,
                "title": assignment.get("title", []),
                "tasks": tasks[:6],
                "task_count": len(tasks),
                "code_classes": [item["class"] for item in listings],
                "code_lines": [
                    {
                        "class": item["class"],
                        "lines": len(item.get("code", "").splitlines()),
                        "ocr": bool(item.get("ocr")),
                    }
                    for item in listings
                ],
                "pictures": len(assignment.get("images", [])),
                "ocr_errors": assignment.get("ocr_errors", [])[:3],
            }
        )

    profile["methodics"] = methodics

    return profile


def _missing_required_inputs(
    recipe: Recipe,
    profile: dict[str, Any],
) -> list[str]:
    suffixes = {
        Path(str(entry.get("path") or entry.get("name") or "")).suffix.lower()
        for entry in profile.get("files", [])
    }
    missing: list[str] = []

    for item in recipe.required_inputs:
        wanted = {str(suffix).lower() for suffix in item["suffixes"]}

        if not (suffixes & wanted):
            missing.append(str(item["name"]))

    return missing


# ----------------------------------------------------------------------
# Brief
# ----------------------------------------------------------------------


def read_brief(
    job: Path,
    brief: str | Path | None,
) -> tuple[str, Path | None]:
    """Return the brief text and its file when the brief is a file."""

    job = Path(job).resolve()

    if isinstance(brief, Path):
        path = brief.expanduser().resolve()

        try:
            path.relative_to(job)
        except ValueError:
            raise RecipeError(
                f"brief must stay inside the job folder: {brief}"
            ) from None

        if not path.is_file():
            raise RecipeError(f"brief not found: {brief}")

        from agent.instructions import read_document

        return read_document(path), path

    if isinstance(brief, str) and brief.strip():
        return brief.strip(), None

    if brief is None:
        try:
            path = find_instruction_file(job)
        except (FileNotFoundError, NotADirectoryError):
            return "", None

        from agent.instructions import read_document

        return read_document(path), path

    return "", None


# ----------------------------------------------------------------------
# Recipe picker and planner
# ----------------------------------------------------------------------


def pick_recipe_with_model(
    llm: Any,
    recipes: list[Recipe],
    brief: str,
    profile: dict[str, Any],
    version: str = "v1",
) -> dict[str, Any]:
    prompt = prompts.load_prompt("recipe_picker", version)
    files = []

    for entry in profile.get("files", []):
        files.append(
            f"- {entry.get('path')} ({entry.get('name')}, {entry.get('type')})"
        )

    for methodic in profile.get("methodics", []):
        files.append(
            "- methodic "
            f"{methodic.get('path')}: classes {methodic.get('code_classes')}, "
            f"pictures {methodic.get('pictures', 0)}"
        )

    answer = _call_json(
        llm,
        prompt,
        {
            "brief_summary": " ".join(str(brief or "").split())[:1500],
            "file_list": "\n".join(files) or "(no files)",
            "recipe_list": "\n".join(recipe_summary(item) for item in recipes),
        },
        temperature=0.0,
        max_tokens=200,
    )

    if not isinstance(answer, dict):
        raise ValueError("the recipe picker did not return an object")

    name = str(answer.get("recipe") or "none").strip()
    missing = answer.get("missing_inputs") or []

    if not isinstance(missing, list):
        missing = []

    return {
        "recipe": name,
        "missing_inputs": [str(item) for item in missing],
        "reason": str(answer.get("reason") or ""),
    }


def pick_recipe_offline(
    recipes: list[Recipe],
    profile: dict[str, Any],
    brief: str,
) -> dict[str, Any]:
    """A local match used when no model is ready: inputs and keywords only."""

    text = " ".join(str(brief or "").lower().split())
    scored: list[tuple[int, str, Recipe]] = []

    for recipe in recipes:
        missing = _missing_required_inputs(recipe, profile)

        if missing:
            continue

        score = 0
        words = set(re.split(r"[^a-z0-9]+", recipe.name.lower())) - {"a", "the"}
        words |= set(re.split(r"[^a-z0-9]+", recipe.title.lower()))

        for word in words:
            if len(word) >= 4 and word in text:
                score += 1

        if recipe.name == "lab_report_from_methodic" and profile.get("methodics"):
            score += 3

        if recipe.name == "xlsx_data_task":
            has_table = any(
                Path(str(entry.get("path") or "")).suffix.lower()
                in {".xlsx", ".csv", ".tsv"}
                for entry in profile.get("files", [])
            )

            if has_table:
                score += 2

        scored.append((score, recipe.name, recipe))

    if not scored:
        return {
            "recipe": "none",
            "missing_inputs": [],
            "reason": "no recipe matches the provided input files",
        }

    scored.sort(key=lambda item: (-item[0], item[1]))
    score, _, chosen = scored[0]

    return {
        "recipe": chosen.name,
        "missing_inputs": [],
        "reason": f"local match by inputs and brief (score {score})",
    }


def _offline_spec(
    recipe: Recipe,
    profile: dict[str, Any],
) -> dict[str, Any] | None:
    """A minimal valid spec for the lab report when no model is configured."""

    if recipe.name != "lab_report_from_methodic":
        return None

    methodics = [
        item
        for item in profile.get("methodics", [])
        if item.get("path") and not item.get("error")
    ]

    if len(methodics) != 1:
        return None

    return {
        "assignment": methodics[0]["path"],
        "output": "output/report.docx",
        "title": [],
        "allow_untrusted": False,
        "db": {},
        "text_fields": {"conclusion": ""},
        "missing_inputs": [],
        "unsupported": [],
    }


def _chatbot_request(
    recipe: Recipe,
    brief: str,
    profile: dict[str, Any],
    version: str,
) -> str:
    prompt = prompts.load_prompt("planner", version)

    return prompt.render(
        {
            "recipe_doc": _json_dump(recipe_document(recipe)),
            "spec_schema": _json_dump(recipe.spec_schema),
            "input_profile": _json_dump(profile)[:12000],
            "brief_text": brief.strip() or "(no brief text)",
            "example_spec": _json_dump(recipe.example_spec),
        }
    )


def plan_spec_with_model(
    llm: Any,
    recipe: Recipe,
    brief: str,
    profile: dict[str, Any],
    version: str = "v1",
) -> dict[str, Any]:
    prompt = prompts.load_prompt("planner", version)

    answer = _call_json(
        llm,
        prompt,
        {
            "recipe_doc": _json_dump(recipe_document(recipe)),
            "spec_schema": _json_dump(recipe.spec_schema),
            "input_profile": _json_dump(profile)[:12000],
            "brief_text": brief.strip() or "(no brief text)",
            "example_spec": _json_dump(recipe.example_spec),
        },
        temperature=0.0,
        max_tokens=1200,
    )

    if not isinstance(answer, dict):
        raise RecipeError("the planner did not return a JSON object")

    cleaned, ignored = mark_model_fields_empty(recipe, answer)
    required_problems = validate_spec(recipe, cleaned)

    if required_problems:
        raise RecipeError(
            "planner spec does not match the recipe schema:\n- "
            + "\n- ".join(required_problems)
        )

    if ignored:
        # Carried to the caller through a key the schema does not allow; the
        # caller pops it before any later validation.
        cleaned["_ignored_text_fields"] = ignored

    return cleaned


# ----------------------------------------------------------------------
# Field extracts
# ----------------------------------------------------------------------


def _extracts_for_field(
    name: str,
    assignment: dict[str, Any] | None,
    evidence: dict[str, Any],
    profile: dict[str, Any] | None,
    step_results: list[dict[str, Any]] | None,
) -> str:
    if assignment is not None:
        facts = {
            "tasks": assignment.get("tasks", []),
            "classes": [
                item.get("class") for item in evidence.get("files", [])
            ],
            "compile": evidence.get("compile", {}),
            "console": evidence.get("console", {}),
            "runs": evidence.get("runs", []),
        }

        return _json_dump(facts)

    facts = {
        "profile": [
            {
                "path": entry.get("path"),
                "type": entry.get("type"),
                "headers": entry.get("header") or entry.get("headers"),
            }
            for entry in (profile or {}).get("files", [])
        ],
        "steps": step_results or [],
        "outputs": evidence.get("files", []),
    }

    return _json_dump(facts)[:12000]


# ----------------------------------------------------------------------
# Repair loop
# ----------------------------------------------------------------------


def request_repair(
    llm: Any,
    recipe: Recipe,
    spec: dict[str, Any],
    failures: list[str],
    profile: dict[str, Any],
    version: str = "v1",
) -> dict[str, Any]:
    prompt = prompts.load_prompt("repair", version)

    try:
        answer = _call_json(
            llm,
            prompt,
            {
                "spec_json": _json_dump(spec),
                "check_errors": "\n".join(f"- {item}" for item in failures),
                "input_profile": _json_dump(profile)[:12000],
            },
            temperature=0.0,
            max_tokens=1200,
        )
    except Exception as exc:
        return {
            "status": "invalid",
            "errors": [f"the repair call failed: {exc}"],
        }

    if not isinstance(answer, dict):
        return {
            "status": "invalid",
            "errors": ["the repair reply is not a JSON object"],
        }

    status = str(answer.get("status") or "fixed").strip().lower()

    if status == "needs_human":
        return {
            "status": "needs_human",
            "reason": str(answer.get("reason") or "the model asked for a person"),
        }

    repaired = answer.get("spec")

    if not isinstance(repaired, dict):
        return {
            "status": "invalid",
            "errors": ["the repair reply has no 'spec' object"],
        }

    problems = validate_spec(recipe, repaired)

    if problems:
        return {
            "status": "invalid",
            "errors": [
                "repaired spec does not match the schema: " + "; ".join(problems)
            ],
        }

    return {
        "status": "fixed",
        "spec": repaired,
        "changed": answer.get("changed") or [],
    }


def run_repair_loop(
    recipe: Recipe,
    spec: dict[str, Any],
    job: Path,
    profile: dict[str, Any],
    llm: Any,
    build_and_check: Callable[[dict[str, Any]], dict[str, Any]],
    max_rounds: int = MAX_REPAIR_ROUNDS,
    prompt_version: str = "v1",
) -> dict[str, Any]:
    """Run build+checks, then ask for repairs at most ``max_rounds`` times."""

    rounds = 0
    repair_errors: list[str] = []
    result = build_and_check(spec)

    if result.get("stopped") or result.get("ok"):
        return {
            **result,
            "spec": spec,
            "repair_rounds": rounds,
            "repair_errors": repair_errors,
        }

    while rounds < max_rounds and not result.get("ok"):
        if llm is None:
            break

        rounds += 1
        repair = request_repair(
            llm,
            recipe,
            spec,
            list(result.get("failures", [])),
            profile,
            prompt_version,
        )

        if repair["status"] == "needs_human":
            return {
                **result,
                "ok": False,
                "status": "needs_human",
                "reason": repair.get("reason", ""),
                "failures": list(result.get("failures", [])),
                "spec": spec,
                "repair_rounds": rounds,
                "repair_errors": repair_errors,
            }

        if repair["status"] != "fixed":
            repair_errors.extend(repair.get("errors", []))
            continue

        candidate = repair["spec"]

        try:
            validate_spec_paths(recipe, candidate, job)
        except RecipeError as exc:
            repair_errors.append(str(exc))
            continue

        spec = candidate
        result = build_and_check(spec)

        if result.get("stopped"):
            break

    status = "ok" if result.get("ok") else "failed"

    if result.get("stopped"):
        status = "stopped"

    return {
        **result,
        "status": status,
        "ok": bool(result.get("ok")),
        "spec": spec,
        "repair_rounds": rounds,
        "repair_errors": repair_errors,
    }


# ----------------------------------------------------------------------
# Spec cache
# ----------------------------------------------------------------------


def _cache_path(job: Path) -> Path:
    return Path(job) / CACHE_NAME


def load_cached_spec(
    job: Path,
    profile: dict[str, Any],
    expected_recipe: str | None = None,
) -> dict[str, Any] | None:
    path = _cache_path(job)

    if not path.is_file():
        return None

    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None

    if not isinstance(data, dict) or data.get("version") != CACHE_VERSION:
        return None

    if expected_recipe is not None and data.get("recipe") != expected_recipe:
        return None

    from agent.profile import fingerprint

    if data.get("fingerprint") != fingerprint(profile):
        return None

    try:
        recipe = load_recipe(str(data.get("recipe")))
    except RecipeError:
        return None

    if data.get("prompt_version") != recipe.prompt_version:
        return None

    spec = data.get("spec")

    if not isinstance(spec, dict) or validate_spec(recipe, spec):
        return None

    return {
        "recipe": recipe,
        "spec": spec,
        "fields": {
            str(key): str(value)
            for key, value in (data.get("fields") or {}).items()
        },
        "field_results": data.get("field_results") or [],
    }


def save_cached_spec(
    job: Path,
    recipe: Recipe,
    profile: dict[str, Any],
    spec: dict[str, Any],
    fields: dict[str, str],
    field_results: list[dict[str, Any]],
) -> Path:
    from agent.profile import fingerprint

    saved_spec = json.loads(json.dumps(spec))
    saved_spec["text_fields"] = dict(fields)

    payload = {
        "version": CACHE_VERSION,
        "recipe": recipe.name,
        "prompt_version": recipe.prompt_version,
        "fingerprint": fingerprint(profile),
        "spec": saved_spec,
        "fields": dict(fields),
        "field_results": field_results,
    }
    path = _cache_path(job)
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True),
        encoding="utf-8",
    )

    return path


# ----------------------------------------------------------------------
# Builders
# ----------------------------------------------------------------------


def _fill_fields(
    recipe: Recipe,
    spec: dict[str, Any],
    brief: str,
    language: str,
    extracts_by_field: dict[str, str],
    llm: Any,
    filled_fields: dict[str, str] | None,
    evidence: dict[str, Any] | None,
) -> tuple[dict[str, str], list[dict[str, Any]]]:
    filled: dict[str, str] = dict(filled_fields or {})
    text_fields = spec.get("text_fields") or {}
    results: list[dict[str, Any]] = []

    for name, definition in field_definitions(recipe).items():
        preset = str(text_fields.get(name) or "").strip()

        if preset:
            filled[name] = preset
            results.append(
                {
                    "field": name,
                    "text": preset,
                    "missing_facts": [],
                    "accepted": True,
                    "status": "from_spec",
                    "reasons": [],
                }
            )
            continue

        if name in filled and filled[name]:
            results.append(
                {
                    "field": name,
                    "text": filled[name],
                    "missing_facts": [],
                    "accepted": True,
                    "status": "cached",
                    "reasons": [],
                }
            )
            continue

        extracts = extracts_by_field.get(name, "")
        result = field_writer.write_field(
            llm,
            definition,
            brief,
            extracts,
            language=language,
            prompt_version=recipe.prompt_version["field_writer"],
        )

        if result["accepted"] and evidence and recipe.name == "lab_report_from_methodic":
            from agent.report_pipeline import _conclusions_keep_run_result

            if not _conclusions_keep_run_result(result["text"], evidence):
                result = {
                    **result,
                    "accepted": False,
                    "status": "rejected",
                    "reasons": [
                        "the field text drops the real compile or console result"
                    ],
                }

        results.append(result)

        if result["accepted"]:
            filled[name] = result["text"]

    return filled, results


def build_lab_report(
    recipe: Recipe,
    spec: dict[str, Any],
    job: Path,
    brief: str,
    llm: Any,
    allow_untrusted: bool,
    filled_fields: dict[str, str] | None,
) -> dict[str, Any]:
    """Read the methodic, run real code, compose, fill fields and build."""

    from agent import report_pipeline

    job = Path(job).resolve()
    assignment_path = _resolve_in_job(
        job,
        spec.get("assignment"),
        "assignment",
        under="inputs",
    )
    output_path = _resolve_in_job(
        job,
        spec.get("output"),
        "output",
        write=True,
        under="output",
    )

    try:
        assignment = report_pipeline.read_assignment(assignment_path, job)
        blocker = report_pipeline._no_listing_reason(assignment)

        if blocker:
            raise RuntimeError(blocker)

        evidence = report_pipeline.do_work(
            assignment,
            job,
            allow_untrusted=bool(
                allow_untrusted or spec.get("allow_untrusted")
            ),
            db=spec.get("db") or None,
        )
    except RuntimeError as exc:
        return {
            "ok": False,
            "stopped": True,
            "status": "stopped",
            "error": str(exc),
            "failures": [str(exc)],
        }

    inner_spec = report_pipeline.compose(assignment, evidence, llm=None)

    if spec.get("title"):
        inner_spec["title"] = list(spec["title"])

    language = detect_language(
        brief,
        " ".join(str(item) for item in assignment.get("title", [])),
    )

    extracts_by_field = {
        name: _extracts_for_field(name, assignment, evidence, None, None)
        for name in field_definitions(recipe)
    }
    filled, field_results = _fill_fields(
        recipe,
        spec,
        brief,
        language,
        extracts_by_field,
        llm,
        filled_fields,
        evidence,
    )

    conclusion = filled.get("conclusion")

    if conclusion:
        for section in inner_spec["sections"]:
            if section.get("heading") == "5. Выводы":
                blocks = section.setdefault("blocks", [])

                if not any(
                    block.get("text") == conclusion for block in blocks
                ):
                    blocks.append(
                        {"type": "paragraph", "text": clean_text(conclusion)}
                    )

                break

    evidence = dict(evidence)
    evidence["extracts"] = "\n".join(extracts_by_field.values())

    built = report_engine.build_report_docx(inner_spec, output_path)

    return {
        "ok": True,
        "build": built,
        "output": str(output_path),
        "inner_spec": inner_spec,
        "evidence": evidence,
        "fields": filled,
        "field_results": field_results,
        "assignment": {
            "path": str(assignment_path),
            "title": assignment.get("title", []),
            "tasks": len(assignment.get("tasks", [])),
            "listings": [item["class"] for item in assignment.get("listings", [])],
            "images": len(assignment.get("images", [])),
        },
    }


def _copy_input(source: Path, output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)

    if source.resolve() != output.resolve():
        shutil.copyfile(source, output)


def _tool_build_failure(exc: Exception) -> dict[str, Any]:
    message = f"build failed: {exc}"

    return {
        "ok": False,
        "stopped": True,
        "status": "stopped",
        "error": message,
        "failures": [message],
    }


def _finish_tool_recipe(
    recipe: Recipe,
    spec: dict[str, Any],
    brief: str,
    llm: Any,
    filled_fields: dict[str, str] | None,
    profile: dict[str, Any],
    built: dict[str, Any],
    step_summaries: list[dict[str, Any]],
    evidence_block: dict[str, Any],
) -> dict[str, Any]:
    evidence: dict[str, Any] = {
        "files": [{"path": built["path"]}],
        "steps": step_summaries,
        "extracts": "",
    }
    evidence.update(evidence_block)
    extracts = _extracts_for_field(
        "summary",
        None,
        evidence,
        profile,
        step_summaries,
    )
    language = detect_language(brief)
    filled, field_results = _fill_fields(
        recipe,
        spec,
        brief,
        language,
        {"summary": extracts},
        llm,
        filled_fields,
        None,
    )
    evidence["extracts"] = extracts

    return {
        "ok": True,
        "build": {
            "path": built["path"],
            "size_bytes": built["size_bytes"],
            "steps": len(step_summaries),
        },
        "output": built["path"],
        "inner_spec": None,
        "evidence": evidence,
        "fields": filled,
        "field_results": field_results,
        "assignment": None,
    }


def _build_docx_recipe(
    recipe: Recipe,
    spec: dict[str, Any],
    job: Path,
    brief: str,
    llm: Any,
    filled_fields: dict[str, str] | None,
    profile: dict[str, Any],
) -> dict[str, Any]:
    try:
        built = report_engine.build_docx_edit(spec, Path(job).resolve())
    except (ValueError, OSError, KeyError, TypeError) as exc:
        return _tool_build_failure(exc)

    applied = built.get("applied") or {}
    message = (
        f"Edited {Path(built['path']).name}: "
        f"{applied.get('replacements', 0)} replacement(s), "
        f"{applied.get('images', 0)} image(s), "
        f"{applied.get('table_edits', 0)} table edit(s)"
        + (", table of contents added" if applied.get("toc") else "")
    )
    step_summaries = [
        {
            "id": "edits",
            "tool": "word",
            "action": "edit",
            "message": message,
            "data": {
                "path": built["path"],
                "size_bytes": built["size_bytes"],
                "replacements": applied.get("replacements", 0),
                "images": applied.get("images", 0),
                "table_edits": applied.get("table_edits", 0),
            },
        }
    ]

    return _finish_tool_recipe(
        recipe,
        spec,
        brief,
        llm,
        filled_fields,
        profile,
        built,
        step_summaries,
        {
            "document": {
                "source_paragraphs": built["source_paragraphs"],
                "source_shapes": built["source_shapes"],
            }
        },
    )


def _build_xlsx_recipe(
    recipe: Recipe,
    spec: dict[str, Any],
    job: Path,
    brief: str,
    llm: Any,
    filled_fields: dict[str, str] | None,
    profile: dict[str, Any],
) -> dict[str, Any]:
    try:
        built = report_engine.build_xlsx_task(spec, Path(job).resolve())
    except (ValueError, OSError, KeyError, TypeError) as exc:
        return _tool_build_failure(exc)

    message = (
        f"Wrote {Path(built['path']).name}: "
        f"{len(built['sheets'])} sheet(s), {built['row_count']} row(s), "
        f"{built['formula_count']} formula(s)"
    )
    step_summaries = [
        {
            "id": "workbook",
            "tool": "excel",
            "action": "build",
            "message": message,
            "data": {
                "path": built["path"],
                "size_bytes": built["size_bytes"],
                "sheets": built["sheets"],
                "rows": built.get("rows") or [],
                "row_count": built["row_count"],
                "column_count": built["column_count"],
                "formula_count": built["formula_count"],
            },
        }
    ]

    return _finish_tool_recipe(
        recipe,
        spec,
        brief,
        llm,
        filled_fields,
        profile,
        built,
        step_summaries,
        {
            "xlsx": {
                "sheets": built["sheets"],
                "cells": built["cells"],
                "headers": built["headers"],
                "widths": built["widths"],
            }
        },
    )


def build_tool_recipe(
    recipe: Recipe,
    spec: dict[str, Any],
    job: Path,
    brief: str,
    llm: Any,
    filled_fields: dict[str, str] | None,
    profile: dict[str, Any],
) -> dict[str, Any]:
    """Run deterministic tool steps from the spec and stamp the metadata."""

    if recipe.name == "docx_edit_format":
        return _build_docx_recipe(
            recipe, spec, job, brief, llm, filled_fields, profile
        )

    if recipe.name == "xlsx_data_task":
        return _build_xlsx_recipe(
            recipe, spec, job, brief, llm, filled_fields, profile
        )

    job = Path(job).resolve()
    source_path = (
        _resolve_in_job(job, spec.get("source"), "source", under="inputs")
        if "source" in spec
        else None
    )
    output_path = _resolve_in_job(
        job,
        spec.get("output"),
        "output",
        write=True,
        under="output",
    )

    if recipe.name == "docx_edit_format" and source_path is not None:
        _copy_input(source_path, output_path)

    registry = build_registry()
    results: dict[str, Any] = {}
    step_summaries: list[dict[str, Any]] = []

    for index, step in enumerate(spec.get("steps") or [], start=1):
        step_id = str(step.get("id") or f"step_{index}")
        tool_name = str(step.get("tool") or "")
        action = str(step.get("action") or "")
        raw_arguments = step.get("arguments") or {}

        try:
            resolved = resolve_arguments(dict(raw_arguments), results)
        except ResolutionError as exc:
            return {
                "ok": False,
                "stopped": True,
                "status": "stopped",
                "error": f"step '{step_id}': {exc}",
                "failures": [f"step '{step_id}': {exc}"],
            }

        absolute = resolve_job_paths(resolved, job)

        try:
            tool = registry.get(tool_name)
        except KeyError:
            return {
                "ok": False,
                "stopped": True,
                "status": "stopped",
                "error": f"step '{step_id}': unknown tool '{tool_name}'",
                "failures": [f"step '{step_id}': unknown tool '{tool_name}'"],
            }

        result = tool.run(action, absolute)

        if not result.success:
            return {
                "ok": False,
                "stopped": True,
                "status": "stopped",
                "error": (
                    f"step '{step_id}' ({tool_name}.{action}) failed: "
                    f"{result.error}"
                ),
                "failures": [f"step '{step_id}' failed: {result.error}"],
            }

        results[step_id] = result
        step_summaries.append(
            {
                "id": step_id,
                "tool": tool_name,
                "action": action,
                "message": result.message,
                "data": {
                    key: value
                    for key, value in result.data.items()
                    if key
                    in {
                        "headers",
                        "row_count",
                        "column_count",
                        "rows",
                        "path",
                        "size_bytes",
                        "sheets",
                        "formula_count",
                        "replacements",
                        "images",
                        "table_edits",
                    }
                },
            }
        )

    if not output_path.is_file():
        return {
            "ok": False,
            "stopped": True,
            "status": "stopped",
            "error": f"output was not created: {spec.get('output')}",
            "failures": [f"output was not created: {spec.get('output')}"],
        }

    report_engine.stamp_office_metadata(output_path, author=report_engine.AUTHOR)

    evidence = {
        "files": [{"path": str(output_path)}],
        "steps": step_summaries,
    }
    extracts = _extracts_for_field(
        "summary",
        None,
        evidence,
        profile,
        step_summaries,
    )
    language = detect_language(brief)

    filled, field_results = _fill_fields(
        recipe,
        spec,
        brief,
        language,
        {"summary": extracts},
        llm,
        filled_fields,
        None,
    )
    evidence["extracts"] = extracts

    return {
        "ok": True,
        "build": {
            "path": str(output_path),
            "size_bytes": output_path.stat().st_size,
            "steps": len(step_summaries),
        },
        "output": str(output_path),
        "inner_spec": None,
        "evidence": evidence,
        "fields": filled,
        "field_results": field_results,
        "assignment": None,
    }


# ----------------------------------------------------------------------
# End-to-end entry point
# ----------------------------------------------------------------------


def _resolve_llm(
    use_ai: bool | None,
    env: Mapping[str, str] | None,
    probe_ollama: Callable[[str], bool] | None,
) -> tuple[Any, str, list[str]]:
    """Pick a route free-first; return (client or None, route name, notes)."""

    if use_ai is False:
        return None, "off", ["AI is turned off for this run"]

    notes: list[str] = []
    routes = router.route_candidates(env, probe_ollama)

    for route in routes:
        if not route.available:
            continue

        if route.name == "chatbot":
            return None, "chatbot", notes

        try:
            client = router.create_route_llm(route, env)
        except Exception as exc:
            notes.append(f"{route.name} failed to start: {exc}")
            continue

        if client is None:
            continue

        return client, route.name, notes

    return None, "chatbot", notes


def _track_llm(
    llm: Any,
    tracker: cost.CostTracker | None,
    route_name: str,
) -> Any:
    """Wrap a model client so every call is recorded with its cost."""

    if llm is None or tracker is None:
        return llm

    route = str(getattr(llm, "route", None) or route_name or "injected")

    if route == "cache":
        route = "injected"

    provider = str(
        getattr(llm, "provider", None) or cost.default_provider(route) or "custom"
    )
    model = str(getattr(llm, "model", None) or "")

    return cost.TrackingLLM(
        llm,
        tracker,
        route=route,
        provider=provider,
        model=model,
    )


def _write_recipe_report(job: Path, payload: dict[str, Any]) -> None:
    """Put the recipe status, checks and model cost in report.json and run.log."""

    job = Path(job).expanduser().resolve()
    job.mkdir(parents=True, exist_ok=True)
    report_path = job / "report.json"
    report: dict[str, Any] = {}

    if report_path.is_file():
        try:
            existing = json.loads(report_path.read_text(encoding="utf-8"))

            if isinstance(existing, dict):
                report.update(existing)
        except (OSError, json.JSONDecodeError):
            pass

    report.update(
        {
            "recipe": payload.get("recipe"),
            "status": payload.get("status"),
            "ok": bool(payload.get("ok")),
            "checked": bool(payload.get("checked")),
            "from_cache": bool(payload.get("from_cache")),
            "model_route": payload.get("model_route"),
            "model_cost": payload.get("model_cost"),
            "model_calls": payload.get("model_calls") or [],
            "checks": payload.get("checks") or [],
            "failures": payload.get("failures") or [],
            "missing_facts": payload.get("missing_facts") or [],
            "repair_rounds": payload.get("repair_rounds", 0),
            "output": payload.get("output"),
        }
    )

    if payload.get("error"):
        report["error"] = payload["error"]

    report_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2, default=str) + "\n",
        encoding="utf-8",
    )

    stamp = datetime.now().astimezone().isoformat(timespec="seconds")
    lines: list[str] = []
    recipe_name = payload.get("recipe") or "(none)"

    lines.append(f"Recipe: {recipe_name}")
    lines.append(f"Status: {payload.get('status')}")

    summary = payload.get("model_cost") or {}

    if isinstance(summary, dict) and summary.get("text"):
        lines.append(f"Model cost: {summary['text']}")

    for index, call in enumerate(payload.get("model_calls") or [], start=1):
        cost_text = (
            "free"
            if call.get("free")
            else (
                f"{cost.format_usd(float(call['cost_usd']))} (estimated)"
                if call.get("cost_usd") is not None
                else "cost not known"
            )
        )
        tokens_note = "estimated" if call.get("tokens_estimated") else "from provider"
        lines.append(
            f"Model call {index}: route={call.get('route')} "
            f"provider={call.get('provider')} model={call.get('model')} "
            f"prompt_tokens={call.get('prompt_tokens')} "
            f"completion_tokens={call.get('completion_tokens')} "
            f"tokens={tokens_note} cost={cost_text} "
            f"note={call.get('note')}"
        )

    checks = payload.get("checks") or []

    for check in checks:
        mark = "OK" if check.get("ok") else "FAIL"
        lines.append(f"Check {check.get('name', 'check')}: {mark}")

        for message in check.get("messages") or []:
            lines.append(f"  {message}")

    for failure in payload.get("failures") or []:
        if not checks:
            lines.append(f"Failure: {failure}")

    with (job / "run.log").open("a", encoding="utf-8") as handle:
        for line in lines:
            handle.write(f"{stamp}  {'RECIPE':<12}  {line}\n")


def run_recipe_job(
    job: Path,
    brief: str | Path | None = None,
    recipe: str | None = None,
    llm: Any = None,
    use_ai: bool | None = None,
    allow_untrusted: bool = False,
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
    max_repair_rounds: int = MAX_REPAIR_ROUNDS,
) -> dict[str, Any]:
    """Run one recipe job from brief and inputs to a checked file."""

    tracker = cost.CostTracker()
    job_path = Path(job).expanduser().resolve()

    payload = _run_recipe_job(
        job,
        brief=brief,
        recipe=recipe,
        llm=llm,
        use_ai=use_ai,
        allow_untrusted=allow_untrusted,
        env=env,
        probe_ollama=probe_ollama,
        max_repair_rounds=max_repair_rounds,
        tracker=tracker,
    )
    payload["model_calls"] = tracker.calls
    payload["model_cost"] = tracker.total()

    try:
        _write_recipe_report(job_path, payload)
    except OSError as exc:
        payload["model_notes"] = list(payload.get("model_notes") or []) + [
            f"could not write report.json or run.log: {exc}"
        ]

    return payload


def _run_recipe_job(
    job: Path,
    brief: str | Path | None = None,
    recipe: str | None = None,
    llm: Any = None,
    use_ai: bool | None = None,
    allow_untrusted: bool = False,
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
    max_repair_rounds: int = MAX_REPAIR_ROUNDS,
    tracker: cost.CostTracker | None = None,
) -> dict[str, Any]:
    """The body of run_recipe_job, with a cost tracker for model calls."""

    job = Path(job).expanduser().resolve()
    job.mkdir(parents=True, exist_ok=True)

    for name in ("inputs", "output", "evidence"):
        (job / name).mkdir(parents=True, exist_ok=True)

    try:
        brief_text, brief_path = read_brief(job, brief)
    except (RecipeError, ValueError, FileNotFoundError) as exc:
        return {
            "ok": False,
            "status": "missing_brief",
            "error": str(exc),
            "failures": [str(exc)],
            "recipe": recipe,
        }

    profile = build_input_profile(job, brief_path)

    cached = load_cached_spec(job, profile, recipe)

    model_route = "cache"
    model_notes: list[str] = []

    if cached is not None:
        chosen_recipe: Recipe = cached["recipe"]
        spec = cached["spec"]
        filled_fields = cached["fields"]
        field_results = cached["field_results"]
        from_cache = True
        ignored_text_fields: list[str] = []
        llm = _track_llm(llm, tracker, model_route)
    else:
        from_cache = False

        if llm is None:
            llm, model_route, model_notes = _resolve_llm(
                use_ai,
                env,
                probe_ollama,
            )
        else:
            model_route = "injected"

        llm = _track_llm(llm, tracker, model_route)

        recipes = load_recipes()

        if recipe:
            try:
                chosen_recipe = load_recipe(recipe)
            except RecipeError as exc:
                return {
                    "ok": False,
                    "status": "unknown_recipe",
                    "error": str(exc),
                    "failures": [str(exc)],
                    "recipe": recipe,
                }
        else:
            try:
                if llm is not None:
                    picked = pick_recipe_with_model(
                        llm,
                        recipes,
                        brief_text,
                        profile,
                        version=recipes[0].prompt_version["recipe_picker"]
                        if recipes
                        else "v1",
                    )
                else:
                    picked = pick_recipe_offline(recipes, profile, brief_text)
            except Exception as exc:
                return {
                    "ok": False,
                    "status": "recipe_picker_failed",
                    "error": f"Recipe picker failed: {exc}",
                    "failures": [str(exc)],
                    "recipe": None,
                    "model_route": model_route,
                }

            name = picked["recipe"]

            if name == "none" or not name:
                return {
                    "ok": False,
                    "status": "no_recipe",
                    "error": (
                        "No recipe fits this task: "
                        + (picked.get("reason") or "no match")
                    ),
                    "failures": [picked.get("reason") or "no recipe fits"],
                    "recipe": None,
                    "model_route": model_route,
                    "model_notes": model_notes,
                }

            if picked.get("missing_inputs"):
                return {
                    "ok": False,
                    "status": "missing_inputs",
                    "error": (
                        "Missing required input(s): "
                        + ", ".join(picked["missing_inputs"])
                    ),
                    "failures": [
                        "missing input: " + item
                        for item in picked["missing_inputs"]
                    ],
                    "recipe": name,
                    "model_route": model_route,
                    "model_notes": model_notes,
                }

            try:
                chosen_recipe = load_recipe(name)
            except RecipeError as exc:
                return {
                    "ok": False,
                    "status": "unknown_recipe",
                    "error": str(exc),
                    "failures": [str(exc)],
                    "recipe": name,
                    "model_route": model_route,
                    "model_notes": model_notes,
                }

        missing = _missing_required_inputs(chosen_recipe, profile)

        if missing:
            return {
                "ok": False,
                "status": "missing_inputs",
                "error": "Missing required input(s): " + ", ".join(missing),
                "failures": ["missing input: " + item for item in missing],
                "recipe": chosen_recipe.name,
                "model_route": model_route,
                "model_notes": model_notes,
            }

        # Validate the spec first: schema, then paths, before any step runs.
        if llm is not None:
            try:
                spec = plan_spec_with_model(
                    llm,
                    chosen_recipe,
                    brief_text,
                    profile,
                    version=chosen_recipe.prompt_version["planner"],
                )
            except Exception as exc:
                return {
                    "ok": False,
                    "status": "invalid_spec",
                    "error": str(exc),
                    "failures": [str(exc)],
                    "recipe": chosen_recipe.name,
                    "model_route": model_route,
                    "model_notes": model_notes,
                }

            ignored_text_fields = [
                item
                for item in (spec.get("_ignored_text_fields") or [])
                if isinstance(item, str)
            ]
            spec.pop("_ignored_text_fields", None)
        else:
            fallback = _offline_spec(chosen_recipe, profile)

            if fallback is None:
                request = _chatbot_request(
                    chosen_recipe,
                    brief_text,
                    profile,
                    chosen_recipe.prompt_version["planner"],
                )
                request_path = job / REQUEST_NAME
                request_path.write_text(request, encoding="utf-8")

                return {
                    "ok": False,
                    "status": "needs_chatbot",
                    "error": (
                        "No model is ready. Paste the request into a chat "
                        f"window and save the JSON reply, or follow {REQUEST_NAME}."
                    ),
                    "failures": ["no model is ready"],
                    "recipe": chosen_recipe.name,
                    "request_path": str(request_path),
                    "model_route": model_route,
                    "model_notes": model_notes,
                }

            spec = fallback
            ignored_text_fields = []

        try:
            require_valid_spec(chosen_recipe, spec)
            validate_spec_paths(chosen_recipe, spec, job)
        except RecipeError as exc:
            return {
                "ok": False,
                "status": "invalid_spec",
                "error": str(exc),
                "failures": [str(exc)],
                "recipe": chosen_recipe.name,
                "model_route": model_route,
                "model_notes": model_notes,
            }

        filled_fields = None
        field_results = []

    # Build closure used by both the first pass and the repair loop.
    state: dict[str, Any] = {"fields": filled_fields or {}, "field_results": field_results or []}

    def build_and_check(candidate: dict[str, Any]) -> dict[str, Any]:
        if chosen_recipe.name == "lab_report_from_methodic":
            built = build_lab_report(
                chosen_recipe,
                candidate,
                job,
                brief_text,
                llm,
                allow_untrusted,
                state["fields"],
            )
        else:
            built = build_tool_recipe(
                chosen_recipe,
                candidate,
                job,
                brief_text,
                llm,
                state["fields"],
                profile,
            )

        if not built.get("ok"):
            return built

        state["fields"] = dict(built.get("fields") or {})
        state["field_results"] = list(built.get("field_results") or [])
        output_path = Path(built["output"])
        spec_for_check = json.loads(json.dumps(candidate))
        spec_for_check["text_fields"] = dict(state["fields"])

        checked = report_engine.check_document(
            chosen_recipe,
            spec_for_check,
            output_path,
            inner_spec=built.get("inner_spec"),
            evidence=built.get("evidence"),
        )

        return {
            **built,
            "checked": checked["ok"],
            "checks": checked["checks"],
            "failures": checked["failures"],
            "ok": bool(built.get("ok") and checked["ok"]),
            "status": "ok" if checked["ok"] else "check_failed",
        }

    # On a cache hit there are no model calls; keep llm as-is only if given.
    if from_cache and llm is None and use_ai is not False:
        llm_for_repair = None
    else:
        llm_for_repair = llm

    outcome = run_repair_loop(
        chosen_recipe,
        spec,
        job,
        profile,
        llm_for_repair,
        build_and_check,
        max_rounds=max_repair_rounds,
        prompt_version=chosen_recipe.prompt_version["repair"],
    )

    final_spec = outcome.get("spec", spec)
    fields = dict(state.get("fields") or {})
    results = list(state.get("field_results") or field_results or [])
    final_spec_for_save = json.loads(json.dumps(final_spec))
    final_spec_for_save["text_fields"] = fields

    missing_facts = [
        fact
        for item in results
        for fact in (item.get("missing_facts") or [])
    ]

    payload: dict[str, Any] = {
        "ok": bool(outcome.get("ok")),
        "status": outcome.get("status", "ok" if outcome.get("ok") else "failed"),
        "checked": bool(outcome.get("checked")),
        "recipe": chosen_recipe.name,
        "spec": final_spec_for_save,
        "fields": fields,
        "field_results": results,
        "missing_facts": missing_facts,
        "ignored_text_fields": ignored_text_fields if not from_cache else [],
        "checks": outcome.get("checks", []),
        "failures": outcome.get("failures", []),
        "repair_rounds": outcome.get("repair_rounds", 0),
        "repair_errors": outcome.get("repair_errors", []),
        "from_cache": from_cache,
        "model_route": model_route,
        "model_notes": model_notes,
    }

    if outcome.get("error"):
        payload["error"] = outcome["error"]

    if outcome.get("reason"):
        payload["reason"] = outcome["reason"]

    built = outcome.get("build") or {}
    payload["output"] = outcome.get("output") or built.get("path")
    payload["build"] = built

    if outcome.get("assignment") is not None:
        payload["assignment"] = outcome["assignment"]

    if outcome.get("evidence") is not None and chosen_recipe.name == "lab_report_from_methodic":
        evidence = outcome["evidence"]
        payload["evidence"] = {
            "files": [
                item.get("class") if isinstance(item, dict) else item
                for item in evidence.get("files", [])
            ],
            "compile_exit": (evidence.get("compile") or {}).get("exit_code"),
            "console": sorted((evidence.get("console") or {}).keys()),
        }

    if outcome.get("ok"):
        try:
            payload["cache_path"] = str(
                save_cached_spec(
                    job,
                    chosen_recipe,
                    profile,
                    final_spec_for_save,
                    fields,
                    results,
                )
            )
        except OSError as exc:
            payload["model_notes"] = list(model_notes) + [
                f"could not save the spec cache: {exc}"
            ]

    return payload
