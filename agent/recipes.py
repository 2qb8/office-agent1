"""Recipe files: what the pipeline can build, how it checks the result.

A recipe is data, not code. It names the inputs it needs, the JSON schema of
its spec, the build steps, the checks and the text fields the model may fill.
``recipes/schema.json`` describes the recipe shape, and every recipe and
spec is validated before any step runs.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from agent import schema
from agent.resources import data_dir


class RecipeError(ValueError):
    """Raised when a recipe or a spec does not match its schema."""


@dataclass(frozen=True)
class Recipe:
    name: str
    title: str
    description: str
    when_it_fits: str
    required_inputs: list[dict[str, Any]]
    spec_schema: dict[str, Any]
    build_steps: list[dict[str, Any]]
    checks: list[str]
    fields: list[dict[str, Any]]
    prompt_version: dict[str, str]
    example_spec: dict[str, Any]
    required_sections: list[str] = field(default_factory=list)
    path: Path | None = None


def recipes_dir() -> Path:
    return data_dir("recipes")


def recipe_schema_path() -> Path:
    return recipes_dir() / "schema.json"


def recipe_schema() -> dict[str, Any]:
    path = recipe_schema_path()

    if not path.is_file():
        raise RecipeError(f"Recipe schema not found: {path}")

    return json.loads(path.read_text(encoding="utf-8"))


def validate_recipe(data: Any) -> list[str]:
    """Check one recipe against recipes/schema.json."""

    return schema.validate(data, recipe_schema())


def _from_dict(data: dict[str, Any], path: Path | None) -> Recipe:
    return Recipe(
        name=str(data["name"]),
        title=str(data["title"]),
        description=str(data["description"]),
        when_it_fits=str(data["when_it_fits"]),
        required_inputs=list(data["required_inputs"]),
        spec_schema=dict(data["spec_schema"]),
        build_steps=list(data["build_steps"]),
        checks=list(data["checks"]),
        fields=list(data["fields"]),
        prompt_version=dict(data["prompt_version"]),
        example_spec=dict(data["example_spec"]),
        required_sections=list(data.get("required_sections") or []),
        path=path,
    )


def load_recipe(name: str) -> Recipe:
    """Load one recipe by name from the shipped recipes folder."""

    directory = recipes_dir()
    path = directory / f"{name}.json"

    if not path.is_file():
        available = ", ".join(recipe.name for recipe in load_recipes())
        raise RecipeError(
            f"Unknown recipe '{name}'. Available recipes: {available or '(none)'}"
        )

    return _load_file(path)


def _load_file(path: Path) -> Recipe:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise RecipeError(f"Could not read recipe {path.name}: {exc}") from None

    problems = validate_recipe(data)

    if problems:
        raise RecipeError(
            f"Recipe {path.name} is invalid:\n- " + "\n- ".join(problems)
        )

    recipe = _from_dict(data, path)

    spec_problems = validate_spec(recipe, recipe.example_spec)

    if spec_problems:
        raise RecipeError(
            f"Recipe {path.name} has an invalid example spec:\n- "
            + "\n- ".join(spec_problems)
        )

    return recipe


def load_recipes() -> list[Recipe]:
    """Every valid recipe in the folder, sorted by name."""

    directory = recipes_dir()

    if not directory.is_dir():
        return []

    if not recipe_schema_path().is_file():
        raise RecipeError(f"Recipe schema not found: {recipe_schema_path()}")

    recipes: list[Recipe] = []

    for path in sorted(directory.glob("*.json")):
        if path.name == "schema.json":
            continue

        recipes.append(_load_file(path))

    return recipes


def validate_spec(recipe: Recipe, spec: Any) -> list[str]:
    """Check a spec against its recipe's spec schema."""

    return schema.validate(spec, recipe.spec_schema, path="$")


def require_valid_spec(recipe: Recipe, spec: Any) -> None:
    problems = validate_spec(recipe, spec)

    if problems:
        raise RecipeError(
            f"Spec does not match recipe '{recipe.name}':\n- "
            + "\n- ".join(problems)
        )


def recipe_summary(recipe: Recipe) -> str:
    """One recipe line for the picker prompt."""

    inputs = "; ".join(
        item["name"]
        + " ("
        + ", ".join(item["suffixes"])
        + "): "
        + item["description"]
        for item in recipe.required_inputs
    )

    return (
        f"- {recipe.name}: {recipe.description} | "
        f"when it fits: {recipe.when_it_fits} | inputs: {inputs}"
    )


def recipe_document(recipe: Recipe) -> dict[str, Any]:
    """The part of a recipe the planner needs, without paths or internals."""

    return {
        "name": recipe.name,
        "title": recipe.title,
        "description": recipe.description,
        "when_it_fits": recipe.when_it_fits,
        "required_inputs": recipe.required_inputs,
        "checks": recipe.checks,
        "fields": recipe.fields,
    }


def field_definitions(recipe: Recipe) -> dict[str, dict[str, Any]]:
    return {str(item["name"]): item for item in recipe.fields}


def mark_model_fields_empty(
    recipe: Recipe,
    spec: dict[str, Any],
) -> tuple[dict[str, Any], list[str]]:
    """Keep text fields marked 'model fills later' empty in a planner spec.

    A planner writes structure and data sources, not prose. If it puts text
    into a field the recipe says the field writer fills, that text is
    dropped and reported, so evidence checks see the field writer's output.
    """

    fields = field_definitions(recipe)
    cleaned = json.loads(json.dumps(spec))
    text_fields = cleaned.get("text_fields")

    if not isinstance(text_fields, dict):
        return cleaned, []

    ignored: list[str] = []

    for name in list(text_fields):
        if name not in fields:
            continue

        marker = str(text_fields.get(name) or "").strip()

        if marker in ("", "model fills later", "<model fills later>"):
            text_fields[name] = ""
        else:
            text_fields[name] = ""
            ignored.append(name)

    return cleaned, ignored
