"""A small JSON Schema validator for recipes and specs.

It supports the keywords the recipe schema and recipe spec schemas use:
type, required, properties, additionalProperties, items, enum, minLength,
maxLength, minimum, maximum, pattern, minItems, maxItems. A schema it does
not understand is reported instead of silently ignored, so a typo in a
recipe cannot turn a check off.
"""

from __future__ import annotations

import re
from typing import Any

SUPPORTED_TYPES = {
    "object": dict,
    "array": list,
    "string": str,
    "integer": int,
    "number": (int, float),
    "boolean": bool,
    "null": type(None),
}

SUPPORTED_KEYWORDS = {
    "$schema",
    "$id",
    "title",
    "description",
    "type",
    "required",
    "properties",
    "additionalProperties",
    "items",
    "enum",
    "minLength",
    "maxLength",
    "minimum",
    "maximum",
    "pattern",
    "minItems",
    "maxItems",
    "default",
    "examples",
}


def validate(
    instance: Any,
    schema: dict[str, Any],
    path: str = "$",
) -> list[str]:
    """Return a list of readable problems; an empty list means valid."""

    if not isinstance(schema, dict):
        return [f"{path}: schema must be an object"]

    unknown = sorted(set(schema) - SUPPORTED_KEYWORDS)

    if unknown:
        return [
            f"{path}: schema uses unsupported keyword(s): "
            + ", ".join(unknown)
        ]

    errors: list[str] = []

    expected = schema.get("type")

    if expected is not None:
        types = expected if isinstance(expected, list) else [expected]

        if not any(_matches_type(instance, name) for name in types):
            return [
                f"{path}: expected {' or '.join(types)}, "
                f"got {_type_name(instance)}"
            ]

    if "enum" in schema and instance not in schema["enum"]:
        errors.append(
            f"{path}: value {instance!r} is not one of "
            + ", ".join(repr(item) for item in schema["enum"])
        )

    if isinstance(instance, str):
        if "minLength" in schema and len(instance) < schema["minLength"]:
            errors.append(
                f"{path}: text is shorter than {schema['minLength']} "
                "character(s)"
            )

        if "maxLength" in schema and len(instance) > schema["maxLength"]:
            errors.append(
                f"{path}: text is longer than {schema['maxLength']} "
                "character(s)"
            )

        if "pattern" in schema:
            try:
                matched = re.search(schema["pattern"], instance) is not None
            except re.error as exc:
                errors.append(f"{path}: bad schema pattern: {exc}")
            else:
                if not matched:
                    errors.append(
                        f"{path}: value {instance!r} does not match "
                        f"pattern {schema['pattern']!r}"
                    )

    if isinstance(instance, (int, float)) and not isinstance(instance, bool):
        if "minimum" in schema and instance < schema["minimum"]:
            errors.append(
                f"{path}: value {instance!r} is below "
                f"{schema['minimum']}"
            )

        if "maximum" in schema and instance > schema["maximum"]:
            errors.append(
                f"{path}: value {instance!r} is above "
                f"{schema['maximum']}"
            )

    if isinstance(instance, list):
        if "minItems" in schema and len(instance) < schema["minItems"]:
            errors.append(
                f"{path}: needs at least {schema['minItems']} item(s)"
            )

        if "maxItems" in schema and len(instance) > schema["maxItems"]:
            errors.append(
                f"{path}: allows at most {schema['maxItems']} item(s)"
            )

        item_schema = schema.get("items")

        if isinstance(item_schema, dict):
            for index, item in enumerate(instance):
                errors.extend(
                    validate(item, item_schema, f"{path}[{index}]")
                )

    if isinstance(instance, dict):
        properties = schema.get("properties") or {}

        for name in schema.get("required", []):
            if name not in instance:
                errors.append(f"{path}: missing required field '{name}'")

        for name, value in instance.items():
            child = f"{path}.{name}"

            if name in properties:
                errors.extend(validate(value, properties[name], child))
                continue

            extra = schema.get("additionalProperties", True)

            if extra is False:
                errors.append(f"{path}: unknown field '{name}'")
            elif isinstance(extra, dict):
                errors.extend(validate(value, extra, child))

    return errors


def _matches_type(instance: Any, name: str) -> bool:
    if name == "integer":
        return isinstance(instance, int) and not isinstance(instance, bool)

    if name == "number":
        return isinstance(instance, (int, float)) and not isinstance(
            instance, bool
        )

    if name == "boolean":
        return isinstance(instance, bool)

    if name == "object":
        return isinstance(instance, dict)

    if name == "array":
        return isinstance(instance, list)

    if name == "string":
        return isinstance(instance, str)

    if name == "null":
        return instance is None

    return True


def _type_name(instance: Any) -> str:
    if isinstance(instance, bool):
        return "boolean"

    if isinstance(instance, int):
        return "integer"

    if isinstance(instance, float):
        return "number"

    if isinstance(instance, str):
        return "string"

    if isinstance(instance, list):
        return "array"

    if isinstance(instance, dict):
        return "object"

    if instance is None:
        return "null"

    return type(instance).__name__
