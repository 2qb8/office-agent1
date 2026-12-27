"""Fill one marked text field, using only facts from the source extracts.

Each field is one small model call: the field description, its word limit
and the extracts prepared for that field. The reply is checked before it is
accepted: the word limit, no placeholders, and every number must already
appear in the extracts. A rejected reply never reaches the document; the
caller falls back to deterministic text and reports why.
"""

from __future__ import annotations

import json
import re
from typing import Any

from agent.prompts import load_prompt

PLACEHOLDERS = ("TODO", "TBD", "XXX", "{{", "FIXME", "заполнить")

NUMBER_PATTERN = re.compile(r"\d+(?:[.,]\d+)?")
QUOTE_PATTERN = re.compile(r"«([^»]+)»")


def word_count(text: str) -> int:
    return len(str(text).split())


def extract_numbers(text: str) -> set[str]:
    """Number tokens as written, with a comma and a dot treated the same."""

    return {
        token.replace(",", ".")
        for token in NUMBER_PATTERN.findall(str(text or ""))
    }


def grounding_problems(
    text: str,
    extracts: str,
    word_limit: int,
) -> list[str]:
    """Why a field text is not acceptable; an empty list means it is."""

    problems: list[str] = []
    cleaned = " ".join(str(text or "").split())

    if not cleaned:
        return ["the field text is empty"]

    count = word_count(cleaned)

    if count > int(word_limit):
        problems.append(
            f"the field has {count} words; the limit is {int(word_limit)}"
        )

    upper = cleaned.upper()

    for marker in PLACEHOLDERS:
        if marker in upper:
            problems.append(f"placeholder left in the field: {marker}")

    known = extract_numbers(extracts)

    for token in sorted(extract_numbers(cleaned) - known):
        problems.append(
            f"number {token} is not in the source extracts"
        )

    source = " ".join(str(extracts or "").split()).lower()

    for quote in QUOTE_PATTERN.findall(cleaned):
        if " ".join(quote.split()).lower() not in source:
            problems.append(
                f"quoted text is not in the source extracts: «{quote}»"
            )

    return problems


def _parse_reply(text: str) -> dict[str, Any] | None:
    cleaned = (text or "").strip()

    if not cleaned:
        return None

    fence = re.search(r"```[A-Za-z0-9_+-]*\s*(.*?)```", cleaned, re.DOTALL)

    candidates = [cleaned]

    if fence:
        candidates.insert(0, fence.group(1).strip())

    start = cleaned.find("{")

    if start >= 0:
        candidates.append(cleaned[start:])

    for candidate in candidates:
        try:
            value = json.loads(candidate)
        except json.JSONDecodeError:
            continue

        if isinstance(value, dict):
            return value

    return None


def write_field(
    llm: Any,
    field: dict[str, Any],
    brief_summary: str,
    extracts: str,
    language: str = "ru",
    prompt_version: str = "v1",
) -> dict[str, Any]:
    """Write one field, or report why it was skipped or rejected."""

    name = str(field.get("name") or "")

    if not name:
        raise ValueError("A field needs a name.")

    if field.get("free_text") is False:
        return {
            "field": name,
            "text": "",
            "missing_facts": [],
            "accepted": False,
            "status": "skipped",
            "reasons": ["the field has no free text"],
        }

    if llm is None:
        return {
            "field": name,
            "text": "",
            "missing_facts": [],
            "accepted": False,
            "status": "skipped",
            "reasons": ["no model is available"],
        }

    prompt = load_prompt("field_writer", prompt_version)
    word_limit = int(field.get("word_limit") or 80)
    description = str(field.get("description") or "")

    user = prompt.render(
        {
            "field_name": name,
            "field_description": description,
            "word_limit": word_limit,
            "language": language,
            "brief_summary": " ".join(str(brief_summary or "").split())[:1200],
            "source_extracts": str(extracts or ""),
        }
    )
    messages = [
        {"role": "system", "content": prompt.system},
        {"role": "user", "content": user},
    ]

    try:
        reply = llm.generate(
            messages,
            temperature=0.2,
            max_tokens=max(64, word_limit * 3 + 40),
        )
    except Exception as exc:  # a model problem must not lose the report
        return {
            "field": name,
            "text": "",
            "missing_facts": [],
            "accepted": False,
            "status": "rejected",
            "reasons": [f"the model call failed: {exc}"],
        }

    data = _parse_reply(str(reply))

    if data is None:
        return {
            "field": name,
            "text": "",
            "missing_facts": [],
            "accepted": False,
            "status": "rejected",
            "reasons": ["the model did not return a JSON object"],
        }

    text = " ".join(str(data.get("text") or "").split())
    raw_missing = data.get("missing_facts")
    missing_facts = (
        [str(item) for item in raw_missing if str(item).strip()]
        if isinstance(raw_missing, list)
        else []
    )

    if not text:
        return {
            "field": name,
            "text": "",
            "missing_facts": missing_facts,
            "accepted": False,
            "status": "missing_facts",
            "reasons": ["the model found no facts for this field"],
        }

    problems = grounding_problems(text, extracts, word_limit)

    if problems:
        return {
            "field": name,
            "text": text,
            "missing_facts": missing_facts,
            "accepted": False,
            "status": "rejected",
            "reasons": problems,
        }

    return {
        "field": name,
        "text": text,
        "missing_facts": missing_facts,
        "accepted": True,
        "status": "ok",
        "reasons": [],
    }
