"""Model cost tracking for recipe runs.

Every model call is recorded with its route, provider, model name, token
counts and an estimated cost. Token counts come from the provider response
when the provider returns them. When the provider sends no counts, the
counts are estimated from the text length and marked as estimated.

Free routes (bundled Qwen, local Ollama, Gemini free tier, OpenRouter
``:free``) always cost nothing. Paid models are priced from the small
table in ``agent/model_prices.json``, which carries its own date. A paid
model that is not in the table gets no made-up price.
"""

from __future__ import annotations

import json
import math
import sys
import time
from pathlib import Path
from typing import Any

PRICES_NAME = "model_prices.json"

# Route name -> provider name, for the routes the router creates.
ROUTE_PROVIDERS = {
    "bundled": "bundled",
    "ollama": "ollama",
    "gemini": "gemini",
    "openrouter-free": "openrouter",
    "chatbot": "",
    "cache": "",
    "off": "",
    "injected": "custom",
}


def prices_path() -> Path:
    local = Path(__file__).resolve().parent / PRICES_NAME

    if local.is_file():
        return local

    bundle = getattr(sys, "_MEIPASS", None)

    if bundle:
        frozen = Path(bundle) / "agent" / PRICES_NAME

        if frozen.is_file():
            return frozen

    return local


def load_prices() -> dict[str, Any]:
    """Read the price table. A missing or broken file gives no prices."""

    try:
        data = json.loads(prices_path().read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {"date": "", "providers": {}, "free_routes": {}, "free_providers": []}

    return data if isinstance(data, dict) else {}


def default_provider(route: str) -> str:
    return ROUTE_PROVIDERS.get(str(route or ""), "custom")


def estimate_tokens(text: str) -> int:
    """Rough token count from text length: about four characters per token.

    This is only a fallback when the provider sends no usage counts, and
    every count made this way is marked as estimated.
    """

    length = len(str(text or ""))

    if length <= 0:
        return 0

    return max(1, math.ceil(length / 4))


def format_usd(amount: float) -> str:
    if amount >= 1:
        return f"${amount:.2f}"

    return f"${amount:.4f}"


class CostTracker:
    """Collects one record per model call and totals them."""

    def __init__(self, prices: dict[str, Any] | None = None) -> None:
        self.prices = prices if prices is not None else load_prices()
        self.calls: list[dict[str, Any]] = []
        self.screenshots = 0

    def add_screenshots(self, count: int = 1) -> None:
        """Count screenshots sent to a vision model in this task."""

        self.screenshots += max(0, int(count))

    def free_label(self, route: str) -> str | None:
        free_routes = self.prices.get("free_routes") or {}

        if route in free_routes:
            return str(free_routes[route])

        return None

    def price_for(self, provider: str, model: str) -> dict[str, float] | None:
        providers = self.prices.get("providers") or {}
        models = providers.get(provider) or {}

        if not isinstance(models, dict):
            return None

        entry = models.get(model)

        if not isinstance(entry, dict):
            return None

        try:
            return {
                "input": float(entry["input"]),
                "output": float(entry["output"]),
            }
        except (KeyError, TypeError, ValueError):
            return None

    def record(
        self,
        *,
        route: str,
        provider: str,
        model: str,
        prompt_tokens: int,
        completion_tokens: int,
        tokens_estimated: bool,
        duration_seconds: float | None = None,
        raw_reply: str = "",
        error: str = "",
    ) -> dict[str, Any]:
        route = str(route or "unknown")
        provider = str(provider or default_provider(route) or "custom")
        model = str(model or "unknown")

        prompt_tokens = max(0, int(prompt_tokens))
        completion_tokens = max(0, int(completion_tokens))

        label = self.free_label(route)
        model_is_free = str(model).strip().lower().endswith(":free")
        provider_is_free = provider in set(self.prices.get("free_providers") or [])

        entry: dict[str, Any] = {
            "route": route,
            "route_label": label or "",
            "provider": provider,
            "model": model,
            "prompt_tokens": prompt_tokens,
            "completion_tokens": completion_tokens,
            "total_tokens": prompt_tokens + completion_tokens,
            "tokens_estimated": bool(tokens_estimated),
            "duration_seconds": (
                round(max(0.0, float(duration_seconds)), 3)
                if duration_seconds is not None
                else None
            ),
            "raw_reply": str(raw_reply or "")[:2000],
            "error": str(error or "")[:2000],
            "free": False,
            "cost_usd": None,
            "cost_estimated": True,
            "note": "",
        }

        if label is not None or model_is_free or provider_is_free:
            entry["free"] = True
            entry["cost_usd"] = 0.0
            entry["cost_estimated"] = False
            entry["route_label"] = label or model or provider
            entry["note"] = f"free route ({entry['route_label']})"

            if tokens_estimated:
                entry["note"] += "; tokens estimated from text length"

            self.calls.append(entry)
            return entry

        price = self.price_for(provider, model)

        if price is None:
            entry["note"] = (
                f"no price in the table (dated {self.prices.get('date') or 'unknown'}) "
                f"for {provider}/{model}"
            )

            if tokens_estimated:
                entry["note"] += "; tokens estimated from text length"

            self.calls.append(entry)
            return entry

        cost = (
            prompt_tokens / 1_000_000 * price["input"]
            + completion_tokens / 1_000_000 * price["output"]
        )
        entry["cost_usd"] = round(cost, 8)
        entry["note"] = (
            "estimated from the price table "
            f"(dated {self.prices.get('date') or 'unknown'})"
        )

        if tokens_estimated:
            entry["note"] += "; tokens estimated from text length"

        self.calls.append(entry)
        return entry

    def total(self) -> dict[str, Any]:
        calls = list(self.calls)
        count = len(calls)
        prompt_tokens = sum(item["prompt_tokens"] for item in calls)
        completion_tokens = sum(item["completion_tokens"] for item in calls)
        tokens_estimated = any(item["tokens_estimated"] for item in calls)
        labels: list[str] = []

        for item in calls:
            label = str(item.get("route_label") or item.get("model") or "")

            if label and label not in labels:
                labels.append(label)

        base: dict[str, Any] = {
            "calls": count,
            "screenshots": int(self.screenshots),
            "prompt_tokens": prompt_tokens,
            "completion_tokens": completion_tokens,
            "total_tokens": prompt_tokens + completion_tokens,
            "tokens_estimated": tokens_estimated,
            "free": True,
            "cost_usd": 0.0,
            "cost_estimated": False,
            "route": calls[0]["route"] if calls else "",
            "provider": calls[0]["provider"] if calls else "",
            "models": labels,
            "notes": [],
            "price_table_date": str(self.prices.get("date") or ""),
        }

        if not calls:
            base["text"] = "free (no model calls)"
            base["notes"] = ["no model calls; the local engine did the work"]
            return base

        if all(item["free"] for item in calls):
            label = ", ".join(labels) or "free route"
            base["text"] = f"free ({label}, {count} {_calls_word(count)})"
            base["notes"] = ["free route"]
            return base

        unknown = [item for item in calls if item["cost_usd"] is None]

        if unknown:
            base["free"] = False
            base["cost_usd"] = None
            base["cost_estimated"] = True
            model = unknown[0]["model"]
            base["text"] = (
                f"not known ({count} {_calls_word(count)}; no price for {model})"
            )
            base["notes"] = [str(item.get("note") or "") for item in unknown]
            return base

        cost = sum(float(item["cost_usd"] or 0.0) for item in calls)
        base["free"] = False
        base["cost_usd"] = round(cost, 8)
        base["cost_estimated"] = True
        estimated_note = ", tokens estimated" if tokens_estimated else ""
        base["text"] = (
            f"about {format_usd(base['cost_usd'])} "
            f"({count} {_calls_word(count)}{estimated_note})"
        )
        base["notes"] = ["estimated from the price table"]

        if tokens_estimated:
            base["notes"].append("prompt or completion tokens estimated from text length")

        return base


def _calls_word(count: int) -> str:
    return "call" if count == 1 else "calls"


def _content_text(content: Any) -> str:
    """Text of one message content, without image bytes."""

    if isinstance(content, str):
        return content

    if isinstance(content, (list, tuple)):
        parts: list[str] = []

        for part in content:
            if isinstance(part, str):
                parts.append(part)
            elif isinstance(part, dict):
                kind = str(part.get("type") or "")

                if kind == "text" or "text" in part and kind != "image_url":
                    parts.append(str(part.get("text") or ""))
                elif kind in {"image_url", "image"}:
                    parts.append("[image]")

        return "\n".join(parts)

    if isinstance(content, dict):
        return _content_text(content.get("text", ""))

    return str(content or "")


def _prompt_text(prompt: Any) -> str:
    if isinstance(prompt, str):
        return prompt

    if isinstance(prompt, (list, tuple)):
        return "\n".join(
            _content_text(item.get("content", ""))
            for item in prompt
            if isinstance(item, dict)
        )

    return str(prompt or "")


class TrackingLLM:
    """Wrap a model client and record each call it makes."""

    def __init__(
        self,
        inner: Any,
        tracker: CostTracker,
        *,
        route: str,
        provider: str | None = None,
        model: str = "",
    ) -> None:
        self.inner = inner
        self.tracker = tracker
        self.route = str(route or "unknown")
        self.provider = str(provider or default_provider(self.route))
        self.model = str(model or "")

    def __getattr__(self, name: str) -> Any:
        # Let callers read attributes of the wrapped client (model, base_url,
        # last_usage) without special cases.
        return getattr(self.inner, name)

    def generate(
        self,
        prompt: Any,
        temperature: float = 0.0,
        max_tokens: int | None = None,
        json_schema: dict[str, Any] | None = None,
    ) -> str:
        try:
            setattr(self.inner, "last_usage", None)
        except Exception:
            pass

        started = time.monotonic()
        kwargs: dict[str, Any] = {
            "temperature": temperature,
            "max_tokens": max_tokens,
        }

        if json_schema is not None:
            kwargs["json_schema"] = json_schema

        try:
            reply = self.inner.generate(prompt, **kwargs)
        except Exception as exc:
            # A failed call still leaves a record: duration, estimated
            # prompt tokens, the error and any raw reply it carried.
            duration = time.monotonic() - started
            prompt_text = _prompt_text(prompt)
            model, provider, route = self._identity()
            raw = str(getattr(exc, "raw_reply", "") or "")
            self.tracker.record(
                route=route,
                provider=provider,
                model=model,
                prompt_tokens=estimate_tokens(prompt_text),
                completion_tokens=estimate_tokens(raw),
                tokens_estimated=True,
                duration_seconds=duration,
                raw_reply=raw,
                error=str(exc),
            )
            raise

        duration = time.monotonic() - started
        model, provider, route = self._identity()
        usage = getattr(self.inner, "last_usage", None)

        prompt_text = _prompt_text(prompt)
        completion_text = str(reply or "")

        prompt_tokens = usage.get("prompt_tokens") if isinstance(usage, dict) else None
        completion_tokens = (
            usage.get("completion_tokens") if isinstance(usage, dict) else None
        )

        if (
            isinstance(prompt_tokens, int)
            and isinstance(completion_tokens, int)
            and prompt_tokens >= 0
            and completion_tokens >= 0
        ):
            tokens_estimated = False
        else:
            prompt_tokens = estimate_tokens(prompt_text)
            completion_tokens = estimate_tokens(completion_text)
            tokens_estimated = True

        self.tracker.record(
            route=route,
            provider=provider,
            model=model,
            prompt_tokens=prompt_tokens,
            completion_tokens=completion_tokens,
            tokens_estimated=tokens_estimated,
            duration_seconds=duration,
            raw_reply=completion_text,
        )

        return reply

    def _identity(self) -> tuple[str, str, str]:
        model = str(
            getattr(self.inner, "last_model", None)
            or getattr(self.inner, "model", None)
            or self.model
            or "unknown"
        )
        provider = str(
            getattr(self.inner, "provider", None)
            or self.provider
            or "custom"
        )
        route = str(getattr(self.inner, "route", None) or self.route)
        return model, provider, route
