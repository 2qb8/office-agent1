"""Pick a model in a free-first order.

Order: bundled Qwen 3B, then local Ollama, then a free OpenAI-compatible
API (Gemini free tier or an OpenRouter ``:free`` model), then planning in a
web chatbot. A paid provider is never chosen by default; the existing
``ai_config`` settings and commands still behave as before.

Nothing here downloads a model or starts a server until a route is actually
selected and ``create_route_llm`` is called. The Ollama probe is a short
loopback socket check and can be replaced in tests.
"""

from __future__ import annotations

import os
import socket
from dataclasses import dataclass
from typing import Any, Callable, Mapping
from urllib.parse import urlparse

from agent.llm import OpenAICompatibleLLM

OLLAMA_DEFAULT_URL = "http://localhost:11434/v1"
OLLAMA_PROBE_TIMEOUT = 0.25

FREE_NAMES = {"bundled", "ollama", "gemini", "openrouter-free", "chatbot"}


@dataclass(frozen=True)
class Route:
    name: str
    label: str
    available: bool
    reason: str = ""
    provider: str | None = None


def _env(env: Mapping[str, str] | None) -> Mapping[str, str]:
    return os.environ if env is None else env


def _configured_provider(env: Mapping[str, str]) -> str:
    return str(env.get("LLM_PROVIDER") or "").strip().lower()


def _api_key(env: Mapping[str, str]) -> str:
    return str(
        env.get("LLM_API_KEY") or env.get("OPENAI_API_KEY") or ""
    ).strip()


def _flag(value: str | None) -> bool:
    return str(value or "").strip().lower() in {
        "1",
        "true",
        "yes",
        "on",
    }


def _is_loopback(url: str) -> bool:
    host = (urlparse(url).hostname or "").lower()

    return host in {"localhost", "127.0.0.1", "::1"}


def ollama_reachable(base_url: str = OLLAMA_DEFAULT_URL) -> bool:
    """True when something listens on the local Ollama port."""

    parsed = urlparse(base_url)
    host = parsed.hostname or "localhost"
    port = parsed.port or 11434

    try:
        with socket.create_connection((host, port), timeout=OLLAMA_PROBE_TIMEOUT):
            return True
    except OSError:
        return False


def route_candidates(
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
) -> list[Route]:
    """Every route in free-first order, with whether it is ready."""

    values = _env(env)
    provider = _configured_provider(values)
    key = _api_key(values)
    probe = probe_ollama or ollama_reachable

    routes: list[Route] = []

    # 1. Bundled Qwen 3B (off unless the flag is set).
    bundled_on = _flag(values.get("OFFICE_AGENT_BUNDLED_MODEL"))

    routes.append(
        Route(
            name="bundled",
            label="Bundled Qwen 2.5 3B (offline)",
            available=bundled_on,
            reason=(
                "enabled"
                if bundled_on
                else "OFFICE_AGENT_BUNDLED_MODEL is not set"
            ),
            provider="bundled",
        )
    )

    # 2. Local Ollama: configured explicitly, or listening on loopback.
    ollama_url = (
        str(values.get("LLM_BASE_URL") or "").strip()
        if provider == "ollama"
        else ""
    ) or OLLAMA_DEFAULT_URL

    if provider == "ollama":
        ollama_ready = True
        ollama_reason = "configured provider"
    else:
        ollama_ready = bool(probe(ollama_url)) if _is_loopback(ollama_url) else False
        ollama_reason = (
            "local Ollama is listening"
            if ollama_ready
            else "local Ollama is not running"
        )

    routes.append(
        Route(
            name="ollama",
            label="Ollama (local)",
            available=ollama_ready,
            reason=ollama_reason,
            provider="ollama",
        )
    )

    # 3a. Gemini free tier.
    gemini_ok = provider == "gemini" and bool(key)
    gemini_reason = (
        "configured Gemini key"
        if gemini_ok
        else (
            "Gemini provider is not configured"
            if provider != "gemini"
            else "Gemini needs an API key"
        )
    )

    routes.append(
        Route(
            name="gemini",
            label="Google Gemini (free tier)",
            available=gemini_ok,
            reason=gemini_reason,
            provider="gemini",
        )
    )

    # 3b. OpenRouter, only with a :free model.
    openrouter_model = str(values.get("LLM_MODEL") or "").strip()
    openrouter_free = (
        provider == "openrouter" and bool(key) and openrouter_model.endswith(":free")
    )

    if provider != "openrouter":
        openrouter_reason = "OpenRouter provider is not configured"
    elif not key:
        openrouter_reason = "OpenRouter needs an API key"
    elif not openrouter_model.endswith(":free"):
        openrouter_reason = (
            "OpenRouter model is not a :free model; "
            "paid models are never chosen by default"
        )
    else:
        openrouter_reason = "configured OpenRouter :free model"

    routes.append(
        Route(
            name="openrouter-free",
            label="OpenRouter (:free model)",
            available=openrouter_free,
            reason=openrouter_reason,
            provider="openrouter",
        )
    )

    # 4. Planning in a web chatbot is always possible.
    routes.append(
        Route(
            name="chatbot",
            label="Plan in a chatbot (paste mode)",
            available=True,
            reason="no model needed; paste the request into a chat window",
            provider=None,
        )
    )

    return routes


def select_route(
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
) -> Route:
    """The first available route in free-first order."""

    for route in route_candidates(env, probe_ollama):
        if route.available:
            return route

    # route_candidates always ends with the chatbot route.
    return route_candidates(env, probe_ollama)[-1]


def create_route_llm(
    route: Route,
    env: Mapping[str, str] | None = None,
) -> Any:
    """Create a client for a selected route; None for the chatbot route."""

    values = _env(env)

    if route.name == "chatbot":
        return None

    if route.name == "bundled":
        from agent import bundled

        return bundled.create_client()

    key = _api_key(values)

    if route.name == "ollama":
        base_url = (
            str(values.get("LLM_BASE_URL") or "").strip()
            or OLLAMA_DEFAULT_URL
        )
        model = (
            str(values.get("LLM_MODEL") or "").strip()
            or "qwen2.5:3b"
        )

        return OpenAICompatibleLLM(
            base_url=base_url,
            api_key="",
            model=model,
            timeout=180,
            max_attempts=1,
        )

    if route.name == "gemini":
        base_url = (
            str(values.get("LLM_BASE_URL") or "").strip()
            or "https://generativelanguage.googleapis.com/v1beta/openai"
        )
        model = (
            str(values.get("LLM_MODEL") or "").strip()
            or "gemini-2.0-flash"
        )

        return OpenAICompatibleLLM(
            base_url=base_url,
            api_key=key,
            model=model,
            timeout=180,
            max_attempts=1,
        )

    if route.name == "openrouter-free":
        base_url = (
            str(values.get("LLM_BASE_URL") or "").strip()
            or "https://openrouter.ai/api/v1"
        )
        model = str(values.get("LLM_MODEL") or "").strip()
        fallback_text = str(values.get("LLM_FALLBACK_MODELS") or "")
        fallback_models = [
            name.strip()
            for name in fallback_text.split(",")
            if name.strip().endswith(":free") and name.strip() != model
        ]

        return OpenAICompatibleLLM(
            base_url=base_url,
            api_key=key,
            model=model,
            fallback_models=fallback_models,
            timeout=180,
            max_attempts=1,
        )

    raise RuntimeError(f"Unknown route: {route.name}")


def describe_routes(
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
) -> str:
    """One line per route, for a status command or a log."""

    lines = ["Model routes (free first):"]

    for index, route in enumerate(route_candidates(env, probe_ollama), start=1):
        state = "ready" if route.available else "off"
        lines.append(
            f"  {index}. {route.name:<15} {state:<5} {route.label} — {route.reason}"
        )

    return "\n".join(lines)
