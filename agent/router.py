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

import json
import os
import socket
import urllib.request
from dataclasses import dataclass
from typing import Any, Callable, Mapping
from urllib.parse import urlparse

from agent.llm import OpenAICompatibleLLM

OLLAMA_DEFAULT_URL = "http://localhost:11434/v1"
OLLAMA_PROBE_TIMEOUT = 0.25
OLLAMA_TAGS_TIMEOUT = 1.5
OLLAMA_SMALL_VISION_CHOICE = "qwen3-vl:2b"
DEFAULT_OLLAMA_TIMEOUT = 420
OLLAMA_TIMEOUT_ENV = "OLLAMA_TIMEOUT"

FREE_NAMES = {"bundled", "ollama", "gemini", "openrouter-free", "chatbot"}


@dataclass(frozen=True)
class Route:
    name: str
    label: str
    available: bool
    reason: str = ""
    provider: str | None = None
    vision: bool = False
    model: str = ""


class VisionRouteError(RuntimeError):
    """No ready vision model exists for a screen step."""


# Model names that can see a screenshot. Used only to tell a vision model
# from a text-only one; the router never downloads or probes a model.
VISION_MODEL_HINTS = (
    "vision",
    "-vl",
    ".vl",
    "vl-",
    "vl:",
    "vl/",
    "2.5vl",
    "2vl",
    "llava",
    "moondream",
    "pixtral",
    "gemma-3",
    "gemma3",
    "minicpm-v",
    "internvl",
    "gpt-4o",
    "gpt-4.1",
    "claude-3",
    "claude-4",
    "gemini",
)


def is_vision_model(model: str | None) -> bool:
    """True when a model name says it can read images."""

    name = str(model or "").strip().lower()

    if not name:
        return False

    return any(hint in name for hint in VISION_MODEL_HINTS)


def _explicit_vision_model(values: Mapping[str, str]) -> str:
    return str(values.get("LLM_VISION_MODEL") or "").strip()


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


def resolve_ollama_timeout(env: Mapping[str, str] | None = None) -> int:
    """Read timeout for one local Ollama reply, from env or default.

    A CPU-only PC can take a few minutes for one vision reply, so the
    default is larger than the cloud timeout.
    """

    values = _env(env)
    raw = str(values.get(OLLAMA_TIMEOUT_ENV) or "").strip()

    if raw:
        try:
            value = float(raw)
        except ValueError:
            value = 0

        if value > 0:
            return int(value)

    return DEFAULT_OLLAMA_TIMEOUT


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


def ollama_api_url(base_url: str, path: str) -> str:
    """Root Ollama API URL from an OpenAI-style base URL."""

    root = str(base_url or OLLAMA_DEFAULT_URL).strip().rstrip("/")

    if root.endswith("/v1"):
        root = root[:-3]

    return root + path


def ollama_models(
    base_url: str = OLLAMA_DEFAULT_URL,
    timeout: float = OLLAMA_TAGS_TIMEOUT,
) -> list[str]:
    """Names of models installed in local Ollama, from ``/api/tags``."""

    url = ollama_api_url(base_url, "/api/tags")

    try:
        request = urllib.request.Request(
            url,
            headers={"Accept": "application/json"},
        )

        with urllib.request.urlopen(request, timeout=timeout) as response:
            payload = json.loads(response.read().decode("utf-8", "replace"))
    except Exception:
        return []

    models = payload.get("models") if isinstance(payload, dict) else None
    names: list[str] = []

    for item in models or []:
        if not isinstance(item, dict):
            continue

        name = item.get("name") or item.get("model")

        if isinstance(name, str) and name.strip():
            names.append(name.strip())

    return names


def installed_vision_models(
    base_url: str = OLLAMA_DEFAULT_URL,
    list_models: Callable[[str], list[str]] | None = None,
) -> list[str]:
    """Installed Ollama model names that can read images, in API order."""

    lister = list_models or ollama_models

    try:
        names = lister(base_url)
    except Exception:
        return []

    return [
        str(name).strip()
        for name in names
        if is_vision_model(str(name))
    ]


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
            vision=False,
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

    ollama_model = (
        str(values.get("LLM_MODEL") or "").strip() or "qwen2.5:3b"
    )

    routes.append(
        Route(
            name="ollama",
            label="Ollama (local)",
            available=ollama_ready,
            reason=ollama_reason,
            provider="ollama",
            vision=is_vision_model(ollama_model),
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
            vision=True,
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
            vision=is_vision_model(openrouter_model),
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
        # LLM_MODEL wins. Without it, reuse the Gemini model the user already
        # configured for vision before the old built-in default.
        model = (
            str(values.get("LLM_MODEL") or "").strip()
            or str(values.get("LLM_VISION_MODEL") or "").strip()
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


def vision_route_candidates(
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
    list_ollama_models: Callable[[str], list[str]] | None = None,
) -> list[Route]:
    """Vision routes for screen work, free first and paid last.

    Free order: Gemini free tier with a key, an OpenRouter ``:free`` vision
    model, then a local Ollama vision model. A paid key the user configured
    is the optional last route. Every route is marked ``vision=True``.
    """

    values = _env(env)
    provider = _configured_provider(values)
    key = _api_key(values)
    probe = probe_ollama or ollama_reachable
    explicit = _explicit_vision_model(values)
    configured = str(values.get("LLM_MODEL") or "").strip()
    routes: list[Route] = []

    # 1. Gemini free tier (vision-capable Flash models).
    gemini_model = explicit or (
        configured
        if provider == "gemini" and is_vision_model(configured)
        else ""
    ) or "gemini-2.0-flash"
    gemini_ok = (
        provider == "gemini"
        and bool(key)
        and is_vision_model(gemini_model)
    )

    if gemini_ok:
        gemini_reason = f"configured Gemini key, model {gemini_model}"
    elif provider != "gemini":
        gemini_reason = "Gemini provider is not configured"
    elif not key:
        gemini_reason = "Gemini needs an API key"
    else:
        gemini_reason = (
            f"model '{gemini_model}' is not a vision model; set "
            "LLM_VISION_MODEL to a vision model"
        )

    routes.append(
        Route(
            name="gemini",
            label="Google Gemini (free tier, vision)",
            available=gemini_ok,
            reason=gemini_reason,
            provider="gemini",
            vision=True,
        )
    )

    # 2. OpenRouter with a :free vision model.
    openrouter_model = explicit or configured

    if provider != "openrouter":
        openrouter_reason = "OpenRouter provider is not configured"
    elif not key:
        openrouter_reason = "OpenRouter needs an API key"
    elif not openrouter_model:
        openrouter_reason = (
            "set LLM_VISION_MODEL to an OpenRouter :free vision model"
        )
    elif not openrouter_model.endswith(":free"):
        openrouter_reason = (
            "OpenRouter vision model is not a :free model; paid models "
            "are never chosen before free routes"
        )
    elif not is_vision_model(openrouter_model):
        openrouter_reason = (
            f"model '{openrouter_model}' is not a vision model"
        )
    else:
        openrouter_reason = f"configured OpenRouter :free model {openrouter_model}"

    routes.append(
        Route(
            name="openrouter-free",
            label="OpenRouter (:free vision model)",
            available=(
                provider == "openrouter"
                and bool(key)
                and bool(openrouter_model)
                and openrouter_model.endswith(":free")
                and is_vision_model(openrouter_model)
            ),
            reason=openrouter_reason,
            provider="openrouter",
            vision=True,
        )
    )

    # 3. Local Ollama vision model: choose one that is installed.
    ollama_url = (
        str(values.get("LLM_BASE_URL") or "").strip()
        if provider == "ollama"
        else ""
    ) or OLLAMA_DEFAULT_URL
    ollama_up = (
        True
        if provider == "ollama"
        else (
            bool(probe(ollama_url))
            if _is_loopback(ollama_url)
            else False
        )
    )
    forced_model = explicit or (
        configured if configured and is_vision_model(configured) else ""
    )

    if forced_model:
        ollama_model = forced_model
    elif ollama_up:
        installed = installed_vision_models(ollama_url, list_ollama_models)
        ollama_model = installed[0] if installed else ""
    else:
        ollama_model = ""

    if forced_model and not is_vision_model(forced_model):
        ollama_ready = False
        ollama_reason = f"model '{forced_model}' is not a vision model"
    elif not ollama_up:
        ollama_ready = False
        ollama_reason = "local Ollama is not running"
    elif not ollama_model:
        ollama_ready = False
        ollama_reason = (
            "local Ollama is running but no vision model is installed; "
            f"pull {OLLAMA_SMALL_VISION_CHOICE} (a small free choice): "
            f"ollama pull {OLLAMA_SMALL_VISION_CHOICE}"
        )
    elif not is_vision_model(ollama_model):
        ollama_ready = False
        ollama_reason = f"model '{ollama_model}' is not a vision model"
    else:
        ollama_ready = True
        where = (
            "configured provider"
            if provider == "ollama"
            else "local Ollama is listening"
        )
        setting = (
            "LLM_VISION_MODEL"
            if explicit
            else (
                "LLM_MODEL"
                if configured and is_vision_model(configured)
                else "installed vision model"
            )
        )
        ollama_reason = f"{where}, {setting} {ollama_model}"

    routes.append(
        Route(
            name="ollama",
            label="Ollama vision model (local)",
            available=ollama_ready,
            reason=ollama_reason,
            provider="ollama",
            vision=True,
            model=ollama_model,
        )
    )

    # 4. Optional paid vision route, only when the user configured a paid
    #    provider and a key. Never before any free vision route.
    paid_model = explicit or configured
    paid_provider: str | None = None
    paid_ok = False

    if provider == "openai" and key:
        paid_model = paid_model or "gpt-4o-mini"
        paid_provider = "openai"
        paid_ok = is_vision_model(paid_model)
        paid_reason = (
            f"configured paid OpenAI key, model {paid_model}"
            if paid_ok
            else f"model '{paid_model}' is not a vision model"
        )
    elif provider == "openrouter" and key:
        paid_provider = "openrouter"
        paid_ok = (
            bool(paid_model)
            and not paid_model.endswith(":free")
            and is_vision_model(paid_model)
        )
        paid_reason = (
            f"configured paid OpenRouter key, model {paid_model}"
            if paid_ok
            else "set a paid OpenRouter vision model in LLM_VISION_MODEL"
        )
    elif provider in {"openai", "openrouter"}:
        paid_reason = "paid provider needs an API key"
    else:
        paid_reason = "no paid provider is configured"

    routes.append(
        Route(
            name="paid-vision",
            label=(
                "OpenAI vision (paid, optional)"
                if paid_provider == "openai"
                else "Paid vision model (optional)"
            ),
            available=paid_ok,
            reason=paid_reason,
            provider=paid_provider,
            vision=True,
        )
    )

    return routes


def select_vision_route(
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
    list_ollama_models: Callable[[str], list[str]] | None = None,
) -> Route:
    """The first ready vision route, free first; raises when none is ready."""

    for route in vision_route_candidates(
        env,
        probe_ollama,
        list_ollama_models,
    ):
        if route.available:
            return route

    raise VisionRouteError(
        "No vision model is ready for screen work. Free options:\n"
        "  - Gemini free tier: set LLM_PROVIDER=gemini and LLM_API_KEY\n"
        "  - OpenRouter: set LLM_PROVIDER=openrouter, LLM_API_KEY and a "
        ":free vision model in LLM_VISION_MODEL (or LLM_MODEL)\n"
        "  - Ollama: run Ollama and pull a small vision model "
        f"(for example {OLLAMA_SMALL_VISION_CHOICE}: "
        f"ollama pull {OLLAMA_SMALL_VISION_CHOICE})\n"
        "Optional paid route: set LLM_PROVIDER=openai (or openrouter) with "
        "a vision model and LLM_API_KEY."
    )


def create_vision_llm(
    route: Route,
    env: Mapping[str, str] | None = None,
) -> Any:
    """Create a multimodal client for a vision route."""

    values = _env(env)
    key = _api_key(values)
    explicit = _explicit_vision_model(values)
    configured = str(values.get("LLM_MODEL") or "").strip()

    if route.name == "gemini":
        base_url = (
            str(values.get("LLM_BASE_URL") or "").strip()
            or "https://generativelanguage.googleapis.com/v1beta/openai"
        )
        model = explicit or (
            configured
            if _configured_provider(values) == "gemini"
            and is_vision_model(configured)
            else ""
        ) or "gemini-2.0-flash"
        client = OpenAICompatibleLLM(
            base_url=base_url,
            api_key=key,
            model=model,
            timeout=180,
            max_attempts=1,
        )
    elif route.name == "openrouter-free":
        base_url = (
            str(values.get("LLM_BASE_URL") or "").strip()
            or "https://openrouter.ai/api/v1"
        )
        model = explicit or configured
        fallback_text = str(values.get("LLM_FALLBACK_MODELS") or "")
        fallback_models = [
            name.strip()
            for name in fallback_text.split(",")
            if name.strip().endswith(":free")
            and is_vision_model(name)
            and name.strip() != model
        ]
        client = OpenAICompatibleLLM(
            base_url=base_url,
            api_key=key,
            model=model,
            fallback_models=fallback_models,
            timeout=180,
            max_attempts=1,
        )
    elif route.name == "ollama":
        base_url = (
            str(values.get("LLM_BASE_URL") or "").strip()
            or OLLAMA_DEFAULT_URL
        )
        model = (
            str(getattr(route, "model", "") or "")
            or explicit
            or (configured if is_vision_model(configured) else "")
        )

        if not model:
            installed = installed_vision_models(base_url)
            model = installed[0] if installed else OLLAMA_SMALL_VISION_CHOICE

        client = OpenAICompatibleLLM(
            base_url=base_url,
            api_key="",
            model=model,
            timeout=resolve_ollama_timeout(values),
            max_attempts=1,
            think=False,
        )
    elif route.name == "paid-vision":
        if route.provider == "openai":
            base_url = (
                str(values.get("LLM_BASE_URL") or "").strip()
                or "https://api.openai.com/v1"
            )
            model = explicit or (
                configured if is_vision_model(configured) else ""
            ) or "gpt-4o-mini"
        else:
            base_url = (
                str(values.get("LLM_BASE_URL") or "").strip()
                or "https://openrouter.ai/api/v1"
            )
            model = explicit or configured

        client = OpenAICompatibleLLM(
            base_url=base_url,
            api_key=key,
            model=model,
            timeout=180,
            max_attempts=1,
        )
    else:
        raise RuntimeError(f"Unknown vision route: {route.name}")

    client.provider = route.provider or route.name

    return client


def describe_vision_routes(
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
    list_ollama_models: Callable[[str], list[str]] | None = None,
) -> str:
    """One line per vision route, for a status command or a log."""

    lines = ["Vision routes (free first, then optional paid):"]

    for index, route in enumerate(
        vision_route_candidates(env, probe_ollama, list_ollama_models),
        start=1,
    ):
        state = "ready" if route.available else "off"
        lines.append(
            f"  {index}. {route.name:<15} {state:<5} {route.label} — {route.reason}"
        )

    return "\n".join(lines)


def describe_routes(
    env: Mapping[str, str] | None = None,
    probe_ollama: Callable[[str], bool] | None = None,
) -> str:
    """One line per route, for a status command or a log."""

    lines = ["Model routes (free first):"]

    for index, route in enumerate(route_candidates(env, probe_ollama), start=1):
        state = "ready" if route.available else "off"
        mark = " [vision]" if route.vision else ""
        lines.append(
            f"  {index}. {route.name:<15} {state:<5} {route.label}{mark} — {route.reason}"
        )

    return "\n".join(lines)
