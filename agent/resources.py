"""Find data folders that ship with the app (recipes, prompts).

In the frozen executable those folders live under ``sys._MEIPASS``. In a
checkout they sit next to ``run.py``. An environment variable can point a
test or a user at another folder.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path


def data_dir(name: str) -> Path:
    override = os.environ.get(f"OFFICE_AGENT_{name.upper()}_DIR", "").strip()

    if override:
        return Path(override).expanduser().resolve()

    bundle = getattr(sys, "_MEIPASS", None)

    if bundle:
        candidate = Path(bundle) / name

        if candidate.is_dir():
            return candidate

    return Path(__file__).resolve().parent.parent / name
