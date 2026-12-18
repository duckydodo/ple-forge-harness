"""Feature-flag configuration for ple-forge-harness."""
from __future__ import annotations

import os
from typing import Any


def _env_bool(name: str, default: bool) -> bool:
    raw = os.environ.get(name)
    if raw is None:
        return default
    return raw.strip().lower() in ("1", "true", "yes", "on")


def _env_int(name: str, default: int) -> int:
    raw = os.environ.get(name)
    if raw is None:
        return default
    try:
        return int(raw.strip())
    except ValueError:
        return default


ENABLE_M1_TRIAGE: bool = _env_bool("ENABLE_M1_TRIAGE", True)
ENABLE_M2_INSPECTORS: bool = _env_bool("ENABLE_M2_INSPECTORS", True)
MAX_ACTIVE_IMAGES: int = max(1, _env_int("MAX_ACTIVE_IMAGES", 4))


def active_config() -> dict[str, Any]:
    """Return active feature flags as a JSON-serializable dict."""
    return {
        "ENABLE_M1_TRIAGE": ENABLE_M1_TRIAGE,
        "ENABLE_M2_INSPECTORS": ENABLE_M2_INSPECTORS,
        "MAX_ACTIVE_IMAGES": MAX_ACTIVE_IMAGES,
    }
