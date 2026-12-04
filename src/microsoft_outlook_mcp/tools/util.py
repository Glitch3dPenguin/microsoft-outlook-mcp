"""Shared helpers for tool implementations."""

from __future__ import annotations

import json
from typing import Any


def dumps(payload: Any) -> str:
    """Serialize a structured result as indented JSON (tool return convention)."""
    return json.dumps(payload, indent=2, ensure_ascii=False)
