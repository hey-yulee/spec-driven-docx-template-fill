"""Built-in generators for template specs."""

from __future__ import annotations

from datetime import datetime
from typing import Any


def today_cn(*, fill_input: dict[str, Any], field: dict[str, Any], context: dict[str, Any]) -> str:
    return datetime.now().strftime("%Y年%m月%d日")


def today_iso(*, fill_input: dict[str, Any], field: dict[str, Any], context: dict[str, Any]) -> str:
    return datetime.now().strftime("%Y-%m-%d")


def copy_from(
    *, fill_input: dict[str, Any], field: dict[str, Any], context: dict[str, Any]
) -> str:
    source_key = field.get("generator_args", {}).get("source_key")
    if not source_key:
        return ""
    return str(fill_input.get(source_key, ""))
