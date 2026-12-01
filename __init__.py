"""ZhiDian Workbench plugin for Hermes Agent (Python 3.11+ stdlib only)."""

from __future__ import annotations

from functools import partial
from typing import Any

from .tools import (
    DESKTOP_BRIDGE_SCHEMA,
    DIFF_COMPARE_SCHEMA,
    ORGANIZE_PLAN_SCHEMA,
    SHEET_INSPECT_SCHEMA,
    PluginSettings,
    zhidian_desktop_bridge,
    zhidian_diff_compare,
    zhidian_organize_plan,
    zhidian_sheet_inspect,
)

TOOLSET_NAME = "zhidian-workbench"


def _load_settings(ctx: Any) -> PluginSettings:
    raw_root = ctx.get_config("workspace_root", "")
    raw_port = ctx.get_config("desktop_bridge_port", 47600)
    raw_locale = ctx.get_config("locale", "en")
    try:
        port = int(raw_port) if raw_port is not None else 47600
    except (TypeError, ValueError):
        port = 0
    if not (1 <= port <= 65535):
        port = 0
    locale = "zh" if str(raw_locale or "en").strip().lower().startswith("zh") else "en"
    return PluginSettings(workspace_root=str(raw_root).strip() if raw_root else "", desktop_bridge_port=port, locale=locale)


def register(ctx: Any) -> None:
    """Register all four ZhiDian Workbench tools with Hermes Agent."""
    settings = _load_settings(ctx)
    for name, schema, fn in (
        ("zhidian_diff_compare", DIFF_COMPARE_SCHEMA, zhidian_diff_compare),
        ("zhidian_sheet_inspect", SHEET_INSPECT_SCHEMA, zhidian_sheet_inspect),
        ("zhidian_organize_plan", ORGANIZE_PLAN_SCHEMA, zhidian_organize_plan),
        ("zhidian_desktop_bridge", DESKTOP_BRIDGE_SCHEMA, zhidian_desktop_bridge),
    ):
        ctx.register_tool(
            name=name,
            toolset=TOOLSET_NAME,
            schema=schema,
            handler=partial(fn, settings=settings),
            requires_env=[],
            is_async=False,
            description=schema["description"],
        )
