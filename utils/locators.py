"""Case-insensitive helpers for user-facing Playwright text locators."""

from __future__ import annotations

import re
from re import Pattern

from playwright.sync_api import Locator, Page

TextLocatorRoot = Page | Locator

_XPATH_UPPER = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
_XPATH_LOWER = "abcdefghijklmnopqrstuvwxyz"


def get_by_text_insensitive(
    root: TextLocatorRoot,
    text: str | Pattern[str],
    *,
    exact: bool = False,
) -> Locator:
    """Find visible text without treating letter case as significant."""
    if isinstance(text, re.Pattern):
        pattern = text.pattern
        flags = text.flags | re.IGNORECASE
        if exact:
            pattern = f"^(?:{pattern})$"
    else:
        pattern = re.escape(text)
        flags = re.IGNORECASE
        if exact:
            pattern = f"^{pattern}$"
    return root.get_by_text(re.compile(pattern, flags))


def get_by_role_insensitive(
    root: TextLocatorRoot,
    role: str,
    *,
    name: str,
    exact: bool = False,
) -> Locator:
    """Find an accessible role by a case-insensitive accessible name."""
    pattern = re.escape(name)
    if exact:
        pattern = f"^{pattern}$"
    return root.get_by_role(role, name=re.compile(pattern, re.IGNORECASE))


def xpath_contains_text(expression: str, text: str) -> str:
    """Build a case-insensitive XPath `contains` predicate."""
    return (
        f"contains(translate({expression}, '{_XPATH_UPPER}', "
        f"'{_XPATH_LOWER}'), {xpath_literal(text.lower())})"
    )


def xpath_equals_text(expression: str, text: str) -> str:
    """Build a case-insensitive XPath equality predicate."""
    return (
        f"translate({expression}, '{_XPATH_UPPER}', '{_XPATH_LOWER}')"
        f" = {xpath_literal(text.lower())}"
    )


def xpath_literal(value: str) -> str:
    """Quote a string as an XPath 1.0 literal, including mixed quotes."""
    if "'" not in value:
        return f"'{value}'"
    if '"' not in value:
        return f'"{value}"'
    parts = value.split("'")
    return "concat(" + ', "\'", '.join(f"'{part}'" for part in parts) + ")"
