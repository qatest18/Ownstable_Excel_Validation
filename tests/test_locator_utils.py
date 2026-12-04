from __future__ import annotations

import re
from unittest.mock import Mock

import pytest

from pages.login_page import LoginPage
from utils.locators import (
    get_by_role_insensitive,
    get_by_text_insensitive,
    xpath_contains_text,
    xpath_equals_text,
    xpath_literal,
)


def test_login_navigation_waits_for_full_load_with_120_second_timeout() -> None:
    page = Mock()

    LoginPage(page, "https://example.test/").goto()

    page.goto.assert_called_once_with(
        "https://example.test/login",
        wait_until="load",
        timeout=120_000,
    )
    page.wait_for_selector.assert_called_once_with("#email", timeout=60_000)


def test_login_navigation_load_failure_is_not_ignored() -> None:
    page = Mock()
    page.goto.side_effect = TimeoutError("page did not load")

    with pytest.raises(TimeoutError, match="page did not load"):
        LoginPage(page, "https://example.test").goto()

    page.wait_for_selector.assert_not_called()


def test_text_locator_is_case_insensitive_for_exact_and_partial_matches() -> None:
    root = Mock()

    get_by_text_insensitive(root, "Live", exact=True)
    exact_pattern = root.get_by_text.call_args.args[0]
    assert exact_pattern == re.compile("^Live$", re.IGNORECASE)

    get_by_text_insensitive(root, "Live")
    partial_pattern = root.get_by_text.call_args.args[0]
    assert partial_pattern == re.compile("Live", re.IGNORECASE)


def test_text_locator_accepts_compiled_pattern_and_preserves_expression() -> None:
    root = Mock()
    empty_state_pattern = re.compile(
        r"No (invoices|data|results) found|nothing to (show|display)|no records",
        re.IGNORECASE,
    )

    get_by_text_insensitive(root, empty_state_pattern)

    assert root.get_by_text.call_args.args[0] == empty_state_pattern


def test_exact_compiled_text_pattern_is_anchored() -> None:
    root = Mock()
    text_pattern = re.compile("Live")

    get_by_text_insensitive(root, text_pattern, exact=True)

    assert root.get_by_text.call_args.args[0] == re.compile(
        "^(?:Live)$", re.IGNORECASE
    )


def test_role_locator_is_case_insensitive_for_exact_accessible_names() -> None:
    root = Mock()

    get_by_role_insensitive(root, "link", name="Live", exact=True)

    root.get_by_role.assert_called_once_with(
        "link",
        name=re.compile("^Live$", re.IGNORECASE),
    )


def test_xpath_text_predicates_ignore_ascii_letter_case() -> None:
    assert xpath_contains_text(".", "Live") == (
        "contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', "
        "'abcdefghijklmnopqrstuvwxyz'), 'live')"
    )
    assert xpath_equals_text("normalize-space()", "Export") == (
        "translate(normalize-space(), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', "
        "'abcdefghijklmnopqrstuvwxyz') = 'export'"
    )


def test_xpath_literal_escapes_values_with_both_quote_types() -> None:
    assert xpath_literal("provider's \"statement\"") == (
        "concat('provider', \"'\", 's \"statement\"')"
    )
