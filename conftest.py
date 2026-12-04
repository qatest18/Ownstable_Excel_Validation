"""Pytest fixtures for OwnStable Playwright tests."""

from __future__ import annotations

from pathlib import Path

import pytest
from playwright.sync_api import Browser, BrowserContext, Page

import config
from pages.login_page import LoginPage
from utils.browser_window import maximize_browser_window


@pytest.fixture(scope="session")
def browser_context_args(browser_context_args: dict) -> dict:
    return {
        **browser_context_args,
        "accept_downloads": True,
        "no_viewport": True,
    }


@pytest.fixture(scope="session")
def browser_type_launch_args(browser_type_launch_args: dict) -> dict:
    """Use system Chrome to avoid downloading Playwright Chromium (disk space)."""
    return {
        **browser_type_launch_args,
        "channel": "chrome",
        "headless": False,
        "args": [*(browser_type_launch_args.get("args") or []), "--start-maximized"],
    }


@pytest.fixture(autouse=True)
def maximize_display_for_ui_tests(request: pytest.FixtureRequest) -> None:
    if "page" in request.fixturenames:
        maximize_browser_window(request.getfixturevalue("page"))


@pytest.fixture(scope="session")
def downloads_dir() -> Path:
    path = config.DOWNLOADS_DIR
    path.mkdir(parents=True, exist_ok=True)
    return path


@pytest.fixture
def logged_in_page(page: Page) -> Page:
    login = LoginPage(page, config.BASE_URL)
    login.login(config.EMAIL, config.PASSWORD)
    login.assert_logged_in()
    return page
