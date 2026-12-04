"""Page object for OwnStable login."""

from __future__ import annotations

from playwright.sync_api import Page, expect


class LoginPage:
    EMAIL = "#email"
    PASSWORD = "#password"
    LOGIN_BUTTON = 'button:has-text("Log in")'
    DONT_SHOW_AGAIN = 'button[aria-label="Don\'t show this again" i]'

    def __init__(self, page: Page, base_url: str) -> None:
        self.page = page
        self.base_url = base_url.rstrip("/")

    def goto(self) -> None:
        self.page.goto(
            f"{self.base_url}/login",
            wait_until="load",
            timeout=120_000,
        )
        self.page.wait_for_selector(self.EMAIL, timeout=60_000)

    def login(self, email: str, password: str) -> None:
        self.goto()
        self.page.locator(self.EMAIL).fill(email)
        self.page.locator(self.PASSWORD).fill(password)
        self.page.locator(self.LOGIN_BUTTON).click()
        # SPA: wait until we leave the login page
        for _ in range(60):
            if "/login" not in self.page.url:
                break
            self.page.wait_for_timeout(1000)
        else:
            raise TimeoutError("Login failed — still on login page after 60s")
        try:
            self.page.wait_for_load_state("domcontentloaded", timeout=15_000)
        except Exception:
            pass
        self.dismiss_optional_popup()

    def dismiss_optional_popup(self) -> None:
        button = self.page.locator(self.DONT_SHOW_AGAIN)
        if button.count() > 0 and button.is_visible(timeout=3_000):
            button.click()
            print("Dismissed 'Don't show this again' popup.")
        else:
            print("'Don't show this again' popup not shown this time — skipped.")

    def assert_logged_in(self) -> None:
        expect(self.page).not_to_have_url(f"{self.base_url}/login", timeout=30_000)
