"""Browser window sizing helpers for visible Playwright sessions."""

from playwright.sync_api import Page


def maximize_browser_window(page: Page) -> None:
    """Maximize the browser window without emulating a fixed viewport."""
    session = page.context.new_cdp_session(page)
    try:
        window_id = session.send("Browser.getWindowForTarget")["windowId"]
        session.send(
            "Browser.setWindowBounds",
            {"windowId": window_id, "bounds": {"windowState": "maximized"}},
        )
    finally:
        session.detach()
