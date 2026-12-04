#!/usr/bin/env python3
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from playwright.sync_api import sync_playwright
import config
from pages.login_page import LoginPage
from utils.browser_window import maximize_browser_window

with sync_playwright() as p:
    browser = p.chromium.launch(
        channel="chrome", headless=False, args=["--start-maximized"]
    )
    context = browser.new_context(no_viewport=True)
    page = context.new_page()
    maximize_browser_window(page)
    LoginPage(page, config.BASE_URL).login(config.EMAIL, config.PASSWORD)
    page.goto(
        f"{config.BASE_URL}/reports/provider-statement",
        wait_until="load",
        timeout=120_000,
    )
    print("URL:", page.url)
    print(page.locator("body").inner_text()[:4000])
    html = page.content()
    for needle in ["Please select", "service provider", "Month Due", "Export"]:
        i = html.lower().find(needle.lower())
        print(f"\n--- {needle} at {i} ---")
        if i >= 0:
            print(html[i:i+800])
    browser.close()
