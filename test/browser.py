"""Optional headless smoke test. Run through test/packed.sh with EXCELTS_CHROMIUM set."""

import os
from pathlib import Path
import sys

from playwright.sync_api import sync_playwright


def verify(browser, script):
    # Use a new offline context for each script, on a secure localhost origin.
    page = browser.new_page(offline=True)
    try:
        page.set_default_timeout(15000)
        origin = "http://localhost"
        page.route(f"{origin}/browser.html", lambda route: route.fulfill(path=Path("browser.html")))
        page.route(f"{origin}/browser.js", lambda route: route.fulfill(path=Path(script)))
        page.route(f"{origin}/accounting.xlsx", lambda route: route.fulfill(path=Path("accounting.xlsx")))
        page.route(f"{origin}/filters.xlsx", lambda route: route.fulfill(path=Path("filters.xlsx")))
        page.route(f"{origin}/phonetic.xlsx", lambda route: route.fulfill(path=Path("phonetic.xlsx")))
        page.route(f"{origin}/locale.xlsx", lambda route: route.fulfill(path=Path("locale.xlsx")))
        page.goto(f"{origin}/browser.html")
        page.wait_for_function("document.querySelector('#result').textContent !== 'Pending'")
        result = page.locator("#result").inner_text()
        if result != "Passed":
            raise RuntimeError(f"{script} failed: {result}")
        print(script, "passed in Chromium", browser.version)
    finally:
        page.close()


with sync_playwright() as playwright:
    browser = playwright.chromium.launch(
        executable_path=os.environ["EXCELTS_CHROMIUM"],
        headless=True,
        chromium_sandbox=True,
        timeout=15000,
    )
    try:
        for script in sys.argv[1:] or ["browser.js"]:
            verify(browser, script)
    finally:
        browser.close()
