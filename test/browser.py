"""Optional headless smoke test. Run through test/packed.sh with EXCELTS_CHROMIUM set."""

import os
from pathlib import Path

from playwright.sync_api import sync_playwright

with sync_playwright() as playwright:
    browser = playwright.chromium.launch(
        executable_path=os.environ["EXCELTS_CHROMIUM"],
        headless=True,
        chromium_sandbox=True,
        timeout=15000,
    )
    try:
        page = browser.new_page(offline=True)
        page.set_default_timeout(15000)
        # Serve just the two test artifacts in memory on a secure localhost origin.
        origin = "http://localhost"
        page.route(f"{origin}/browser.html", lambda route: route.fulfill(path=Path("browser.html")))
        page.route(f"{origin}/browser.js", lambda route: route.fulfill(path=Path("browser.js")))
        page.goto(f"{origin}/browser.html")
        page.wait_for_function("document.querySelector('#result').textContent !== 'Pending'")
        result = page.locator("#result").inner_text()
        if result != "Passed":
            raise RuntimeError(result)
        print("Packed consumer passed in Chromium", browser.version)
    finally:
        browser.close()
