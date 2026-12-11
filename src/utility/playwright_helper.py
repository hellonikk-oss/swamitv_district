import os
from contextlib import contextmanager
from typing import Generator

from playwright.sync_api import Browser, BrowserContext, Page, sync_playwright

CONTAINER_CHROMIUM_ARGS = [
    "--no-sandbox",
    "--disable-setuid-sandbox",
    "--disable-dev-shm-usage",
    "--disable-gpu",
]

DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)


def launch_chromium(playwright_instance, headless: bool = True) -> Browser:
    """Launches Chromium with container-safe flags suitable for Render/Docker."""
    return playwright_instance.chromium.launch(
        headless=headless,
        args=list(CONTAINER_CHROMIUM_ARGS),
    )


@contextmanager
def open_playwright_page(
    headless: bool = True,
    accept_downloads: bool = True,
    ignore_https_errors: bool = True,
) -> Generator[Page, None, None]:
    """Opens a container-safe Playwright Chromium page and guarantees cleanup."""
    with sync_playwright() as p:
        browser = launch_chromium(p, headless=headless)
        context: BrowserContext = browser.new_context(
            accept_downloads=accept_downloads,
            ignore_https_errors=ignore_https_errors,
            user_agent=DEFAULT_USER_AGENT,
        )
        page = context.new_page()
        try:
            yield page
        finally:
            context.close()
            browser.close()
