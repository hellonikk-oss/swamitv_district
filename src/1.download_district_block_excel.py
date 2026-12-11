from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
import inspect
import json
import os
from pathlib import Path
import re
import sys

# Ensure UTF-8 output encoding for Windows terminal
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# Get the base directory (two levels up from the current file)
BASE_DIR = Path(__file__).resolve().parent.parent

# Add the project root to Python's search path so "from src..." imports work
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

# Define the file directory
FILE_DIR = BASE_DIR / "file"

from src.utility.playwright_helper import open_playwright_page

# Wrap open_playwright_page as a context manager if @contextmanager is missing in playwright_helper.py
if inspect.isgeneratorfunction(open_playwright_page):
    open_playwright_page = contextmanager(open_playwright_page)

IST = timezone(timedelta(hours=5, minutes=30))


def _rotate_and_save_download(download, filename: str, label: str) -> None:
    """Rotates an existing Excel file to ``*_old.xls`` and saves the new download."""
    print("download started")
    target_file = os.path.join(FILE_DIR, filename)
    stem, ext = os.path.splitext(filename)
    old_file = os.path.join(FILE_DIR, f"{stem}_old{ext}")
    if os.path.exists(target_file):
        if os.path.exists(old_file):
            os.remove(old_file)
        os.rename(target_file, old_file)
    download.save_as(target_file)
    print(f"download completed {label}")


def download_handle_district(download):
    _rotate_and_save_download(download, "district.xls", "District")


def download_handle_block(download):
    _rotate_and_save_download(download, "block.xls", "Block")


def _fallback_ist_hour() -> str:
    return datetime.now(IST).strftime("%d %b %Y, %I:00 %p IST")


def download_svamitva_excel(headless=False, raise_on_error: bool = False):
    """Downloads district and block-level Svamitva Excel reports and fetches the last refreshed time.

    Launches a Chromium browser via Playwright to navigate the MPIGR Svamitva dashboard,
    downloads the district-level report ('./file/district.xls'), opens the Jabalpur
    block-level view to download the block report ('./file/block.xls'), and extracts
    the dashboard's last refreshed timestamp with minutes rounded to ':00'.
    Existing report files are rotated to '_old.xls' before saving new ones.

    Args:
        headless (bool, optional): If True, runs the browser in headless mode without
            a visible UI. Defaults to False.
        raise_on_error (bool, optional): If True, raises a RuntimeError with step
            context instead of returning None on failure. Defaults to False.

    Returns:
        str | None: The formatted last refreshed timestamp (e.g., '23 Nov 2026, 05:00 PM IST'),
            or None if an error occurs and ``raise_on_error`` is False.
    """
    os.makedirs(FILE_DIR, exist_ok=True)
    full_text_hour = None
    current_step = "launching browser"

    try:
        with open_playwright_page(headless=headless) as page:
            # 1. Open district registration dashboard and download District report
            current_step = "loading district dashboard"
            district_url = "https://services.mpigr.gov.in/svamitva_dashboard/district-registration"
            page.goto(district_url, timeout=60000, wait_until="domcontentloaded")

            current_step = "downloading district Excel report"
            excel_download = page.wait_for_selector("button.btn-download-excel", timeout=45000)
            with page.expect_download(timeout=60000) as download_info:
                excel_download.click(force=True)
            download_handle_district(download_info.value)

            # 2. Click Jabalpur district row and wait for the block-level view URL
            current_step = "navigating to Jabalpur block view"
            current_url = page.url
            jabalpur_link = page.locator("//a[contains(text(),'जबलपुर')]").first
            jabalpur_link.wait_for(state="visible", timeout=45000)
            jabalpur_link.click()
            page.wait_for_url(lambda url: url != current_url, timeout=45000)
            page.wait_for_load_state("domcontentloaded", timeout=30000)

            # 3. Download Block level report
            current_step = "downloading block Excel report"
            block_download = page.wait_for_selector("button.btn-download-excel", timeout=45000)
            with page.expect_download(timeout=60000) as download_info:
                block_download.click(force=True)
            download_handle_block(download_info.value)

            # 4. Get last refreshed timestamp (fallback to current IST hour if navbar fails)
            current_step = "fetching dashboard refresh timestamp"
            try:
                page.goto(
                    "https://services.mpigr.gov.in/svamitva_dashboard/",
                    timeout=45000,
                    wait_until="domcontentloaded",
                )
                refreshed_locator = page.locator("span.navbar-refreshed-value")
                refreshed_locator.wait_for(state="visible", timeout=30000)
                full_text = refreshed_locator.inner_text().strip()
                full_text_hour = re.sub(r":\d{2}", ":00", full_text)
            except Exception as ts_exc:
                print(f"Warning: could not read dashboard refresh timestamp ({ts_exc}); using IST fallback.")
                full_text_hour = _fallback_ist_hour()

            print("Full text:", full_text_hour)

            # Persist and rotate refreshed timestamp in refresh_time.json
            time_file = os.path.join(FILE_DIR, "refresh_time.json")
            old_time = None
            if os.path.exists(time_file):
                try:
                    with open(time_file, "r", encoding="utf-8") as f:
                        prev_data = json.load(f)
                        old_time = prev_data.get("current_time")
                except Exception:
                    pass

            if not old_time:
                district_old = os.path.join(FILE_DIR, "district_old.xls")
                if os.path.exists(district_old):
                    dt = datetime.fromtimestamp(os.path.getmtime(district_old), tz=IST)
                    old_time = dt.strftime("%d %b %Y, %I:00 %p IST")

            time_data = {
                "current_time": full_text_hour,
                "old_time": old_time,
            }
            try:
                with open(time_file, "w", encoding="utf-8") as f:
                    json.dump(time_data, f, indent=2)
                print(f"Saved refreshed time to {time_file}")
            except Exception as e:
                print(f"Warning: could not save {time_file}: {e}")

    except Exception as e:
        print(f"\n[X] Error during {current_step}: {e}")
        print("\nPossible reasons: website server error, network connectivity issue, or element not found.")
        if raise_on_error:
            raise RuntimeError(f"Failed while {current_step}: {e}") from e
        return None

    return full_text_hour


# if __name__ == "__main__":
#     refreshed_time = download_svamitva_excel()
#     print("Returned value:", refreshed_time)