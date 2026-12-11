import os
import shutil
import sys
from pathlib import Path
# Windows terminal me Hindi text sahi se print karne ke liye
# if hasattr(sys.stdout, "reconfigure"):
#     sys.stdout.reconfigure(encoding="utf-8")



# Get the base directory (two levels up from the current file)
BASE_DIR = Path(__file__).resolve().parent.parent

# Add the project root so imports from the src package work when run directly.
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

# Define the file directory
FILE_DIR = BASE_DIR / "file"

from src.utility.playwright_helper import open_playwright_page

TEHSIL_LIST = [
    "कटंगी",
    "कुंडम",
    "जबलपुर",
    "पनागर",
    "पाटन",
    "पोंडा",
    "मझौली",
    "शहपुरा",
    "सिहोरा",
]


def download_all_tehsils(tehsil_list, output_dir=FILE_DIR, headless=False):
    """Downloads tehsil-wise Svamitva Excel reports for Jabalpur district.

    Launches a Chromium browser via Playwright, iterates through each tehsil in
    ``tehsil_list``, navigates the MPIGR Svamitva dashboard to drill down into
    district ``'जबलपुर'`` and the target tehsil, triggers the Excel export, and
    saves the downloaded workbook as ``<tehsil>.xlsx`` inside ``output_dir``.
    """
    os.makedirs(output_dir, exist_ok=True)
    errors: dict[str, str] = {}

    with open_playwright_page(headless=headless) as page:
        for tehsil in tehsil_list:
            try:
                print(f"\n--- Processing Tehsil: {tehsil} ---")
                page.goto(
                    "https://services.mpigr.gov.in/svamitva_dashboard/",
                    timeout=60000,
                    wait_until="domcontentloaded",
                )

                # 1. Select District 'जबलपुर' and wait for URL transition
                url_home = page.url
                jabalpur_link = page.locator("//a[contains(text(),'जबलपुर')]").first
                jabalpur_link.wait_for(state="visible", timeout=45000)
                jabalpur_link.click()
                page.wait_for_url(lambda url: url != url_home, timeout=45000)
                page.wait_for_load_state("domcontentloaded", timeout=30000)

                # 2. Select target Tehsil and wait for URL transition
                url_district = page.url
                tehsil_link = page.locator(f"//a[contains(text(),'{tehsil}')]").first
                tehsil_link.wait_for(state="visible", timeout=45000)
                tehsil_link.click()
                page.wait_for_url(lambda url: url != url_district, timeout=45000)
                page.wait_for_load_state("domcontentloaded", timeout=30000)

                # 3. Download Excel report
                download_btn = page.wait_for_selector("button.btn-download-excel", timeout=45000)
                with page.expect_download(timeout=60000) as download_info:
                    download_btn.click(force=True)

                download = download_info.value

                xlsx_path = os.path.join(output_dir, f"{tehsil}.xlsx")
                xls_path = os.path.join(output_dir, f"{tehsil}.xls")

                for f in [xlsx_path, xls_path]:
                    if os.path.exists(f):
                        os.remove(f)

                download.save_as(xlsx_path)
                shutil.copyfile(xlsx_path, xls_path)
                print(f"Download completed: {xlsx_path}")
                os.remove(xls_path)

            except Exception as e:
                errors[tehsil] = str(e)
                print(f"[Error] {tehsil} download nahi ho paya: {e}")

    return errors


if __name__ == "__main__":
    download_all_tehsils(TEHSIL_LIST)
