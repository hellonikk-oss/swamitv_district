from playwright.sync_api import sync_playwright
import os
import shutil

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILE_DIR = os.path.join(BASE_DIR, 'file')
os.makedirs(FILE_DIR, exist_ok=True)
def download_handle_barela(download):
    print('download started')
    barela_file = os.path.join(FILE_DIR, 'barela.xls')
    download.save_as(barela_file)
    print('download completed and saved to', barela_file)
    return barela_file


def download_barela_excel(headless: bool = False) -> str:
    """Open the MPIGR Svamitva dashboard, navigate to Jabalpur, and download the Barela Excel report.

    Uses Playwright Chromium and attaches ``download_handle_barela`` to handle
    saving the downloaded file.

    Args:
        headless: Whether to run Chromium in headless mode. Defaults to False.

    Returns:
        Path to the saved ``file/barela.xls`` file.
    """
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        try:
            page = browser.new_page()
            page.goto('https://services.mpigr.gov.in/svamitva_dashboard/', timeout=30000)
            print('open')
            page.wait_for_selector("//a[contains(text(),'जबलपुर')]").click()
            page.wait_for_selector("//a[contains(text(),'जबलपुर')]").click()
            download_btn = page.wait_for_selector("//button[contains(text(),'⬇ Download Excel')]")
            with page.expect_download() as download_info:
                download_btn.click()
            return download_handle_barela(download_info.value)
        finally:
            browser.close()


if __name__ == "__main__":
    download_barela_excel()
