import os
import sys

<<<<<<< HEAD
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)
FILE_DIR = os.path.join(BASE_DIR, "file")
os.makedirs(FILE_DIR, exist_ok=True)

from src.utility.playwright_helper import open_playwright_page


def download_handle_barela(download):
    print("download started")
    barela_file = os.path.join(FILE_DIR, "barela.xls")
    download.save_as(barela_file)
    print("download completed and saved to", barela_file)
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
    with open_playwright_page(headless=headless) as page:
        page.goto(
            "https://services.mpigr.gov.in/svamitva_dashboard/",
            timeout=60000,
            wait_until="domcontentloaded",
        )
        print("open")

        url_home = page.url
        district_link = page.locator("//a[contains(text(),'जबलपुर')]").first
        district_link.wait_for(state="visible", timeout=45000)
        district_link.click()
        page.wait_for_url(lambda url: url != url_home, timeout=45000)
        page.wait_for_load_state("domcontentloaded", timeout=30000)

        url_district = page.url
        tehsil_link = page.locator("//a[contains(text(),'जबलपुर')]").first
        tehsil_link.wait_for(state="visible", timeout=45000)
        tehsil_link.click()
        page.wait_for_url(lambda url: url != url_district, timeout=45000)
        page.wait_for_load_state("domcontentloaded", timeout=30000)

        download_btn = page.wait_for_selector("button.btn-download-excel", timeout=45000)
        with page.expect_download(timeout=60000) as download_info:
            download_btn.click(force=True)
        return download_handle_barela(download_info.value)


if __name__ == "__main__":
    download_barela_excel()
=======
os.makedirs('./cmhelpline', exist_ok=True)

def download_handle(download):
    print('download started')
    for f in ['./cmhelpline/swamitv.xls', './cmhelpline/swamitv.xlsx']:
        if os.path.exists(f):
            os.remove(f)
  
    download.save_as('./cmhelpline/swamitv.xlsx')
    shutil.copyfile('./cmhelpline/swamitv.xlsx', './cmhelpline/swamitv.xls')
    print('download completed')
    

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    page = browser.new_page()
    page.goto('https://services.mpigr.gov.in/svamitva_dashboard/')
    print('open')
    page.wait_for_selector("//a[contains(text(),'जबलपुर')]").click()
    page.wait_for_selector("//a[contains(text(),'जबलपुर')]").click()
    page.on('download', download_handle) 
    page.wait_for_selector("//button[contains(text(),'⬇ Download Excel')]").click()
    page.wait_for_timeout(5000)
    browser.close()
>>>>>>> parent of f9247b8 (swamitv_barla_excel)
