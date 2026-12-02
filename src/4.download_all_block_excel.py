from playwright.sync_api import sync_playwright
import os
import sys
import shutil

# Windows terminal me Hindi text sahi se print karne ke liye
sys.stdout.reconfigure(encoding='utf-8')

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILE_DIR = os.path.join(BASE_DIR, 'file')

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

    Workflow per Tehsil:
        1. Ensures ``output_dir`` exists (creating it if necessary).
        2. Navigates to ``https://services.mpigr.gov.in/svamitva_dashboard/``
           (30 s timeout) and waits for ``networkidle`` (15 s timeout).
        3. Clicks the ``'जबलपुर'`` district link (10 s selector timeout) and waits
           for ``networkidle`` (15 s timeout).
        4. Clicks the link matching ``tehsil`` (10 s selector timeout) and waits
           for ``networkidle`` (15 s timeout).
        5. Triggers ``'⬇ Download Excel'`` inside ``page.expect_download`` (30 s
           download timeout, 10 s selector timeout).
        6. Deletes any pre-existing ``<tehsil>.xlsx`` or ``<tehsil>.xls`` in
           ``output_dir``, saves the download to ``<tehsil>.xlsx``, temporarily
           copies it to ``<tehsil>.xls``, logs completion, and removes ``<tehsil>.xls``.
        7. Logs any per-tehsil exception and continues with remaining tehsils;
           closes the browser once all tehsils finish.

    Args:
        tehsil_list (list[str]): Sequence of Hindi tehsil names (e.g.,
            ``TEHSIL_LIST``) matching the dashboard link text and output filenames.
        output_dir (str, optional): Directory path where downloaded ``<tehsil>.xlsx``
            files are saved. Defaults to ``FILE_DIR``.
        headless (bool, optional): If ``True``, runs Chromium in headless mode
            without a visible browser window. Defaults to ``False``.

    Returns:
        None

    Side Effects:
        - Creates ``output_dir`` if it does not already exist.
        - Removes existing ``<output_dir>/<tehsil>.xlsx`` and
          ``<output_dir>/<tehsil>.xls`` files before saving the new download.
        - Writes ``<output_dir>/<tehsil>.xlsx`` for each successfully downloaded tehsil.
        - Prints progress and error messages to standard output.
    """
    os.makedirs(output_dir, exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        page = browser.new_page()

        for tehsil in tehsil_list:
            try:
                print(f"\n--- Processing Tehsil: {tehsil} ---")
                page.goto('https://services.mpigr.gov.in/svamitva_dashboard/', timeout=30000)
                page.wait_for_load_state('networkidle', timeout=15000)

                # 1. Pehli baar click: District 'जबलपुर' select karna
                page.wait_for_selector("//a[contains(text(),'जबलपुर')]", timeout=10000).click()
                page.wait_for_load_state('networkidle', timeout=15000)

                # 2. Doosri baar click: Tehsil select karna
                page.wait_for_selector(f"//a[contains(text(),'{tehsil}')]", timeout=10000).click()
                page.wait_for_load_state('networkidle', timeout=15000)

                # 3. Excel download karna
                with page.expect_download(timeout=30000) as download_info:
                    page.wait_for_selector("//button[contains(text(),'⬇ Download Excel')]", timeout=10000).click()

                download = download_info.value

                xlsx_path = os.path.join(output_dir, f"{tehsil}.xlsx")
                xls_path = os.path.join(output_dir, f"{tehsil}.xls")

                for f in [xlsx_path, xls_path]:
                    if os.path.exists(f):
                        os.remove(f)

                download.save_as(xlsx_path)
                shutil.copyfile(xlsx_path, xls_path)
                print(f"Download completed: {xlsx_path}")
                os.remove(xls_path)  # Optional: Remove the .xlsx file if only .xls is needed

            except Exception as e:
                print(f"[Error] {tehsil} download nahi ho paya: {e}")

        browser.close()


if __name__ == "__main__":
    download_all_tehsils(TEHSIL_LIST)