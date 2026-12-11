import os
import shutil
import sys
from playwright.sync_api import sync_playwright

from pathlib import Path
# Windows terminal me Hindi text sahi se print karne ke liye
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")



# Get the base directory (two levels up from the current file)
BASE_DIR = Path(__file__).resolve().parent.parent

# Define the file directory
FILE_DIR = BASE_DIR / "file"

def download_handle(download):
    print('download started')
    for f in [FILE_DIR / "barela.xls", FILE_DIR / "barela.xlsx"]:
        if os.path.exists(f):
            os.remove(f)
  
    download.save_as(FILE_DIR / "barela.xlsx")
    shutil.copyfile(FILE_DIR / "barela.xlsx", FILE_DIR / "barela.xls")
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
