
import re
import os
import sys
import json
from playwright.sync_api import sync_playwright
from datetime import datetime


from pathlib import Path
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# Get the base directory (two levels up from the current file)
BASE_DIR = Path(__file__).resolve().parent.parent.parent
# Define the file directory
FILE_DIR = str(BASE_DIR) / "file"

def download_handle_district(download):
    print('download started')
    district_file = os.path.join(FILE_DIR, 'district.xls')
    district_old_file = os.path.join(FILE_DIR, 'district_old.xls')
    if os.path.exists(district_file):
        if os.path.exists(district_old_file):
            os.remove(district_old_file)
        os.rename(district_file, district_old_file)
    download.save_as(district_file)
    print('download completed District')


def download_handle_block(download):
    print('download started')
    block_file = os.path.join(FILE_DIR, 'block.xls')
    block_old_file = os.path.join(FILE_DIR, 'block_old.xls')
    if os.path.exists(block_file):
        if os.path.exists(block_old_file):
            os.remove(block_old_file)
        os.rename(block_file, block_old_file)
    download.save_as(block_file)
    print('download completed Block')
