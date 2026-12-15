from datetime import datetime
import json
from pathlib import Path
import re
import pandas as pd

# Locate project root (<repo>/src/utility/helper_organizing_bock_dis_file.py -> <repo>)
BASE_DIR = Path(__file__).resolve().parent.parent.parent
FILE_DIR = BASE_DIR / "file"
FILE_DIR.mkdir(parents=True, exist_ok=True)


def parse_and_format_timestamp(raw_value):
    """
    Parses a timestamp string or epoch float/int and formats it as:
    'Completed on DD-MM-YYYY at H:MM AM/PM' (e.g., 'Completed on 25-11-2026 at 5:00 PM').
    """
    if not raw_value:
        return None

    # If it's a file mtime (float/int)
    if isinstance(raw_value, (int, float)):
        dt = datetime.fromtimestamp(raw_value)
        date_str = dt.strftime('%d-%m-%Y')
        hour_str = dt.strftime('%I').lstrip('0')
        minute_ampm = dt.strftime('%M %p')
        return f"Completed on {date_str} at {hour_str}:{minute_ampm}"

    if isinstance(raw_value, str):
        val = raw_value.strip()
        if val.startswith("Completed on "):
            return val

        # Format: "25 Nov 2026, 05:00 PM IST" or "25 Nov 2026, 05:00 PM"
        m1 = re.search(r'(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4}),?\s+(\d{1,2}):(\d{2})\s*(AM|PM)?', val, re.IGNORECASE)
        if m1:
            day, month_str, year, hour, minute, ampm = m1.groups()
            ampm_part = ampm or ""
            dt = datetime.strptime(f"{day} {month_str[:3]} {year} {hour}:{minute} {ampm_part}".strip(),
                                   "%d %b %Y %I:%M %p" if ampm else "%d %b %Y %H:%M")
            date_str = dt.strftime('%d-%m-%Y')
            hour_str = dt.strftime('%I').lstrip('0')
            minute_ampm = dt.strftime('%M %p')
            return f"Completed on {date_str} at {hour_str}:{minute_ampm}"

        # Format: "25-11-2026 5:00 PM" or "25-11-2026 at 5:00 PM"
        m2 = re.search(r'(\d{1,2})[-/](\d{1,2})[-/](\d{4})\s*(?:at)?\s*(\d{1,2}):(\d{2})\s*(AM|PM)?', val, re.IGNORECASE)
        if m2:
            day, month, year, hour, minute, ampm = m2.groups()
            ampm_part = ampm or ""
            dt = datetime.strptime(f"{int(day):02d}-{int(month):02d}-{year} {hour}:{minute} {ampm_part}".strip(),
                                   "%d-%m-%Y %I:%M %p" if ampm else "%d-%m-%Y %H:%M")
            date_str = dt.strftime('%d-%m-%Y')
            hour_str = dt.strftime('%I').lstrip('0')
            minute_ampm = dt.strftime('%M %p')
            return f"Completed on {date_str} at {hour_str}:{minute_ampm}"

    return str(raw_value)


def get_column_headers(current_file=None, old_file=None):
    """
    Determines the header names for 'Completed' and 'Completed_old'.
    Priority:
    1. refresh_time.json (saved from 1.block_dis_excel_download.py)
    2. File modification timestamps of current_file and old_file.
    """
    time_file = FILE_DIR / "refresh_time.json"
    current_time_raw = None
    old_time_raw = None

    if time_file.exists():
        try:
            with time_file.open("r", encoding="utf-8") as f:
                data = json.load(f)
                current_time_raw = data.get('current_time')
                old_time_raw = data.get('old_time')
        except Exception:
            pass

    # Fallbacks from file modification times if missing
    current_path = Path(current_file) if current_file else None
    if not current_time_raw and current_path and current_path.exists():
        current_time_raw = current_path.stat().st_mtime

    old_path = Path(old_file) if old_file else None
    if not old_time_raw and old_path and old_path.exists():
        old_time_raw = old_path.stat().st_mtime

    current_header = parse_and_format_timestamp(current_time_raw) 
    old_header = parse_and_format_timestamp(old_time_raw) 

    return current_header, old_header


def check_files_exist(file_paths):
    """Verify all required input files exist before processing."""
    missing = [p for p in file_paths if not Path(p).exists()]
    if missing:
        print("Skipping step — missing required file(s):")
        for m in missing:
            print(f"  - {m}")
        current_files = [entry.name for entry in FILE_DIR.iterdir()]
        print(f"Files currently inside '{FILE_DIR}': {current_files}")
        return False
    return True
def sort_with_total_at_bottom(df, name_col, sort_cols=None, ascending=True):
    """Separates the 'Total' row, sorts the remaining rows, and places 'Total' at the bottom."""
    is_total = df[name_col].astype(str).str.strip().str.lower() == 'total'
    total_row = df[is_total]
    main_df = df[~is_total]

    if sort_cols:
        main_df = main_df.sort_values(by=sort_cols, ascending=ascending)

    return pd.concat([main_df, total_row], ignore_index=True)
