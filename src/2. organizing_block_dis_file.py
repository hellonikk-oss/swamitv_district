import os
import sys
import json
import re
from datetime import datetime
import pandas as pd
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# Automatically locate swamitv root and the 'file' folder (targets swamitv/file)
script_path = Path(__file__).resolve()
BASE_DIR = next(
    (parent for parent in script_path.parents if parent.name.lower() == 'swamitv'),
    Path(r'D:\swamitv') if Path(r'D:\swamitv').is_dir() else None,
)
if BASE_DIR is None:
    raise RuntimeError("Could not locate the swamitv project directory.")
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

# Define the file directory
FILE_DIR = BASE_DIR / "file"
from src.utility.helper_organizing_bock_dis_file import check_files_exist, get_column_headers, parse_and_format_timestamp, sort_with_total_at_bottom



def organizing_district_file():
    """
    Processes and compares current and previous district-level Excel reports.

    Merges 'district.xls' and 'district_old.xls' on 'District Name', computes
    progress (difference in completed counts), rearranges columns, renames
    completion headers with timestamps, sorts rows by 'Completion %' descending
    with the 'Total' row positioned at the bottom, and saves the output to
    'final_district.xlsx' ('Data' sheet).
    """
    district_file = os.path.join(FILE_DIR, 'district.xls')
    district_old_file = os.path.join(FILE_DIR, 'district_old.xls')
    output_file = os.path.join(FILE_DIR, 'final_district.xlsx')

    if not check_files_exist([district_file, district_old_file]):
        return

    if os.path.exists(output_file):
        os.remove(output_file)

    current_header, old_header = get_column_headers(district_file, district_old_file)

    df1 = pd.read_excel(district_file, sheet_name='Data')
    df2 = pd.read_excel(district_old_file, sheet_name='Data', usecols=['District Name', 'Completed'])

    df3 = pd.merge(df1, df2, how='outer', on='District Name', suffixes=('', '_old'))
    df3['Progress'] = df3['Completed'] - df3['Completed_old']

    target_idx = df3.columns.get_loc('Completion %')
    df3.insert(target_idx, 'Completed_old', df3.pop('Completed_old'))
    df3.insert(target_idx + 1, 'Progress', df3.pop('Progress'))

    # Sort by Completion % descending while keeping 'Total' at the very last row
    df3 = sort_with_total_at_bottom(df3, 'District Name', sort_cols=['Completion %'], ascending=[False])

    # Rename 'Completed' and 'Completed_old' to their timestamp headers
    df3 = df3.rename(columns={
        'Completed': current_header,
        'Completed_old': old_header
    })

    df3.to_excel(output_file, index=False, sheet_name='Data')
    print(f"Saved: {output_file}")


def organizing_block_file():
    """
    Processes and compares current and previous block/tehsil-level Excel reports.

    Merges 'block.xls' and 'block_old.xls' on 'Tehsil Name', calculates progress
    between runs, updates timestamp headers, and saves the consolidated data
    to the 'Data' sheet of 'final_block.xlsx'. It also merges category mappings
    from 'svamitva_registry_tehsilwise.xlsx', filters by type ('1urban' and 'rural'),
    sorts by type and 'Completion %' while keeping 'Total' at the bottom, and writes
    the categorized data to 'sheet1' in 'final_block.xlsx'.
    """
    block_file = os.path.join(FILE_DIR, 'block.xls')
    block_old_file = os.path.join(FILE_DIR, 'block_old.xls')
    typedate_file = os.path.join(FILE_DIR, 'svamitva_registry_tehsilwise.xlsx')
    output_file = os.path.join(FILE_DIR, 'final_block.xlsx')

    if not check_files_exist([block_file, block_old_file, typedate_file]):
        return

    if os.path.exists(output_file):
        os.remove(output_file)

    current_header, old_header = get_column_headers(block_file, block_old_file)

    df1 = pd.read_excel(block_file, sheet_name='Data')
    df2 = pd.read_excel(block_old_file, sheet_name='Data', usecols=['Tehsil Name', 'Completed'])

    df3 = pd.merge(df1, df2, how='outer', on='Tehsil Name', suffixes=('', '_old'))
    df3['Progress'] = df3['Completed'] - df3['Completed_old']

    target_idx = df3.columns.get_loc('Completion %')
    df3.insert(target_idx, 'Completed_old', df3.pop('Completed_old'))
    df3.insert(target_idx + 1, 'Progress', df3.pop('Progress'))

    # Keep 'Total' at the bottom of the Data sheet
    df3 = sort_with_total_at_bottom(df3, 'Tehsil Name')

    # Rename 'Completed' and 'Completed_old' to their timestamp headers
    df3 = df3.rename(columns={
        'Completed': current_header,
        'Completed_old': old_header
    })

    df3.to_excel(output_file, index=False, sheet_name='Data')

    df_type = pd.read_excel(typedate_file, sheet_name='detail', usecols=['Tehsil Name', 'type'])
    df4 = pd.merge(df3, df_type, how='outer', on='Tehsil Name', suffixes=('', '_old'))

    # Keep 'Total' row even when filtering by '1urban' and 'rural'
    is_total = df4['Tehsil Name'].astype(str).str.strip().str.lower() == 'total'
    df4 = df4[df4['type'].isin(['1urban', 'rural']) | is_total]

    # Sort by type and Completion % while keeping 'Total' at the very last row
    df4 = sort_with_total_at_bottom(df4, 'Tehsil Name', sort_cols=['type', 'Completion %'], ascending=[True, True])

    with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df4.to_excel(writer, index=False, sheet_name='sheet1')
    print(f"Saved: {output_file}")


# if __name__ == '__main__':
#     organizing_block_file()
#     organizing_district_file()
