import os
import sys
import pandas as pd
import openpyxl

# Ensure Hindi tehsil names print cleanly in Windows PowerShell
sys.stdout.reconfigure(encoding='utf-8')

# Automatically locate the 'file' folder (targets swamitv/file)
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


def create_patwari_pivots(tehsil_list, folder=FILE_DIR, ascending=True,no_patawari:int=15):
    """
    Processing Steps per Tehsil:
        1. Reads the first worksheet (``sheet_name=0``) of ``<folder>/<tehsil>.xlsx``.
           Skips the tehsil with a log message if the file does not exist.
        2. Filters out rows where ``Patwari Name`` is null or equals ``'total'``
           (case-insensitive, ignoring surrounding whitespace).
        3. Builds a pivot table grouped by ``Patwari Name`` aggregating:
           - ``Village Name`` via ``count`` (renamed to ``No of Village``)
           - ``Total Plots`` via ``sum``
           - ``Total Beneficiaries`` via ``sum``
           - ``Completed`` via ``sum``
        4. Computes ``Completion %`` as ``Completed / Total Plots`` (treating zero
           ``Total Plots`` safely as ``0`` via ``pd.NA`` replacement and ``fillna(0)``),
           rounded to 4 decimal places.
        5. Reorders columns to ``['Patwari Name', 'No of Village', 'Total Plots',
           'Total Beneficiaries', 'Completed', 'Completion %']``, sorts by
           ``Completion %`` according to ``ascending``, and keeps the first
           ``no_patawari`` rows.
        6. Prepends a ``Tehsil`` column on a copy of the pivot and appends it to the
           merged collection.
        7. Appends/replaces the ``Patwari_Pivot`` worksheet in the original
           ``<tehsil>.xlsx`` file using ``openpyxl``.
        8. After all tehsils are processed, if at least one tehsil succeeded, saves
           the concatenated DataFrame to ``<folder>/all_patwari_tehsilwise.xlsx``
           under the ``All_Tehsil_Patwari`` sheet.

    Args:
        tehsil_list (list[str]): Sequence of tehsil names (e.g., ``TEHSIL_LIST``)
            corresponding to ``<tehsil>.xlsx`` filenames to process.
        folder (str, optional): Target directory path parameter. Defaults to
            ``FILE_DIR``. Note: currently reassigned to ``FILE_DIR`` at the start of
            the function.
        ascending (bool, optional): Sort order for ``Completion %``. ``True`` sorts
            lowest completion first (bottom performers); ``False`` sorts highest first.
            Defaults to ``True``.
        no_patawari (int, optional): Maximum number of Patwari rows to retain per
            tehsil after sorting. Defaults to ``15``.

    Returns:
        None

    Side Effects:
        - Updates or adds the ``Patwari_Pivot`` sheet inside each processed
          ``FILE_DIR/<tehsil>.xlsx`` workbook.
        - Creates or overwrites ``FILE_DIR/all_patwari_tehsilwise.xlsx`` with the
          ``All_Tehsil_Patwari`` sheet when ``merged_dfs`` is non-empty.
        - Prints ``[Skipped]``, ``[Done]``, ``[Error]``, and ``[Merged]`` status
          messages to standard output; exceptions during an individual tehsil's
          processing are caught and logged without halting remaining tehsils.
    """
    # Fallback to FILE_DIR if given folder doesn't exist
    
    folder = FILE_DIR
    merged_dfs = []
    for tehsil in tehsil_list:
        file_path = os.path.join(folder, f"{tehsil}.xlsx")

        if not os.path.exists(file_path):
            print(f"[Skipped] File not found: {file_path}")
            continue

        try:
            # Read the first sheet of the downloaded tehsil file
            df = pd.read_excel(file_path, sheet_name=0)

            # Remove any existing 'Total' row before pivoting
            df = df[df['Patwari Name'].notna()]
            df = df[df['Patwari Name'].astype(str).str.strip().str.lower() != 'total']

            # Create pivot table with count of villages and sum of numeric columns per Patwari
            pivot = pd.pivot_table(
                df,
                index='Patwari Name',
                values=['Village Name', 'Total Plots', 'Total Beneficiaries', 'Completed'],
                aggfunc={
                    'Village Name': 'count',
                    'Total Plots': 'sum',
                    'Total Beneficiaries': 'sum',
                    'Completed': 'sum'
                }
            ).reset_index()

            # Rename 'Village Name' to 'No of Village'
            pivot = pivot.rename(columns={'Village Name': 'No of Village'})

            # Recalculate Completion % accurately (Completed / Total Plots)
            pivot['Completion %'] = (
                pivot['Completed'] / pivot['Total Plots'].replace(0, pd.NA)
            ).fillna(0).round(4)

            # Reorder columns and sort by Completion %
            pivot = pivot[['Patwari Name', 'No of Village', 'Total Plots', 'Total Beneficiaries', 'Completed', 'Completion %']]
            pivot = pivot.sort_values(by='Completion %', ascending=ascending).reset_index(drop=True)
            pivot = pivot.head(no_patawari)  # Limit to top no_patawari Patwaris

            tehsil_pivot = pivot.copy()
            tehsil_pivot.insert(0, 'Tehsil', tehsil)
            merged_dfs.append(tehsil_pivot)
            # # Add Grand Total row at the bottom
            # total_plots = pivot['Total Plots'].sum()
            # total_villages = pivot['No of Village'].sum()
            # total_ben = pivot['Total Beneficiaries'].sum()
            # total_comp = pivot['Completed'].sum()
            # total_pct = round(total_comp / total_plots, 4) if total_plots else 0

            # total_row = pd.DataFrame([{
            #     'Patwari Name': 'Total',
            #     'No of Village': total_villages,                
            #     'Total Plots': total_plots,
            #     'Total Beneficiaries': total_ben,
            #     'Completed': total_comp,
            #     'Completion %': total_pct
            # # }])
            # pivot = pd.concat([pivot, total_row], ignore_index=True)

            # Save pivot table as a new sheet in the same Excel file
            with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                pivot.to_excel(writer, index=False, sheet_name='Patwari_Pivot')

            print(f"[Done] Patwari_Pivot added to: {file_path}")

        except Exception as e:
            print(f"[Error] Failed processing {tehsil}: {e}")

    # Save the final merged Excel file after the loop finishes
    if merged_dfs:
        merged_df = pd.concat(merged_dfs, ignore_index=True)
        merged_path = os.path.join(folder, "all_patwari_tehsilwise.xlsx")
        merged_df.to_excel(merged_path, index=False, sheet_name='All_Tehsil_Patwari')
        print(f"[Merged] Saved to: {merged_path}")
def all_bottom_patwari():
    """Copies the merged Patwari summary data into the ``bottom_patwari.xlsx`` workbook.

    Reads the consolidated tehsil-wise Patwari table produced by
    ``create_patwari_pivots`` from ``all_patwari_tehsilwise.xlsx`` (in ``FILE_DIR``)
    and copies all cell values into the ``Data`` worksheet of ``bottom_patwari.xlsx``.
    Existing rows in the destination ``Data`` sheet are cleared prior to writing while
    preserving any other worksheets in ``bottom_patwari.xlsx``. After saving, the
    intermediate ``all_patwari_tehsilwise.xlsx`` file is deleted.

    Workflow:
        1. Opens ``all_patwari_tehsilwise.xlsx`` and ``bottom_patwari.xlsx`` from
           ``FILE_DIR`` using ``openpyxl``.
        2. Selects ``All_Tehsil_Patwari`` from the source workbook if ``'sheet1'`` is
           present in ``source_wb.sheetnames``; otherwise uses ``source_wb.active``
           (which is typically ``All_Tehsil_Patwari`` when created by
           ``create_patwari_pivots``).
        3. Selects the ``Data`` worksheet in ``bottom_patwari.xlsx`` and deletes all
           rows (1 through ``max_row``) if ``max_row > 0``, or creates the ``Data``
           worksheet if it does not exist.
        4. Copies every row's values from the source sheet into the destination
           ``Data`` sheet starting at row 1, column 1.
        5. Saves ``bottom_patwari.xlsx``, closes both workbooks, removes
           ``all_patwari_tehsilwise.xlsx``, and prints a confirmation message.

    Args:
        None

    Returns:
        None

    Side Effects:
        - Overwrites the ``Data`` sheet in ``FILE_DIR/bottom_patwari.xlsx``.
        - Permanently deletes ``FILE_DIR/all_patwari_tehsilwise.xlsx``.
        - Prints ``"Block data cleared safely, and new data successfully copied!"`` to
          standard output.

    Raises:
        FileNotFoundError: If ``all_patwari_tehsilwise.xlsx`` or
            ``bottom_patwari.xlsx`` does not exist in ``FILE_DIR``.
        PermissionError: If either Excel file is currently open/locked by another process.
    """
    source_file = os.path.join(FILE_DIR, 'all_patwari_tehsilwise.xlsx')
    dest_file = os.path.join(FILE_DIR, 'bottom_patwari.xlsx')
    source_wb = openpyxl.load_workbook(source_file)
    dest_wb = openpyxl.load_workbook(dest_file)
      
    source_sheet = source_wb['All_Tehsil_Patwari'] if 'sheet1' in source_wb.sheetnames else source_wb.active
    if 'Data' in dest_wb.sheetnames:
        dest_sheet = dest_wb['Data']
        # This deletes all data from row 1 down to the very last row used
        if dest_sheet.max_row > 0:
            dest_sheet.delete_rows(1, dest_sheet.max_row)
    else:
        dest_sheet = dest_wb.create_sheet('Data')

    for row_idx, row_data in enumerate(source_sheet.iter_rows(values_only=True), start=1):
        for col_idx, cell_value in enumerate(row_data, start=1):
            dest_sheet.cell(row=row_idx, column=col_idx, value=cell_value)

    # Save the changes
    dest_wb.save(dest_file)
    source_wb.close()
    dest_wb.close()
    os.remove(source_file)  # Remove the source file after copying
    
    print("Block data cleared safely, and new data successfully copied!")
if __name__ == "__main__":
    create_patwari_pivots(TEHSIL_LIST)
    all_bottom_patwari()
