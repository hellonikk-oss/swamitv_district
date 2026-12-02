import openpyxl
import pandas as pd
import os

# Automatically locate swamitv root and the 'file' folder (targets swamitv/file)
curr = os.path.dirname(os.path.abspath(__file__))
while curr and os.path.basename(curr) != 'swamitv' and os.path.dirname(curr) != curr:
    curr = os.path.dirname(curr)
BASE_DIR = curr
FILE_DIR = os.path.join(BASE_DIR, 'file')
os.makedirs(FILE_DIR, exist_ok=True)

def finalreport_block():
    """Copies block-level Svamitva report data into the master tehsil-wise workbook.

    Reads all cell values from ``final_block.xlsx`` (located in ``FILE_DIR``) and
    writes them into the ``Data`` worksheet of ``svamitva_registry_tehsilwise.xlsx``.
    Existing rows in the destination ``Data`` sheet are cleared before copying while
    preserving any other worksheets (such as summary or formatted report sheets) in
    the destination workbook. After saving, the temporary ``final_block.xlsx`` source
    file is deleted.

    Workflow:
        1. Opens ``final_block.xlsx`` and ``svamitva_registry_tehsilwise.xlsx`` from
           ``FILE_DIR``.
        2. Selects the ``sheet1`` worksheet from the source workbook if it exists;
           otherwise falls back to the active worksheet.
        3. Selects the ``Data`` worksheet in the destination workbook and deletes all
           existing rows (1 through ``max_row``) if ``max_row > 0``, or creates the
           ``Data`` worksheet if it does not exist.
        4. Iterates through all source rows (values only) and writes each cell into
           the destination ``Data`` sheet starting at row 1, column 1.
        5. Saves the destination workbook, closes both workbooks, removes
           ``final_block.xlsx``, and prints a confirmation message.

    Args:
        None

    Returns:
        None

    Side Effects:
        - Overwrites the ``Data`` sheet in ``FILE_DIR/svamitva_registry_tehsilwise.xlsx``.
        - Permanently deletes ``FILE_DIR/final_block.xlsx``.
        - Prints a status message to standard output.

    Raises:
        FileNotFoundError: If either ``final_block.xlsx`` or
            ``svamitva_registry_tehsilwise.xlsx`` does not exist in ``FILE_DIR``.
        PermissionError: If either Excel file is currently open/locked by another process.
    """
    source_file = os.path.join(FILE_DIR, 'final_block.xlsx')
    dest_file = os.path.join(FILE_DIR, 'svamitva_registry_tehsilwise.xlsx')
    source_wb = openpyxl.load_workbook(source_file)
    dest_wb = openpyxl.load_workbook(dest_file)
      
    source_sheet = source_wb['sheet1'] if 'sheet1' in source_wb.sheetnames else source_wb.active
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

def finalreport_district():
    """Copies district-level Svamitva report data into the master district workbook.

    Reads all cell values from ``final_district.xlsx`` (located in ``FILE_DIR``) and
    writes them into the ``Data`` worksheet of ``Svamitva_Registry_District.xlsx``.
    Existing rows in the destination ``Data`` sheet are cleared prior to copying while
    keeping all other worksheets in the destination workbook intact. Once copied and
    saved, the intermediate ``final_district.xlsx`` file is removed.

    Workflow:
        1. Opens ``final_district.xlsx`` and ``Svamitva_Registry_District.xlsx`` from
           ``FILE_DIR``.
        2. Selects the ``Data`` worksheet from the source workbook if present;
           otherwise falls back to the active worksheet.
        3. Selects the ``Data`` worksheet in the destination workbook and deletes all
           existing rows (1 through ``max_row``) if ``max_row > 0``, or creates a new
           ``Data`` worksheet if missing.
        4. Copies every row's cell values from the source sheet into the destination
           ``Data`` sheet starting at row 1, column 1.
        5. Saves the destination workbook, closes both workbooks, deletes
           ``final_district.xlsx``, and prints a confirmation message.

    Args:
        None

    Returns:
        None

    Side Effects:
        - Overwrites the ``Data`` sheet in ``FILE_DIR/Svamitva_Registry_District.xlsx``.
        - Permanently deletes ``FILE_DIR/final_district.xlsx``.
        - Prints a status message to standard output.

    Raises:
        FileNotFoundError: If either ``final_district.xlsx`` or
            ``Svamitva_Registry_District.xlsx`` does not exist in ``FILE_DIR``.
        PermissionError: If either Excel file is currently open/locked by another process.
    """
    source_file = os.path.join(FILE_DIR, 'final_district.xlsx')
    dest_file = os.path.join(FILE_DIR, 'Svamitva_Registry_District.xlsx')
    source_wb = openpyxl.load_workbook(source_file)
    dest_wb = openpyxl.load_workbook(dest_file)
      
    source_sheet = source_wb['Data'] if 'Data' in source_wb.sheetnames else source_wb.active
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
    
    print("District data cleared safely, and new data successfully copied!")

finalreport_block()
finalreport_district()
