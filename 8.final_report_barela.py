import os
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Ensure Hindi text prints cleanly in Windows PowerShell
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

SRC_DIR = os.path.dirname(os.path.abspath(__file__))
if SRC_DIR not in sys.path:
    sys.path.insert(0, SRC_DIR)

from utility.helper_organizing_bock_dis_file import check_files_exist


BASE_DIR = os.path.dirname(SRC_DIR)
FILE_DIR = os.path.join(BASE_DIR, 'file')
os.makedirs(FILE_DIR, exist_ok=True)

SUM_COLUMNS = [
    'Total Plots',
    'Total Beneficiaries',
    'Registry Initiated',
    'Patwari Verification',
    'Submitted',
    'Completed',
]

REPORT_HEADERS = [
    'Patwariname',
    'Village Name',
    'Sum of Total Plots',
    'Sum of Total Beneficiaries',
    'Sum of Registry Initiated',
    'Sum of Patwari Verification',
    'Sum of Submitted',
    'Sum of Completed',
    'Sum of complet%',
]


def _load_patwari_mapping(workbook_path):
    """Loads the Patwari LGD mapping sheet ('patwari_sheet' or 'patwari_data')."""
    xl = pd.ExcelFile(workbook_path)
    for candidate in ('patwari_sheet', 'patwari_data'):
        if candidate in xl.sheet_names:
            df = pd.read_excel(workbook_path, sheet_name=candidate)
            break
    else:
        raise ValueError(
            f"Neither 'patwari_sheet' nor 'patwari_data' found in {workbook_path}. "
            f"Available sheets: {xl.sheet_names}"
        )

    lgd_col = 'LGD कोड' if 'LGD कोड' in df.columns else 'LGD Code'
    name_col = 'उपयोगकर्ता नाम' if 'उपयोगकर्ता नाम' in df.columns else 'Patwari name'

    df = df[[lgd_col, name_col]].copy()
    df = df.rename(columns={lgd_col: 'LGD Code', name_col: 'Patwariname'})
    df['LGD Code'] = pd.to_numeric(df['LGD Code'], errors='coerce')
    df = df[df['LGD Code'].notna() & (df['LGD Code'] != 0)].copy()
    df['Patwariname'] = df['Patwariname'].astype(str).str.strip()
    df = df[(df['Patwariname'] != '') & (df['Patwariname'].str.lower() != 'nan')]
    return df.drop_duplicates(subset=['LGD Code'])


def _build_pivot_rows(merged_df):
    """Builds tabular pivot rows with Patwari subtotals sorted by completion % ascending."""
    grouped = (
        merged_df.groupby(['Patwariname', 'Village Name'], as_index=False)[SUM_COLUMNS]
        .sum()
        .fillna(0)
    )
    grouped['complet%'] = (
        grouped['Completed'] / grouped['Total Plots'].replace(0, pd.NA)
    ).fillna(0.0)

    patwari_totals = (
        grouped.groupby('Patwariname', as_index=False)[SUM_COLUMNS]
        .sum()
    )
    patwari_totals['complet%'] = (
        patwari_totals['Completed'] / patwari_totals['Total Plots'].replace(0, pd.NA)
    ).fillna(0.0)
    patwari_totals = patwari_totals.sort_values(
        by=['complet%', 'Patwariname'], ascending=[True, True]
    )

    rows = []
    for _, tot_row in patwari_totals.iterrows():
        patwari = tot_row['Patwariname']
        sub_df = grouped[grouped['Patwariname'] == patwari].sort_values(
            by='Village Name', ascending=True
        )
        for _, v_row in sub_df.iterrows():
            rows.append((
                'data',
                [
                    patwari,
                    v_row['Village Name'],
                    int(v_row['Total Plots']),
                    int(v_row['Total Beneficiaries']),
                    int(v_row['Registry Initiated']),
                    int(v_row['Patwari Verification']),
                    int(v_row['Submitted']),
                    int(v_row['Completed']),
                    float(v_row['complet%']),
                ],
            ))

        rows.append((
            'subtotal',
            [
                f"{patwari} Total",
                None,
                int(tot_row['Total Plots']),
                int(tot_row['Total Beneficiaries']),
                int(tot_row['Registry Initiated']),
                int(tot_row['Patwari Verification']),
                int(tot_row['Submitted']),
                int(tot_row['Completed']),
                float(tot_row['complet%']),
            ],
        ))

    grand_sums = {col: int(grouped[col].sum()) for col in SUM_COLUMNS}
    grand_pct = (
        grand_sums['Completed'] / grand_sums['Total Plots']
        if grand_sums['Total Plots'] else 0.0
    )
    rows.append((
        'grand_total',
        [
            'Grand Total',
            None,
            grand_sums['Total Plots'],
            grand_sums['Total Beneficiaries'],
            grand_sums['Registry Initiated'],
            grand_sums['Patwari Verification'],
            grand_sums['Submitted'],
            grand_sums['Completed'],
            float(grand_pct),
        ],
    ))
    return rows


def _write_styled_sheet(output_file, sheet_name, rows):
    """Writes the pivot report to `sheet_name` with PivotStyleMedium4 olive styling."""
    wb = openpyxl.load_workbook(output_file)
    if sheet_name in wb.sheetnames:
        idx = wb.sheetnames.index(sheet_name)
        del wb[sheet_name]
        ws = wb.create_sheet(title=sheet_name, index=idx)
    else:
        ws = wb.create_sheet(title=sheet_name)

    thin_side = Side(style='thin', color='000000')
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_fill = PatternFill(fill_type='solid', start_color='76933C', end_color='76933C')
    accent_fill = PatternFill(fill_type='solid', start_color='C4D79B', end_color='C4D79B')
    white_fill = PatternFill(fill_type='solid', start_color='FFFFFF', end_color='FFFFFF')

    font_white = Font(name='Calibri', size=12, bold=False, color='FFFFFF')
    font_white_bold = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    font_black = Font(name='Calibri', size=12, bold=False, color='000000')

    align_header = Alignment(horizontal='left', vertical='bottom')
    align_text = Alignment(horizontal='left', vertical='center')
    align_num = Alignment(horizontal='right', vertical='center')

    ws.row_dimensions[1].height = 46
    for col_idx, header in enumerate(REPORT_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = font_white
        cell.alignment = align_header
        cell.border = cell_border

    for row_offset, (row_type, values) in enumerate(rows, start=2):
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_offset, column=col_idx, value=val)
            cell.border = cell_border
            cell.alignment = align_text if col_idx <= 2 else align_num

            if col_idx in range(3, 9):
                cell.number_format = '0'
            elif col_idx == 9:
                cell.number_format = 'General'

            if row_type == 'data':
                if col_idx == 1:
                    cell.fill = accent_fill
                    cell.font = font_white
                else:
                    cell.fill = white_fill
                    cell.font = font_black
            elif row_type == 'subtotal':
                cell.fill = accent_fill
                cell.font = font_white_bold
            else:
                cell.fill = header_fill
                cell.font = font_white_bold

    filter_last_row = max(len(rows), 1)
    ws.auto_filter.ref = f"A1:B{filter_last_row}"

    for col_idx, header in enumerate(REPORT_HEADERS, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(str(header))
        for _, values in rows:
            val = values[col_idx - 1]
            if val is not None:
                text = f"{val:.9f}" if col_idx == 9 else str(val)
                max_len = max(max_len, len(text))
        extra = 5 if col_idx <= 2 else 3
        ws.column_dimensions[col_letter].width = max(max_len + extra, 14)

    wb.save(output_file)
    wb.close()


def organizing_barela_file():
    barela_file = os.path.join(FILE_DIR, 'barela.xls')
    output_file = os.path.join(FILE_DIR, 'final_barela.xlsx')

    if not check_files_exist([barela_file, output_file]):
        return

    df1 = pd.read_excel(barela_file, sheet_name='Data')
    df1 = df1[df1['LGD Code'].notna()].copy()
    df1 = df1[df1['Village Name'].astype(str).str.strip().str.lower() != 'total'].copy()
    df1['LGD Code'] = pd.to_numeric(df1['LGD Code'], errors='coerce')

    df2 = _load_patwari_mapping(output_file)
    df3 = pd.merge(df1, df2, how='inner', on='LGD Code')

    rows = _build_pivot_rows(df3)
    _write_styled_sheet(output_file, 'Data_final', rows)
    print(f"Saved: {output_file} (sheet: Data_final)")


if __name__ == "__main__":
    organizing_barela_file()
