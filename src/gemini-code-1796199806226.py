import os
from datetime import date
import pandas as pd

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILE_DIR = os.path.join(BASE_DIR, 'file')
os.makedirs(FILE_DIR, exist_ok=True)


def organizing_barela_file():
    """Build and save the Patwari- and village-wise Barela progress report.

    Reads the ``Data`` sheet from ``file/barela.xls`` and the ``patwari_data``
    sheet from ``file/final_barela.xlsx``, inner-merges them on ``LGD Code``,
    aggregates plot and verification metrics per Patwari and village, appends
    per-Patwari total rows with ``Completion %``, and writes the ``Data_final``
    and ``Data_1`` sheets back to ``file/final_barela.xlsx``.
    """
    barela_file = os.path.join(FILE_DIR, 'barela.xls')
    output_file = os.path.join(FILE_DIR, 'final_barela.xlsx')

    
    

    # Read both sheets from barela_file (change path if patwari_data is in another file)
    df1 = pd.read_excel(barela_file, sheet_name='Data')
    df2 = pd.read_excel(output_file, sheet_name='patwari_data')
    df3 = pd.merge(df1, df2, how='inner', on='LGD Code', suffixes=('', '_barela'))

    num_cols = [
        'Total Plots',
        'Total Beneficiaries',
        'Registry Initiated',
        'Patwari Verification',
        'Submitted',
        'Completed',
    ]

    # 1. Create the pivot table
    pivot = pd.pivot_table(
        df3,
        index=['Patwari Name', 'Village Name'],
        values=num_cols,
        aggfunc='sum'
    ).reset_index()

    # Keep exact column order
    pivot = pivot[['Patwari Name', 'Village Name'] + num_cols]

    # 2. Add a "<Patwari Name> Total" row after each Patwari
    rows = []
    for patwari, group in pivot.groupby('Patwari Name', sort=False):
        rows.append(group)
        subtotal = group[num_cols].sum()
        subtotal['Patwari Name'] = f"{patwari} Total"
        subtotal['Village Name'] = ''
        rows.append(pd.DataFrame([subtotal]))

    final_df = pd.concat(rows, ignore_index=True)

    # 3. Calculate Completion % = Completed / Total Plots
    final_df['Completion %'] = (
        (final_df['Completed'] / final_df['Total Plots'])
        .fillna(0)
        .map(lambda x: f"{x:.1%}")
    )

    # 4. Save to Excel with DATE on Row 3 and table headers on Row 4
    if os.path.exists(output_file):
        writer = pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace')
    else:
         writer = pd.ExcelWriter(output_file, engine='openpyxl', mode='w')

    with writer:
        final_df.to_excel(writer, index=False, sheet_name='Data_final', startrow=3)
        df3.to_excel(writer, index=False, sheet_name='Data_1', startrow=1)
    ws = writer.sheets['Data_final']
    ws['A3'] = 'DATE'
    ws['C3'] = date.today().strftime('%d-%m-%Y')

    print(f"Saved: {output_file}")

if __name__ == "__main__":
    organizing_barela_file()