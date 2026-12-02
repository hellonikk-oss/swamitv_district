import os
from datetime import date
import pandas as pd

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILE_DIR = os.path.join(BASE_DIR, 'file')
os.makedirs(FILE_DIR, exist_ok=True)


def organizing_barela_file():
    barela_file = os.path.join(FILE_DIR, 'barela.xls')
    output_file = os.path.join(FILE_DIR, 'final_barela.xlsx')

    # Read both sheets from barela_file (change path if patwari_data is in another file)
    df1 = pd.read_excel(barela_file, sheet_name='Data')
    df2 = pd.read_excel(output_file, sheet_name='patwari_data')
    df3 = pd.merge(df1, df2, how='outer', on='LGD Code', suffixes=('', '_barela'))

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

    # 2. Group each Patwari's villages + Total row, and calculate their overall Completion %
    patwari_blocks = []
    for patwari, group in pivot.groupby('Patwari Name', sort=False):
        subtotal = group[num_cols].sum()
        patwari_pct = (subtotal['Completed'] / subtotal['Total Plots']) if subtotal['Total Plots'] else 0

        subtotal['Patwari Name'] = f"{patwari} Total"
        subtotal['Village Name'] = ''
        block = pd.concat([group, pd.DataFrame([subtotal])], ignore_index=True)

        patwari_blocks.append((patwari_pct, block))

    # Sort Patwaris by total Completion % (change reverse=True to reverse=False for lowest to highest)
    patwari_blocks.sort(key=lambda item: item[0], reverse=True)

    final_df = pd.concat([block for _, block in patwari_blocks], ignore_index=True)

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
        ws = writer.sheets['Data_final']
        ws['A3'] = 'DATE'
        ws['C3'] = date.today().strftime('%d-%m-%Y')

    print(f"Saved: {output_file}")


if __name__ == "__main__":
    organizing_barela_file()