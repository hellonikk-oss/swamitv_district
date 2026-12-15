import os
import re
import shutil
import sys
from datetime import datetime

import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(BASE_DIR)
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)
FILE_DIR = os.path.join(ROOT_DIR, 'file')

from src.utility.playwright_helper import open_playwright_page

TEHSIL_LIST = [
    "कटंगी", "कुंडम", "जबलपुर", "पनागर", "पाटन", "पोंडा", "मझौली", "शहपुरा", "सिहोरा"
]


def get_3color_scale(val, min_val, mid_val, max_val):
    """Interpolates Excel-like 3-color scale: Low=#F8696B, Mid=#FFEB84, High=#63BE7B."""
    if min_val == max_val:
        return '#ffffff'
    val = max(min_val, min(max_val, val))
    c_low = (248, 105, 107)   # Red
    c_mid = (255, 235, 132)   # Yellow
    c_high = (99, 190, 123)   # Green

    if val <= mid_val:
        factor = (val - min_val) / (mid_val - min_val) if mid_val > min_val else 0
        r = int(c_low[0] + factor * (c_mid[0] - c_low[0]))
        g = int(c_low[1] + factor * (c_mid[1] - c_low[1]))
        b = int(c_low[2] + factor * (c_mid[2] - c_low[2]))
    else:
        factor = (val - mid_val) / (max_val - mid_val) if max_val > mid_val else 0
        r = int(c_mid[0] + factor * (c_high[0] - c_mid[0]))
        g = int(c_mid[1] + factor * (c_high[1] - c_mid[1]))
        b = int(c_mid[2] + factor * (c_high[2] - c_mid[2]))

    return f"#{r:02x}{g:02x}{b:02x}"


def extract_date_str(header_text, default_date=None):
    """Extracts DD.MM.YYYY date from header text or returns default_date."""
    if not default_date:
        default_date = datetime.now().strftime('%d.%m.%Y')
    if not header_text:
        return default_date
    m = re.search(r'(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})', str(header_text))
    if m:
        d, mon, y = m.groups()
        return f"{int(d):02d}.{int(mon):02d}.{y}"
    return default_date


def format_number(val, is_pct=False, is_num=False):
    """Formats cell values matching Excel report representation."""
    if val is None or val == '':
        return ''
    if is_pct:
        try:
            num = float(str(val).replace('%', '').strip())
            if num <= 1.0 and '%' not in str(val):
                num *= 100
            return f"{num:.2f}%"
        except Exception:
            return str(val).strip()
    if is_num:
        try:
            f = float(str(val).replace(',', '').strip())
            return f"{int(f):,}" if f.is_integer() else f"{f:,.2f}"
        except Exception:
            return str(val).strip()
    return str(val).strip()


def _is_beneficiaries_completed_col(header_text):
    """Returns True for the extra 'Beneficiaries · Registry Completed' column."""
    h = str(header_text or '').lower()
    return 'beneficiaries' in h and 'completed' in h


def _strip_extra_district_columns(headers, rows_iter):
    """Keeps the 14 standard District Report columns, dropping 'Beneficiaries · Registry Completed'."""
    drop_indices = {i for i, h in enumerate(headers) if _is_beneficiaries_completed_col(h)}
    clean_headers = [h for i, h in enumerate(headers) if i not in drop_indices][:14]
    clean_rows = []
    for row in rows_iter:
        filtered = [v for i, v in enumerate(row) if i not in drop_indices][:14]
        clean_rows.append(filtered)
    return clean_headers, clean_rows


def generate_district_html(excel_path):
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    has_data_sheet = 'Data' in wb.sheetnames

    sheet_name = 'District Report'
    for candidate in ['District Report', 'District_Report', 'district_report']:
        if candidate in wb.sheetnames:
            sheet_name = candidate
            break
    ws_report = wb[sheet_name] if sheet_name in wb.sheetnames else None

    # Locate header row (Row 3 or Row 4) and check if ws_report has evaluated data
    report_header_row = None
    has_valid_report_data = False
    if ws_report:
        for r in range(1, min(6, ws_report.max_row + 1)):
            row_vals = [str(ws_report.cell(r, c).value or '').strip() for c in range(1, ws_report.max_column + 1)]
            if any(v.lower() == 'district name' for v in row_vals):
                report_header_row = r
                break
        if report_header_row and ws_report.max_row > report_header_row:
            val_dname = ws_report.cell(report_header_row + 1, 2).value
            if val_dname is not None and str(val_dname).strip() != '':
                has_valid_report_data = True

    if not has_valid_report_data and has_data_sheet:
        ws_data = wb['Data']
        data_headers = [str(ws_data.cell(1, c).value or '').strip() for c in range(1, ws_data.max_column + 1)]
        raw_rows = [
            [ws_data.cell(r, c).value for c in range(1, ws_data.max_column + 1)]
            for r in range(2, ws_data.max_row + 1)
        ]
        clean_headers, clean_rows = _strip_extra_district_columns(data_headers, raw_rows)

        report_date = extract_date_str(clean_headers[10] if len(clean_headers) > 10 else '')
        raw_headers = [
            'S.No.', 'District Name', 'Tehsils', 'Villages', 'Total Plots',
            'Total\nBeneficiaries', 'Registry\nInitiated', 'Patwari\nVerification',
            'Submitted', 'Registration\nin Process',
            clean_headers[10] if len(clean_headers) > 10 else '',
            clean_headers[11] if len(clean_headers) > 11 else '',
            f'Progress\n{report_date}', 'Completion\n%'
        ]
        title_text = f"स्वामित्व रजिस्ट्री जिलावार रिपोर्ट दिनांक {report_date}"

        rows_data = []
        total_data = None
        for vals in clean_rows:
            district_name = str(vals[1] or '').strip()
            if not district_name:
                continue
            if district_name.lower() == 'total':
                total_data = [None, 'Total'] + vals[2:14]
            else:
                rank = len(rows_data) + 1
                rows_data.append([rank] + vals[1:14])
    else:
        ws = ws_report
        hdr_row = report_header_row or 4
        raw_all_headers = [str(ws.cell(hdr_row, c).value or '').strip() for c in range(1, ws.max_column + 1)]
        if has_data_sheet:
            ws_data = wb['Data']
            data_headers = [str(ws_data.cell(1, c).value or '').strip() for c in range(1, ws_data.max_column + 1)]
            for idx in range(min(len(raw_all_headers), len(data_headers))):
                if not raw_all_headers[idx] and data_headers[idx]:
                    raw_all_headers[idx] = data_headers[idx]

        raw_rows = [
            [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            for r in range(hdr_row + 1, ws.max_row + 1)
        ]
        raw_headers, clean_rows = _strip_extra_district_columns(raw_all_headers, raw_rows)

        # Extract date for title and Progress column header
        report_date = extract_date_str(raw_headers[10] if len(raw_headers) > 10 else '')
        if len(raw_headers) > 12:
            raw_headers[12] = f"Progress\n{report_date}"
        title_text = f"स्वामित्व रजिस्ट्री जिलावार रिपोर्ट दिनांक {report_date}"

        # Process data rows
        rows_data = []
        total_data = None
        for vals in clean_rows:
            district_name = str(vals[1] or '').strip()
            if not district_name and vals[0] is None:
                continue
            is_total = district_name.lower() == 'total' or (vals[0] is None and 'total' in district_name.lower())
            if is_total:
                total_data = vals
            else:
                rows_data.append(vals)

    # Build Header HTML
    header_ths = []
    for h in raw_headers:
        formatted_h = h.replace('\n', '<br>')
        header_ths.append(f'<th>{formatted_h}</th>')

    # Build Data Rows HTML
    rows_html = []
    for vals in rows_data:
        district_name = str(vals[1] or '').strip()
        is_jabalpur = 'जबलपुर' in district_name

        tds = []
        for c_idx, val in enumerate(vals):
            is_pct = (c_idx == 13)
            # Villages (col 3) displayed without commas in reference image; counts >= 1000 formatted with commas elsewhere
            is_num = (c_idx in range(2, 13) and c_idx != 3)
            disp = format_number(val, is_pct=is_pct, is_num=is_num)

            cell_styles = []
            if is_jabalpur:
                cell_styles.append('background-color: #ffff00; font-weight: bold;')
                if is_pct:
                    cell_styles.append('color: #008000;')
            else:
                if c_idx == 0:
                    cell_styles.append('font-weight: bold;')
                if c_idx in (10, 11, 12):  # Completed current, Completed old, Progress
                    cell_styles.append('background-color: #fbd4b3; font-weight: bold;')
                if is_pct:
                    cell_styles.append('color: #008000; font-weight: bold;')

            style_attr = f' style="{" ".join(cell_styles)}"' if cell_styles else ''
            tds.append(f'<td{style_attr}>{disp}</td>')

        tr_class = ' class="jabalpur-row"' if is_jabalpur else ''
        rows_html.append(f'<tr{tr_class}>{"".join(tds)}</tr>')

    # Build Total Row HTML
    total_html = ''
    if total_data:
        tds = []
        for c_idx, val in enumerate(total_data):
            is_pct = (c_idx == 13)
            is_num = (c_idx in range(2, 13) and c_idx != 3)
            disp = format_number(val, is_pct=is_pct, is_num=is_num)
            if c_idx == 0 and not disp:
                disp = ''
            elif c_idx == 1 and not disp:
                disp = 'Total'

            style = 'color: #008000; font-weight: bold;' if is_pct else ''
            style_attr = f' style="{style}"' if style else ''
            tds.append(f'<td{style_attr}>{disp}</td>')
        total_html = f'<tr class="total-row">{"".join(tds)}</tr>'

    html = f"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    @page {{
      size: A4 portrait;
      margin: 2.5mm 2mm;
    }}
    * {{
      box-sizing: border-box;
    }}
    html, body {{
      margin: 0;
      padding: 0;
      background: #ffffff;
      color: #000000;
      font-family: 'Noto Sans Devanagari', 'Nirmala UI', Arial, sans-serif;
      font-size: 9.8px;
      height: 100%;
    }}
    .container {{
      border: 1.5px solid #000000;
      width: 100%;
      height: 99.4%;
      display: flex;
      flex-direction: column;
    }}
    .title-banner {{
      text-align: center;
      font-weight: bold;
      font-size: 16px;
      padding: 5px 4px;
      border-bottom: 1.5px solid #000000;
      letter-spacing: 0.2px;
      background: #ffffff;
      flex-shrink: 0;
    }}
    table {{
      width: 100%;
      height: 100%;
      border-collapse: collapse;
      table-layout: fixed;
    }}
    th, td {{
      border: 1px solid #000000;
      text-align: center;
      vertical-align: middle;
      padding: 1px 1px;
      line-height: 1.15;
      overflow: hidden;
      white-space: nowrap;
      text-overflow: ellipsis;
    }}
    th {{
      background-color: #c5d9f1;
      font-weight: bold;
      font-size: 8.2px;
      line-height: 1.15;
      white-space: normal;
      padding: 3px 1px;
    }}
    /* Column widths (14 columns) */
    th:nth-child(1), td:nth-child(1) {{ width: 3.5%; }}  /* S.No. */
    th:nth-child(2), td:nth-child(2) {{ width: 12.5%; }} /* District Name */
    th:nth-child(3), td:nth-child(3) {{ width: 4.8%; }}  /* Tehsils */
    th:nth-child(4), td:nth-child(4) {{ width: 5.8%; }}  /* Villages */
    th:nth-child(5), td:nth-child(5) {{ width: 8.0%; }}  /* Total Plots */
    th:nth-child(6), td:nth-child(6) {{ width: 8.6%; }}  /* Total Beneficiaries */
    th:nth-child(7), td:nth-child(7) {{ width: 6.0%; }}  /* Registry Initiated */
    th:nth-child(8), td:nth-child(8) {{ width: 6.8%; }}  /* Patwari Verification */
    th:nth-child(9), td:nth-child(9) {{ width: 5.8%; }}  /* Submitted */
    th:nth-child(10), td:nth-child(10) {{ width: 6.8%; }}/* Registration in Process */
    th:nth-child(11), td:nth-child(11) {{ width: 8.2%; }}/* Completed current */
    th:nth-child(12), td:nth-child(12) {{ width: 8.2%; }}/* Completed old */
    th:nth-child(13), td:nth-child(13) {{ width: 7.5%; }}/* Progress */
    th:nth-child(14), td:nth-child(14) {{ width: 7.5%; }}/* Completion % */

    .total-row td {{
      background-color: #c5d9f1 !important;
      font-weight: bold;
      border-top: 1.5px solid #000000;
    }}
  </style>
</head>
<body>
  <div class="container">
    <div class="title-banner">{title_text}</div>
    <table>
      <thead><tr>{"".join(header_ths)}</tr></thead>
      <tbody>{"".join(rows_html)}</tbody>
      <tfoot>{total_html}</tfoot>
    </table>
  </div>
</body>
</html>"""
    return html


def generate_tehsil_html(excel_path):
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    has_data_sheet = 'Data' in wb.sheetnames

    sheet_name = 'स्वामित्व रजिस्ट्री रिपोर्ट'
    for candidate in ['tehsil_report', 'स्वामित्व रजिस्ट्री रिपोर्ट', 'Tehsil Report', 'Tehsil_Report']:
        if candidate in wb.sheetnames:
            sheet_name = candidate
            break
    ws_report = wb[sheet_name] if sheet_name in wb.sheetnames else None

    # Check if ws_report has valid evaluated data (not empty due to uncalculated formulas)
    has_valid_report_data = False
    if ws_report and ws_report.max_row >= 5:
        val_tname = ws_report.cell(5, 5).value
        if val_tname is not None and str(val_tname).strip() != '':
            has_valid_report_data = True

    if not has_valid_report_data and has_data_sheet:
        ws_data = wb['Data']
        ws_detail = wb['detail'] if 'detail' in wb.sheetnames else None

        detail_map = {}
        if ws_detail:
            for r in range(2, ws_detail.max_row + 1):
                tname = str(ws_detail.cell(r, 1).value or '').strip()
                if tname:
                    detail_map[tname] = {
                        'adm': ws_detail.cell(r, 2).value or '',
                        'subdiv': ws_detail.cell(r, 3).value or '',
                        'tehsildar': ws_detail.cell(r, 4).value or '',
                        'type': ws_detail.cell(r, 5).value or ''
                    }

        data_headers = [str(ws_data.cell(1, c).value or '').strip() for c in range(1, ws_data.max_column + 1)]
        drop_data_idx = {i for i, h in enumerate(data_headers) if _is_beneficiaries_completed_col(h)}
        clean_data_headers = [h for i, h in enumerate(data_headers) if i not in drop_data_idx]

        comp_cur_hdr = clean_data_headers[9] if len(clean_data_headers) > 9 else ''
        comp_old_hdr = clean_data_headers[10] if len(clean_data_headers) > 10 else ''
        report_date = extract_date_str(comp_cur_hdr)
        display_headers = [
            'S.No.', 'ADM', 'Sub division', 'Tehsil Name', 'Tehsildar Name',
            'Villages', 'Total Plots', 'Total Beneficiaries',
            'Registry Initiated', 'Patwari Verification', 'Submitted',
            'Registration in Process',
            comp_cur_hdr,
            comp_old_hdr,
            f'Progress\n{report_date}', 'Completion %'
        ]
        title_text = f"स्वामित्व रजिस्ट्री तहसीलवार दैनिक प्रगति रिपोर्ट दिनांक {report_date}"

        urban_rows = []
        rural_rows = []
        total_row = None

        for r in range(2, ws_data.max_row + 1):
            raw_vals = [ws_data.cell(r, c).value for c in range(1, ws_data.max_column + 1)]
            vals = [v for i, v in enumerate(raw_vals) if i not in drop_data_idx]
            t_name = str(vals[1] or '').strip()
            if not t_name:
                continue
            if t_name.lower() == 'total':
                total_row = [
                    '', '', '', '', '',
                    vals[2], vals[3], vals[4], vals[5], vals[6], vals[7], vals[8],
                    vals[9], vals[10], vals[11], vals[12]
                ]
                continue

            det = detail_map.get(t_name, {})
            row_type = str((vals[13] if len(vals) > 13 else '') or det.get('type', '')).strip().lower()

            row_data = [
                None,
                det.get('adm', ''),
                det.get('subdiv', ''),
                t_name,
                det.get('tehsildar', ''),
                vals[2], vals[3], vals[4], vals[5], vals[6], vals[7], vals[8],
                vals[9], vals[10], vals[11], vals[12]
            ]
            if 'urban' in row_type:
                urban_rows.append(row_data)
            else:
                rural_rows.append(row_data)

        for idx, r in enumerate(urban_rows, start=1):
            r[0] = str(idx)
        for idx, r in enumerate(rural_rows, start=len(urban_rows) + 1):
            r[0] = str(idx)
    else:
        ws = ws_report
        # Headers in Row 3; trim any trailing columns past 'Completion %' and drop 'Beneficiaries · Registry Completed'
        raw_headers = [str(ws.cell(3, c).value or '').strip() for c in range(1, ws.max_column + 1)]
        pct_idx = next(
            (i for i, h in enumerate(raw_headers) if 'completion' in h.lower() and '%' in h),
            min(len(raw_headers) - 1, 16),
        )
        valid_col_indices = [
            i for i in range(pct_idx + 1)
            if not _is_beneficiaries_completed_col(raw_headers[i])
        ][:16]

        display_headers = [raw_headers[i] for i in valid_col_indices]
        if len(display_headers) >= 5:
            display_headers[2] = 'Sub division'
            display_headers[3] = 'Tehsil Name'
            display_headers[4] = 'Tehsildar Name'

        if has_data_sheet and len(display_headers) > 13 and (not display_headers[12] or not display_headers[13]):
            ws_data = wb['Data']
            data_headers = [str(ws_data.cell(1, c).value or '').strip() for c in range(1, ws_data.max_column + 1)]
            clean_data_headers = [h for h in data_headers if not _is_beneficiaries_completed_col(h)]
            if not display_headers[12] and len(clean_data_headers) > 9:
                display_headers[12] = clean_data_headers[9]
            if not display_headers[13] and len(clean_data_headers) > 10:
                display_headers[13] = clean_data_headers[10]

        # Extract date for title and Progress column header
        report_date = extract_date_str(display_headers[12] if len(display_headers) > 12 else '')
        if len(display_headers) > 14:
            display_headers[14] = f"Progress\n{report_date}"
        title_text = f"स्वामित्व रजिस्ट्री तहसीलवार दैनिक प्रगति रिपोर्ट दिनांक {report_date}"

        # Parse rows into Urban and Rural
        urban_rows = []
        rural_rows = []
        total_row = None
        current_section = None

        for r in range(4, ws.max_row + 1):
            vals = [ws.cell(r, i + 1).value for i in valid_col_indices]
            first_val = str(vals[0] or '').strip()
            third_val = str(vals[2] or '').strip()

            if 'नगरीय' in first_val:
                current_section = 'urban'
                continue
            elif 'ग्रामीण' in first_val:
                current_section = 'rural'
                continue
            elif first_val.lower() == 'total' or third_val.lower() == 'total':
                total_row = vals
                continue

            if not any(v is not None and str(v).strip() != '' for v in vals):
                continue

            # Swap Col 4 (Tehsildar Name) and Col 5 (Tehsil Name) to match image
            if len(vals) >= 5:
                row_copy = list(vals)
                row_copy[3] = vals[4]  # Tehsil Name
                row_copy[4] = vals[3]  # Tehsildar Name
                vals = row_copy

            if current_section == 'urban':
                urban_rows.append(vals)
            elif current_section == 'rural':
                rural_rows.append(vals)

    def compute_min_mid_max(rows, col_idx):
        nums = []
        for row in rows:
            v = row[col_idx]
            if v is not None and v != '':
                try:
                    num = float(str(v).replace('%', '').replace(',', '').strip())
                    if col_idx == 15 and num <= 1.0 and '%' not in str(v):
                        num *= 100
                    nums.append(num)
                except Exception:
                    pass
        if not nums:
            return 0, 0, 0
        sorted_nums = sorted(nums)
        n = len(sorted_nums)
        min_v = sorted_nums[0]
        max_v = sorted_nums[-1]
        pos = 0.5 * (n - 1)
        lo = int(pos)
        hi = min(lo + 1, n - 1)
        mid_v = sorted_nums[lo] + (pos - lo) * (sorted_nums[hi] - sorted_nums[lo])
        return min_v, mid_v, max_v

    # Color scaling for Rural group
    rural_comp_min, rural_comp_mid, rural_comp_max = compute_min_mid_max(rural_rows, 12)  # Col 13: Completed
    rural_pct_min, rural_pct_mid, rural_pct_max = compute_min_mid_max(rural_rows, 15)     # Col 16: Completion %

    # Color scaling for Urban group
    urban_comp_min, urban_comp_mid, urban_comp_max = compute_min_mid_max(urban_rows, 12)
    urban_pct_min, urban_pct_mid, urban_pct_max = compute_min_mid_max(urban_rows, 15)

    def render_row(vals, is_urban=False):
        tds = []
        for c_idx, val in enumerate(vals):
            is_pct = (c_idx == 15)
            # Total Plots (6) & Total Beneficiaries (7) have commas; Completed & Progress are plain integers
            is_num = (c_idx in (6, 7))
            disp = format_number(val, is_pct=is_pct, is_num=is_num)
            if not is_pct and not is_num and c_idx in range(5, 15) and val is not None and val != '':
                try:
                    f = float(str(val).replace(',', '').strip())
                    disp = f"{int(f)}" if f.is_integer() else f"{f:.2f}"
                except Exception:
                    pass

            # Multiline text formatting for officer names
            if c_idx in [1, 2, 3, 4] and val is not None:
                disp = str(val).strip().replace('\n', '<br>')

            # Cell coloring & weight matching Image 0
            cell_styles = []
            if c_idx == 12:  # Completed current (colored, normal weight)
                try:
                    v_num = float(str(val).replace(',', '').strip())
                    bg_color = (
                        get_3color_scale(v_num, urban_comp_min, urban_comp_mid, urban_comp_max)
                        if is_urban
                        else get_3color_scale(v_num, rural_comp_min, rural_comp_mid, rural_comp_max)
                    )
                    cell_styles.append(f'background-color: {bg_color};')
                except Exception:
                    pass
            elif c_idx == 14:  # Progress (bold)
                cell_styles.append('font-weight: bold;')
            elif is_pct:     # Completion % (colored + bold)
                try:
                    v_num = float(str(val).replace('%', '').strip())
                    if v_num <= 1.0 and '%' not in str(val):
                        v_num *= 100
                    bg_color = (
                        get_3color_scale(v_num, urban_pct_min, urban_pct_mid, urban_pct_max)
                        if is_urban
                        else get_3color_scale(v_num, rural_pct_min, rural_pct_mid, rural_pct_max)
                    )
                    cell_styles.append(f'background-color: {bg_color}; font-weight: bold;')
                except Exception:
                    cell_styles.append('font-weight: bold;')

            style_attr = f' style="{" ".join(cell_styles)}"' if cell_styles else ''
            tds.append(f'<td{style_attr}>{disp}</td>')

        return f'<tr>{"".join(tds)}</tr>'

    header_ths = []
    for h in display_headers:
        formatted_h = h.replace('\n', '<br>')
        header_ths.append(f'<th>{formatted_h}</th>')

    # Total row: 5 separate empty cells + numeric totals + Completion % (without %)
    total_html = ''
    if total_row:
        tds = ['<td></td>' for _ in range(5)]
        for c_idx in range(5, len(total_row)):
            val = total_row[c_idx]
            is_pct = (c_idx == 15)
            if is_pct:
                try:
                    num = float(str(val).replace('%', '').strip())
                    if num <= 1.0 and '%' not in str(val):
                        num *= 100
                    disp = f"{num:.2f}"
                except Exception:
                    disp = format_number(val, is_pct=False, is_num=False)
            else:
                try:
                    f = float(str(val).replace(',', '').strip())
                    disp = f"{int(f)}" if f.is_integer() else f"{f:.2f}"
                except Exception:
                    disp = format_number(val, is_pct=False, is_num=False)
            tds.append(f'<td>{disp}</td>')
        total_html = f'<tr class="total-row">{"".join(tds)}</tr>'

    urban_html = "".join([render_row(r, is_urban=True) for r in urban_rows])
    rural_html = "".join([render_row(r, is_urban=False) for r in rural_rows])

    html = f"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    @page {{
      size: A4 landscape;
      margin: 5mm 4mm;
    }}
    * {{
      box-sizing: border-box;
    }}
    html, body {{
      margin: 0;
      padding: 0;
      background: #ffffff;
      color: #000000;
      font-family: 'Noto Sans Devanagari', 'Nirmala UI', Arial, sans-serif;
      font-size: 9px;
      height: 100%;
    }}
    .container {{
      border: 1.5px solid #000000;
      width: 100%;
      height: 99%;
      display: flex;
      flex-direction: column;
    }}
    .title-banner {{
      text-align: center;
      font-weight: bold;
      font-size: 15.5px;
      padding: 5px;
      border-bottom: 1.5px solid #000000;
      letter-spacing: 0.2px;
      background: #ffffff;
      flex-shrink: 0;
    }}
    table {{
      width: 100%;
      height: 100%;
      border-collapse: collapse;
      table-layout: fixed;
    }}
    th, td {{
      border: 1px solid #000000;
      text-align: center;
      vertical-align: middle;
      padding: 3px 2px;
      line-height: 1.2;
      word-wrap: break-word;
    }}
    th {{
      background-color: #c5d9f1;
      font-weight: bold;
      font-size: 8.8px;
      padding: 5px 2px;
    }}
    /* Column widths (16 columns) */
    th:nth-child(1), td:nth-child(1) {{ width: 3.0%; }}  /* S.No. */
    th:nth-child(2), td:nth-child(2) {{ width: 8.2%; }}  /* ADM */
    th:nth-child(3), td:nth-child(3) {{ width: 10.8%; }} /* Sub division */
    th:nth-child(4), td:nth-child(4) {{ width: 5.8%; }}  /* Tehsil Name */
    th:nth-child(5), td:nth-child(5) {{ width: 10.2%; }} /* Tehsildar Name */
    th:nth-child(6), td:nth-child(6) {{ width: 4.6%; }}  /* Villages */
    th:nth-child(7), td:nth-child(7) {{ width: 5.6%; }}  /* Total Plots */
    th:nth-child(8), td:nth-child(8) {{ width: 6.4%; }}  /* Total Beneficiaries */
    th:nth-child(9), td:nth-child(9) {{ width: 5.2%; }}  /* Registry Initiated */
    th:nth-child(10), td:nth-child(10) {{ width: 6.2%; }}/* Patwari Verification */
    th:nth-child(11), td:nth-child(11) {{ width: 5.2%; }}/* Submitted */
    th:nth-child(12), td:nth-child(12) {{ width: 6.0%; }}/* Registration in Process */
    th:nth-child(13), td:nth-child(13) {{ width: 6.4%; }}/* Completed current */
    th:nth-child(14), td:nth-child(14) {{ width: 6.4%; }}/* Completed old */
    th:nth-child(15), td:nth-child(15) {{ width: 5.0%; }}/* Progress */
    th:nth-child(16), td:nth-child(16) {{ width: 5.0%; }}/* Completion % */

    .section-banner td {{
      background-color: #ffffff !important;
      font-weight: bold;
      font-size: 13.5px;
      padding: 4px;
      border-top: 1.5px solid #000000;
      border-bottom: 1.5px solid #000000;
    }}
    .total-row td {{
      background-color: #c5d9f1 !important;
      font-weight: bold;
      font-size: 9.5px;
      border-top: 1.5px solid #000000;
      padding: 5px 2px;
    }}
  </style>
</head>
<body>
  <div class="container">
    <div class="title-banner">{title_text}</div>
    <table>
      <thead><tr>{"".join(header_ths)}</tr></thead>
      <tbody>
        <tr class="section-banner"><td colspan="{len(display_headers)}">नगरीय तहसील</td></tr>
        {urban_html}
        <tr class="section-banner"><td colspan="{len(display_headers)}">ग्रामीण तहसील</td></tr>
        {rural_html}
      </tbody>
      <tfoot>{total_html}</tfoot>
    </table>
  </div>
</body>
</html>"""
    return html


def convert_district_report_to_pdf(page, output_filename="Svamitva_Registry_District.pdf"):
    """
    Converts 'District Report' sheet from Svamitva_Registry_District.xlsx into a single-page A4 portrait PDF.
    """
    excel_path = os.path.join(FILE_DIR, 'Svamitva_Registry_District.xlsx')
    if not os.path.exists(excel_path):
        print(f"[Skipped] District report not found: {excel_path}")
        return None

    html = generate_district_html(excel_path)
    pdf_path = os.path.join(FILE_DIR, output_filename)
    page.set_content(html)
    page.pdf(
        path=pdf_path,
        format='A4',
        landscape=False,
        print_background=True,
        margin={'top': '2.5mm', 'bottom': '2.5mm', 'left': '2mm', 'right': '2mm'}
    )

    alt_pdf_path = os.path.join(FILE_DIR, 'District_Report.pdf')
    try:
        shutil.copyfile(pdf_path, alt_pdf_path)
    except Exception:
        pass

    print(f"Generated: {pdf_path}")
    return pdf_path


def convert_tehsil_report_to_pdf(page, output_filename="svamitva_registry_tehsilwise.pdf"):
    """
    Converts 'tehsil_report' sheet from svamitva_registry_tehsilwise.xlsx into a single-page A4 landscape PDF.
    """
    excel_path = os.path.join(FILE_DIR, 'svamitva_registry_tehsilwise.xlsx')
    if not os.path.exists(excel_path):
        print(f"[Skipped] Tehsil report not found: {excel_path}")
        return None

    html = generate_tehsil_html(excel_path)
    pdf_path = os.path.join(FILE_DIR, output_filename)
    page.set_content(html)
    page.pdf(
        path=pdf_path,
        format='A4',
        landscape=True,
        print_background=True,
        margin={'top': '5mm', 'bottom': '5mm', 'left': '4mm', 'right': '4mm'}
    )

    alt_pdf_path = os.path.join(FILE_DIR, 'tehsil_report.pdf')
    try:
        shutil.copyfile(pdf_path, alt_pdf_path)
    except Exception:
        pass

    print(f"Generated: {pdf_path}")
    return pdf_path


def convert_patwari_pivots_to_pdf(page, tehsil_list=TEHSIL_LIST):
    """
    Converts Tehsil Patwari Pivot sheets into individual PDF files.
    """
    import pandas as pd
    for tehsil in tehsil_list:
        excel_path = os.path.join(FILE_DIR, f"{tehsil}.xlsx")
        if not os.path.exists(excel_path):
            excel_path = os.path.join(FILE_DIR, f"{tehsil}_bottom_patwari.xlsx")
        if not os.path.exists(excel_path):
            continue

        try:
            df = pd.read_excel(excel_path, sheet_name='Patwari_Pivot')
            df['Completion %'] = (df['Completion %'] * 100).round(2).astype(str) + '%'

            html = f"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    body {{ font-family: 'Noto Sans Devanagari', 'Nirmala UI', Arial, sans-serif; margin: 25px; }}
    h2 {{ text-align: center; color: #1a365d; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
    th, td {{ border: 1px solid #cbd5e0; padding: 7px; text-align: center; }}
    th {{ background-color: #2b6cb0; color: white; }}
    tr:last-child {{ font-weight: bold; background-color: #edf2f7; }}
  </style>
</head>
<body>
  <h2>{tehsil} - Patwari Progress</h2>
  {df.to_html(index=False)}
</body>
</html>"""
            page.set_content(html)
            pdf_path = os.path.join(FILE_DIR, f"{tehsil}.pdf")
            page.pdf(path=pdf_path, format="A4", print_background=True)
            print(f"Generated: {pdf_path}")
        except Exception as e:
            print(f"[Skipped] Could not generate Patwari pivot for {tehsil}: {e}")


def main():
    with open_playwright_page(headless=True) as page:
        convert_district_report_to_pdf(page)
        convert_tehsil_report_to_pdf(page)
        convert_patwari_pivots_to_pdf(page)


if __name__ == '__main__':
    main()
