build a app.py file using fastapi in root folder  and creat a endpoint for
1-Downloads tehsil-wise Svamitva Excel reports for Jabalpur district.
`tehsil_list``, navigates the MPIGR Svamitva dashboard to drill down into
    district ``'जबलपुर'`` and the target tehsil, triggers the Excel export, and
    saves the downloaded workbook as ``<tehsil>.xlsx`` inside ``output_dir``.

    Workflow per Tehsil:
        1. Ensures ``output_dir`` exists (creating it if necessary).
        2. Navigates to ``https://services.mpigr.gov.in/svamitva_dashboard/``
           (30 s timeout) and waits for ``networkidle`` (15 s timeout).
        3. Clicks the ``'जबलपुर'`` district link (10 s selector timeout) and waits
           for ``networkidle`` (15 s timeout).
        4. Clicks the link matching ``tehsil`` (10 s selector timeout) and waits
           for ``networkidle`` (15 s timeout).
        5. Triggers ``'⬇ Download Excel'`` inside ``page.expect_download`` (30 s
           download timeout, 10 s selector timeout).
        6. Deletes any pre-existing ``<tehsil>.xlsx`` or ``<tehsil>.xls`` in
           ``output_dir``, saves the download to ``<tehsil>.xlsx``, temporarily
           copies it to ``<tehsil>.xls``, logs completion, and removes ``<tehsil>.xls``.
        7. Logs any per-tehsil exception and continues with remaining tehsils;
           closes the browser once all tehsils finish.
           using @4.download_all_block_excel.py
2-Creates Patwari-wise pivot tables sorted by completion percentage for each tehsil.

    Processes each tehsil Excel workbook (``<tehsil>.xlsx``) in ``FILE_DIR``, aggregates
    village-level Svamitva metrics per Patwari, recalculates the completion ratio, sorts
    and truncates the results to the requested number of Patwaris, writes the resulting
    pivot back into each tehsil workbook on a ``Patwari_Pivot`` sheet, and exports a
    combined tehsil-wise summary workbook. using @5.sort_patwriweise.py

    build a app.py file using fastapi in root folder  and creat a endpoint for
1-Converts 'District Report' sheet from Svamitva_Registry_District.xlsx into a single-page A4 portrait PDF.
2-Converts 'tehsil_report' sheet from svamitva_registry_tehsilwise.xlsx into a single-page A4 landscape PDF
3-Converts Tehsil Patwari Pivot sheets into individual PDF files.

creat a endpoint for
download Svamitva_Registry_District.pdf,Svamitva_Registry_District.pdf,Svamitva_Registry_District.xlsx,svamitva_registry_tehsilwise.xlsx,bottom_patwari.xlsx and all pdf file for tehsilwise bottom patwari pdf file
modify frontend and app.py
    add a textbox to telegram authetication code for first time and dynamic telegram number to send file
  add nessary chang to these project for deploying on cloud
  creat a endpoint for @app.py and fronted for below specification using @index.html

  open the MPIGR Svamitva dashboard, navigate to Jabalpur, and download the Barela Excel report.
Build and save the Patwari- and village-wise Barela progress report.

    Reads the ``Data`` sheet from ``file/barela.xls`` and the ``patwari_data``
    sheet from ``file/final_barela.xlsx``, inner-merges them on ``LGD Code``,
    aggregates plot and verification metrics per Patwari and village, appends
    per-Patwari total rows with ``Completion %``, and writes the ``Data_final``
    and ``Data_1`` sheets back to ``file/final_barela.xlsx``.
    using @ 7.excel_download_barela.py and @8.final_report_barela.py