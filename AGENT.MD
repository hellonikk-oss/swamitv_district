# AGENT.md

## Project overview

This project downloads, organizes, compares, and reports Svamitva data for Jabalpur district.
It provides:

- District and block-level Excel downloads
- Tehsil-wise Excel downloads
- Patwari pivot-table generation
- District, tehsil, and Patwari PDF reports
- Telegram distribution of reports
- A browser-based FastAPI dashboard

Generated workbooks and PDFs are stored in `file/`.

## Architecture

```text
D:\swamitv
|-- app.py
|-- templates\
|   `-- index.html
|-- file\
|   |-- District_Report.pdf
|   |-- Svamitva_Registry_District.xlsx
|   `-- svamitva_registry_tehsilwise.xlsx
|-- src\
|   |-- 1.download_district_block_excel.py
|   |-- 2. organizing_block_dis_file.py
|   |-- 3.copy_data_to main_file.py
|   |-- 4.download_all_block_excel.py
|   |-- 5.sort_patwriweise.py
|   |-- 6.PDF_FILE_COVERT.py
|   |-- 7.excel_download_barela.py
|   |-- 8.final_report_barela.py
|   |-- 9.telegram_file.py
|   `-- utility\
|       |-- downlon_excel_from_Website.py
|       |-- helper_organizing_bock_dis_file.py
|       `-- playwright_helper.py
|-- .env
`-- my_session.session
```

`app.py` is the FastAPI entry point. It should load the scripts from `src/` and expose dashboard/API routes.
The scripts in `src/` contain the report automation logic.
Keep browser automation, workbook processing, PDF generation, and Telegram delivery separated by responsibility.

## Where changes belong

- API routes and dashboard endpoints: `app.py`
- Jinja2 dashboard template: `templates/index.html`
- District/block download logic: `src/1.download_district_block_excel.py`
- Report organization/comparison: `src/2. organizing_block_dis_file.py`
- Master workbook updates: `src/3.copy_data_to main_file.py`
- Tehsil downloads: `src/4.download_all_block_excel.py`
- Patwari pivots: `src/5.sort_patwriweise.py`
- PDF conversion: `src/6.PDF_FILE_COVERT.py`
- Barela/other Excel reports: `src/7.excel_download_barela.py` and `src/8.final_report_barela.py`
- Telegram distribution: `src/9.telegram_file.py`
- Shared browser/report helpers: `src/utility/`
- Downloaded and generated reports: `file/`

Do not move existing scripts solely for naming consistency. Preserve their names unless a change is explicitly requested.

## Code style

- Python: PEP 8 and snake_case for new variables and functions.
- Use Python 3.10 or newer.
- Keep scripts simple and beginner-friendly.
- Create short functions only when they reduce repetition or make a complex workflow easier to read.
- Preserve existing file names, workflows, and public function names unless they are broken.
- Use clear print messages or HTTP exceptions to report failures.
- Catch errors around browser and file operations when the current workflow depends on continuing or reporting partial success.
- Never place secrets in source files or commit `.env` or Telegram session files.

## Tech constraints

- FastAPI is the web framework.
- Jinja2 is the server-side dashboard template engine.
- Vanilla JavaScript only; do not add React or jQuery.
- Playwright is used for browser automation.
- Pandas and openpyxl are used for Excel processing.
- Telethon is used for Telegram distribution.
- Do not add dependencies unless explicitly requested.
- Do not add a database or ORM unless explicitly requested.

## Setup and commands

```powershell
python -m venv env
.\\env\\Scripts\\Activate.ps1

pip install fastapi uvicorn python-dotenv jinja2 playwright pandas openpyxl telethon beautifulsoup4
playwright install chromium

python -m uvicorn app:app --host 0.0.0.0 --port 8000 --reload
```

- The app runs on port `8000`.
- API documentation is available at `/docs`.
- Run automation scripts from the repository root.
- Use `pytest` for tests when a test suite exists.

## UI and dashboard rules

- Keep Jinja2 internal links using `url_for()` when routes are named and available.
- Keep page-specific styles separated into CSS files when new pages are added.
- Do not add inline styles or inline JavaScript to existing dashboard markup unless a small surgical fix requires it.
- Preserve existing downloadable report names and route behavior.

## Safety and output rules

- Inspect and preserve existing report files before overwriting them.
- Use the project's backup/rotation behavior for `.xls` and `.xlsx` downloads.
- Do not delete `file/` contents or the Telegram session as routine cleanup.
- Use UTF-8 for code and terminal output that contains Hindi or Unicode names.
- Report exact file paths and script names when a step fails.
