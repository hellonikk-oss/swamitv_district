import asyncio
from functools import lru_cache
import importlib.util
from io import BytesIO
import json
import os
import re
from typing import Any, Awaitable, Callable
import zipfile

from dotenv import load_dotenv
from fastapi import Body, FastAPI, HTTPException, Query, Request
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel
from telethon import TelegramClient
from telethon.errors import (
    FloodWaitError,
    PhoneCodeExpiredError,
    PhoneCodeInvalidError,
    SessionPasswordNeededError,
)
from telethon.tl.functions.contacts import ImportContactsRequest
from telethon.tl.types import InputPhoneContact
import uvicorn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(BASE_DIR, ".env"))

SRC_DIR = os.path.join(BASE_DIR, "src")
FILE_DIR = os.path.join(BASE_DIR, "file")
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
TELEGRAM_SESSION_PATH = os.getenv(
    "TELEGRAM_SESSION_PATH",
    os.path.join(BASE_DIR, "my_session"),
)

TELEGRAM_LOCK = asyncio.Lock()
_telegram_auth_state: dict[str, Any] = {
    "phone": None,
    "phone_code_hash": None,
    "needs_password": False,
}

templates = Jinja2Templates(directory=TEMPLATES_DIR)

app = FastAPI(
    title="Svamitva Report Automation API",
    description=(
        "FastAPI service to download, organize/compare, and copy Svamitva "
        "district and block-level Excel reports into master workbooks."
    ),
    version="1.0.0",
)


@lru_cache(maxsize=None)
def _load_src_module(module_name: str, filename: str) -> Any:
    """Loads a module from ``src/`` by filename (supports digits/spaces in names)."""
    module_path = os.path.join(SRC_DIR, filename)
    if not os.path.exists(module_path):
        raise FileNotFoundError(f"Source script not found: {module_path}")

    spec = importlib.util.spec_from_file_location(module_name, module_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Could not create module spec for: {module_path}")

    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _ensure_files_exist(filenames: list[str]) -> dict[str, str]:
    """Validates that all required files exist in ``FILE_DIR`` and returns their paths."""
    paths = {name: os.path.join(FILE_DIR, name) for name in filenames}
    missing = [name for name, path in paths.items() if not os.path.exists(path)]
    if missing:
        raise HTTPException(
            status_code=404,
            detail=f"Missing required file(s) in '{FILE_DIR}': {', '.join(missing)}",
        )
    return paths


def _to_http_exception(exc: Exception) -> HTTPException:
    """Translates common filesystem/runtime exceptions into HTTP exceptions."""
    if isinstance(exc, HTTPException):
        return exc
    if isinstance(exc, FileNotFoundError):
        return HTTPException(status_code=404, detail=str(exc))
    if isinstance(exc, PermissionError):
        return HTTPException(
            status_code=423,
            detail=f"File is locked or open in another program: {exc}",
        )
    return HTTPException(status_code=500, detail=str(exc))


def _run_safely(action: Callable[[], Any]) -> Any:
    """Executes a synchronous pipeline step and translates errors to HTTP errors."""
    try:
        return action()
    except Exception as exc:
        raise _to_http_exception(exc) from exc


async def _run_safely_async(action: Callable[[], Awaitable[Any]]) -> Any:
    """Executes an asynchronous pipeline step and translates errors to HTTP errors."""
    try:
        return await action()
    except Exception as exc:
        raise _to_http_exception(exc) from exc


def _execute_download(headless: bool = True) -> dict[str, Any]:
    """Runs Step 1: downloads district and block Excel reports."""
    download_mod = _load_src_module(
        "download_district_block_excel",
        "1.download_district_block_excel.py",
    )
    try:
        refreshed_time = download_mod.download_svamitva_excel(
            headless=headless,
            raise_on_error=True,
        )
    except Exception as exc:
        raise HTTPException(
            status_code=502,
            detail=f"Failed to download Svamitva Excel reports from the dashboard: {exc}",
        ) from exc

    if not refreshed_time:
        raise HTTPException(
            status_code=502,
            detail="Failed to download Svamitva Excel reports from the dashboard.",
        )

    return {
        "status": "success",
        "message": "District and block-level Svamitva Excel reports downloaded.",
        "refreshed_time": refreshed_time,
        "files": {
            "district": os.path.join(FILE_DIR, "district.xls"),
            "block": os.path.join(FILE_DIR, "block.xls"),
            "refresh_time": os.path.join(FILE_DIR, "refresh_time.json"),
        },
    }


def _execute_organize() -> dict[str, Any]:
    """Runs Step 2: compares current/previous reports and writes final_district/final_block."""
    _ensure_files_exist(
        [
            "district.xls",
            "district_old.xls",
            "block.xls",
            "block_old.xls",
            "svamitva_registry_tehsilwise.xlsx",
        ]
    )
    organize_mod = _load_src_module(
        "organizing_block_dis_file",
        "2. organizing_block_dis_file.py",
    )
    organize_mod.organizing_district_file()
    organize_mod.organizing_block_file()

    outputs = _ensure_files_exist(["final_district.xlsx", "final_block.xlsx"])
    return {
        "status": "success",
        "message": "District and block-level Excel reports processed and saved.",
        "files": {
            "final_district": outputs["final_district.xlsx"],
            "final_block": outputs["final_block.xlsx"],
        },
    }


def _execute_copy_to_master() -> dict[str, Any]:
    """Runs Step 3: copies final district and block data into the master workbooks."""
    _ensure_files_exist(
        [
            "final_district.xlsx",
            "final_block.xlsx",
            "Svamitva_Registry_District.xlsx",
            "svamitva_registry_tehsilwise.xlsx",
        ]
    )
    copy_mod = _load_src_module(
        "copy_data_to_main_file",
        "3.copy_data_to main_file.py",
    )
    copy_mod.finalreport_district()
    copy_mod.finalreport_block()

    return {
        "status": "success",
        "message": "District and block report data copied into master workbooks.",
        "files": {
            "master_district": os.path.join(FILE_DIR, "Svamitva_Registry_District.xlsx"),
            "master_block": os.path.join(FILE_DIR, "svamitva_registry_tehsilwise.xlsx"),
        },
    }


def _execute_download_tehsils(
    tehsils: list[str] | None = None,
    headless: bool = True,
) -> dict[str, Any]:
    """Downloads tehsil-wise Svamitva Excel reports for Jabalpur district."""
    tehsil_mod = _load_src_module(
        "download_all_block_excel",
        "4.download_all_block_excel.py",
    )
    target_tehsils = tehsils or list(tehsil_mod.TEHSIL_LIST)
    previous_mtimes = {
        tehsil: os.path.getmtime(path)
        for tehsil in target_tehsils
        if os.path.exists(path := os.path.join(FILE_DIR, f"{tehsil}.xlsx"))
    }

    errors = tehsil_mod.download_all_tehsils(
        target_tehsils,
        output_dir=FILE_DIR,
        headless=headless,
    )

    downloaded: dict[str, str] = {}
    failed: list[str] = []
    for tehsil in target_tehsils:
        path = os.path.join(FILE_DIR, f"{tehsil}.xlsx")
        if os.path.exists(path) and (
            tehsil not in previous_mtimes or os.path.getmtime(path) > previous_mtimes[tehsil]
        ):
            downloaded[tehsil] = path
        else:
            failed.append(tehsil)

    if not downloaded:
        error_summary = "; ".join(f"{k}: {v}" for k, v in (errors or {}).items())
        detail = "Failed to download any tehsil-wise Svamitva Excel reports."
        if error_summary:
            detail = f"{detail} ({error_summary})"
        raise HTTPException(
            status_code=502,
            detail=detail,
        )

    return {
        "status": "success" if not failed else "partial_success",
        "message": f"Downloaded {len(downloaded)} of {len(target_tehsils)} tehsil Excel reports.",
        "downloaded": downloaded,
        "failed": failed,
    }


def _execute_patwari_pivots(
    tehsils: list[str] | None = None,
    ascending: bool = True,
    no_patawari: int = 15,
    update_bottom_patwari: bool = True,
) -> dict[str, Any]:
    """Creates Patwari-wise pivot tables per tehsil and exports the combined summary."""
    patwari_mod = _load_src_module(
        "sort_patwriweise",
        "5.sort_patwriweise.py",
    )
    target_tehsils = tehsils or list(patwari_mod.TEHSIL_LIST)

    existing_tehsil_files = {
        tehsil: os.path.join(FILE_DIR, f"{tehsil}.xlsx")
        for tehsil in target_tehsils
        if os.path.exists(os.path.join(FILE_DIR, f"{tehsil}.xlsx"))
    }
    if not existing_tehsil_files:
        raise HTTPException(
            status_code=404,
            detail=f"No tehsil Excel workbooks found in '{FILE_DIR}' for: {', '.join(target_tehsils)}",
        )

    if update_bottom_patwari:
        _ensure_files_exist(["bottom_patwari.xlsx"])

    patwari_mod.create_patwari_pivots(
        target_tehsils,
        folder=FILE_DIR,
        ascending=ascending,
        no_patawari=no_patawari,
    )

    merged_outputs = _ensure_files_exist(["all_patwari_tehsilwise.xlsx"])
    files: dict[str, Any] = {
        "tehsil_workbooks": existing_tehsil_files,
        "combined_summary": merged_outputs["all_patwari_tehsilwise.xlsx"],
    }

    if update_bottom_patwari:
        patwari_mod.all_bottom_patwari()
        files["bottom_patwari"] = os.path.join(FILE_DIR, "bottom_patwari.xlsx")
        files.pop("combined_summary", None)

    return {
        "status": "success",
        "message": "Patwari-wise pivot tables created and combined tehsil summary exported.",
        "processed_tehsils": list(existing_tehsil_files.keys()),
        "skipped_tehsils": [t for t in target_tehsils if t not in existing_tehsil_files],
        "files": files,
    }


def _run_with_playwright_page(action: Callable[[Any], Any]) -> Any:
    """Opens a headless Playwright Chromium page, executes ``action(page)``, and closes cleanly."""
    from src.utility.playwright_helper import open_playwright_page

    with open_playwright_page(headless=True) as page:
        return action(page)


def _execute_district_pdf(page: Any, pdf_mod: Any) -> dict[str, Any]:
    """Converts District Report sheet into a single-page A4 portrait PDF."""
    _ensure_files_exist(["Svamitva_Registry_District.xlsx"])
    pdf_path = pdf_mod.convert_district_report_to_pdf(page)
    if not pdf_path or not os.path.exists(pdf_path):
        raise HTTPException(status_code=500, detail="Failed to generate District Report PDF.")

    files = {"district_pdf": pdf_path}
    alt_pdf = os.path.join(FILE_DIR, "District_Report.pdf")
    if os.path.exists(alt_pdf):
        files["alt_district_pdf"] = alt_pdf

    return {
        "status": "success",
        "message": "District Report converted to A4 portrait PDF.",
        "files": files,
    }


def _execute_tehsil_pdf(page: Any, pdf_mod: Any) -> dict[str, Any]:
    """Converts tehsil_report sheet into a single-page A4 landscape PDF."""
    _ensure_files_exist(["svamitva_registry_tehsilwise.xlsx"])
    pdf_path = pdf_mod.convert_tehsil_report_to_pdf(page)
    if not pdf_path or not os.path.exists(pdf_path):
        raise HTTPException(status_code=500, detail="Failed to generate Tehsil Report PDF.")

    files = {"tehsil_pdf": pdf_path}
    alt_pdf = os.path.join(FILE_DIR, "tehsil_report.pdf")
    if os.path.exists(alt_pdf):
        files["alt_tehsil_pdf"] = alt_pdf

    return {
        "status": "success",
        "message": "Tehsil Report converted to A4 landscape PDF.",
        "files": files,
    }


def _execute_patwari_pdfs(
    page: Any,
    pdf_mod: Any,
    tehsils: list[str] | None = None,
) -> dict[str, Any]:
    """Converts Tehsil Patwari Pivot sheets into individual PDF files."""
    target_tehsils = tehsils or list(pdf_mod.TEHSIL_LIST)
    has_source = any(
        os.path.exists(os.path.join(FILE_DIR, f"{t}.xlsx"))
        or os.path.exists(os.path.join(FILE_DIR, f"{t}_bottom_patwari.xlsx"))
        for t in target_tehsils
    )
    if not has_source:
        raise HTTPException(
            status_code=404,
            detail=f"No tehsil Excel workbooks found in '{FILE_DIR}' for: {', '.join(target_tehsils)}",
        )

    previous_mtimes = {
        t: os.path.getmtime(path)
        for t in target_tehsils
        if os.path.exists(path := os.path.join(FILE_DIR, f"{t}.pdf"))
    }
    pdf_mod.convert_patwari_pivots_to_pdf(page, tehsil_list=target_tehsils)

    generated: dict[str, str] = {}
    skipped: list[str] = []
    for t in target_tehsils:
        pdf_path = os.path.join(FILE_DIR, f"{t}.pdf")
        if os.path.exists(pdf_path) and (
            t not in previous_mtimes or os.path.getmtime(pdf_path) > previous_mtimes[t]
        ):
            generated[t] = pdf_path
        else:
            skipped.append(t)

    if not generated:
        raise HTTPException(
            status_code=500,
            detail="Could not generate any Patwari pivot PDFs (verify Patwari_Pivot sheets exist).",
        )

    return {
        "status": "success" if not skipped else "partial_success",
        "message": f"Generated {len(generated)} of {len(target_tehsils)} Patwari pivot PDFs.",
        "generated": generated,
        "skipped": skipped,
    }


def _execute_barela_download(headless: bool = True) -> dict[str, Any]:
    """Downloads the Jabalpur Barela Excel report (`barela.xls`) from the MPIGR dashboard."""
    barela_dl_mod = _load_src_module(
        "excel_download_barela",
        "7.excel_download_barela.py",
    )
    barela_path = os.path.join(FILE_DIR, "barela.xls")
    previous_mtime = os.path.getmtime(barela_path) if os.path.exists(barela_path) else None

    saved_path = barela_dl_mod.download_barela_excel(headless=headless) or barela_path
    if not os.path.exists(saved_path) or (
        previous_mtime is not None and os.path.getmtime(saved_path) <= previous_mtime
    ):
        raise HTTPException(
            status_code=502,
            detail="Failed to download Barela Excel report (barela.xls) from the MPIGR dashboard.",
        )

    return {
        "status": "success",
        "message": "Barela Svamitva Excel report downloaded from MPIGR dashboard.",
        "files": {
            "barela": saved_path,
        },
    }


def _execute_barela_report() -> dict[str, Any]:
    """Builds and saves the Patwari- and village-wise Barela progress report (`Data_final`, `Data_1`)."""
    _ensure_files_exist(["barela.xls", "final_barela.xlsx"])
    barela_report_mod = _load_src_module(
        "final_report_barela",
        "8.final_report_barela.py",
    )
    output_path = barela_report_mod.organizing_barela_file() or os.path.join(
        FILE_DIR,
        "final_barela.xlsx",
    )
    if not os.path.exists(output_path):
        raise HTTPException(
            status_code=500,
            detail="Failed to generate final_barela.xlsx.",
        )

    return {
        "status": "success",
        "message": "Patwari- and village-wise Barela progress report saved to Data_final and Data_1.",
        "files": {
            "final_barela": output_path,
        },
    }


BASE_REPORT_DOWNLOAD_FILES = [
    "Svamitva_Registry_District.pdf",
    "svamitva_registry_tehsilwise.pdf",
    "Svamitva_Registry_District.xlsx",
    "svamitva_registry_tehsilwise.xlsx",
    "bottom_patwari.xlsx",
    "final_barela.xlsx",
]

TELEGRAM_REPORT_FILES = [
    "block.xls",
    "district.xls",
    "bottom_patwari.xlsx",
    "Svamitva_Registry_District.xlsx",
    "svamitva_registry_tehsilwise.xlsx",
    "svamitva_registry_tehsilwise.pdf",
    "Svamitva_Registry_District.pdf",
]


class TelegramSendCodeRequest(BaseModel):
    phone: str | None = None


class TelegramVerifyCodeRequest(BaseModel):
    code: str = ""
    phone: str | None = None
    password: str | None = None


class TelegramSendRequest(BaseModel):
    recipient: str = "nikhil_claw_bot"
    caption: str = "Here is your Excel report."
    auth_code: str | None = None
    phone: str | None = None
    password: str | None = None


def _get_telegram_credentials() -> tuple[int, str, str]:
    """Reads Telegram API credentials and optional default phone from environment variables."""
    api_id_raw = (os.getenv("API_ID") or "").strip()
    api_hash = (os.getenv("API_HASH") or "").strip()
    default_phone = (os.getenv("PHONE_NUMBER") or "").strip()

    if not api_id_raw or not api_hash:
        raise HTTPException(
            status_code=500,
            detail="Telegram API_ID and API_HASH environment variables must be configured.",
        )
    try:
        api_id = int(api_id_raw)
    except ValueError as exc:
        raise HTTPException(
            status_code=500,
            detail="Telegram API_ID environment variable must be a valid integer.",
        ) from exc
    return api_id, api_hash, default_phone


def _looks_like_phone(value: str) -> bool:
    """Returns True if the input looks like a phone number rather than a username or chat ID."""
    stripped = value.strip()
    if not stripped:
        return False
    if stripped.startswith("+"):
        digits = re.sub(r"[\s\-()]+", "", stripped[1:])
        return digits.isdigit() and 7 <= len(digits) <= 15
    digits = re.sub(r"[\s\-()]+", "", stripped)
    return digits.isdigit() and 10 <= len(digits) <= 15


def _normalize_phone(raw_phone: str) -> str:
    """Normalizes a phone number into E.164 format (defaults 10-digit numbers to +91)."""
    cleaned = re.sub(r"[\s\-()]+", "", raw_phone.strip())
    if not cleaned:
        return ""
    if cleaned.startswith("+"):
        digits = cleaned[1:]
        if not digits.isdigit() or not (7 <= len(digits) <= 15):
            raise HTTPException(status_code=400, detail=f"Invalid phone number: '{raw_phone}'")
        return f"+{digits}"
    if not cleaned.isdigit() or not (7 <= len(cleaned) <= 15):
        raise HTTPException(status_code=400, detail=f"Invalid phone number: '{raw_phone}'")
    if len(cleaned) == 10:
        return f"+91{cleaned}"
    return f"+{cleaned}"


def _create_telegram_client(api_id: int, api_hash: str) -> TelegramClient:
    """Creates a Telethon client backed by ``TELEGRAM_SESSION_PATH``."""
    session_dir = os.path.dirname(os.path.abspath(TELEGRAM_SESSION_PATH))
    if session_dir:
        os.makedirs(session_dir, exist_ok=True)
    return TelegramClient(TELEGRAM_SESSION_PATH, api_id, api_hash)


def _reset_telegram_auth_state() -> None:
    """Clears any pending in-memory Telegram OTP login state."""
    _telegram_auth_state["phone"] = None
    _telegram_auth_state["phone_code_hash"] = None
    _telegram_auth_state["needs_password"] = False


def _format_telegram_user(user: Any) -> dict[str, Any] | None:
    """Extracts safe display metadata from a Telethon User object."""
    if user is None:
        return None
    return {
        "id": getattr(user, "id", None),
        "first_name": getattr(user, "first_name", None),
        "last_name": getattr(user, "last_name", None),
        "username": getattr(user, "username", None),
        "phone": getattr(user, "phone", None),
    }


async def _complete_telegram_sign_in(
    client: TelegramClient,
    phone: str,
    code: str,
    password: str | None = None,
) -> Any:
    """Completes Telethon OTP (and optional 2FA password) sign-in using pending auth state."""
    clean_code = code.strip()
    clean_password = password if password else None

    if _telegram_auth_state.get("needs_password") and clean_password and not clean_code:
        user = await client.sign_in(password=clean_password)
        _reset_telegram_auth_state()
        return user

    phone_code_hash = _telegram_auth_state.get("phone_code_hash")
    if not phone_code_hash:
        raise HTTPException(
            status_code=400,
            detail="No active Telegram OTP request found. Click 'Send Auth Code' first.",
        )

    if not clean_code and not (_telegram_auth_state.get("needs_password") and clean_password):
        raise HTTPException(
            status_code=400,
            detail="Please enter the Telegram authentication code.",
        )

    try:
        if _telegram_auth_state.get("needs_password") and clean_password:
            user = await client.sign_in(password=clean_password)
        else:
            user = await client.sign_in(
                phone=phone,
                code=clean_code,
                phone_code_hash=phone_code_hash,
            )
    except SessionPasswordNeededError as exc:
        _telegram_auth_state["needs_password"] = True
        if clean_password:
            user = await client.sign_in(password=clean_password)
        else:
            raise HTTPException(
                status_code=401,
                detail="Telegram 2-step verification password is required. Enter your 2FA password and verify again.",
            ) from exc
    except PhoneCodeInvalidError as exc:
        raise HTTPException(
            status_code=400,
            detail="Invalid Telegram authentication code. Please check the code and try again.",
        ) from exc
    except PhoneCodeExpiredError as exc:
        _reset_telegram_auth_state()
        raise HTTPException(
            status_code=400,
            detail="Telegram authentication code expired. Click 'Send Auth Code' to request a new code.",
        ) from exc
    except FloodWaitError as exc:
        raise HTTPException(
            status_code=429,
            detail=f"Telegram rate limit reached. Please wait {exc.seconds} seconds before retrying.",
        ) from exc

    _reset_telegram_auth_state()
    return user


async def _resolve_telegram_recipient(client: TelegramClient, recipient: str) -> Any:
    """Resolves a dynamic Telegram recipient (phone number, @username, chat ID, or 'me')."""
    target = recipient.strip()
    if not target:
        raise HTTPException(
            status_code=400,
            detail="Telegram recipient (phone number or username) is required.",
        )

    if target.lstrip("-").isdigit() and not _looks_like_phone(target):
        try:
            return await client.get_input_entity(int(target))
        except ValueError as exc:
            raise HTTPException(
                status_code=404,
                detail=f"Could not find Telegram chat ID '{target}'.",
            ) from exc

    if _looks_like_phone(target):
        normalized = _normalize_phone(target)
        try:
            return await client.get_input_entity(normalized)
        except ValueError:
            imported = await client(
                ImportContactsRequest(
                    [
                        InputPhoneContact(
                            client_id=0,
                            phone=normalized,
                            first_name="Svamitva",
                            last_name="Recipient",
                        )
                    ]
                )
            )
            if imported.users:
                return imported.users[0]
            raise HTTPException(
                status_code=404,
                detail=(
                    f"No Telegram user found for phone number '{normalized}'. "
                    "Ensure the number is registered on Telegram or provide their @username."
                ),
            )

    try:
        return await client.get_input_entity(target)
    except ValueError as exc:
        raise HTTPException(
            status_code=404,
            detail=f"Could not find Telegram recipient '{target}'.",
        ) from exc


def _get_allowed_download_files() -> list[str]:
    """Returns the allowlisted report Excel/PDF files and tehsil Patwari pivot PDFs."""
    patwari_mod = _load_src_module("sort_patwriweise", "5.sort_patwriweise.py")
    tehsil_pdfs = [f"{tehsil}.pdf" for tehsil in patwari_mod.TEHSIL_LIST]
    return BASE_REPORT_DOWNLOAD_FILES + tehsil_pdfs


def _get_download_file_status() -> tuple[list[str], list[str]]:
    """Splits allowlisted downloadable files into available and missing lists."""
    allowed = _get_allowed_download_files()
    available = [name for name in allowed if os.path.exists(os.path.join(FILE_DIR, name))]
    missing = [name for name in allowed if name not in available]
    return available, missing


def _load_refresh_time() -> dict[str, Any] | None:
    """Reads ``refresh_time.json`` from ``FILE_DIR`` if present."""
    time_file = os.path.join(FILE_DIR, "refresh_time.json")
    if not os.path.exists(time_file):
        return None
    try:
        with open(time_file, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


@app.get("/", response_class=HTMLResponse)
def dashboard(request: Request) -> HTMLResponse:
    """Renders the Jinja2 web dashboard for running Svamitva report workflows."""
    patwari_mod = _load_src_module("sort_patwriweise", "5.sort_patwriweise.py")
    available_files, missing_files = _get_download_file_status()
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context={
            "tehsils": list(patwari_mod.TEHSIL_LIST),
            "available_files": available_files,
            "missing_files": missing_files,
            "refresh_time": _load_refresh_time(),
            "has_env_tg_phone": bool((os.getenv("PHONE_NUMBER") or "").strip()),
        },
    )


@app.get("/api/info")
def api_info() -> dict[str, Any]:
    """Health check and API endpoint overview."""
    return {
        "service": "Svamitva Report Automation API",
        "endpoints": {
            "ui_dashboard": "GET /",
            "api_info": "GET /api/info",
            "download_reports": "POST /download-reports",
            "organize_reports": "POST /organize-reports",
            "copy_to_master": "POST /copy-to-master",
            "run_pipeline": "POST /run-pipeline",
            "download_tehsil_reports": "POST /download-tehsil-reports",
            "patwari_pivots": "POST /patwari-pivots",
            "run_tehsil_pipeline": "POST /run-tehsil-pipeline",
            "pdf_district_report": "POST /pdf/district-report",
            "pdf_tehsil_report": "POST /pdf/tehsil-report",
            "pdf_patwari_pivots": "POST /pdf/patwari-pivots",
            "pdf_all": "POST /pdf/all",
            "barela_download": "POST /barela/download",
            "barela_report": "POST /barela/report",
            "barela_run_pipeline": "POST /barela/run-pipeline",
            "list_download_files": "GET /files/list",
            "download_all_reports": "GET /files/download",
            "download_report_file": "GET /files/download/{filename}",
            "telegram_status": "GET /telegram/status",
            "telegram_send_code": "POST /telegram/send-code",
            "telegram_verify_code": "POST /telegram/verify-code",
            "telegram_logout": "POST /telegram/logout",
            "send_telegram": "POST /send-telegram",
        },
    }


@app.post("/download-reports")
def download_reports(
    headless: bool = Query(
        default=True,
        description="Run Playwright Chromium in headless mode.",
    ),
) -> dict[str, Any]:
    """Downloads district and block-level Svamitva Excel reports."""
    return _run_safely(lambda: _execute_download(headless=headless))


@app.post("/organize-reports")
def organize_reports() -> dict[str, Any]:
    """Processes and compares current and previous district and block Excel reports."""
    return _run_safely(_execute_organize)


@app.post("/copy-to-master")
def copy_to_master() -> dict[str, Any]:
    """Copies processed district and block report data into the master workbooks."""
    return _run_safely(_execute_copy_to_master)


@app.post("/run-pipeline")
def run_pipeline(
    headless: bool = Query(
        default=True,
        description="Run Playwright Chromium in headless mode.",
    ),
) -> dict[str, Any]:
    """Runs download, organize/compare, and copy-to-master steps sequentially."""
    def _pipeline() -> dict[str, Any]:
        step1 = _execute_download(headless=headless)
        step2 = _execute_organize()
        step3 = _execute_copy_to_master()
        return {
            "status": "success",
            "download": step1,
            "organize": step2,
            "copy_to_master": step3,
        }

    return _run_safely(_pipeline)


@app.post("/download-tehsil-reports")
def download_tehsil_reports(
    tehsils: list[str] | None = Query(
        default=None,
        description="Optional list of Hindi tehsil names; defaults to all Jabalpur tehsils.",
    ),
    headless: bool = Query(
        default=True,
        description="Run Playwright Chromium in headless mode.",
    ),
) -> dict[str, Any]:
    """Downloads tehsil-wise Svamitva Excel reports for Jabalpur district."""
    return _run_safely(lambda: _execute_download_tehsils(tehsils=tehsils, headless=headless))


@app.post("/patwari-pivots")
def patwari_pivots(
    tehsils: list[str] | None = Query(
        default=None,
        description="Optional list of Hindi tehsil names; defaults to all Jabalpur tehsils.",
    ),
    ascending: bool = Query(
        default=True,
        description="Sort Completion % ascending (lowest first) when True, descending when False.",
    ),
    no_patawari: int = Query(
        default=15,
        ge=1,
        description="Maximum number of Patwari rows to retain per tehsil.",
    ),
    update_bottom_patwari: bool = Query(
        default=True,
        description="Copy merged summary into bottom_patwari.xlsx (removes intermediate all_patwari_tehsilwise.xlsx).",
    ),
) -> dict[str, Any]:
    """Creates Patwari-wise pivot tables per tehsil and exports the combined summary."""
    return _run_safely(
        lambda: _execute_patwari_pivots(
            tehsils=tehsils,
            ascending=ascending,
            no_patawari=no_patawari,
            update_bottom_patwari=update_bottom_patwari,
        )
    )


@app.post("/run-tehsil-pipeline")
def run_tehsil_pipeline(
    tehsils: list[str] | None = Query(
        default=None,
        description="Optional list of Hindi tehsil names; defaults to all Jabalpur tehsils.",
    ),
    headless: bool = Query(
        default=True,
        description="Run Playwright Chromium in headless mode.",
    ),
    ascending: bool = Query(
        default=True,
        description="Sort Completion % ascending (lowest first) when True, descending when False.",
    ),
    no_patawari: int = Query(
        default=15,
        ge=1,
        description="Maximum number of Patwari rows to retain per tehsil.",
    ),
    update_bottom_patwari: bool = Query(
        default=True,
        description="Copy merged summary into bottom_patwari.xlsx (removes intermediate all_patwari_tehsilwise.xlsx).",
    ),
) -> dict[str, Any]:
    """Downloads all tehsil Excel reports and generates Patwari-wise pivot tables."""
    def _pipeline() -> dict[str, Any]:
        step1 = _execute_download_tehsils(tehsils=tehsils, headless=headless)
        step2 = _execute_patwari_pivots(
            tehsils=tehsils,
            ascending=ascending,
            no_patawari=no_patawari,
            update_bottom_patwari=update_bottom_patwari,
        )
        return {
            "status": "success" if step1["status"] == "success" else "partial_success",
            "download_tehsils": step1,
            "patwari_pivots": step2,
        }

    return _run_safely(_pipeline)


def _run_pdf_step(action: Callable[[Any, Any], dict[str, Any]]) -> dict[str, Any]:
    """Loads the PDF converter module and runs ``action(page, pdf_mod)`` safely."""
    def _step() -> dict[str, Any]:
        pdf_mod = _load_src_module("pdf_file_convert", "6.PDF_FILE_COVERT.py")
        return _run_with_playwright_page(lambda page: action(page, pdf_mod))

    return _run_safely(_step)


@app.post("/pdf/district-report")
def pdf_district_report() -> dict[str, Any]:
    """Converts 'District Report' sheet from Svamitva_Registry_District.xlsx into an A4 portrait PDF."""
    return _run_pdf_step(_execute_district_pdf)


@app.post("/pdf/tehsil-report")
def pdf_tehsil_report() -> dict[str, Any]:
    """Converts 'tehsil_report' sheet from svamitva_registry_tehsilwise.xlsx into an A4 landscape PDF."""
    return _run_pdf_step(_execute_tehsil_pdf)


@app.post("/pdf/patwari-pivots")
def pdf_patwari_pivots(
    tehsils: list[str] | None = Query(
        default=None,
        description="Optional list of Hindi tehsil names; defaults to all Jabalpur tehsils.",
    ),
) -> dict[str, Any]:
    """Converts Tehsil Patwari Pivot sheets into individual PDF files."""
    return _run_pdf_step(lambda page, pdf_mod: _execute_patwari_pdfs(page, pdf_mod, tehsils=tehsils))


@app.post("/pdf/all")
def pdf_all(
    tehsils: list[str] | None = Query(
        default=None,
        description="Optional list of Hindi tehsil names for Patwari pivot PDFs.",
    ),
) -> dict[str, Any]:
    """Generates District Report PDF, Tehsil Report PDF, and Tehsil Patwari Pivot PDFs in one session."""
    def _all(page: Any, pdf_mod: Any) -> dict[str, Any]:
        district_res = _execute_district_pdf(page, pdf_mod)
        tehsil_res = _execute_tehsil_pdf(page, pdf_mod)
        patwari_res = _execute_patwari_pdfs(page, pdf_mod, tehsils=tehsils)
        return {
            "status": "success" if patwari_res["status"] == "success" else "partial_success",
            "district_report": district_res,
            "tehsil_report": tehsil_res,
            "patwari_pivots": patwari_res,
        }

    return _run_pdf_step(_all)


@app.post("/barela/download")
def barela_download(
    headless: bool = Query(
        default=True,
        description="Run Playwright Chromium in headless mode.",
    ),
) -> dict[str, Any]:
    """Opens the MPIGR Svamitva dashboard, navigates to Jabalpur, and downloads the Barela Excel report."""
    return _run_safely(lambda: _execute_barela_download(headless=headless))


@app.post("/barela/report")
def barela_report() -> dict[str, Any]:
    """Builds and saves the Patwari- and village-wise Barela progress report to final_barela.xlsx."""
    return _run_safely(_execute_barela_report)


@app.post("/barela/run-pipeline")
def barela_run_pipeline(
    headless: bool = Query(
        default=True,
        description="Run Playwright Chromium in headless mode.",
    ),
) -> dict[str, Any]:
    """Downloads the Barela Excel report and builds the Patwari- and village-wise Barela progress report."""
    def _pipeline() -> dict[str, Any]:
        step1 = _execute_barela_download(headless=headless)
        step2 = _execute_barela_report()
        return {
            "status": "success",
            "download_barela": step1,
            "barela_report": step2,
        }

    return _run_safely(_pipeline)


@app.get("/files/list")
def list_download_files() -> dict[str, Any]:
    """Lists available and missing downloadable report Excel and PDF files."""
    def _list() -> dict[str, Any]:
        available, missing = _get_download_file_status()
        return {
            "status": "success",
            "available": available,
            "missing": missing,
        }

    return _run_safely(_list)


@app.get("/files/download")
def download_all_reports() -> StreamingResponse:
    """Downloads the report PDFs, master Excel workbooks, and tehsil Patwari PDFs as a ZIP archive."""
    def _build_zip() -> StreamingResponse:
        allowed = _get_allowed_download_files()
        existing = [
            (name, os.path.join(FILE_DIR, name))
            for name in allowed
            if os.path.exists(os.path.join(FILE_DIR, name))
        ]
        if not existing:
            raise HTTPException(
                status_code=404,
                detail=f"None of the downloadable report files were found in '{FILE_DIR}'.",
            )

        buffer = BytesIO()
        with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
            for name, path in existing:
                zf.write(path, arcname=name)
        buffer.seek(0)

        return StreamingResponse(
            buffer,
            media_type="application/zip",
            headers={"Content-Disposition": 'attachment; filename="svamitva_reports.zip"'},
        )

    return _run_safely(_build_zip)


@app.get("/files/download/{filename}")
def download_report_file(filename: str) -> FileResponse:
    """Downloads a single allowlisted report PDF or Excel file."""
    def _get_file() -> FileResponse:
        allowed = set(_get_allowed_download_files())
        if filename not in allowed:
            raise HTTPException(
                status_code=404,
                detail=f"File '{filename}' is not in the downloadable report allowlist.",
            )
        file_path = os.path.join(FILE_DIR, filename)
        if not os.path.exists(file_path):
            raise HTTPException(status_code=404, detail=f"File not found: {file_path}")
        return FileResponse(path=file_path, filename=filename)

    return _run_safely(_get_file)


async def _with_telegram_client(
    action: Callable[[TelegramClient, str], Awaitable[Any]],
) -> Any:
    """Acquires ``TELEGRAM_LOCK``, connects Telethon, and executes ``action(client, default_phone)``."""
    api_id, api_hash, default_phone = _get_telegram_credentials()
    async with TELEGRAM_LOCK:
        client = _create_telegram_client(api_id, api_hash)
        await client.connect()
        try:
            return await action(client, default_phone)
        finally:
            await client.disconnect()


@app.get("/telegram/status")
async def telegram_status() -> dict[str, Any]:
    """Checks whether the Telegram session is already authenticated for sending reports."""
    async def _status(client: TelegramClient, default_phone: str) -> dict[str, Any]:
        authorized = await client.is_user_authorized()
        user = _format_telegram_user(await client.get_me()) if authorized else None
        return {
            "status": "success",
            "authorized": authorized,
            "has_default_phone": bool(default_phone),
            "pending_verification": bool(_telegram_auth_state.get("phone_code_hash")),
            "needs_password": bool(_telegram_auth_state.get("needs_password")),
            "pending_phone": _telegram_auth_state.get("phone"),
            "user": user,
        }

    return await _run_safely_async(lambda: _with_telegram_client(_status))


@app.post("/telegram/send-code")
async def telegram_send_code(
    payload: TelegramSendCodeRequest | None = Body(default=None),
    phone: str | None = Query(
        default=None,
        description="Telegram login phone number (optional if PHONE_NUMBER env var is set).",
    ),
) -> dict[str, Any]:
    """Requests a first-time Telegram authentication OTP code for cloud/headless login."""
    raw_phone = (payload.phone if payload and payload.phone is not None else phone) or ""

    async def _send_code(client: TelegramClient, default_phone: str) -> dict[str, Any]:
        if await client.is_user_authorized():
            _reset_telegram_auth_state()
            return {
                "status": "already_authorized",
                "authorized": True,
                "message": "Telegram session is already authenticated.",
                "user": _format_telegram_user(await client.get_me()),
            }

        target_raw = raw_phone.strip() or default_phone
        if not target_raw:
            raise HTTPException(
                status_code=400,
                detail="Enter your Telegram login phone number or configure PHONE_NUMBER in .env.",
            )
        target_phone = _normalize_phone(target_raw)

        try:
            sent = await client.send_code_request(target_phone)
        except FloodWaitError as exc:
            raise HTTPException(
                status_code=429,
                detail=f"Telegram rate limit reached. Please wait {exc.seconds} seconds.",
            ) from exc

        _telegram_auth_state["phone"] = target_phone
        _telegram_auth_state["phone_code_hash"] = sent.phone_code_hash
        _telegram_auth_state["needs_password"] = False
        return {
            "status": "code_sent",
            "authorized": False,
            "message": f"Authentication code sent to {target_phone}. Enter the code and verify.",
            "phone": target_phone,
        }

    return await _run_safely_async(lambda: _with_telegram_client(_send_code))


@app.post("/telegram/verify-code")
async def telegram_verify_code(
    payload: TelegramVerifyCodeRequest | None = Body(default=None),
    code: str | None = Query(
        default=None,
        description="Telegram OTP authentication code received on your Telegram app/SMS.",
    ),
    phone: str | None = Query(
        default=None,
        description="Telegram login phone number used when requesting the OTP.",
    ),
    password: str | None = Query(
        default=None,
        description="Optional Telegram 2-step verification password.",
    ),
) -> dict[str, Any]:
    """Verifies the first-time Telegram authentication code and saves the session."""
    auth_code = (payload.code if payload and payload.code else code) or ""
    raw_phone = (payload.phone if payload and payload.phone is not None else phone) or ""
    auth_password = payload.password if payload and payload.password is not None else password

    async def _verify(client: TelegramClient, default_phone: str) -> dict[str, Any]:
        if await client.is_user_authorized():
            _reset_telegram_auth_state()
            return {
                "status": "success",
                "authorized": True,
                "message": "Telegram session is already authenticated.",
                "user": _format_telegram_user(await client.get_me()),
            }

        target_raw = (
            raw_phone.strip()
            or _telegram_auth_state.get("phone")
            or default_phone
        )
        if not target_raw:
            raise HTTPException(
                status_code=400,
                detail="Phone number is missing. Request an auth code first.",
            )
        target_phone = _normalize_phone(target_raw)
        user = await _complete_telegram_sign_in(
            client,
            phone=target_phone,
            code=auth_code,
            password=auth_password,
        )
        return {
            "status": "success",
            "authorized": True,
            "message": "Telegram authenticated successfully. Session saved.",
            "user": _format_telegram_user(user),
        }

    return await _run_safely_async(lambda: _with_telegram_client(_verify))


@app.post("/telegram/logout")
async def telegram_logout() -> dict[str, Any]:
    """Logs out and clears the saved Telegram session file."""
    async def _logout(client: TelegramClient, _default_phone: str) -> dict[str, Any]:
        if await client.is_user_authorized():
            await client.log_out()
        _reset_telegram_auth_state()
        return {
            "status": "success",
            "authorized": False,
            "message": "Telegram session logged out and cleared.",
        }

    async def _safe_logout() -> dict[str, Any]:
        res = await _with_telegram_client(_logout)
        for suffix in ("", ".session", ".session-journal"):
            candidate = f"{TELEGRAM_SESSION_PATH}{suffix}"
            if os.path.exists(candidate):
                try:
                    os.remove(candidate)
                except OSError:
                    pass
        return res

    return await _run_safely_async(_safe_logout)


@app.post("/send-telegram")
async def send_telegram(
    payload: TelegramSendRequest | None = Body(default=None),
    recipient: str = Query(
        default="nikhil_claw_bot",
        description="Dynamic Telegram phone number (+91...) or username to send the report files to.",
    ),
    caption: str = Query(
        default="Here is your Excel report.",
        description="Caption sent alongside the report files.",
    ),
    auth_code: str | None = Query(
        default=None,
        description="Optional first-time Telegram OTP code if completing login while sending.",
    ),
    phone: str | None = Query(
        default=None,
        description="Optional login phone number for first-time Telegram authentication.",
    ),
    password: str | None = Query(
        default=None,
        description="Optional Telegram 2FA password.",
    ),
) -> dict[str, Any]:
    """Sends the 7 Svamitva Excel and PDF report files over Telegram to a dynamic recipient."""
    target_recipient = (
        payload.recipient if payload and payload.recipient is not None else recipient
    ).strip()
    target_caption = (
        payload.caption if payload and payload.caption is not None else caption
    ).strip() or "Here is your Excel report."
    otp_code = (payload.auth_code if payload and payload.auth_code is not None else auth_code) or ""
    login_phone = (payload.phone if payload and payload.phone is not None else phone) or ""
    tg_password = payload.password if payload and payload.password is not None else password

    async def _send(client: TelegramClient, default_phone: str) -> dict[str, Any]:
        if not target_recipient:
            raise HTTPException(
                status_code=400,
                detail="Enter a Telegram phone number or username to send the report files.",
            )

        file_map = _ensure_files_exist(TELEGRAM_REPORT_FILES)
        file_paths = [file_map[name] for name in TELEGRAM_REPORT_FILES]

        if not await client.is_user_authorized():
            if otp_code.strip() or (_telegram_auth_state.get("needs_password") and tg_password):
                target_raw = (
                    login_phone.strip()
                    or _telegram_auth_state.get("phone")
                    or default_phone
                )
                if not target_raw:
                    raise HTTPException(
                        status_code=400,
                        detail="Enter your Telegram login phone number and request an auth code first.",
                    )
                await _complete_telegram_sign_in(
                    client,
                    phone=_normalize_phone(target_raw),
                    code=otp_code,
                    password=tg_password,
                )
            else:
                raise HTTPException(
                    status_code=401,
                    detail=(
                        "Telegram is not authenticated yet. Click 'Send Auth Code', enter the "
                        "authentication code, and verify first."
                    ),
                )

        entity = await _resolve_telegram_recipient(client, target_recipient)
        await client.send_file(entity, file_paths, caption=target_caption)

        return {
            "status": "success",
            "message": "Report files sent over Telegram successfully.",
            "recipient": target_recipient,
            "caption": target_caption,
            "files": file_paths,
        }

    return await _run_safely_async(lambda: _with_telegram_client(_send))


if __name__ == "__main__":
    host = os.getenv("HOST", "127.0.0.1")
    port = int(os.getenv("PORT", "8000"))
    reload_enabled = os.getenv("UVICORN_RELOAD", "false").lower() == "true"
    uvicorn.run("app:app", host=host, port=port, reload=reload_enabled)
