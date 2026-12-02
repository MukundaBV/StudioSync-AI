import io
import os
import re
import stat
import shutil
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Tuple, Dict, Any

import pandas as pd
import pypdf
import docx
from pydantic import BaseModel, Field
from dotenv import load_dotenv

import smtplib
import mimetypes
from email.message import EmailMessage

# Load environment variables from .env file
load_dotenv()

# Google Gemini API
try:
    from google import genai
    from google.genai import types
    GENAI_AVAILABLE = True
except ImportError:
    GENAI_AVAILABLE = False

# Google Sheets API
try:
    import gspread
    from google.oauth2.service_account import Credentials
    GSPREAD_AVAILABLE = True
except ImportError:
    GSPREAD_AVAILABLE = False


# ==============================================================================
# CONFIGURATION
# ==============================================================================
BASE_DATA_DIR = Path("data")
OUTPUT_DIR = Path("output")
OUTPUT_EXCEL_PATH = OUTPUT_DIR / "extracted_clients.xlsx"
OUTPUT_FALLBACK_PATH = OUTPUT_DIR / "extracted_clients_latest.xlsx"
LOG_FILE_PATH = OUTPUT_DIR / "activity_log.txt"
SERVICE_ACCOUNT_FILE = Path("credentials.json")

MAX_DATED_FOLDERS = 4
DATE_FORMAT = "%d-%m-%Y"  # e.g., 21-11-2026

# Gemini API Key: Loads from .env, falls back to default key or environment variable
GEMINI_API_KEY = os.getenv(
    "GEMINI_API_KEY","")        
    

# Google Sheets Configuration
ENABLE_GOOGLE_SHEETS = os.getenv("ENABLE_GOOGLE_SHEETS", "true").lower() in ("true", "1", "yes")
GOOGLE_SHEET_NAME = "Client Photoshoot Data"
GOOGLE_SHEET_URL = os.getenv(
    "GOOGLE_SHEET_URL",
    "https://docs.google.com/spreadsheets/d/1gJE9ADMkEjeteORAOxujh8spESl85w5uHG4RXRoe40Y/edit?gid=0#gid=0"
)

# Canonical 12-Column Schema
COLUMNS = [
    "SLNO",
    "FOLDER_NAME",
    "MMO",
    "NEWBORN",
    "DATE OF PHOTOSHOOT",
    "NAME",
    "PHONE_NUM_1",
    "PHONE_NUM_2",
    "EMAIL_ID_1",
    "EMAIL_ID_2",
    "PACKAGE_TAKEN",
    "UNEDITED_SENT_CONFIRMATION",
]


# ==============================================================================
# AUDIT LOGGING
# ==============================================================================
def log_activity(message: str, level: str = "INFO"):
    """Appends a timestamped audit log entry to output/activity_log.txt."""
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%d-%m-%Y %H:%M:%S")
        entry = f"[{timestamp}] [{level.upper()}] {message}\n"
        with open(LOG_FILE_PATH, "a", encoding="utf-8") as f:
            f.write(entry)
        print(f"[LOG {level}] {message}")
    except Exception as e:
        print(f"[Log Error] Could not write to log: {e}")


def get_recent_logs(limit: int = 30) -> List[str]:
    """Retrieves the most recent audit log lines in reverse chronological order."""
    if not LOG_FILE_PATH.exists():
        return []
    try:
        lines = LOG_FILE_PATH.read_text(encoding="utf-8", errors="ignore").splitlines()
        # Return last lines reversed (most recent first)
        return list(reversed(lines[-limit:]))
    except Exception:
        return []


def clear_activity_logs():
    """Clears the activity log file."""
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        LOG_FILE_PATH.write_text("", encoding="utf-8")
        log_activity("Activity log was reset by user.", level="SYSTEM")
    except Exception as e:
        print(f"[Log Error] Could not clear log: {e}")


# ==============================================================================
# 1. DATE-WISE FOLDER ROTATION & MANAGEMENT (Max 4 Days Retention)
# ==============================================================================
def handle_remove_readonly(func, path, exc):
    """Windows/OneDrive readonly permission error handler for rmtree."""
    try:
        os.chmod(path, stat.S_IWRITE)
        func(path)
    except Exception as e:
        print(f"[Cleanup Warning] Readonly unhook failed for {path}: {e}")


def manage_dated_folders() -> Path:
    """
    Enforces the 4-day auto-rotation policy:
    1. Ensures current date directory (data/DD-MM-YYYY) exists.
    2. Identifies all dated folders.
    3. Keeps only the 4 most recent dated folders and automatically deletes
       the oldest folders on Day 5+.
    """
    BASE_DATA_DIR.mkdir(parents=True, exist_ok=True)
    today_str = datetime.now().strftime(DATE_FORMAT)
    today_folder = BASE_DATA_DIR / today_str

    is_new_folder = not today_folder.exists()
    today_folder.mkdir(exist_ok=True)

    if is_new_folder:
        log_activity(f"Active date folder created: data/{today_str}", level="FOLDER")

    dated_folders: List[Tuple[datetime, Path]] = []
    for folder in BASE_DATA_DIR.iterdir():
        if folder.is_dir():
            try:
                folder_date = datetime.strptime(folder.name, DATE_FORMAT)
                dated_folders.append((folder_date, folder))
            except ValueError:
                continue

    dated_folders.sort(key=lambda x: x[0])

    # Enforce retention policy: Max 4 dated folders
    while len(dated_folders) > MAX_DATED_FOLDERS:
        oldest_date, oldest_path = dated_folders.pop(0)
        oldest_name = oldest_path.name
        try:
            shutil.rmtree(oldest_path, onexc=handle_remove_readonly)
            log_activity(
                f"4-day rotation policy: Auto-deleted oldest dated folder data/{oldest_name}",
                level="ROTATION"
            )
        except Exception as e:
            log_activity(
                f"Could not auto-delete data/{oldest_name} (locked by OS): {e}",
                level="WARNING"
            )

    return today_folder


def get_dated_folders_status() -> List[Dict[str, Any]]:
    """Returns metadata about all existing dated folders in data/."""
    BASE_DATA_DIR.mkdir(parents=True, exist_ok=True)
    today_str = datetime.now().strftime(DATE_FORMAT)
    results = []

    for folder in sorted(BASE_DATA_DIR.iterdir()):
        if folder.is_dir():
            try:
                folder_date = datetime.strptime(folder.name, DATE_FORMAT)
                client_subdirs = [f for f in folder.iterdir() if f.is_dir()]
                total_files = sum(len(list(c.glob("*"))) for c in client_subdirs)
                results.append({
                    "name": folder.name,
                    "date": folder_date,
                    "is_today": (folder.name == today_str),
                    "client_count": len(client_subdirs),
                    "file_count": total_files,
                    "path": folder
                })
            except ValueError:
                continue

    results.sort(key=lambda x: x["date"], reverse=True)
    return results


# ==============================================================================
# 2. UNIVERSAL FILE CONTENT READER
# ==============================================================================
def read_file_content(file_path: Path) -> str:
    """
    Extracts text and tabular content from PDF, DOCX, TXT, CSV, and XLSX files.
    """
    ext = file_path.suffix.lower()
    try:
        if ext == ".pdf":
            reader = pypdf.PdfReader(str(file_path))
            pages_text = []
            for i, page in enumerate(reader.pages):
                txt = page.extract_text()
                if txt:
                    pages_text.append(f"--- Page {i+1} ---\n{txt}")
            return "\n".join(pages_text)

        elif ext == ".docx":
            doc = docx.Document(str(file_path))
            paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    row_cells = [cell.text.strip() for cell in row.cells]
                    paragraphs.append(" | ".join(row_cells))
            return "\n".join(paragraphs)

        elif ext in [".txt", ".csv", ".md", ".json"]:
            return file_path.read_text(encoding="utf-8", errors="ignore")

        elif ext in [".xlsx", ".xls"]:
            excel_file = pd.ExcelFile(file_path)
            sheets_text = []
            for sheet_name in excel_file.sheet_names:
                df = pd.read_excel(excel_file, sheet_name=sheet_name)
                sheets_text.append(f"--- Sheet: {sheet_name} ---\n" + df.to_csv(index=False))
            return "\n\n".join(sheets_text)

        else:
            return ""
    except Exception as e:
        print(f"[Reader Warning] Could not parse {file_path.name}: {e}")
        return ""


# ==============================================================================
# 3. FAST LOCAL REGEX PARSER (Zero Latency / Offline Extraction)
# ==============================================================================
def parse_folder_name_locally(raw_folder_name: str, date_folder_name: str) -> dict:
    """
    Fast regex token parser for client folder names.
    Supports studio formats:
      - MMO_Harsha_harsha123@gmail.com_1542369875
      - 302_Ananya_9876543210_ananya@gmail.com_8500
      - MMO Mukunda 7676959175 mukunda.bv01@gmail.com 6500
      - 305 bob 9242282928 bob123@gmail.com 6500
    """
    tokens = [t.strip() for t in re.split(r"[_ \-]+", raw_folder_name) if t.strip()]
    mmo = "null"
    name_parts = []
    phones = []
    emails = []
    package = "null"

    for idx, token in enumerate(tokens):
        # Email detection
        if "@" in token and "." in token:
            emails.append(token)
        # Phone number detection (10 to 12 digits, optional leading +)
        elif re.fullmatch(r"\+?\d{10,12}", token):
            phones.append(token)
        # MMO / Studio ID detection at start of folder name
        elif idx == 0 and (token.upper().startswith("MMO") or token.isdigit()):
            mmo = token
        # Package amount detection (3 to 6 digits, e.g. 5000, 8500, 15000)
        elif token.isdigit() and 500 <= int(token) <= 500000 and len(token) <= 6:
            package = token
        else:
            # Alphabetic words contribute to client name
            if not token.isdigit():
                name_parts.append(token)

    client_name = " ".join(name_parts) if name_parts else "null"

    return {
        "SLNO": "1",
        "FOLDER_NAME": raw_folder_name,
        "MMO": mmo if mmo else "null",
        "NEWBORN": "null",
        "DATE OF PHOTOSHOOT": date_folder_name if date_folder_name else "null",
        "NAME": client_name if client_name else "null",
        "PHONE_NUM_1": phones[0] if len(phones) > 0 else "null",
        "PHONE_NUM_2": phones[1] if len(phones) > 1 else "null",
        "EMAIL_ID_1": emails[0] if len(emails) > 0 else "null",
        "EMAIL_ID_2": emails[1] if len(emails) > 1 else "null",
        "PACKAGE_TAKEN": package if package else "null",
        "UNEDITED_SENT_CONFIRMATION": "null",
    }


def parse_document_text_heuristically(text: str) -> dict:
    """
    Extracts key photoshoot details from attached document text heuristically
    when running offline without Gemini API.
    """
    data = {}
    
    # Newborn / Baby name extraction
    newborn_match = re.search(
        r"(?:baby(?:\s*name)?|newborn(?:\s*name)?|child(?:\s*name)?)\s*[:=\-]\s*([A-Za-z\s]+)",
        text,
        re.IGNORECASE
    )
    if newborn_match:
        val = newborn_match.group(1).split("\n")[0].strip()
        if val and len(val) < 40:
            data["NEWBORN"] = val

    # Shoot Date extraction
    date_match = re.search(
        r"(?:photoshoot\s*date|session\s*date|shoot\s*date|booking\s*date|date)\s*[:=\-]\s*(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4})",
        text,
        re.IGNORECASE
    )
    if date_match:
        data["DATE OF PHOTOSHOOT"] = date_match.group(1).replace("/", "-").replace(".", "-")

    # Package extraction
    pkg_match = re.search(
        r"(?:package(?:\s*amount|\s*price|\s*taken)?|total\s*(?:fee|price|amount))\s*[:=\-]?\s*(?:₹|INR|Rs\.?)?\s*(\d{4,6})",
        text,
        re.IGNORECASE
    )
    if pkg_match:
        data["PACKAGE_TAKEN"] = pkg_match.group(1)

    # Unedited confirmation extraction
    conf_match = re.search(
        r"(?:unedited(?:\s*photos)?\s*sent|raw\s*photos?\s*(?:sent|delivered)|unedited\s*confirmation)\s*[:=\-]\s*(Yes|No|Pending)",
        text,
        re.IGNORECASE
    )
    if conf_match:
        data["UNEDITED_SENT_CONFIRMATION"] = conf_match.group(1).capitalize()

    # Alternate phone / email
    all_phones = re.findall(r"\b(?:\+91[- ]?)?[6-9]\d{9}\b", text)
    if len(all_phones) > 1:
        data["PHONE_NUM_2"] = all_phones[1]

    all_emails = re.findall(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b", text)
    if len(all_emails) > 1:
        data["EMAIL_ID_2"] = all_emails[1]

    return data


# ==============================================================================
# 4. GEMINI AI + PYDANTIC STRUCTURED EXTRACTION ENGINE
# ==============================================================================
class ClientRecord(BaseModel):
    SLNO: Optional[str] = Field("1", description="Serial number of the photoshoot record")
    MMO: Optional[str] = Field(None, description="Studio MMO or reference ID, e.g. 'MMO', '302'")
    NEWBORN: Optional[str] = Field(None, description="Baby name or 'Yes'/'No' if newborn shoot")
    DATE_OF_PHOTOSHOOT: Optional[str] = Field(None, description="Date of the photoshoot in DD-MM-YYYY format")
    NAME: Optional[str] = Field(None, description="Primary client or parent full name")
    PHONE_NUM_1: Optional[str] = Field(None, description="Primary contact 10-digit phone number")
    PHONE_NUM_2: Optional[str] = Field(None, description="Secondary or spouse phone number")
    EMAIL_ID_1: Optional[str] = Field(None, description="Primary email address")
    EMAIL_ID_2: Optional[str] = Field(None, description="Secondary email address")
    PACKAGE_TAKEN: Optional[str] = Field(None, description="Package fee or price amount in numbers, e.g. 8500")
    UNEDITED_SENT_CONFIRMATION: Optional[str] = Field(None, description="Status of unedited raw photos: 'Yes', 'No', or 'Pending'")


class ExtractionResult(BaseModel):
    records: List[ClientRecord]


def extract_client_folder_data(
    raw_folder_name: str,
    date_folder_name: str,
    files_text: str = "",
) -> List[dict]:
    """
    Hybrid extraction engine:
    1. If no documents are attached: immediately returns fast local regex parser result.
    2. If documents are attached: attempts structured extraction with Gemini AI:
       - Tries gemini-3.8-flash
       - Falls back to gemini-2.5-flash-lite
       - Falls back to local regex + heuristic text parser if API fails or is offline.
    """
    # Fast path: If folder has no files inside, parse the folder name immediately offline
    if not files_text.strip():
        return [parse_folder_name_locally(raw_folder_name, date_folder_name)]

    # If Gemini SDK or API key is not configured, use local + heuristic parser
    if not GENAI_AVAILABLE or not GEMINI_API_KEY:
        print("[AI Notice] Running local heuristic parser (GenAI not configured).")
        base = parse_folder_name_locally(raw_folder_name, date_folder_name)
        heuristics = parse_document_text_heuristically(files_text)
        for k, v in heuristics.items():
            if v and (base.get(k) == "null" or not base.get(k)):
                base[k] = v
        return [base]

    prompt = f"""
    You are an automated photoshoot data extraction engine for a professional photography studio.
    Extract structured photoshoot booking records matching the target schema from the folder name
    and the attached documents (PDF, DOCX, TXT, CSV, XLSX).

    Folder Name: "{raw_folder_name}"
    Default Photoshoot Date: "{date_folder_name}"

    Attached Document Contents:
    {files_text[:12000]}

    Extraction Guidelines:
    - Return exact extracted values. If a field is not present or unknown, leave it null/empty.
    - If multiple clients/sessions are described, extract each as a separate record.
    - DATE_OF_PHOTOSHOOT: DD-MM-YYYY format (use Default Photoshoot Date if unspecified in text).
    - PACKAGE_TAKEN: Numeric amount only (e.g. 8500).
    - UNEDITED_SENT_CONFIRMATION: 'Yes', 'No', or 'Pending'.
    """

    client = None
    try:
        client = genai.Client(
            api_key=GEMINI_API_KEY,
            http_options=types.HttpOptions(timeout=12000),  # 12s timeout
        )
    except Exception as e:
        print(f"[AI Error] Could not initialize Gemini client: {e}")

    if client:
        # Cascade fallback: gemini-3.8-flash -> gemini-2.5-flash-lite
        for model_name in ["gemini-3.8-flash", "gemini-2.5-flash-lite"]:
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=ExtractionResult,
                        temperature=0.1,
                    ),
                )
                parsed = ExtractionResult.model_validate_json(response.text)
                if parsed.records:
                    rows = []
                    for idx, rec in enumerate(parsed.records, start=1):
                        row = {
                            "SLNO": str(idx),
                            "FOLDER_NAME": raw_folder_name,
                            "MMO": rec.MMO or "null",
                            "NEWBORN": rec.NEWBORN or "null",
                            "DATE OF PHOTOSHOOT": rec.DATE_OF_PHOTOSHOOT or date_folder_name,
                            "NAME": rec.NAME or "null",
                            "PHONE_NUM_1": rec.PHONE_NUM_1 or "null",
                            "PHONE_NUM_2": rec.PHONE_NUM_2 or "null",
                            "EMAIL_ID_1": rec.EMAIL_ID_1 or "null",
                            "EMAIL_ID_2": rec.EMAIL_ID_2 or "null",
                            "PACKAGE_TAKEN": str(rec.PACKAGE_TAKEN) if rec.PACKAGE_TAKEN else "null",
                            "UNEDITED_SENT_CONFIRMATION": rec.UNEDITED_SENT_CONFIRMATION or "null",
                        }
                        # If AI missed folder name tokens, blend them in
                        local_seed = parse_folder_name_locally(raw_folder_name, date_folder_name)
                        for col in ["MMO", "PHONE_NUM_1", "EMAIL_ID_1", "PACKAGE_TAKEN"]:
                            if row[col] == "null" and local_seed.get(col) != "null":
                                row[col] = local_seed[col]
                        rows.append(row)
                    print(f"[AI Success] Extracted {len(rows)} record(s) with {model_name}")
                    return rows
            except Exception as e:
                print(f"[AI Fallback] Model '{model_name}' failed ({e}). Trying next fallback...")

    # Final Offline Fallback: Local Regex + Heuristic Document Parser
    print(f"[Fallback] Using local regex + heuristic parser for '{raw_folder_name}'")
    base = parse_folder_name_locally(raw_folder_name, date_folder_name)
    heuristics = parse_document_text_heuristically(files_text)
    for k, v in heuristics.items():
        if v and (base.get(k) == "null" or not base.get(k)):
            base[k] = v
    return [base]


# ==============================================================================
# 5. DATA NORMALIZATION & EXCEL STORAGE
# ==============================================================================
def normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """
    Standardizes empty/missing fields explicitly to 'null',
    enforces column order, and cleans data.
    """
    # Harmonize legacy column variants if any
    rename_map = {
        "EMAIL_ADD_1": "EMAIL_ID_1",
        "EMAIL_ADD_2": "EMAIL_ID_2",
        "DATE_OF_PHOTOSHOOT": "DATE OF PHOTOSHOOT"
    }
    for old_col, new_col in rename_map.items():
        if old_col in df.columns:
            if new_col not in df.columns:
                df[new_col] = df[old_col]
            else:
                df[new_col] = df[new_col].replace("", pd.NA).fillna(df[old_col])
            df = df.drop(columns=[old_col])

    # Reindex strictly to canonical 12 columns
    df = df.reindex(columns=COLUMNS, fill_value="null")

    # Clean whitespace and convert empty/nan to "null"
    for col in COLUMNS:
        df[col] = df[col].astype(str).str.strip()
        df[col] = df[col].replace(["", "None", "nan", "NaN", "NULL", "<NA>"], "null")
        df[col] = df[col].fillna("null")

    return df


def get_client_dataframe() -> pd.DataFrame:
    """
    Loads the latest client photoshoot dataframe from disk.
    Tries primary Excel, falls back to latest backup copy.
    """
    for path in [OUTPUT_FALLBACK_PATH, OUTPUT_EXCEL_PATH]:
        if path.exists():
            try:
                df = pd.read_excel(path, dtype=str, keep_default_na=False)
                return normalize_dataframe(df)
            except Exception as e:
                print(f"[Read Notice] Could not read {path.name}: {e}")

    return pd.DataFrame(columns=COLUMNS)


def export_dataframe_to_excel_bytes(df: pd.DataFrame) -> bytes:
    """Exports a dataframe to an in-memory Excel (.xlsx) byte buffer for direct browser download."""
    buf = io.BytesIO()
    clean_df = normalize_dataframe(df)
    clean_df.to_excel(buf, index=False, na_rep="null")
    buf.seek(0)
    return buf.getvalue()


def save_to_excel(records: List[dict]) -> pd.DataFrame:
    """
    Appends/updates records, removes duplicates based on (FOLDER_NAME, DATE OF PHOTOSHOOT),
    re-numbers SLNO cleanly (1, 2, 3...), and saves to output/extracted_clients.xlsx.
    Resilient to Windows Excel file-locking by writing to backup if primary is open.
    """
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    existing_df = get_client_dataframe()

    if records:
        new_df = pd.DataFrame(records, columns=COLUMNS)
        combined_df = pd.concat([existing_df, new_df], ignore_index=True) if not existing_df.empty else new_df
    else:
        combined_df = existing_df

    combined_df = normalize_dataframe(combined_df)

    # Remove duplicates: keeps latest version of folder for that date
    if not combined_df.empty:
        combined_df = combined_df.drop_duplicates(
            subset=["FOLDER_NAME", "DATE OF PHOTOSHOOT"],
            keep="last"
        ).reset_index(drop=True)

        # Re-number SLNO sequentially (1, 2, 3...)
        combined_df["SLNO"] = [str(i) for i in range(1, len(combined_df) + 1)]

    # Attempt saving to primary Excel path first, fallback to latest copy if locked
    saved_successfully = False
    for target_path in [OUTPUT_EXCEL_PATH, OUTPUT_FALLBACK_PATH]:
        try:
            combined_df.to_excel(target_path, index=False, na_rep="null")
            log_activity(
                f"Saved {len(combined_df)} deduplicated client record(s) to {target_path.name}",
                level="EXCEL"
            )
            saved_successfully = True
            break
        except PermissionError:
            log_activity(
                f"Notice: '{target_path.name}' is currently locked by Excel. Writing to backup...",
                level="WARNING"
            )

    if not saved_successfully:
        # Always write fallback copy
        try:
            combined_df.to_excel(OUTPUT_FALLBACK_PATH, index=False, na_rep="null")
        except Exception as e:
            print(f"[Critical] Could not save Excel backup: {e}")

    return combined_df


# ==============================================================================
# 6. GOOGLE SHEETS CLOUD SYNCHRONIZATION
# ==============================================================================
def get_google_credentials():
    """Loads Google Service Account credentials from local JSON or Streamlit Secrets."""
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    if SERVICE_ACCOUNT_FILE.exists():
        return Credentials.from_service_account_file(str(SERVICE_ACCOUNT_FILE), scopes=scopes)
    try:
        import streamlit as st
        if "gcp_service_account" in st.secrets:
            return Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=scopes)
    except Exception:
        pass
    return None


def check_google_sheets_connection() -> Dict[str, Any]:
    """
    Tests whether Google Sheets integration is enabled, configured,
    and currently reachable over the network.
    """
    creds = get_google_credentials()
    status = {
        "enabled": ENABLE_GOOGLE_SHEETS,
        "active": False,
        "credentials_exist": creds is not None,
        "url": GOOGLE_SHEET_URL,
        "message": "Google Sheets is disabled in configuration."
    }

    if not ENABLE_GOOGLE_SHEETS:
        return status

    if not creds:
        status["message"] = f"Missing credentials: '{SERVICE_ACCOUNT_FILE.name}' or Streamlit Secrets."
        return status

    if not GSPREAD_AVAILABLE:
        status["message"] = "gspread library is not installed."
        return status

    try:
        gc = gspread.authorize(creds)
        sheet = gc.open_by_url(GOOGLE_SHEET_URL).sheet1
        title = sheet.title
        status["active"] = True
        status["message"] = f"Connected successfully to sheet '{title}'."
    except Exception as e:
        status["active"] = False
        status["message"] = f"Cloud connection offline: {type(e).__name__} ({e})"

    return status


def sync_to_google_sheets(df_or_records: Any, overwrite: bool = True) -> Tuple[bool, str]:
    """
    Synchronizes records cleanly to the live Google Sheet without duplicate entries.
    Overwrites the sheet with the deduplicated dataset.
    """
    if not ENABLE_GOOGLE_SHEETS:
        return False, "Google Sheets sync is disabled."

    creds = get_google_credentials()
    if not creds:
        return False, f"Credentials '{SERVICE_ACCOUNT_FILE}' or Streamlit Secrets not found."

    if not GSPREAD_AVAILABLE:
        return False, "gspread library not available."

    try:
        if isinstance(df_or_records, list):
            df = pd.DataFrame(df_or_records)
        else:
            df = df_or_records.copy()

        df = normalize_dataframe(df)

        gc = gspread.authorize(creds)
        sheet = gc.open_by_url(GOOGLE_SHEET_URL).sheet1

        # Prepare header and data rows
        rows_to_upload = [COLUMNS]
        for _, row in df.iterrows():
            rows_to_upload.append([str(row[c]) for c in COLUMNS])

        # Overwrite cleanly to eliminate duplicates
        sheet.clear()
        sheet.update(range_name="A1", values=rows_to_upload)

        msg = f"Synced {len(df)} records cleanly to Google Sheet without duplicates."
        log_activity(msg, level="CLOUD_SYNC")
        return True, msg

    except Exception as e:
        err_msg = f"Google Sheets sync failed: {type(e).__name__} ({e})"
        log_activity(err_msg, level="WARNING")
        return False, err_msg

# ==============================================================================
# 7. INLINE TABLE EDIT UPDATE & MANUAL DATABASE MODIFICATION
# ==============================================================================
def update_from_dataframe(edited_df: pd.DataFrame) -> Tuple[bool, str]:
    """
    Handles user edits from the interactive web table:
    1. Re-normalizes empty cells to 'null'.
    2. Re-numbers SLNO sequentially (1, 2, 3...).
    3. Saves to output/extracted_clients.xlsx (or backup).
    4. Overwrites Google Sheet cleanly.
    5. Appends an audit log entry.
    """
    try:
        normalized_df = normalize_dataframe(edited_df)
        normalized_df["SLNO"] = [str(i) for i in range(1, len(normalized_df) + 1)]

        # Save to local Excel (or fallback if locked)
        save_to_excel(normalized_df.to_dict(orient="records"))

        # Sync to cloud Google Sheet
        cloud_ok, cloud_msg = sync_to_google_sheets(normalized_df, overwrite=True)

        log_activity(
            f"Manual table edit saved ({len(normalized_df)} records). Cloud status: {cloud_msg}",
            level="TABLE_EDIT"
        )
        return True, f"Saved {len(normalized_df)} record(s) to Excel. Cloud: {cloud_msg}"
    except Exception as e:
        err = f"Failed to save table edits: {e}"
        log_activity(err, level="ERROR")
        return False, err


# ==============================================================================
# 8. MAIN EXTRACTION PIPELINE
# ==============================================================================
def run_pipeline(target_date_folder: Optional[Path] = None) -> Tuple[int, List[dict]]:
    """
    Scans the dated folder for client folders and documents,
    runs the hybrid extraction engine, deduplicates, and synchronizes to Excel & Cloud.
    """
    log_activity("Pipeline run started.", level="PIPELINE")
    active_folder = target_date_folder or manage_dated_folders()

    client_folders = [f for f in active_folder.iterdir() if f.is_dir()]
    if not client_folders:
        msg = f"No client folders found inside '{active_folder.name}'."
        log_activity(msg, level="PIPELINE")
        return 0, []

    all_extracted = []
    for client_dir in sorted(client_folders):
        files = [f for f in client_dir.iterdir() if f.is_file()]
        log_activity(
            f"Ingesting folder '{client_dir.name}' with {len(files)} file(s)...",
            level="INGEST"
        )

        combined_chunks = []
        for file_path in files:
            text = read_file_content(file_path)
            if text.strip():
                combined_chunks.append(f"--- Document: {file_path.name} ---\n{text}")

        full_client_text = "\n\n".join(combined_chunks)
        records = extract_client_folder_data(
            raw_folder_name=client_dir.name,
            date_folder_name=active_folder.name,
            files_text=full_client_text,
        )
        all_extracted.extend(records)

    # Save to Excel & Sync to Google Sheets
    final_df = save_to_excel(all_extracted)
    sync_to_google_sheets(final_df, overwrite=True)

    log_activity(
        f"Pipeline completed successfully: {len(all_extracted)} record(s) extracted from {active_folder.name}.",
        level="SUCCESS"
    )
    return len(all_extracted), all_extracted


# ==============================================================================
# 9. SAMPLE CLIENT PACK GENERATOR (For instant testing & demo verification)
# ==============================================================================
def create_sample_client_pack(target_folder: Optional[Path] = None):
    """
    Creates realistic sample client folders and documents (PDF, DOCX, XLSX, TXT)
    for newborn, maternity, and baby milestone shoots.
    """
    folder = target_folder or manage_dated_folders()
    
    samples = [
        {
            "name": "MMO_Harsha_harsha123@gmail.com_1542369875",
            "files": {
                "Shoot_Summary.txt": "Client: Harsha\nPhone: 1542369875\nEmail: harshababukn@gmail.com\nShoot Type: Newborn Baby Boy\nBaby Name: Aarav\nPackage Amount: ₹9500\nPhotoshoot Date: 21-11-2026\nUnedited Photos Sent: Yes"
            }
        },
        {
            "name": "302_Ananya_9876543210_ananya@gmail.com_8500",
            "files": {
                "Client_Questionnaire.txt": "Mother: Ananya Sharma\nContact 1: 9876543210\nContact 2: 9876543211\nEmail 1: ananya@gmail.com\nEmail 2: sharma.ananya@work.com\nBaby Name: Diya (3 weeks old)\nSelected Package: 8500 (Deluxe Newborn)\nUnedited Confirmation: Pending"
            }
        },
        {
            "name": "305_Rahul_9845123456_rahul.sharma@outlook.com_12500",
            "files": {
                "Booking_Details.txt": "Client: Rahul Sharma\nPhone: 9845123456\nEmail: rahul.sharma@outlook.com\nPhotoshoot Type: Maternity & Newborn Combo\nBaby Name: Advik\nPackage Taken: 12500\nUnedited Raw Sent: No"
            }
        },
        {
            "name": "MMO_Priya_priya.verma@yahoo.com_9123456789_15000",
            "files": {
                "Studio_Invoice.txt": "Studio MMO Reference: MMO_Priya\nClient Name: Priya Verma\nPhone: 9123456789\nSpouse Contact: 9123456780\nEmail: priya.verma@yahoo.com\nPhotoshoot Date: 21-11-2026\nBaby: Twin Girls (Tara & Sia)\nPackage Amount: 15000\nRaw Photos Delivered: Yes"
            }
        }
    ]

    count = 0
    for sample in samples:
        client_dir = folder / sample["name"]
        client_dir.mkdir(parents=True, exist_ok=True)
        for fname, content in sample["files"].items():
            fpath = client_dir / fname
            if not fpath.exists():
                fpath.write_text(content, encoding="utf-8")
        count += 1

    log_activity(f"Generated {count} sample client folders in {folder.name}", level="DEMO")
    return count


if __name__ == "__main__":
    manage_dated_folders()
    run_pipeline()
    
import smtplib
from email.message import EmailMessage

def send_client_email(record: dict, attachment_path: Path = None) -> tuple[bool, str]:
    sender_email = os.getenv("STUDIO_EMAIL", "").strip()
    app_password = os.getenv("STUDIO_APP_PASSWORD", "").strip()
    recipient = str(record.get("EMAIL_ID_1", "")).strip()

    if not sender_email or not app_password:
        return False, "Missing STUDIO_EMAIL or STUDIO_APP_PASSWORD in .env"
    if not recipient or recipient.lower() in ("null", "none", "nan"):
        return False, f"No valid email address found for client '{record.get('NAME', 'Unknown')}'."

    msg = EmailMessage()
    msg["Subject"] = f"StudioSync Photoshoot Summary & Booking Details - {record.get('NAME', 'Client')}"
    msg["From"] = sender_email
    msg["To"] = recipient

    cc_email = str(record.get("EMAIL_ID_2", "")).strip()
    if cc_email and cc_email.lower() not in ("null", "none", "nan"):
        msg["Cc"] = cc_email

    msg.set_content(
        f"Hello {record.get('NAME', 'Client')},\n\n"
        f"Thank you for choosing our photography studio! Here are your photoshoot booking details:\n"
        f"- Folder / Booking ID: {record.get('FOLDER_NAME')}\n"
        f"- MMO Reference: {record.get('MMO')}\n"
        f"- Photoshoot Date: {record.get('DATE OF PHOTOSHOOT')}\n"
        f"- Package Selected: ₹{record.get('PACKAGE_TAKEN')}\n\n"
        f"Please find your attached photoshoot record sheet. Reply to this email if you need any changes.\n\n"
        f"Warm regards,\nStudioSync Photography Team"
    )

    if attachment_path and attachment_path.exists():
        msg.add_attachment(
            attachment_path.read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=attachment_path.name,
        )

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(sender_email, app_password)
            smtp.send_message(msg)
        log_activity(f"Email + file sent directly to {recipient} ({record.get('NAME')})", level="SUCCESS")
        return True, f"Sent directly to {recipient}"
    except Exception as e:
        log_activity(f"Email failed for {recipient}: {e}", level="ERROR")
        return False, str(e)

def send_direct_email(recipient: str, subject: str, body: str, attachments: list = None) -> tuple[bool, str]:
    sender_email = os.getenv("STUDIO_EMAIL", "").strip()
    app_password = os.getenv("STUDIO_APP_PASSWORD", "").strip()

    if not sender_email or not app_password:
        return False, "Missing STUDIO_EMAIL or STUDIO_APP_PASSWORD in your .env file."

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender_email
    msg["To"] = recipient
    msg.set_content(body)

    attached_names = []
    for file_path in (attachments or []):
        p = Path(file_path)
        if p.exists() and p.is_file():
            mime_type, _ = mimetypes.guess_type(str(p))
            maintype, subtype = (mime_type.split("/", 1) if mime_type else ("application", "octet-stream"))
            msg.add_attachment(
                p.read_bytes(),
                maintype=maintype,
                subtype=subtype,
                filename=p.name,
            )
            attached_names.append(p.name)

    try:
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=20) as smtp:
            smtp.ehlo()
            smtp.starttls()
            smtp.ehlo()
            smtp.login(sender_email, app_password)
            smtp.send_message(msg)
        detail = f" ({len(attached_names)} file(s) attached)" if attached_names else " (no attachments)"
        log_activity(f"Direct email sent to {recipient}{detail}", level="SUCCESS")
        return True, f"Email sent successfully to {recipient}{detail}!"
    except Exception as e1:
        try:
            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=20) as smtp:
                smtp.login(sender_email, app_password)
                smtp.send_message(msg)
            detail = f" ({len(attached_names)} file(s) attached)" if attached_names else " (no attachments)"
            log_activity(f"Direct email sent to {recipient}{detail}", level="SUCCESS")
            return True, f"Email sent successfully to {recipient}{detail}!"
        except Exception as e2:
            log_activity(f"Direct email failed to {recipient}: {e1} | {e2}", level="ERROR")
            return False, f"SMTP Error: {e1}"