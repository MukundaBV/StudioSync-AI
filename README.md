# 📸 StudioSync AI — Automated Client Photoshoot Data Extractor & Workflow Manager

**StudioSync AI** is a production-ready, full-stack workflow automation and intelligent document data extraction system designed for high-volume photography studios (specializing in newborn, maternity, family, and baby milestone sessions).

---

## 🌟 Key Capabilities

1. **4-Day Auto-Rotation Date Folder Engine (`data/DD-MM-YYYY`)**:
   - Automatically initializes and manages the daily active folder.
   - Enforces strict 4-day retention: keeps only the 4 most recent date folders and automatically deletes Day 5+ folders to prevent disk clutter.

2. **Multi-Format Ingestion**:
   - Ingests structured folder names with instant regex token extraction (0ms latency).
   - Supports dragging and dropping supporting documents: `.pdf`, `.docx`, `.txt`, `.csv`, `.xlsx`.

3. **Hybrid Extraction Engine with Auto-Failover**:
   - **Fast Local Regex Parser**: Parses studio tokens immediately from folder names.
   - **Gemini AI + Pydantic Structured Extraction**:
     - Primary: `gemini-3.8-flash`
     - Auto-failover: `gemini-2.5-flash-lite`
     - Offline safety fallback: Local Regex + Heuristic Document Text Parser.

4. **Strict Normalization & Deduplication**:
   - Canonical 12-column database schema.
   - Standardizes all missing, empty, or whitespace cells explicitly to `"null"`.
   - Deduplicates based on `(FOLDER_NAME, DATE OF PHOTOSHOOT)`, keeping the latest version.
   - Auto-numbers sequential `SLNO` (`1, 2, 3...`).

5. **Cloud Synchronization & Excel Export**:
   - Dual-sync to local Excel (`output/extracted_clients.xlsx` / fallback `extracted_clients_latest.xlsx`).
   - Clean overwrite sync to Google Sheets (eliminating duplicate rows).
   - Resilient to Windows Excel file-locking (serves in-memory Excel byte downloads).

6. **Studio Operations Analytics & Inline Database Editor**:
   - **3 KPI Metric Cards**: Total Clients, Total Revenue (₹), Pending Unedited Deliveries.
   - **Search & Workflow Filter**: Real-time multi-field search + checkbox toggle for pending deliveries.
   - **Interactive Table Editor**: Inline double-click editing with `SLNO` and `FOLDER_NAME` locked, and dropdown status selectors.
   - **Audit Logs**: Live scrollable `activity_log.txt` tracking folder creations, deletions, extractions, and manual edits.

---

## 🏗️ 12-Column Canonical Database Schema

| Column Index | Field Name | Description | Editable |
| :---: | :--- | :--- | :---: |
| 1 | `SLNO` | Sequential client record number (1, 2, 3...) | 🔒 Locked |
| 2 | `FOLDER_NAME` | Client source directory name | 🔒 Locked |
| 3 | `MMO` | Studio MMO or booking reference code | ✏️ Yes |
| 4 | `NEWBORN` | Baby name / gender / milestone details | ✏️ Yes |
| 5 | `DATE OF PHOTOSHOOT` | Photoshoot date (`DD-MM-YYYY`) | ✏️ Yes |
| 6 | `NAME` | Primary client or parent full name | ✏️ Yes |
| 7 | `PHONE_NUM_1` | Primary 10-12 digit contact number | ✏️ Yes |
| 8 | `PHONE_NUM_2` | Secondary / spouse contact number | ✏️ Yes |
| 9 | `EMAIL_ID_1` | Primary email address | ✏️ Yes |
| 10 | `EMAIL_ID_2` | Secondary email address | ✏️ Yes |
| 11 | `PACKAGE_TAKEN` | Total package price or fee (e.g. `8500`) | ✏️ Yes |
| 12 | `UNEDITED_SENT_CONFIRMATION` | Raw photo delivery status (`Yes`, `No`, `Pending`, `null`) | ✏️ Dropdown |

---

## 📁 Studio Folder Naming Conventions

StudioSync AI automatically detects and parses structured tokens from folder names formatted like:
- `MMO_Harsha_harsha123@gmail.com_1542369875`
- `302_Ananya_9876543210_ananya@gmail.com_8500`
- `305_Rahul_9845123456_rahul.sharma@outlook.com_12500`
- `MMO_Priya_priya.verma@yahoo.com_9123456789_15000`

---

## 🚀 Quickstart & Setup Guide

### 1. Prerequisites
Ensure Python 3.10+ is installed on your system.

### 2. Environment Configuration (`.env`)
Create a `.env` file in the project root:
```env
# Gemini API Key (get from https://aistudio.google.com/)
GEMINI_API_KEY=your_gemini_api_key_here

# Google Sheets Integration
ENABLE_GOOGLE_SHEETS=true
GOOGLE_SHEET_NAME=Client Photoshoot Data
GOOGLE_SHEET_URL=https://docs.google.com/spreadsheets/d/1l-WwNsQm3PjTvoBSh9K1eO7T7olKkByfWlsFrU8VGaw/edit
```

### 3. Google Service Account Setup (`credentials.json`)
To enable live Google Sheets synchronization:
1. Create a Google Cloud Project in Google Cloud Console.
2. Enable the **Google Sheets API** and **Google Drive API**.
3. Create a Service Account and download its JSON key as `credentials.json` in the project root.
4. Share your Google Sheet with the Service Account email (e.g., `sheets-sync@...iam.gserviceaccount.com`) granting `Editor` permissions.

*(Note: If Google Sheets is offline or credentials are not supplied, StudioSync AI automatically operates in offline fallback mode with zero crashes).*

### 4. Running the Web Application
Launch the StudioSync AI Dashboard:
```bash
streamlit run app.py
```
Open your browser at `http://localhost:8501`.

### 5. Running the Pipeline via CLI
Alternatively, run the extraction pipeline directly from the command line:
```bash
python main.py
```

---

## 📂 Project Structure

```text
infantproject/
├── app.py                   # Streamlit web dashboard UI with Dark/Light theme & interactive editor
├── main.py                  # Core backend: folder rotation, file readers, AI engine, cloud sync
├── .env                     # Environment variables (GEMINI_API_KEY, GOOGLE_SHEET_URL)
├── .env.example             # Configuration template
├── credentials.json         # Google Cloud Service Account credentials
├── README.md                # Comprehensive documentation
├── .streamlit/
│   ├── config.toml          # Streamlit theme & server settings
│   └── credentials.toml     # Headless credentials config
├── data/                    # Active rolling date directories
│   ├── 18-11-2026/
│   ├── 19-11-2026/
│   ├── 20-11-2026/
│   └── 21-11-2026/          # Active date folder with client photoshoot folders
├── output/
│   ├── extracted_clients.xlsx  # Primary deduplicated Excel database
│   ├── extracted_clients_latest.xlsx # Backup copy for Excel locking resilience
│   └── activity_log.txt     # Timestamped audit logs
└── sample_docs/             # Realistic sample documents (DOCX, XLSX, TXT, CSV, PDF)
```

---

## 🔒 Resilience & Windows Excel Locking Handling
When `extracted_clients.xlsx` is open in Microsoft Excel on Windows, Excel acquires an exclusive file lock. StudioSync AI automatically detects this and:
1. Writes updates safely to `output/extracted_clients_latest.xlsx`.
2. Serves download requests dynamically from an in-memory byte buffer via `export_dataframe_to_excel_bytes()`, guaranteeing that clicking **"Download Excel (.xlsx)"** in the UI always provides the latest fresh data.
