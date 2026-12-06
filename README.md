# ExcelFlow RAG Automation — Document Intelligence & Microsoft Excel Platform

**ExcelFlow** is a production-ready RAG document intelligence, railway signal computer vision, and Microsoft Excel automation platform supporting **live Microsoft Excel Online (Microsoft Graph API v1.0 + OneDrive / SharePoint)** and **local Microsoft Excel Desktop / `.xlsx` workbooks**.

Users upload PDFs (digital, scanned, encrypted, multi-column, or fillable AcroForm), Word documents (`.docx`, `.doc`), spreadsheets (`.xlsx`, `.xls`, `.xlsm`, `.csv`), plain text (`.txt`), or technical/railway signal images -> ExcelFlow intelligently classifies documents across 16 domains (`academic_attendance`, `banking_statement`, `financial_invoice`, `financial_statement`, `expense_report`, `inventory_stock`, `medical_lab`, `legal_contract`, `hr_payroll`, `form_application`, `railway_signalling`, `engineering_spec`, `government_academic`, `spreadsheet_tabular`, `report_narrative`, `scanned_document`) -> extracts clean structured tables & validated records with zero raw OCR/path leakage -> creates dedicated worksheets per document or distinct report section -> formats headers, currency/date/percentage types, filters, conditional formatting, totals (`SUBTOTAL`), and frozen panes -> writes into Microsoft Excel Online (Graph sessions) and/or local `.xlsx` -> and reads cells back for verification.

---

## Architecture Overview

```text
+-----------------------------------------------------------------------------+
| React + Vite Web Application (Vercel / localhost:5173)                      |
| 10 Frosted-Glass Views | AuthModal | WebSocket Progress | Download Center  |
+--------------------------------------+--------------------------------------+
                                       | HTTPS REST + WSS/WS
                                       v
+-----------------------------------------------------------------------------+
| FastAPI Backend Engine (Docker / Render / localhost:8000)                   |
| - Multi-User Auth (scrypt + HMAC-SHA256 tokens) & Strict Session Isolation  |
| - Multi-Format Parsing (PDF, DOCX, DOC, XLSX, XLS, CSV, TXT, TIFF/Images)  |
| - OCR & Vision (RapidOCR ONNX + 90/180/270 OSD rotation + bilateral denoise)|
| - Real RAG Engine (ChromaDB persistent vectors + MiniLM-L6-v2 + BM25 RRF)   |
| - Bidirectional Sync Engine + Conflict Resolution + Cell Verification Logs  |
+-------------------+--------------------------------------+------------------+
                    | Local Direct COM (Same Windows PC)   | Browser FSA / WS
                    v                                      v (/api/agent/ws)
+----------------------------------+    +-------------------------------------+
| Microsoft Excel Desktop (Local)  |    | Browser File System Access & Agent  |
| xlwings COM (open workbooks)     |    | IndexedDB persistent file handle +  |
| openpyxl atomic (closed files)   |    | /api/excel/update-bytes workbook    |
+----------------------------------+    | merge & optional Windows agent CLI  |
                                        +-------------------------------------+
```

---

## Core Capabilities

### 1. Real Retrieval-Augmented Generation (RAG) Engine
- Implemented in [`backend/app/services/rag_engine.py`](backend/app/services/rag_engine.py).
- **Structure-Aware Chunking**: Preserves page numbers, section headings, table headers, row-column records, and technical diagram summaries.
- **Persistent Vector Storage**: Stores 384-dimensional dense embeddings (`sentence-transformers/all-MiniLM-L6-v2`) in persistent `ChromaDB` alongside sparse BM25 hybrid retrieval with Reciprocal Rank Fusion (RRF).
- **Evidence-Grounded Queries**: `POST /api/documents/{document_id}/rag-query` cites source pages, similarity scores, and chunk excerpts without fabricating missing values.

### 2. Universal Document Classification, Multi-Format Parsing, OCR & Vision
- Implemented in [`backend/app/services/document_classifier.py`](backend/app/services/document_classifier.py), [`backend/app/services/academic_extractor.py`](backend/app/services/academic_extractor.py), [`backend/app/services/document_parser.py`](backend/app/services/document_parser.py), [`backend/app/services/ocr_service.py`](backend/app/services/ocr_service.py), [`backend/app/services/diagram_analyzer.py`](backend/app/services/diagram_analyzer.py), [`backend/app/services/railway_signal_analyzer.py`](backend/app/services/railway_signal_analyzer.py), and [`backend/app/services/vision_service.py`](backend/app/services/vision_service.py).
- **Classification-First Architecture**: Documents are classified using title, headings, table headers, interactive AcroForm fields, and layout context *before* any specialized Vision/Railway Signal CV pipeline runs — guaranteeing academic/business/financial PDFs never enter signal vision detection.
- **Supported Formats & PDF Archetypes**: Digital multi-page PDFs (including 2-column reading order, 2-row merged course/component headers, and cross-page table stitching), scanned & rotated (`90°`/`180°`/`270°`) PDFs, watermarked/hybrid scans, interactive fillable AcroForm PDFs, **AES-encrypted password-protected PDFs**, multi-report academic PDFs (auto-split into per-report worksheets with banner metadata), multi-schema financial packets, medical lab reports, legal contracts, invoices/receipts, Word (`.docx`, legacy `.doc`/RTF), Spreadsheets (`.xlsx`, `.xls`, `.xlsm`, `.csv`), Plain Text/Delimited (`.txt`, `.md`, `.log`, `.tsv`), multi-frame `.tiff`/`.tif`, `.png`, `.jpg`/`.jpeg`, `.bmp`, and `.webp`.
- **OCR Hardening**: RapidOCR ONNX runtime + Tesseract fallback + OpenCV `bilateralFilter` noise suppression + automatic 90°/180°/270° orientation recovery.
- **Resilience**: Incremental per-page processing keeps FastAPI non-blocking across 50–100+ page documents and records unreadable page numbers cleanly in `failed_pages`.

### 3. Microsoft Excel Online (Graph API v1.0) & Local Excel Automation
- **Microsoft Excel Online** ([`backend/app/services/excel_online_service.py`](backend/app/services/excel_online_service.py)): Authentic Microsoft OAuth 2.0 + PKCE & Device Code flows, AES-256-HMAC encrypted token storage, serialized per-session token refresh lock preventing rotating refresh-token races, transient-error resilience (preserving active connections during Graph/network blips), automatic stale `workbook-session-id` recovery, OneDrive/SharePoint workbook selection & creation, multi-sheet per-report creation, `#1E3A8A` header styling, column auto-fit, freeze panes, Excel Tables, and cell-by-cell read-back verification.
- **Local Desktop & Downloadable XLSX** ([`backend/app/services/excel_automation.py`](backend/app/services/excel_automation.py)): Live Desktop Excel (`xlwings` COM) & atomic `openpyxl` writer with ListObject Excel tables, AutoFilter, frozen header rows, dynamic row heights, `SUBTOTAL(109)` total rows, status conditional formatting, and direct `.xlsx`/`.csv` downloads.

### 4. Remote Cloud <-> Local Windows Desktop Excel Agent & Bidirectional Sync
- Implemented in [`backend/app/services/agent_relay.py`](backend/app/services/agent_relay.py), [`backend/app/services/bidirectional_sync.py`](backend/app/services/bidirectional_sync.py), [`backend/app/api/cloud_agent_routes.py`](backend/app/api/cloud_agent_routes.py), and [`windows_excel_agent/excelflow_agent.py`](windows_excel_agent/excelflow_agent.py).
- **Local & Remote Excel Connections**: Browser users on Chrome/Edge can authorize any local `.xlsx` file persistently via the File System Access API (`IndexedDB` handle + `/api/excel/update-bytes`), download `.xlsx`/`.csv` workbooks anytime, or optionally run `windows_excel_agent/excelflow_agent.py` with a one-time pairing code (`POST /api/agent/pair-code` + `WS /api/agent/ws`) to drive local Microsoft Excel Desktop.
- **Bidirectional Sync & Conflict Resolution**:
  - **App -> Excel**: Inline edits on `Extracted Data` (`PUT /api/documents/{id}/extracted-data/{rec_id}?sync_excel=true`) push directly to the workbook and refresh the snapshot.
  - **Excel -> App**: `POST /api/excel/sync-from-workbook` (or automatic heartbeat detection) pulls external edits made inside Microsoft Excel into SQLite.
  - **Simultaneous Conflict Handling**: Three-way divergence flags conflicts (`GET /api/excel/conflicts`) resolved with `keep_excel` or `keep_app` (`POST /api/excel/conflicts/{id}/resolve`).

### 5. Frontend Web Application (10 Frosted-Glass Navigation Views)
Implemented in `frontend/src/` with a unified glassmorphism aesthetic (`backdrop-filter: blur`):
1. **Overview** (`DashboardPage.jsx`) — Live Excel status, active workbook controls, quick download, and pipeline KPIs.
2. **Document Upload** (`UploadExtractPage.jsx`) — Multi-format upload (PDF, DOCX, DOC, XLSX, XLS, CSV, TXT, images), optional PDF password support, custom `target_fields`, operating mode (`auto` / `review`), and direct `.xlsx`/`.csv` download.
3. **Document Processing** (`LiveProcessingPage.jsx`) — Real-time WebSocket stage telemetry across all pipeline stages with zero fake spinners.
4. **RAG Search** (`RagProcessingPage.jsx`) — ChromaDB/BM25 chunk inspection, vector telemetry, and semantic RAG query workbench.
5. **Extracted Information** (`ExtractionResultsPage.jsx`) — Interactive tabular editor, search/selection, inline Save -> Excel sync, selected-row `.xlsx`/`.csv` export, and structured JSON/table/diagram views.
6. **Excel Preview** (`ExcelPreviewPage.jsx`) — Multi-sheet spreadsheet inspector with live column filtering, sorting, search, and direct `.xlsx`/`.csv` download.
7. **Excel Automation** (`ExcelConnectionPage.jsx`) — Browser File System Access persistent workbook handles (IndexedDB `queryPermission` check avoiding repeated prompts), `/api/excel/update-bytes` formula-preserving merge, Desktop COM / server workbook controls, Bidirectional Sync pull, and conflict resolution.
8. **Download Center** (`DownloadCenterPage.jsx`) — Unified export hub for full-workbook `.xlsx`/`.csv`, combined multi-document datasets (`/api/documents/export-dataset`), and per-document exports.
9. **Processing History** (`HistoryPage.jsx`) — Audit log, status filters, and per-document `.xlsx`/`.csv` downloads.
10. **Settings** (`SettingsPage.jsx`) — Cloud backend URL override, operating mode, duplicate strategy, and OCR/Vision configuration.

---

## Ports & Services

| Component | Default Port | URL / Endpoint |
| --- | --- | --- |
| Vite React Frontend (Dev) | `5173` | `http://localhost:5173` |
| FastAPI Backend + REST/WS | `8000` | `http://127.0.0.1:8000` (API prefix `/api`) |
| Legacy Local HTTP Excel Agent | `8765` | `http://127.0.0.1:8765` (`backend/excel_agent.py`) |

---

## Local Windows Setup & Running

### Prerequisites
- Windows 10/11 with **Microsoft Excel Desktop** installed
- Python `3.10+` (`backend/requirements.txt`)
- Node.js `18+` (`frontend/package.json`)

### Quick Start
Run both backend and frontend servers via the included launcher:
```bat
start.bat
```
Or launch manually in separate terminals:
```powershell
cd backend
pip install -r requirements.txt
uvicorn app.main:app --host 127.0.0.1 --port 8000
```
```powershell
cd frontend
npm install
npm run dev -- --host 0.0.0.0 --port 5173
```

### Pairing the Standalone Windows Excel Agent (Optional Desktop COM Bridge)
1. Generate a pairing code in **Excel Automation** -> **Pair Local Excel Agent** (or use **Browser File System Access** directly in Chromium browsers without installing any local script).
2. Run the optional Python agent from `windows_excel_agent/`:
   ```powershell
   cd windows_excel_agent
   pip install -r requirements-agent.txt
   python excelflow_agent.py --server "https://excelflow-backend.onrender.com" --pair EF-XXXX-XXXX --headless
   ```
   To package a single-file `.exe` with PyInstaller, run `windows_excel_agent/build_agent_exe.bat`.

---

## Live Production URLs & API Reference

- **Public Web Application (Vercel)**: `https://excelflow-rag-ut.vercel.app/`
- **Backend API Base (Render)**: `https://excelflow-backend.onrender.com`
- **Health Checks**: `https://excelflow-backend.onrender.com/health` (`GET /health`) and `https://excelflow-backend.onrender.com/api/ready`
- **Interactive API Docs (Swagger UI / OpenAPI)**: `https://excelflow-backend.onrender.com/docs` (`https://excelflow-backend.onrender.com/openapi.json`)

Key REST & WebSocket Endpoints:
- `GET /health`, `GET /api/ready`, `GET /api/health/detailed` — Service, DB, OCR, and RAG vector health
- `POST /api/upload` / `POST /api/process/{document_id}` — Multi-format ingestion (`PDF`, `DOCX`, `DOC`, `XLSX`, `XLS`, `XLSM`, `CSV`, `TXT`, `PNG`, `JPG`, `JPEG`, `TIFF`, `BMP`, `WEBP`) + custom `target_fields`
- `WS /api/ws/processing/{document_id}` & `WS /api/ws/events` — Real-time pipeline stage progress telemetry
- `POST /api/documents/{document_id}/rag-query` & `GET /api/documents/{document_id}/extracted-data` — Hybrid ONNX MiniLM + BM25 RRF retrieval & structured records
- `POST /api/excel/preview`, `GET /api/excel/download`, `GET /api/excel/export-csv`, `GET /api/documents/{id}/export-excel`, `GET /api/documents/{id}/export-csv`, `GET /api/documents/export-dataset`, `POST /api/excel/update-bytes`

---

## Environment Variables

### Backend (`backend/.env`, copy from `backend/.env.example`)
- `DATABASE_URL` — Async SQLAlchemy URL (`sqlite+aiosqlite:///./app.db` or `/tmp/excelflow_data/app.db`)
- `UPLOAD_DIR`, `OUTPUT_DIR`, `CHROMA_DIR` — Persistent storage paths
- `EXCELFLOW_SECRET_KEY` — 32+ char signing secret for HMAC-SHA256 user tokens
- `ALLOWED_ORIGINS` — Comma-separated frontend origins (e.g., `https://excelflow-rag-ut.vercel.app`)
- `ALLOWED_ORIGIN_REGEX` — Origin regex (`^https://[a-zA-Z0-9-]+\.(vercel\.app|tmp\.now)$`)
- `PUBLIC_API_URL` — Public HTTPS backend URL advertised in agent pairing CLI commands
- `MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET`, `MICROSOFT_TENANT_ID` (`common`), `MICROSOFT_REDIRECT_URI` — Microsoft Entra ID OAuth 2.0 credentials for Graph Excel Online sync (public Device Code client works out-of-the-box)
- `DEFAULT_OPERATING_MODE` (`auto` | `review`), `MAX_UPLOAD_SIZE`

### Frontend (`frontend/.env` / Vercel Environment Variables)
- `VITE_API_URL` / `VITE_API_BASE_URL` — Cloud backend base URL (`https://excelflow-backend.onrender.com`; defaults automatically to the Render backend on non-local HTTPS origins if unset, and uses the Vite proxy on localhost)
- `VITE_WS_URL` — Optional explicit WebSocket origin (`wss://...`; automatically derived from `VITE_API_URL` if omitted)

---

## Production Deployment Architecture (Vercel + Docker/Render)

Because Vercel serves static frontends and serverless functions without Windows COM automation, Microsoft Excel automation is cleanly split:
1. **Frontend on Vercel** (`vercel.json`): Builds `frontend/` (`cd frontend && npm run build`) -> serves `frontend/dist` with SPA rewrites and security headers (`X-Frame-Options: DENY`, `X-Content-Type-Options: nosniff`). Configured in Vercel Project Settings with `VITE_API_URL` and `VITE_API_BASE_URL` pointing to `https://excelflow-backend.onrender.com`.
2. **Backend on Render / Docker Host** (`backend/Dockerfile` + `render.yaml`): Runs FastAPI + RapidOCR + pre-cached quantized ONNX `all-MiniLM-L6-v2` + ChromaDB (~106 MB encoder vs ~520 MB PyTorch, engineered cleanly within Render's 512 MB free tier) under `/tmp/excelflow_data` with `GET /health` and `GET /api/ready` health checks, plus cross-origin CORS (`ALLOWED_ORIGIN_REGEX`) exposing `Content-Disposition` and `X-ExcelFlow-Sync-Stats`.
   - 1-Click Render Blueprint: `https://render.com/deploy?repo=https://github.com/sharan4284/RAG-UT`
3. **Local Workbook Workflows**:
   - **Browser File System Access** (`frontend/src/services/browserExcelHandle.js`): Persists authorized `FileSystemFileHandle` objects in `IndexedDB` and checks `queryPermission` first so existing `.xlsx` workbooks are updated cleanly without repeated permission prompts via `POST /api/excel/update-bytes`.
   - **Reliable Exports & Preview**: Full workbook & per-document `.xlsx`/`.csv` downloads (`GET /api/excel/download`, `/api/excel/export-csv`, `/api/documents/{id}/export-excel`, `/api/documents/{id}/export-csv`), multi-document dataset exports (`GET /api/documents/export-dataset`), and multi-sheet grid preview (`POST /api/excel/preview`).

---

## Automated Verification & Evaluation Results

All suites use isolated temporary databases and ChromaDB stores (`python -B -m py_compile`, `npm run build`, E2E suite, and stress/evaluation suite):

1. **Production Full Test Suite** (`python tests/test_production_full_suite.py`): **`20/20 PASSED, 0 FAILED`** (10 railway signal CV/OCR cases, encrypted OAuth tokens, Graph MockTransport E2E, dual-sync isolation, worker crash recovery, `/health/live` & `/health/ready`, `.exe` rejection, cross-tenant `404` isolation, human verification, and 14-column XLSX export).
2. **Universal PDF Archetype Suite** (`python tests/test_all_pdf_types.py`): **`9/9 PASSED`** covering rotated/watermarked scanned invoice, interactive AcroForm PDF, multi-table financial statement auto-split into separate worksheets, borderless medical lab report, legal contract, 2-page bank statement, 2-column narrative briefing, HR payroll statement, and the 17-page `25-29 III CIA Assessment Report-Joel_removed.pdf` academic regression (`academic_attendance`, `9` sections, `524` structured rows, `0` railway signals).
3. **Excel Online Stability Suite** (`python tests/test_excel_online_stability.py`): **`5/5 PASSED`** covering 6-way concurrent rotating refresh token storms, transient 503 resilience, public-client `AADSTS700025` retry, permanent `invalid_grant` revocation, and stale `workbook-session-id` `404 InvalidSession` recovery.
4. **Live Client Acceptance Suite** (`tests/test_client_acceptance_e2e.py`): Full 14-test HTTP + live Graph + restart recovery suite.

---

## Troubleshooting & Known Limitations

- **Render Free Plan Ephemeral SQLite**: Unless an external PostgreSQL `DATABASE_URL` (e.g., Render PostgreSQL / Neon / Supabase) and constant `EXCELFLOW_SECRET_KEY` are configured on Render, Free-plan container sleeps (~15 min idle) or deploys reset local SQLite and require signing in again for Excel Online. Configure `DATABASE_URL=postgresql://...` + `EXCELFLOW_SECRET_KEY` for persistent cloud sessions.
- **Microsoft Excel COM unavailable in headless/Linux cloud hosts**: Expected on Linux containers (e.g., Render/Docker). Use Microsoft Excel Online or run `windows_excel_agent/excelflow_agent.py` / Browser File System Access for local Excel updates.
- **Excel file locked while editing manually**: Close open cell-edit mode in Excel (press `Enter` or `Esc`) if a write reports HTTP `423`, or let ExcelFlow queue/update cleanly via `xlwings` COM.
