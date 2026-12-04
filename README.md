# ExcelFlow — Real-Time RAG Document Intelligence & Microsoft Excel Automation Platform

**ExcelFlow** is an end-to-end, real-time document intelligence and Microsoft Excel automation system built exclusively for **Microsoft Excel Desktop** (`xlwings` live COM + atomic `openpyxl`) with zero Google Sheets, Google Drive, or Google OAuth integrations.

Users upload PDFs, Word documents (`.docx`, `.doc`), spreadsheets (`.xlsx`, `.xls`, `.xlsm`, `.csv`), plain text (`.txt`), or technical/financial images -> ExcelFlow extracts text, bordered & borderless tables, and diagram measurements -> builds structure-aware RAG vector embeddings (`ChromaDB` + `all-MiniLM-L6-v2` + BM25 hybrid retrieval) -> validates structured records -> maps columns intelligently -> writes directly into the user's connected local Microsoft Excel workbook (`auto` or `review` mode, Desktop COM / Browser File System Access persistent handle / Atomic `openpyxl`), saves, and verifies cell values with bidirectional sync and simultaneous conflict resolution.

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

### 2. Multi-Format Document, OCR & Vision Processing
- Implemented in [`backend/app/services/document_parser.py`](backend/app/services/document_parser.py), [`backend/app/services/ocr_service.py`](backend/app/services/ocr_service.py), [`backend/app/services/diagram_analyzer.py`](backend/app/services/diagram_analyzer.py), and [`backend/app/services/vision_service.py`](backend/app/services/vision_service.py).
- **Supported Formats**: Digital multi-page PDFs, scanned PDFs, **AES-encrypted password-protected PDFs**, Word (`.docx`, legacy `.doc`/RTF), Spreadsheets (`.xlsx`, `.xls`, `.xlsm`, `.csv`), Plain Text/Delimited (`.txt`, `.md`, `.log`, `.tsv`), multi-frame `.tiff`/`.tif`, `.png`, `.jpg`/`.jpeg`, `.bmp`, and `.webp`.
- **OCR Hardening**: RapidOCR ONNX runtime + OpenCV `bilateralFilter` noise suppression + automatic 90°/180°/270° orientation recovery.
- **Resilience**: Incremental per-page processing keeps FastAPI non-blocking across 50–100+ page documents and records unreadable page numbers cleanly in `failed_pages`.

### 3. Direct Local Microsoft Excel Automation + Download
- Implemented in [`backend/app/services/excel_automation.py`](backend/app/services/excel_automation.py) and [`backend/excel_agent.py`](backend/excel_agent.py).
- **Live COM (`xlwings` + `pywin32`)**: Detects Microsoft Excel Desktop and running workbooks, inserts/updates rows directly in open Excel windows, applies native Date & Currency formats, preserves formulas and `.xlsm` VBA macros, and reads cells back for verification.
- **Safe File Engine (`openpyxl`)**: Performs atomic temporary-file replacement for closed workbooks, repairs mismatched `autoFilter`/ListObject table bounds automatically before COM open, and maintains timestamped `.excel_backups/` copies.
- **Intelligent Schema & Primary-Key Mapping**: Synonym matching + domain-agnostic primary-key resolution (`Unit ID`, `Signal ID`, `Order ID`, `Part SKU`, `Invoice No`, etc.) with `update_existing`, `skip_duplicates`, or `append_all` handling.
- **Always-Available Excel Download**: Every destination workbook panel provides a direct `GET /api/excel/download` action (also proxying bytes over WebSocket when paired to a remote Windows Agent).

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
- `GEMINI_API_KEY`, `OPENAI_API_KEY`, `VISION_PROVIDER`, `OCR_ENGINE`, `EMBEDDING_MODEL`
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

1. **Static Compilation & Production Frontend Build**:
   - `python -B -m py_compile` (30 files): **`PY_COMPILE_OK (30 files)`**
   - `frontend` `npm run build` (Vite v5.4.21): **`✓ 1650 modules transformed` (`8.43s`)**
2. **Core E2E Suite** (`tests/test_doc_to_excel_e2e.py`):
   - **9/9 Tests Passed (`Ran 9 tests in 80.786s` — `OK`)**:
     - Covers end-to-end PDF/image upload, RAG query, cell sync, live Microsoft Excel COM (`test_06_live_open_microsoft_excel_xlwings_com`), and `test_09_multiformat_docx_doc_xlsx_csv_txt_preview_export_and_health` (DOCX, DOC, XLSX, CSV with UTF-8 `€`/`£`/`ü`, TXT, custom `target_fields`, Excel preview, CSV/XLSX/selected-record exports, formula-preserving `/api/excel/update-bytes` merge, and root `GET /health`).
3. **Extreme Stress & Quality Evaluation Suite** (`tests/stress_and_quality_suite.py`):
   - **4/4 Suites Passed (`Ran 4 tests in 119.990s` — `OK`)**:
     - Multi-page Digital PDF scale (**`1p=2.611s`**, **`10p=5.863s`**, **`50p=18.536s`**, **`100p=42.905s`**)
     - Table Primary ID Recall: **`100.00%`** | Excel Cell Verification Fidelity: **`100.00%`**
     - Clean OCR Token Accuracy: **`100.00%`** | Sample CER: **`0.0`** | 3-Frame TIFF: **`3 pages`**
     - AES-256 Encrypted PDF handling (`422 PASSWORD_REQUIRED` -> `200 completed`), 90°-rotated & noisy image OCR, blank/corrupt PDF resilience
     - 2-User Multi-Tenant Auth Isolation + 2 Concurrent Remote Windows Agent WebSockets + Remote Download Streaming
     - Bidirectional Sync (`App -> Excel`, `Excel -> App` pull) + Three-Way Conflict Detection & `keep_app` Resolution
4. **Live Cloud Production E2E Verification** (`https://excelflow-rag-ut.vercel.app/` <-> `https://excelflow-backend.onrender.com`):
   - Verified `GET /health` (`200`), `GET /docs` (`200`), concurrent fresh-session init (`[200, 200, 200]`), invalid `.exe` rejection (`400`), CORS preflight (`200`), simultaneous 2-page PDF (tables + diagram) & PNG OCR upload (`completed`), hybrid RAG retrieval (`cos=0.387`), multi-sheet dataset `.xlsx` (`7,652 bytes`, `19` rows) + `.csv` (`1,309 bytes`) downloads, and `0 console errors` in Chrome.

---

## Troubleshooting & Known Limitations

- **Microsoft Excel COM unavailable in headless/Linux cloud hosts**: Expected on Linux containers (e.g., Render/Docker). Pair and run `windows_excel_agent/excelflow_agent.py` on the user's Windows Desktop to bridge COM automation over WebSocket.
- **Excel file locked while editing manually**: Close open cell-edit mode in Excel (press `Enter` or `Esc`) if a write reports HTTP `423`, or let ExcelFlow queue/update cleanly via `xlwings` COM.
- **First startup offline without cached MiniLM weights**: Set `HF_HUB_OFFLINE=1` / `TRANSFORMERS_OFFLINE=1` only when `all-MiniLM-L6-v2` is already cached locally; online environments download it automatically on first boot.
- **SQLite concurrency**: Default single-node deployments use SQLite (`WAL` mode + 30s timeout). High-concurrency multi-worker deployments should configure PostgreSQL (`asyncpg`).
