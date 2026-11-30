# ExcelFlow — Real-Time RAG Document Intelligence & Microsoft Excel Automation Platform

**ExcelFlow** is an end-to-end, real-time document intelligence and Microsoft Excel automation system built exclusively for **Microsoft Excel Desktop** (`xlwings` live COM + atomic `openpyxl`) with zero Google Sheets, Google Drive, or Google OAuth integrations.

Users upload PDFs or technical/financial images -> ExcelFlow extracts text, bordered & borderless tables, and diagram measurements -> builds structure-aware RAG vector embeddings (`ChromaDB` + `all-MiniLM-L6-v2` + BM25 hybrid retrieval) -> validates structured records -> maps columns intelligently -> writes directly into the user's connected local Microsoft Excel workbook (`auto` or `review` mode), saves, and verifies cell values with bidirectional sync and simultaneous conflict resolution.

---

## Architecture Overview

```text
+-----------------------------------------------------------------------------+
| React + Vite Web Application (Vercel / localhost:5173)                      |
| 8 Navigation Views | AuthModal | WebSocket Progress | Destination Downloads |
+--------------------------------------+--------------------------------------+
                                       | HTTPS REST + WSS/WS
                                       v
+-----------------------------------------------------------------------------+
| FastAPI Backend Engine (Docker / Render / localhost:8000)                   |
| - Multi-User Auth (scrypt + HMAC-SHA256 tokens) & Strict Session Isolation  |
| - PDF/Image Parsing (PyMuPDF, pdfplumber, multi-frame TIFF, AES unlock)     |
| - OCR & Vision (RapidOCR ONNX + 90/180/270 OSD rotation + bilateral denoise)|
| - Real RAG Engine (ChromaDB persistent vectors + MiniLM-L6-v2 + BM25 RRF)   |
| - Bidirectional Sync Engine + Conflict Resolution + Cell Verification Logs  |
+-------------------+--------------------------------------+------------------+
                    | Local Direct COM (Same Windows PC)   | Outbound WS Tunnel
                    v                                      v (/api/agent/ws)
+----------------------------------+    +-------------------------------------+
| Microsoft Excel Desktop (Local)  |    | Windows Local Excel Agent           |
| xlwings COM (open workbooks)     |    | windows_excel_agent/                |
| openpyxl atomic (closed files)   |    | excelflow_agent.py (GUI + CLI)      |
+----------------------------------+    | Drives user's local Excel Desktop   |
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
- **Supported Formats**: Digital multi-page PDFs, scanned PDFs, **AES-encrypted password-protected PDFs**, multi-frame `.tiff`/`.tif`, `.png`, `.jpg`/`.jpeg`, `.bmp`, and `.webp`.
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
- **Paired Windows Excel Agent**: Users hosted on a cloud URL (e.g., Vercel frontend + Render/Docker backend) download `ExcelFlow_Windows_Agent.zip` (`GET /api/agent/download-bundle`), generate a 10-minute one-time pairing code (`POST /api/agent/pair-code`), and link their local Windows PC via encrypted outbound WebSocket (`WS /api/agent/ws`).
- **Bidirectional Sync & Conflict Resolution**:
  - **App -> Excel**: Inline edits on `Extracted Data` (`PUT /api/documents/{id}/extracted-data/{rec_id}?sync_excel=true`) push directly to the workbook and refresh the snapshot.
  - **Excel -> App**: `POST /api/excel/sync-from-workbook` (or automatic heartbeat detection) pulls external edits made inside Microsoft Excel into SQLite.
  - **Simultaneous Conflict Handling**: Three-way divergence flags conflicts (`GET /api/excel/conflicts`) resolved with `keep_excel` or `keep_app` (`POST /api/excel/conflicts/{id}/resolve`).

### 5. Frontend Web Application (8 Navigation Views)
Implemented in `frontend/src/`:
1. **Overview** (`DashboardPage.jsx`) — Live Excel status, active workbook controls, quick download, and pipeline KPIs.
2. **Upload & Extract** (`UploadExtractPage.jsx`) — Multi-file upload, optional password-protected PDF support, operating mode (`auto` / `review`), destination workbook bar, and direct Excel download.
3. **Live Processing** (`LiveProcessingPage.jsx`) — Real-time WebSocket stage telemetry across all 17 pipeline stages.
4. **Extracted Data** (`ExtractionResultsPage.jsx`) — Interactive tabular editor with inline Save -> Excel sync, failed-page banners, and structured JSON/table/diagram views.
5. **RAG Intelligence** (`RagProcessingPage.jsx`) — ChromaDB/BM25 chunk inspection, vector telemetry, and semantic RAG query workbench.
6. **Excel Connection** (`ExcelConnectionPage.jsx`) — Connect/Create workbook or worksheet, Desktop open/download, Paired Windows Agent pairing & bundle download, Bidirectional Sync pull, Conflict resolution, and verification audit log.
7. **Processing History** (`HistoryPage.jsx`) — Audit log and document timeline.
8. **Settings** (`SettingsPage.jsx`) — Operating mode, duplicate strategy, OCR/Vision configuration.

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

### Pairing the Standalone Windows Excel Agent (Cloud or Separate PC)
1. Open **Excel Connection** -> **Download Windows Agent (.zip)** (or run from `windows_excel_agent/`).
2. Click **Generate Pairing Code** in the web UI.
3. Double-click `Start_ExcelFlow_Agent.bat` (or run CLI):
   ```powershell
   cd windows_excel_agent
   pip install -r requirements-agent.txt
   python excelflow_agent.py --server "https://your-backend-host" --pair EF-XXXX-XXXX --headless
   ```
   To package a single-file `.exe` with PyInstaller, run `windows_excel_agent/build_agent_exe.bat`.

---

## Environment Variables

### Backend (`backend/.env`, copy from `backend/.env.example`)
- `DATABASE_URL` — Async SQLAlchemy URL (`sqlite+aiosqlite:///./app.db` or `/data/app.db`)
- `UPLOAD_DIR`, `OUTPUT_DIR`, `CHROMA_DIR` — Persistent storage paths
- `EXCELFLOW_SECRET_KEY` — 32+ char signing secret for HMAC-SHA256 user tokens
- `ALLOWED_ORIGINS` — Comma-separated frontend origins (e.g., `https://your-app.vercel.app`)
- `ALLOWED_ORIGIN_REGEX` — Origin regex (default `^https://[a-zA-Z0-9-]+\.vercel\.app$`)
- `PUBLIC_API_URL` — Public HTTPS backend URL advertised in agent pairing CLI commands
- `GEMINI_API_KEY`, `OPENAI_API_KEY`, `VISION_PROVIDER`, `OCR_ENGINE`, `EMBEDDING_MODEL`
- `DEFAULT_OPERATING_MODE` (`auto` | `review`), `MAX_UPLOAD_SIZE`

### Frontend (`frontend/.env`)
- `VITE_API_URL` — Cloud backend base URL (e.g., `https://excelflow-backend.onrender.com`; leave empty in local Vite dev proxy)
- `VITE_WS_URL` — Optional explicit WebSocket origin (`wss://...`; automatically derived from `VITE_API_URL` if omitted)

---

## Production Deployment Architecture (Vercel + Docker/Render)

Because Vercel serves static frontends and serverless functions without Windows COM automation, Microsoft Excel automation is cleanly split:
1. **Frontend on Vercel** (`vercel.json`): Builds `frontend/` (`cd frontend && npm run build`) -> serves `frontend/dist` with SPA rewrites and security headers (`X-Frame-Options: DENY`, `X-Content-Type-Options: nosniff`). Set `VITE_API_URL` in Vercel Project Settings.
2. **Backend on Render / Docker Host** (`backend/Dockerfile` + `render.yaml`): Runs FastAPI + RapidOCR + MiniLM-L6-v2 + ChromaDB on a persistent `/data` volume with health check `GET /api/ready`.
3. **Each User's Windows Desktop**: Runs `windows_excel_agent/excelflow_agent.py` connecting outbound over TLS (`wss://<backend>/api/agent/ws`) to drive local Microsoft Excel Desktop safely behind firewalls/NAT.

---

## Automated Verification & Evaluation Results

All suites use isolated temporary databases and ChromaDB stores (`python -m py_compile`, `npx vite build`, E2E suite, stress/evaluation suite, live COM, and live agent WS bundle probe):

1. **Core E2E Suite** (`tests/test_doc_to_excel_e2e.py`):
   - **7 Sandboxed E2E Tests** (`test_01`–`test_05`, `test_07`, `test_08`): **7/7 Passed (`OK` in 80.836s)**.
   - **Live Microsoft Excel COM Test** (`test_06_live_open_microsoft_excel_xlwings_com`): **Passed (`OK` in 17.815s)** against installed Excel Desktop.
2. **Extreme Stress & Quality Evaluation Suite** (`tests/stress_and_quality_suite.py`):
   - **4/4 Suites Passed (`OK` in 137.555s)**:
     - Multi-page Digital PDF scale (`1p=27.194s` incl. cold AI warmup, **`10p=3.081s`**, **`50p=13.845s`**, **`100p=36.389s`**)
     - Table Primary ID Recall: **`100.00%`** | Excel Cell Verification Fidelity: **`100.00%`**
     - Clean OCR Token Accuracy: **`100.00%`** | Sample CER: **`0.0`** | 3-Frame TIFF: **`3 pages`**
     - AES-256 Encrypted PDF handling (`422 PASSWORD_REQUIRED` -> `200 completed`), 90°-rotated & noisy image OCR, blank/corrupt PDF resilience
     - 2-User Multi-Tenant Auth Isolation + 2 Concurrent Remote Windows Agent WebSockets + Remote Download Streaming
     - Bidirectional Sync (`App -> Excel`, `Excel -> App` pull) + Three-Way Conflict Detection & `keep_app` Resolution
3. **Standalone Windows Agent Bundle Live Probe**:
   - Extracted `ExcelFlow_Windows_Agent.zip` (`25,499 bytes`), paired via live `/api/agent/pair`, connected over WebSocket to `uvicorn`, created workbook, synced PDF rows (`['SIG-901', 'SIG-902']`), and streamed `.xlsx` download (`6,096 bytes`).

---

## Troubleshooting & Known Limitations

- **Microsoft Excel COM unavailable in headless/Linux cloud hosts**: Expected on Linux containers (e.g., Render/Docker). Pair and run `windows_excel_agent/excelflow_agent.py` on the user's Windows Desktop to bridge COM automation over WebSocket.
- **Excel file locked while editing manually**: Close open cell-edit mode in Excel (press `Enter` or `Esc`) if a write reports HTTP `423`, or let ExcelFlow queue/update cleanly via `xlwings` COM.
- **First startup offline without cached MiniLM weights**: Set `HF_HUB_OFFLINE=1` / `TRANSFORMERS_OFFLINE=1` only when `all-MiniLM-L6-v2` is already cached locally; online environments download it automatically on first boot.
- **SQLite concurrency**: Default single-node deployments use SQLite (`WAL` mode + 30s timeout). High-concurrency multi-worker deployments should configure PostgreSQL (`asyncpg`).
