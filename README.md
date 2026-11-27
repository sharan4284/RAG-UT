# Intelligent Multimodal RAG Automation

An enterprise-grade multimodal document understanding, computer vision, and automated spreadsheet generation platform. Built with **FastAPI**, **PyMuPDF**, **OpenCV**, **OpenPyXL**, and **React (Vite)**.

Unlike basic PDF-to-text converters, this system understands **complex technical diagrams, circuit schematics, engineering drawings, flowcharts, multidimensional tables, and scanned pages**, automatically extracts structured parameters, and organizes everything into **publication-ready multi-worksheet Excel workbooks**.

---

## 🏗️ System Architecture

```
                                  [Uploaded Document]
                               (PDF, Scanned, JPG, PNG)
                                          │
                                          ▼
                               ┌─────────────────────┐
                               │ File Classification │
                               └──────────┬──────────┘
                                          │
                  ┌───────────────────────┴───────────────────────┐
                  ▼                                               ▼
         [Digital / Text PDF]                            [Scanned / Image]
                  │                                               │
       ┌──────────┴──────────┐                         ┌──────────┴──────────┐
       │ PyMuPDF Text Stream │                         │ OpenCV Preprocess   │
       │ Layout Decomposition│                         │ & Pytesseract OCR   │
       └──────────┬──────────┘                         └──────────┬──────────┘
                  │                                               │
                  └───────────────────────┬───────────────────────┘
                                          │
                     ┌────────────────────┼────────────────────┐
                     ▼                    ▼                    ▼
             [Table Extraction]  [Diagram Detection]  [Symbol & Arrow Logic]
             Row/Col Matrix Grid  Contour Shapes/Hough Signal Flow & Buses
                     │                    │                    │
                     └────────────────────┼────────────────────┘
                                          │
                                          ▼
                        ┌───────────────────────────────────┐
                        │    Multimodal Information Fusion  │
                        │ & Dense Semantic Vector Indexing  │
                        └─────────────────┬─────────────────┘
                                          │
                  ┌───────────────────────┴───────────────────────┐
                  ▼                                               ▼
      ┌───────────────────────┐                       ┌───────────────────────┐
      │ Structured Extraction │                       │    Interactive RAG    │
      │  - Component IDs      │                       │       Assistant       │
      │  - Measurements & Unit│                       │  - Grounded QA        │
      │  - Specifications     │                       │  - Symbol Query       │
      │  - Connections & Steps│                       │  - Page Citations     │
      └───────────┬───────────┘                       └───────────────────────┘
                  │
                  ▼
      ┌───────────────────────┐
      │ Automated Multi-Tab   │
      │ Excel Generation      │
      │  - Executive Summary  │
      │  - All Extracted Data │
      │  - Category Tabs      │
      │  - Confidence Audit   │
      └───────────────────────┘
```

---

## ✨ Key Features

### 1. Advanced Document & Visual Understanding
- **Digital & Scanned PDFs**: Automatic scanned page detection with adaptive OpenCV thresholding and OCR fallback.
- **Complex Diagrams & Schematics**: Contour polygon approximation detects shapes (rectangles, circles, decision diamonds).
- **Signal Pathways & Connections**: Hough transform line detection matches lines and directed arrows to component bounding boxes (`Comp_A -> Comp_B`).
- **Technical Symbols**: Identifies electronics symbols (`R`, `C`, `U`, `IC`, `SW`, `GND`, `VCC`, `LED`, `D`).
- **Structured Table Extraction**: Preserves rows, columns, numerical values, and header units.

### 2. Intelligent Structured Data Extraction
- **Measurements & Units**: Automatic regex & contextual NLP captures numbers and units (`mm`, `cm`, `V`, `mA`, `kW`, `Ω`, `kΩ`, `°C`, `psi`, `bar`, `rpm`, `Hz`, etc.).
- **Physical Dimensions**: Extracts multi-axis dimension expressions (e.g. `220 x 145 x 65 mm`).
- **Key-Value Specifications**: Captures technical specs (e.g. `Operating Voltage: 24V DC`, `Peak Power = 85W`).
- **Process Steps**: Sequenced operations (e.g. `Step 1: Surface Preparation`, `Step 2: Robotic SMT Assembly`).
- **Duplicate Detection & Confidence Scoring**: Deduplicates entries and scores extraction reliability (0.0 – 1.0).

### 3. Automated Publication-Ready Excel Workbooks
- **Executive Summary Sheet**: High-level KPI cards, document metadata, and category breakdown.
- **Master All Extracted Data Sheet**: Complete inventory with auto-filters, frozen headers, and color-coded confidence indicators (Green $\ge 80\%$, Yellow $50-79\%$, Red $< 50\%$).
- **Categorized Worksheets**: Auto-creates individual tabs for `Components`, `Measurements`, `Specifications`, `Connections`, `Bill of Materials`, and `Process Steps`.
- **Verification Audit Sheet**: Flags low-confidence records ($< 80\%$) or missing values for immediate engineering review.
- **Auto-Fitted Columns**: Dynamic cell width adjustment ensuring zero text clipping.

### 4. Grounded Multimodal RAG Assistant
- Answers natural-language technical inquiries with **exact document name and page number references**.
- **Specialized Direct Query Handlers**:
  - *"Extract all measurements"* $\rightarrow$ Compiles tabular list of parameters, values, and units.
  - *"Identify all symbols in this document"* $\rightarrow$ Lists symbols, component designators, and confidence.
  - *"What are the connections between these components?"* $\rightarrow$ Lists directional pathways and signal links.
  - *"Explain this diagram"* $\rightarrow$ Synthesizes computer vision decomposition.
  - *"Extract all tables"* $\rightarrow$ Formats Bill-of-Materials and tabular matrix rows.

### 5. Enterprise Frontend (10 Full Sections)
1. **Dashboard**: Live KPI statistics, recent documents table, and system health status.
2. **Document Upload**: Drag-and-drop zone with format detection and progress tracking.
3. **Document Library**: Filterable library with search, status badges, and quick action buttons.
4. **Processing Pipeline**: Live 8-stage stepper showing real-time background execution.
5. **Diagram Analysis**: Visual gallery displaying extracted graphics, shape breakdowns, and connectivity graphs.
6. **Extracted Data**: Interactive table with category pills, search filters, and **inline cell editing**.
7. **Excel Preview**: Live spreadsheet viewer with tab switching matching the generated `.xlsx`.
8. **AI Assistant**: RAG chat with document scope selector, suggested prompt chips, and citations.
9. **Processing History**: Chronological event audit log with timestamps and telemetry logs.
10. **Settings**: Multimodal model preferences, vision pipeline options, and Excel styling themes.
- **Dark & Light Themes**: Seamless instant toggle persisted to browser storage.

---

## 🚀 Quick Start Guide

### Prerequisites
- **Python 3.10+**
- **Node.js 18+**

### Option A: One-Click Launch (Windows)
Double-click `start.bat` in the project root:
```bat
start.bat
```
This automatically launches:
- **FastAPI Backend**: `http://localhost:8000`
- **React Frontend**: `http://localhost:5173`
- **Interactive Swagger Docs**: `http://localhost:8000/docs`

---

### Option B: Manual Setup

#### 1. Backend Setup
```bash
cd backend
pip install -r requirements.txt
pip install reportlab
cp .env.example .env
python -m uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
```

#### 2. Frontend Setup
```bash
cd frontend
npm install
npm run dev
```

#### 3. Generate Test Dataset
```bash
python demo_data/create_demo_images.py
python demo_data/create_demo_pdfs.py
```

#### 4. Run Pipeline Integration Test
```bash
python test_pipeline.py
```

---

## 📁 Project Structure

```
RAG UT/
├── backend/
│   ├── app/
│   │   ├── api/
│   │   │   └── routes.py              # REST API Endpoints
│   │   ├── core/
│   │   │   ├── config.py              # Settings & Environment
│   │   │   └── database.py            # Async SQLite & SQLAlchemy Engine
│   │   ├── models/
│   │   │   ├── database_models.py     # ORM Entities (Document, ExtractedData, etc.)
│   │   │   └── schemas.py             # Pydantic Schemas
│   │   ├── services/
│   │   │   ├── diagram_analyzer.py    # OpenCV Computer Vision & Symbol Detector
│   │   │   ├── embeddings.py          # Vector Database & Dense Semantic Vectorizer
│   │   │   ├── extraction.py          # Structured Extraction & Classification
│   │   │   ├── excel_generator.py     # OpenPyXL Styled Multi-Tab Generator
│   │   │   ├── processing.py          # End-to-End Multimodal Orchestrator
│   │   │   └── chat.py                # Grounded RAG Assistant Service
│   │   ├── utils/
│   │   │   └── helpers.py             # Utilities & File Sanitization
│   │   └── main.py                    # FastAPI Entrypoint & Middleware
│   ├── requirements.txt               # Backend Python Dependencies
│   └── .env.example                   # Environment Configuration Template
├── frontend/
│   ├── src/
│   │   ├── components/                # Reusable UI Widgets
│   │   ├── pages/
│   │   │   ├── Dashboard.jsx          # KPI Metrics & Recent Activity
│   │   │   ├── Upload.jsx             # Drag & Drop File Ingestion
│   │   │   ├── Documents.jsx          # Document Library & Actions
│   │   │   ├── Processing.jsx         # 8-Stage Pipeline Live Stepper
│   │   │   ├── DiagramAnalysis.jsx    # Visual CV Gallery & Decomposition
│   │   │   ├── ExtractedData.jsx      # Tabular Records & Inline Editing
│   │   │   ├── ExcelPreview.jsx       # Multi-Tab Spreadsheet Preview
│   │   │   ├── Assistant.jsx          # RAG Chatbot with Page Citations
│   │   │   ├── History.jsx            # Event Audit Trail
│   │   │   └── Settings.jsx           # Platform Configuration
│   │   ├── services/
│   │   │   └── api.js                 # Axios API Client
│   │   ├── styles/
│   │   │   └── index.css              # Dark/Light Theme CSS System
│   │   ├── App.jsx                    # Navigation Shell & Router
│   │   └── main.jsx                   # React Entrypoint
│   ├── package.json                   # Frontend Dependencies
│   └── vite.config.js                 # Vite Bundler & Reverse Proxy
├── demo_data/
│   ├── create_demo_images.py          # Generates schematics, flowcharts & tables
│   ├── create_demo_pdfs.py            # Generates technical specs, BOMs, & scanned PDFs
│   ├── technical_spec.pdf             # Spec with component IDs, measurements, & tables
│   ├── electrical_components.pdf      # Complete 15-row Bill of Materials
│   ├── process_document.pdf           # Assembly line steps & QC limits
│   ├── mixed_content.pdf              # Mixed text, telemetry, & embedded diagrams
│   ├── scanned_spec.pdf               # Simulated legacy scanned document
│   ├── flowchart.png                  # Process control diagram
│   └── circuit_diagram.png            # Precision DC voltage regulator schematic
├── test_pipeline.py                   # Automated Integration Verification Test
├── start.bat                          # One-Click Launch Script
├── setup.bat                          # One-Click Setup Script
└── README.md                          # Comprehensive Documentation
```

---

## 🧪 Included Demo Dataset

| File | Type | Content Extracted |
| --- | --- | --- |
| `technical_spec.pdf` | Digital PDF | Dimensions (`220 x 145 x 65 mm`), Specs (`24V DC`, `450mA`), Component IDs (`U1`, `R1`, `C1`), Connections (`J1 -> 24V`), Specs Table |
| `electrical_components.pdf` | Table-Heavy PDF | 15-item Bill of Materials with unit prices, suppliers, tolerances, and quantities |
| `process_document.pdf` | Procedural PDF | 8 numbered assembly process steps, torque/pressure specs, quality limits table |
| `circuit_diagram.png` | Electrical Schematic | Components (`R1`, `C1`, `R2`, `V1`, `GND`), wiring connections, voltage values |
| `flowchart.png` | Process Flowchart | Start/End terminals, process blocks, decision diamond, branch pathways |
| `data_table.png` | Visual Matrix | Image-based component rating grid parsed via computer vision |
| `scanned_spec.pdf` | Scanned Document | Hydraulic valve pressures (`250 bar`, `600 bar`), flow rates (`120 L/min`), torque specs |

---

## 🔒 Security & Data Integrity
- All uploaded files are stored safely in dedicated document-specific sandboxes.
- Database records use parameterized queries with SQLAlchemy ORM preventing SQL injection.
- Complete audit logging on every stage transition in `ProcessingLog`.
