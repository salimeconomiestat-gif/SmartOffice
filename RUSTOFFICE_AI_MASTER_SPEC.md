# SmartOffice+ — Unified Master Architecture & Global Innovation Specification

> **Document Purpose:** Single unified engineering, product, security, brand, and competition-readiness specification synthesizing the core Microsoft-Office-parity engine, Enterprise AI Studios, the 5 Global Innovation Pillars, the 5 Signature Innovations, and the official **SmartOffice+** visual identity (*"Work Smarter. Create More. Achieve Greater."*).

---

## 1. Executive Vision & Core Mission

**SmartOffice+** *(formerly RustOffice AI)* is an independent, open-source, local-first intelligent productivity platform uniting:

- Full document, spreadsheet, presentation, PDF, and Markdown/HTML authoring
- Deterministic statistical & econometric computing (OLS, HC1 Robust SE, VIF, Durbin-Watson, Breusch-Pagan, ANOVA, Welch t-test, Jarque-Bera, Correlation)
- A local SQLite + FTS5 knowledge base, Read/Write Database Studio, Research Reference Library, BI Dashboards, and SVG Diagram Studio
- A Verifiable AI Agent & Cross-Document Intelligence Graph with **Local-First Private / Offline Deterministic Mode** and **Cloud Gemini Hybrid Mode**
- Model Context Protocol (`MCP` JSON-RPC 2.0) interoperability for external engineering & AI agents

### Guiding Engineering Principles

1. **Verifiable Truthfulness**: Quantitative calculations (formulas, regressions, p-values, variance) execute in deterministic TypeScript/numeric engines—never delegated to probabilistic LLM guessing.
2. **Evidence & Citation Integrity**: Every AI insight and research synthesis binds to stored workspace records, source chunks, or verified bibliographic entries in `provenance_ledger`.
3. **Local-First Sovereignty**: All primary workspace state resides locally in SQLite (`data/rustoffice.db` and `data/sandbox_studio.db`), and users can toggle **Offline Private Mode** to disable outbound AI API calls at any time.
4. **Honest Scope & Compatibility**: Native Rust/Tauri 2 binary packaging and AES-256 PDF export are explicitly tracked in the Feature Control Center (`Not Implemented` in browser/Node runtime) rather than simulated.

---

## 2. The Five Global Innovation Pillars

1. **Pillar 1 — Multi-Document Autonomous AI Productivity**: End-to-end orchestration across Word, Excel, PowerPoint, PDF, SQLite, Research Citations, and Kanban Tasks through 10 specialized Agent Modes and the flagship *"From Research to Decision"* pipeline.
2. **Pillar 2 — Local-First Privacy & Offline AI Sovereignty**: Dual execution modes (**Offline Deterministic Mode** using SQLite FTS5, chunked TF retrieval, extractive summarization, and local econometric solvers vs. **Hybrid Cloud Gemini Mode**) with zero silent background exfiltration.
3. **Pillar 3 — Unified Engineering & Research Workspace**: Eliminates copy-paste fragility between literature libraries, spreadsheets, statistical regressions, executive memos, slide decks, and SQLite databases.
4. **Pillar 4 — Verifiable & Reproducible AI Provenance**: Every AI-assisted synthesis or multi-step artifact logs its input sources, deterministic computation results, model/mode metadata, and step trace into `provenance_ledger` and `agent_logs`.
5. **Pillar 5 — Universal Multilingual Accessibility**: Native RTL/LTR typesetting and full UI localization across **English (`en`)**, **French (`fr`)**, **Arabic (`ar` RTL)**, **Spanish (`es`)**, **Chinese (`zh`)**, and **German (`de`)**, paired with a keyboard-first `Ctrl+K` / `Cmd+K` Universal Command Palette.

---

## 3. Five Signature Innovations

### 3.1 Flagship Orchestrator — *"From Research to Decision"*
A unified one-click pipeline (`POST /api/innovation/flagship-demo`) that:
1. Ingests workspace spreadsheets (`xlsx`), qualitative reports (`docx`/`pdf`), and bibliographic references (`research_references`).
2. Executes deterministic descriptive statistics and Multiple OLS regression (`runMultipleOls` with White HC1 robust SE and VIF diagnostics) directly over numeric dataset columns.
3. Synthesizes a cross-linked **Word Scientific Report (`.docx`)**, an editable **PowerPoint Executive Presentation (`.pptx`)** with embedded data charts/tables and speaker notes, and a structured **Markdown/PDF Executive Brief (`.md`)**.
4. Records verifiable lineage inside `provenance_ledger` and wires live links into the Document Intelligence Graph.

### 3.2 Universal Document Intelligence Graph
Interactive cross-document graph (`GET /api/graph`) automatically resolving nodes and edges across:
- **Documents** (`docx`, `xlsx`, `pptx`, `pdf`, `md`)
- **Spreadsheets & Calculated Formulas**
- **Research Citations** (`research_references`)
- **Workspace Tasks** (`workspace_tasks` via `linked_doc_id`)
- **Provenance Audits** (`provenance_ledger`)

Users filter by entity type, inspect edges/summaries, and jump straight to any source artifact in one click.

### 3.3 Verifiable AI & Provenance Ledger
SQLite-backed audit table (`provenance_ledger`) storing:
- `source_type` & `source_ref` (exact workbook, citation keys, or FTS5 chunks)
- `target_doc_id` (generated report/deck/task)
- `calculation_summary` (exact deterministic OLS R², coefficients, F-stat, or formula sums)
- `model_used` (`offline-deterministic-engine` or `gemini-4-hydrogen` / `gemini-3.5-flash-lite`)
- `offline_mode` boolean audit flag and ISO timestamp

### 3.4 Local-First Private / Offline Mode
When toggled ON (header control or AI panel), `/api/ai/chat`, `/api/knowledge/ask`, and `/api/innovation/flagship-demo` short-circuit external Gemini calls and execute 100% locally via SQLite FTS5, chunked relevance scoring, extractive answer synthesis, and deterministic econometric/formula computation.

### 3.5 Global Command Palette & 6-Language Localization
- `Ctrl+K` / `Cmd+K` modal jumping instantaneously to any document, Enterprise Studio, file creator, language locale, theme, Offline/Cloud toggle, or Flagship Demo.
- Full localization dictionary covering 6 languages (`en`, `fr`, `ar`, `es`, `zh`, `de`) with dynamic `dir="rtl"` / `dir="ltr"` switching.

---

## 4. Technical Architecture (Current Web/Node Runtime & Target Rust/Tauri 2 Blueprint)

| Layer | Current Implemented Runtime (`port 3000`) | Target Native Desktop Architecture (Rust / Tauri 2) |
| :--- | :--- | :--- |
| **Frontend UI** | React 19 + TypeScript + Vite + Tailwind CSS v4 + Lucide | Same modular React/TS codebase hosted in Tauri WebView |
| **Database & Search** | `node:sqlite` (`DatabaseSync`) + FTS5 `unicode61` (`data/rustoffice.db`, `data/sandbox_studio.db`) | SQLx + SQLite + FTS5 compiled statically in Rust |
| **Office Parsing & Export** | `docx`, `mammoth`, `xlsx`, `pptxgenjs`, `jszip`, `pdf-lib`, `pdfjs-dist` | Native Rust OOXML (`quick-xml` / `zip`) + `lopdf`/`pdfium` + Web export fallback |
| **Econometrics & Formulas** | Pure TypeScript recursive parser (`60+` functions) & Gauss-Jordan OLS/HC1/VIF solver | High-precision `nalgebra` / `ndarray` Rust backend exposed via Tauri IPC |
| **Sandboxed Macros** | Node `vm.createContext` with explicit confirmation & 300ms timeout | `boa_engine` / WASM sandboxed runtime |
| **AI & MCP Bridge** | `@google/genai` server proxy + Offline Deterministic engine + `POST /api/mcp` JSON-RPC 2.0 | Local `llama.cpp` / ONNX GGUF + Cloud Gemini hybrid + stdio/HTTP MCP server |

---

## 5. Phased Implementation Roadmap (6 Milestones)

| Milestone | Scope | Primary Deliverables | Status |
| :--- | :--- | :--- | :--- |
| **M1: Core Office Parity** | Word, Excel, PowerPoint, PDF, Markdown/HTML | Ribbons, OOXML/PDF round-trips, 60+ formulas, FTS5 persistence | Implemented |
| **M2: Enterprise Studios** | SQLite Studio, Research Library, BI, Diagrams, Automation, MCP | Sandbox SQL, 5 citation styles, OLS/HC1/VIF, Kanban, RAG, JSON-RPC 2.0 | Implemented |
| **M3: Innovation Hub & Graph** | Intelligence Graph, Provenance Ledger, Flagship Pipeline | `provenance_ledger`, `/api/graph`, *"From Research to Decision"* pipeline | Implemented |
| **M4: Offline & Global UX** | Offline AI mode, 6-language i18n, `Ctrl+K` Command Palette | Zero-network AI fallback, `en/fr/ar/es/zh/de`, measured benchmarks | Implemented |
| **M5: Native Rust/Tauri 2** | Native Rust IPC bridge, `lopdf` AES-256 PDF encryption, `.docx` `<w:ins>` XML | Desktop installers (`.msi`, `.dmg`, `.AppImage`) | Planned (Tracked in Matrix) |
| **M6: Real-Time Collaboration** | Multi-device CRDT document sync & shared cursors | Yjs / Automerge WebSocket sync layer | Planned (Tracked in Matrix) |

---

## 6. Security & OWASP Engineering Alignment

SmartOffice+ is engineered in alignment with **OWASP Top 10 / ASVS** principles (note: this project does not claim formal external ISO 27001 or SOC 2 certification):

- **Secret Isolation**: `GEMINI_API_KEY` is read strictly on the Node.js server via `process.env`; never shipped to client bundles.
- **SQL Safety**: `Database Studio` enforces strict Read-Only validation (`SELECT`/`WITH`/`PRAGMA`/`EXPLAIN` only, mutating statement rejection) on workspace metadata (`workspace_ro`), isolating DDL/DML experiments inside `sandbox_studio.db` (`sandbox_rw`) while blocking `ATTACH`/`LOAD_EXTENSION`.
- **Sandboxed Macro Consent**: JavaScript workflow macros execute inside an isolated `node:vm` context with a 300ms timeout and require explicit user authorization (`confirmedSandbox: true`).
- **XSS Mitigation**: Markdown/HTML preview and document previews sanitize `<script>` tags and inline event handlers.
- **Immutable Verification Separation**: Production features vs. Innovation Lab tools are transparently separated inside the UI, with no invented telemetry or fabricated metrics.

---

## 7. Verification & Quality Assurance Strategy

The integrated **Feature Control Center** executes 9 live automated checks directly inside the running runtime:
1. 10-Function Excel Formula verification (`SUM`, `VLOOKUP`, `XLOOKUP`, `PMT`, `CORREL`, `DATEDIF`, `TEXTJOIN`)
2. Econometrics & Statistics invariance (`OLS β`, `R²`, `VIF`, IQR outliers, `ANOVA F`, `Welch t-test`)
3. Word `.docx` OOXML generation & `mammoth` round-trip parsing
4. Excel `.xlsx` multi-sheet binary serialization & re-read
5. PowerPoint `.pptx` 16:9 OOXML ZIP XML verification
6. PDF `pdf-lib` metadata, 90° rotation, and AcroForm `TextField`/`CheckBox` reload
7. SQLite health & MCP JSON-RPC 2.0 `tools/list` bridge
8. Enterprise APIs (Sandbox SQL, Research References, Tasks, Workflows, Knowledge RAG)
9. Global Innovation Suite (`GET /api/graph`, `GET /api/provenance`, Offline RAG, and Flagship *"From Research to Decision"* execution)
10. National Development Intelligence Lab, GIS GeoJSON (`GET /api/devlab/regions`, `POST /api/devlab/simulate`), Contradiction Audit (`GET /api/innovation/contradictions`), Granger Causality & ARIMA(1,1,0)

---

## 8. National Development Intelligence Lab, Spatial GIS & Feature Governance (Next-Gen Expansion)

### 8.1 Dedicated National Development Intelligence Lab & Spatial GIS Studio (`NationalDevLabStudio.tsx`)
- **Regional Indicator Persistence (`national_dev_regions`)**: SQLite-backed CRUD endpoints (`GET/POST /api/devlab/regions`, `DELETE /api/devlab/regions/:id`) storing regional profiles (`region_code`, `gdp_growth_pct`, `unemployment_pct`, `inflation_pct`, `public_investment_musd`, `digital_index`, `population_m`, `latitude`, `longitude`) and exporting RFC 7946 **GeoJSON FeatureCollection** layers.
- **Interactive Choropleth Spatial Explorer**: Dynamic SVG projection plotting regional corridors colored across 4 layers (`Composite Dev Score`, `Unemployment %`, `Digital Index`, `Public Investment`) with spatial gap-to-leading disparity tables.
- **3-Scenario Economic Policy Simulator (`econSimEngine.ts`)**: Simulates **Optimistic**, **Baseline**, and **Pessimistic** trajectories over a 2–8 year horizon driven by 4 policy levers (`publicInvestmentDeltaPct`, `digitalAccelerationPts`, `structuralReformIntensity`, `externalDemandShockPct`), paired with a live cross-regional Multiple OLS fit (`GDP Growth ~ Digital Index + Investment per Capita`).
- **Explicit Scientific Transparency**: Every simulation explicitly displays its calibrated equations, structural multipliers, calibration assumptions, and analytical limitations rather than presenting synthetic forecasts as guaranteed outcomes.
- **One-Click Policy Deliverables (`POST /api/devlab/deliverables`)**: Generates a cross-linked **Word Policy Simulation Report (`.docx`)** and **PowerPoint Briefing Deck (`.pptx`)** logged to `provenance_ledger`.

### 8.2 Time-Series Econometrics Extensions (`econometricsEngine.ts`)
- **`runGrangerCausalityTest(ySeries, xSeries, lags)`**: Computes restricted AR($p$) vs. unrestricted VAR($p$) regressions via exact Gauss-Jordan inversion to evaluate incremental predictive F-statistics and p-values.
- **`runArima110Forecast(series, horizon)`**: Estimates first-differenced AR(1) dynamics ($\Delta y_t = \mu + \phi \Delta y_{t-1} + \varepsilon_t$), in-sample residual RMSE, and multi-step out-of-sample projections with 95% confidence bounds.

### 8.3 Flagship "One Project, Many Deliverables" & Contradiction Detector (`GET /api/innovation/contradictions`)
Integrated into `IntelligenceGraphStudio.tsx`, automatically scans `provenance_ledger` and workspace documents for:
- **Stale Deliverables**: Generated `.docx`/`.pptx`/`.md` outputs whose `updated_at` timestamp trails behind updated source workbooks (`stale_deliverable`).
- **Duplicate Titles**: Conflicting files sharing normalized titles (`duplicate_title`).
- **Uncited Reports**: Analytical Word documents (>80 words) lacking verified bibliographic references (`citation_gap`).

### 8.4 Accessibility & Section 19 Feature Governance
- **Accessibility Controls**: Persisted **Text Scale** (`100%` / `110%` / `120%`) and **High-Contrast Mode** (`ro-contrast` + `ro-font-scale`), plus keyboard-visible focus rings and full RTL/LTR support across 6 languages.
- **Feature Governance Matrix**: Tracks every capability's **Tier**, **Module**, **Status** (`Implemented`, `Partially Supported`, `In Progress`, `Not Implemented`), **Test Verification Status**, and **Known Limitations** directly inside `FeatureMatrixView.tsx`.

---

## 9. Official Brand Identity & Custom Icon System (`BRAND_GUIDELINES.md`)

- **Product Identity**: **SmartOffice+** — *"Work Smarter. Create More. Achieve Greater."* (*"The Next-Generation Intelligent Office Suite."*).
- **Color Palette**: Deep Navy (`#07152F`), Electric Blue (`#1677FF`), Cyan (`#16C8F4`), Royal Purple (`#773BFF`), Premium Gold (`#F5B942`), White (`#FFFFFF`).
- **Complete Vector & Binary Asset Pack (`/public/brand/`)**: 35 production assets including light/dark/monochrome SVG & PNG lockups, cross-platform Windows `.ico` / macOS 1024px / Linux 512px icons, installer banners, splash screens, browser favicons, and document/presentation branding masters.
- **23-Icon SVG System (`SmartIcons.tsx`)**: Uniform 24×24 grid, `1.8px` rounded strokes, and module badges showcased inside `BrandStudioView.tsx`, paired with `StartupSplash.tsx` and `AboutModal.tsx`.
