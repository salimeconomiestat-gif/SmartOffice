<div align="center">

<img src="src/assets/images/smartoffice_banner_1798060742912.jpg" alt="SmartOffice+ Banner — Work Smarter. Create More. Achieve Greater." width="100%" />

<br />
<br />

<img src="src/assets/images/smartoffice_logo_1798060744990.jpg" alt="SmartOffice+ App Logo" width="96" />

# SmartOffice+

### *The Next-Generation Intelligent Office Suite*
**Work Smarter. Create More. Achieve Greater.**

**Developed by Slimani Salim**

<p>
  <img src="https://img.shields.io/badge/Developed%20by-Slimani%20Salim-F5B942?style=for-the-badge" alt="Developed by Slimani Salim" />
  <img src="https://img.shields.io/badge/Node.js-%E2%89%A522.5%20(node%3Asqlite)-339933?style=for-the-badge&logo=node.js&logoColor=white" alt="Node.js >= 22.5" />
  <img src="https://img.shields.io/badge/React-19-1677FF?style=for-the-badge&logo=react&logoColor=white" alt="React 19" />
  <img src="https://img.shields.io/badge/TypeScript-Strict-3178C6?style=for-the-badge&logo=typescript&logoColor=white" alt="TypeScript" />
  <img src="https://img.shields.io/badge/AI-Offline%20%2B%20Gemini%20Hybrid-773BFF?style=for-the-badge" alt="Hybrid AI" />
  <img src="https://img.shields.io/badge/MCP-JSON--RPC%202.0-16C8F4?style=for-the-badge" alt="MCP JSON-RPC 2.0" />
</p>

</div>

---

## Table of Contents

- [Overview](#overview)
- [Five Global Innovation Pillars](#five-global-innovation-pillars)
- [Core Office Suite Modules](#core-office-suite-modules)
- [Enterprise, Scientific & AI Studios](#enterprise-scientific--ai-studios)
- [Tech Stack & Architecture](#tech-stack--architecture)
- [Project Structure](#project-structure)
- [Prerequisites](#prerequisites)
- [Installation & Quick Start](#installation--quick-start)
- [Environment Configuration](#environment-configuration)
- [Available Scripts](#available-scripts)
- [API & MCP Overview](#api--mcp-overview)
- [Security & Local-First Privacy](#security--local-first-privacy)
- [Brand Identity & Assets](#brand-identity--assets)
- [Author & Credits](#author--credits)

---

## Overview

**SmartOffice+** *(formerly RustOffice AI)* is an independent, local-first intelligent office and analytical productivity suite built with **React 19**, **TypeScript**, **Tailwind CSS v4**, **Express**, and **SQLite (`node:sqlite` + FTS5)**.

It brings together full-featured **Word (`.docx`)**, **Excel (`.xlsx`)**, **PowerPoint (`.pptx`)**, **PDF**, and **Markdown/HTML** editors alongside **deterministic statistical & econometric computing**, a **Read/Write SQLite Studio**, an **Academic Research Reference Library**, **BI Dashboards**, **Spatial GIS Policy Simulation**, an **MCP JSON-RPC 2.0 Server**, and a **Verifiable Hybrid AI Engine** capable of running either **100% Offline** (deterministic local retrieval & computation) or in **Cloud Gemini Hybrid Mode**.

---

## Five Global Innovation Pillars

1. **Multi-Document Autonomous AI Productivity** — Orchestrates workflows across Word, Excel, PowerPoint, PDF, SQLite, Research Citations, and Kanban Tasks, anchored by the one-click **"From Research to Decision"** pipeline (`POST /api/innovation/flagship-demo`).
2. **Local-First Privacy & Offline AI Sovereignty** — Primary workspace state lives locally in `data/rustoffice.db` and `data/sandbox_studio.db`. Toggling **Offline Private Mode** short-circuits external API calls and executes locally via SQLite FTS5, extractive synthesis, and deterministic numeric engines.
3. **Unified Engineering & Research Workspace** — Eliminates copy-paste fragility between bibliographic libraries, live formulas, econometric regressions, executive memos, slide decks, and relational databases.
4. **Verifiable & Reproducible AI Provenance** — Quantitative metrics execute deterministically in TypeScript/numeric engines (never guessed by LLMs), with every synthesis step logged to `provenance_ledger` and `agent_logs`.
5. **Universal Multilingual Accessibility** — Full localization across **6 languages** (`en`, `fr`, `ar` RTL, `es`, `zh`, `de`), dynamic `dir="rtl"` / `dir="ltr"` switching, High-Contrast mode, text scaling (`100%` / `110%` / `120%`), and a `Ctrl+K` / `Cmd+K` **Universal Command Palette**.

---

## Core Office Suite Modules

### 1. Smart Writer (`DocxEditor.tsx` & `src/components/writer/`)
- **Microsoft Word-Parity Ribbon Interface**: `File` Backstage view, `Home`, `Insert`, `Draw`, `Design`, `Layout`, `References`, `Mailings`, `Review`, `View`, and `Academic AI`.
- **Precision Print Layout & Auto-Pagination**: Interactive horizontal & vertical rulers (`WordRulerAndParagraphDialog.tsx`) with draggable indent/tab markers, Paragraph settings dialog, fixed Layout-governed page boundaries (`A3`, `A4`, `A5`, `B5`, `Letter`, `Legal`, Portrait/Landscape, Margins), automatic content overflow splitting, seamless `Enter`-at-page-end new page creation, and `Ctrl + Mouse Wheel` / toggleable Wheel Zoom (`40%–250%`).
- **Academic & Mailings Tools**: Citation insertion & bibliographies (`APA`, `MLA`, `Chicago`, `Harvard`, `IEEE`, `Vancouver`, `Springer`), Track Changes & Reviewing Pane, Mail Merge (`Envelopes`, `Labels`, Excel data-source merge), and round-trip import/export (`.docx` via `docx` & `mammoth`, `.pdf`, `.html`, `.md`, `.txt`, `.bib`, `.ris`).

### 2. Smart Sheets (`SheetsEditor.tsx` & `src/components/sheets/`)
- **Multi-Sheet Formula Engine (`formulaEngine.ts`)**: `60+` recursive Excel-compatible functions including `SUM`, `AVERAGE`, `IF`, `VLOOKUP`, `XLOOKUP`, `INDEX/MATCH`, `PMT`, `CORREL`, `DATEDIF`, `TEXTJOIN`, and conditional formatting.
- **Visualizations & Smart Curves**: Multi-series interactive charting (`AdvancedChartsSuite.tsx`, `SmartCurvesPanel.tsx`).
- **Quantitative & Econometric Laboratories**:
  - **Pro Econometrics Lab (`proEconometricsEngine.ts`, `econometricsEngine.ts`)**: Multiple OLS, White HC1 robust standard errors, VIF multicollinearity diagnostics, Durbin-Watson, Breusch-Pagan, ANOVA, Welch *t*-test, Jarque-Bera, and IQR outlier detection.
  - **Advanced Time-Series Lab (`advancedEconometricsRegistry.ts`)**: Granger Causality tests and `ARIMA(1,1,0)` multi-step forecasting with confidence intervals.
  - **Economic Analysis Center & Smart Sheets AI**: AI-assisted workbook generation and strictly grounded numeric interpretation.

### 3. Smart Slides (`SlidesEditor.tsx` & `src/components/slides/`)
- **16:9 Presentation Authoring**: Interactive slide canvas, Canva-style editing panel (`CanvaToolPanel.tsx`), custom themes, Brand Kits, and reusable template galleries (`SlideDesignGallery.tsx`).
- **Native Data & Diagrams**: Embedded SVG chart and diagram renderers (`SlideChartRenderer.tsx`, `SlideDiagramRenderer.tsx`) plus Presentation Quality Checker (`SlideQualityModal.tsx`).
- **Slides Multi-Agent AI Studio & Image Studio**: Automated multi-agent deck generation, single-slide layout rebalancing/regeneration, slide deck translation (`English`, `Arabic`, `French`, `Spanish`), AI image studio, and `.pptx` import/export (`pptxgenjs` & `jszip`).

### 4. Smart PDF Studio (`PdfStudio.tsx` & `src/components/pdf/`)
- **High-Fidelity Viewing & Manipulation**: Powered by `pdfjs-dist` and `pdf-lib` with `Home`, `Comment`, `Organize`, `Convert`, and `View` ribbons.
- **Editing & Conversion**: Page rotation/reordering/splitting/merging, interactive annotation & AcroForm layer (`PdfInteractiveLayer.tsx`), document search pane, OCR (`performImageOcr`), and multi-format conversion (`PdfConverterHub.tsx`).
- **26 Smart PDF AI Agents (`server/smartPdfAi.ts`)**: Specialized agents for legal review, academic extraction, summarization, executive briefing blueprints, and PDF quality inspection.

### 5. Markdown & HTML Studio (`MarkdownStudio.tsx`)
- Real-time Markdown and HTML authoring with live sanitized rendering (`marked` + `DOMPurify`).

---

## Enterprise, Scientific & AI Studios

| Studio / View | Component | Key Capabilities |
| :--- | :--- | :--- |
| **Intelligence Graph & Provenance** | `IntelligenceGraphStudio.tsx` | Cross-document knowledge graph, `provenance_ledger` lineage, **Contradiction Detector** (stale deliverables, duplicate titles, uncited reports), live runtime benchmarks, and the **"From Research to Decision"** Flagship Pipeline. |
| **National Dev & Spatial GIS Lab** | `NationalDevLabStudio.tsx` | SQLite-backed regional indicator persistence, RFC 7946 **GeoJSON** export, interactive choropleth spatial map, 3-scenario policy simulator (`econSimEngine.ts`), and 1-click `.docx`/`.pptx` policy briefings. |
| **SQLite Database Studio** | `DatabaseStudio.tsx` | Dual-target SQL runner: read-only workspace explorer (`workspace_ro`) and isolated read/write experimentation (`sandbox_rw`), schema inspector, query history, and natural-language-to-SQL assistant. |
| **Research Reference Library** | `ResearchStudio.tsx` | Citation manager (`DOI`, BibTeX/metadata, abstracts) with cross-document literature synthesis. |
| **BI Dashboard Studio** | `BiDashboardStudio.tsx` | KPI aggregation over workspace spreadsheets and automated executive briefings. |
| **Diagram Studio** | `DiagramStudio.tsx` | Clean vector flowcharts and architecture diagrams. |
| **Enterprise Ops & Automation** | `EnterpriseOpsView.tsx` | Kanban task board, AI meeting-notes task extraction, and multi-step automation workflows with sandboxed JavaScript macros (`node:vm`). |
| **MCP JSON-RPC 2.0 Bridge** | `McpBridgeView.tsx` | Interactive inspector and tester for the built-in Model Context Protocol server (`POST /api/mcp`). |
| **Brand & Design Studio** | `BrandStudioView.tsx` | Interactive color token copier, 23 custom SVG icons (`SmartIcons.tsx`), splash replay, and downloadable 35-file brand kit (`/public/brand/`). |
| **Feature Control Center** | `FeatureMatrixView.tsx` | Transparent capability governance matrix and **10 live automated runtime verification checks**. |

---

## Tech Stack & Architecture

| Layer | Technology |
| :--- | :--- |
| **Frontend** | React 19, TypeScript, Vite 8, Tailwind CSS v4, Lucide Icons, Motion |
| **Backend** | Node.js, Express 4, `tsx` |
| **Database & Search** | Built-in `node:sqlite` (`DatabaseSync`, WAL mode) + SQLite `FTS5` (`unicode61`) |
| **Office & PDF Engines** | `docx`, `mammoth`, `xlsx`, `pptxgenjs`, `jszip`, `pdf-lib`, `pdfjs-dist`, `jspdf`, `marked`, `dompurify` |
| **AI & Interoperability** | `@google/genai` (server-side proxy), Offline Deterministic Engine, MCP JSON-RPC 2.0 (`POST /api/mcp`) |

---

## Project Structure

```text
.
├── server.ts                        # Express server, REST APIs, MCP endpoint & Vite middleware
├── server/
│   ├── db.ts                        # node:sqlite + FTS5 persistence (rustoffice.db & sandbox_studio.db)
│   ├── ai.ts                        # Gemini server proxy & Offline deterministic fallback
│   ├── aiModelRegistry.ts           # Model routing profiles & health registry
│   ├── academicAgents.ts            # Indexed-database academic writer & audit agents
│   ├── smartPdfAi.ts                # 26 Smart PDF AI agents & blueprint generator
│   ├── smartSheetsAi.ts             # Quantitative runtimes & spreadsheet agents
│   └── slideMultiAgent.ts           # Multi-agent presentation & image studio backend
├── src/
│   ├── App.tsx                      # Application shell, navigation rail, tabs & Ctrl+K launcher
│   ├── components/
│   │   ├── DocxEditor.tsx           # Smart Writer core editor & auto-pagination engine
│   │   ├── SheetsEditor.tsx         # Smart Sheets multi-tab grid & labs
│   │   ├── SlidesEditor.tsx         # Smart Slides presentation studio
│   │   ├── PdfStudio.tsx            # Smart PDF viewer, editor & AI studio
│   │   ├── MarkdownStudio.tsx       # Markdown & HTML live editor
│   │   ├── writer/                  # Word ribbons, ruler, mailings, references & File backstage
│   │   ├── sheets/                  # Econometrics labs, curves & advanced charts
│   │   ├── slides/                  # Canva tools, diagrams, charts & Slides AI studio
│   │   ├── pdf/                     # PDF ribbons, OCR, converters & 26 AI agents
│   │   └── ...                      # Database, Research, BI, GIS DevLab, Graph, Ops, Brand & MCP views
│   ├── engines/                     # Formula parser, OLS/HC1, ARIMA/Granger, policy sim & exporters
│   ├── i18n/                        # 6-language localization dictionary (en, fr, ar, es, zh, de)
│   ├── types/                       # Shared TypeScript interfaces
│   └── assets/images/               # Project logo and banner assets
├── public/brand/                    # 35 SVG/PNG/ICO brand, favicon, splash & desktop icon assets
├── scripts/                         # Brand asset generator scripts
├── data/                            # Local SQLite databases (auto-created at runtime)
├── BRAND_GUIDELINES.md              # Official SmartOffice+ visual identity specification
├── RUSTOFFICE_AI_MASTER_SPEC.md     # Full technical & innovation specification
├── .env.example                     # Environment variable template
└── package.json                     # Dependencies and npm scripts
```

---

## Prerequisites

- **Node.js `>= 22.5.0`** *(required because `server/db.ts` uses the built-in `node:sqlite` `DatabaseSync` module)*
- **npm `>= 10`** (or **Bun**)
- **Gemini API Key** *(optional)* — Required only for **Cloud Gemini Hybrid AI** features. Without an API key, SmartOffice+ automatically operates in **Offline Deterministic Mode** with full SQLite FTS5 search, formula evaluation, econometrics, and local document workflows.

---

## Installation & Quick Start

### 1. Clone the repository

```bash
git clone <repository-url>
cd smartoffice-plus
```

### 2. Install dependencies

```bash
npm install
```

### 3. Configure environment variables

```bash
cp .env.example .env
```

Edit `.env` and add your optional `GEMINI_API_KEY` (see [Environment Configuration](#environment-configuration)).

### 4. Start the development server

```bash
npm run dev
```

The Express + Vite full-stack server starts on port `3000`:

```text
http://localhost:3000
```

SQLite databases (`data/rustoffice.db` and `data/sandbox_studio.db`) and starter workspace documents are initialized automatically on first launch.

### 5. Build and run in production

```bash
npm run build
NODE_ENV=production npm start
```

### 6. Run TypeScript static verification

```bash
npm run lint
```

---

## Environment Configuration

Defined in `.env.example`:

| Variable | Required | Default | Description |
| :--- | :--- | :--- | :--- |
| `GEMINI_API_KEY` | Optional | — | Google Gemini API key used strictly server-side by `/api/ai/*`. Omit to stay 100% offline. |
| `APP_URL` | Optional | `http://localhost:3000` | Public base URL where the application is hosted. |
| `PORT` | Optional | `3000` | HTTP server port (`server.ts` binds to `0.0.0.0`). |

---

## Available Scripts

| Script | Command | Description |
| :--- | :--- | :--- |
| `npm run dev` | `tsx server.ts` | Starts Express backend + Vite dev middleware on port `3000`. |
| `npm run build` | `vite build` | Compiles production frontend bundle into `dist/` and copies `src/assets`. |
| `npm start` | `node server.ts` | Serves the production build (`NODE_ENV=production`) and all backend APIs. |
| `npm run preview` | `vite preview` | Previews the static `dist/` build. |
| `npm run lint` | `tsc --noEmit` | Runs strict TypeScript type checking across client and server files. |
| `npm run clean` | `rm -rf dist server.js` | Removes generated build artifacts. |

---

## API & MCP Overview

- **Workspace & Search**: `GET/POST /api/documents`, `GET/PATCH/DELETE /api/documents/:id`, `GET /api/documents/:id/versions`, `GET /api/health`
- **Hybrid AI & Writers**: `POST /api/ai/chat`, `POST /api/ai/docx/generate`, `POST /api/ai/docx/transform`, `POST /api/ai/docx/compare`, `GET /api/ai/writer/academic-agents`, `POST /api/ai/writer/academic-run`, `POST /api/ai/writer/academic-audit`
- **Sheets, Slides & PDF AI**: `POST /api/ai/xlsx/analyze`, `GET/POST /api/sheets-ai/*`, `POST /api/ai/pptx/*`, `GET/POST/DELETE /api/slides-ai/*`, `POST /api/ai/pdf/ocr`, `GET/POST /api/pdf-ai/*`
- **SQLite Studio, Research & Ops**: `GET /api/db/schema`, `POST /api/db/query`, `POST /api/ai/sql`, `GET/POST/DELETE /api/research/references`, `GET/POST/PATCH/DELETE /api/tasks`, `GET/POST/DELETE /api/workflows`, `POST /api/workflows/:id/run`
- **Knowledge, Innovation & GIS Lab**: `POST /api/knowledge/search`, `POST /api/knowledge/ask`, `GET /api/graph`, `GET /api/provenance`, `GET /api/innovation/benchmark`, `POST /api/innovation/flagship-demo`, `GET /api/innovation/contradictions`, `GET/POST/DELETE /api/devlab/regions`, `POST /api/devlab/simulate`, `POST /api/devlab/deliverables`
- **Model Context Protocol (`MCP`)**: `POST /api/mcp` (`initialize`, `tools/list`, `tools/call` for `list_documents`, `search_documents`, `read_document`, `create_document`)

---

## Security & Local-First Privacy

- **Server-Side API Key Isolation**: `GEMINI_API_KEY` is read exclusively inside `server.ts` / `server/*` and never exposed to client bundles.
- **SQL Isolation**: `workspace_ro` only permits safe read queries (`SELECT`, `WITH`, `PRAGMA`, `EXPLAIN`); mutations are confined to `sandbox_rw`, while `ATTACH` and `LOAD_EXTENSION` are blocked.
- **Sandboxed Automation Macros**: JavaScript workflow steps execute inside an isolated `node:vm` context with a `300ms` timeout and require explicit confirmation (`confirmedSandbox: true`).
- **XSS Sanitization**: Rich-text HTML and Markdown previews are sanitized via `DOMPurify`.

---

## Brand Identity & Assets

- **Official Slogan**: *"Work Smarter. Create More. Achieve Greater."*
- **Color Palette**: Deep Navy (`#07152F`), Electric Blue (`#1677FF`), Cyan (`#16C8F4`), Royal Purple (`#773BFF`), Premium Gold (`#F5B942`), Pure White (`#FFFFFF`).
- **Included Assets**:
  - README Logo Emblem: `src/assets/images/smartoffice_logo_1798060744990.jpg`
  - README Hero Banner: `src/assets/images/smartoffice_banner_1798060742912.jpg`
  - Full 35-file Vector & Desktop Icon Kit: `public/brand/` (documented in `BRAND_GUIDELINES.md`)

---

## Author & Credits

**Developed by Slimani Salim**

*SmartOffice+ — Work Smarter. Create More. Achieve Greater.*
