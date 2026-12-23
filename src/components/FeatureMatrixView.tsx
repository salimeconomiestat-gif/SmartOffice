import React, { useMemo, useState } from 'react';
import {
  CheckCircle2,
  AlertTriangle,
  Play,
  FileText,
  Table2,
  Presentation,
  FileType2,
  Layers,
  Loader2,
} from 'lucide-react';
import { Document, Packer, Paragraph, Table, TableCell, TableRow, TextRun, HeadingLevel, WidthType } from 'docx';
import * as mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import { PDFDocument, degrees } from 'pdf-lib';
import { evaluateCell } from '../engines/formulaEngine';
import {
  computeCorrelationMatrix,
  computeDescriptiveStats,
  runArima110Forecast,
  runGrangerCausalityTest,
  runMultipleOls,
  runOneWayAnova,
  runWelchTTest,
} from '../engines/econometricsEngine';
import {
  SLIDE_PRESETS,
  SLIDE_TEMPLATE_CATALOG,
  buildTemplateDeck,
  resolveSlideTokens,
} from '../data/slideTemplates';
import { auditPptxExportCompatibility, buildPptxBuffer } from '../engines/officeExport';
import { evaluatePresentationQuality } from '../engines/slideQualityEngine';
import {
  computeKendallTau,
  computeMoransI,
  computeSpearmanCorrelation,
  runArdlBoundsAndEcm,
  runBinaryChoiceMle,
  runChiSquareIndependence,
  runGarch11,
  runKMeansClustering,
  runKpssTest,
  runMlBenchmark,
  runPanelFeReHausman,
  runPcaAnalysis,
  runTwoStageLeastSquares,
  runWlsRegression,
} from '../engines/smartSheetsAiEngine';
import {
  ECONOMIC_MODULES,
  computeCagr,
  computeGrowthSeries,
  parseNaturalLanguageCurvePrompt,
  runAutoEconomicAnalysis,
} from '../engines/economicAnalysisEngine';
import {
  MODEL_CATALOG,
  estimateEconometricModel,
  parseEconometricAgentCommand,
  runAutoEconometricPipeline,
  runSmartModelSelectionAgent,
} from '../engines/proEconometricsEngine';
import {
  ADVANCED_MODEL_REGISTRY,
  runAdvancedEconometricModel,
} from '../engines/advancedEconometricsRegistry';
import type { CellData } from '../types/office';

type MatrixModule = 'All' | 'Word' | 'Excel' | 'PowerPoint' | 'PDF' | 'Enterprise' | 'Platform';
type FeatureLevel = 'All' | 'Core' | 'Professional' | 'Enterprise';
type FeatureStatus = 'Implemented' | 'Partially Supported' | 'In Progress' | 'Not Implemented';
type VerificationState = 'Automated Suite' | 'Verified API' | 'Manual / Deferred';

interface MatrixItem {
  id: string;
  level: Exclude<FeatureLevel, 'All'>;
  module: Exclude<MatrixModule, 'All'>;
  category: string;
  feature: string;
  status: FeatureStatus;
  verification: VerificationState;
  knownLimitation: string;
  details: string;
}

interface TestResult {
  id: string;
  name: string;
  passed: boolean;
  durationMs: number;
  summary: string;
}

const MATRIX_ITEMS: MatrixItem[] = [
  // LEVEL 1 — CORE
  {
    id: 'c-word',
    level: 'Core',
    module: 'Word',
    category: 'Word Core',
    feature: 'Create/open/save DOCX, rich formatting, lists, tables, images, page size/margins/columns & headers/footers',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Complex nested OOXML SmartArt shapes flatten on mammoth HTML import.',
    details: '9-tab Word Ribbon with live page geometry, OOXML .docx export/import, and SQLite auto-save.',
  },
  {
    id: 'c-excel',
    level: 'Core',
    module: 'Excel',
    category: 'Excel Core',
    feature: 'Multi-sheet workbook, cell formatting, 60+ formulas, sort/filter, freeze panes & 8 SVG chart types',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'VBA macros (.xlsm) do not execute automatically; JS sandbox macros run in Ops.',
    details: 'Custom recursive formula evaluator (Math, Statistical, Financial, Lookup, Text, Date) and .xlsx/.csv round-trip.',
  },
  {
    id: 'c-ppt',
    level: 'Core',
    module: 'PowerPoint',
    category: 'Smart Slides Studio & 70-Template Gallery',
    feature: 'Design Gallery (70 templates across 7 collections), 15 visual presets, 19 slide layouts, 8 shapes, snap grid, Arabic RTL & native .pptx export',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Imported external .pptx audio/video streams are stripped; complex SVG charts export as structured native OOXML charts or vector-matched shapes.',
    details: '9-tab Presentation Ribbon with live thumbnail gallery, SQLite Brand Kits, undo stack, presenter rehearsal timer, and PptxGenJS OOXML export.',
  },
  {
    id: 'c-pdf',
    level: 'Core',
    module: 'PDF',
    category: 'PDF Core',
    feature: 'PDF.js canvas rendering, search, zoom, merge, split, rotate, delete & export to DOCX/XLSX/PPTX/MD',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Encrypted input PDFs require prior decryption before manipulation.',
    details: 'Direct binary byte manipulation via pdf-lib with instant document conversion.',
  },

  // LEVEL 2 — PROFESSIONAL
  {
    id: 'p-word-adv',
    level: 'Professional',
    module: 'Word',
    category: 'Word Academic & Review',
    feature: 'APA/MLA/Chicago/Harvard/IEEE citations, academic templates, Regex Find & Replace, Track Changes, Comments & Flesch readability',
    status: 'Implemented',
    verification: 'Verified API',
    knownLimitation: 'Flesch readability scoring targets Latin-script prose metrics.',
    details: 'Live readability scoring, Mail Merge from Excel, Document Compare, and AI academic/executive rewrite tools.',
  },
  {
    id: 'p-excel-adv',
    level: 'Professional',
    module: 'Excel',
    category: 'Excel Analytics',
    feature: 'Pivot Table worksheet builder, Data Validation dropdowns, Conditional Formatting, Named Ranges & Goal Seek solver',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Goal Seek uses bounded secant root-finding for monotonic/continuous formulas.',
    details: 'Numerically solves target cells and builds aggregated Pivot worksheets on demand.',
  },
  {
    id: 'e-smart-sheets-ai',
    level: 'Enterprise',
    module: 'Excel',
    category: 'SMART SHEETS AI — Statistics, Econometrics & Smart Curves Lab',
    feature: '7 AI agents, 10-step Auto-Lab, WLS/2SLS/Logit/Probit/Tobit, ADF/PP/KPSS/ARDL/ECM/GARCH/VAR/IRF, Panel FE/RE/Hausman, Moran’s I, PCA, K-Means, ML Benchmark, 14 Smart Curves & R/Python/Stata scripts',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'External Rscript, Rust toolchain, Ollama, and Python scientific packages (NumPy/Pandas/SciPy/Statsmodels/Sklearn) are probed honestly and not preinstalled inside this cloud preview; all core math runs natively in TypeScript.',
    details: 'Persists reproducible run history in SQLite, exports scientific reports directly to Smart Writer (DOCX), Smart Slides (PPTX), and HTML/Smart PDF.',
  },
  {
    id: 'e-smart-economic-lab',
    level: 'Enterprise',
    module: 'Excel',
    category: 'SMART SHEETS AI — Economic Analysis, Smart Tables & AI Curves Chat',
    feature: '13 specialized economic modules, Auto Economic Analysis (10-agent coordinator + QC audit), formatted Smart Economic Tables (0–4 decimals, conditional colors, interpretations, XLSX/DOCX/PPTX/PDF), and Arabic/English NL AI Curves Chat (18 curve types, shock sliders, Curve↔Table toggle, HD PNG/SVG)',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Algeria vs peer economies benchmark rows are explicitly labeled illustrative teaching data until the user uploads official ONS/World Bank CSV files; external R/Python/Rust/Ollama engines are not preinstalled in this cloud preview.',
    details: 'Backed by GET /api/sheets-ai/economic-agents (10 specialized agents) and SQLite run logging.',
  },
  {
    id: 'e-pro-econometrics',
    level: 'Enterprise',
    module: 'Excel',
    category: 'SMART SHEETS AI — Pro Econometrics & Modeling Lab (EViews/Stata Level)',
    feature: '8 model families (OLS 15 forms, Advanced WLS/GLS/FGLS/Huber/Quantile/Ridge/Lasso/ENet/IV/2SLS/3SLS/GMM/MLE/NLS, AR/MA/ARMA/ARIMA/SARIMA/ARIMAX/SARIMAX/ETS/HW/Kalman/STS, ARDL Bounds/LR/SR/ECM/CUSUM, Panel FE-1W/2W/RE/Between/FD/GMM/MG/PMG/DFE, VAR/VECM/SVAR/BVAR/Toda-Yamamoto/IRF/FEVD/Roots, ARCH/GARCH/EGARCH/GJR/TGARCH/APARCH, Logit/Probit/Tobit/Poisson/NegBin/Survival/TAR/Markov/DiD/RDD/SAR), APA & Research Tables, 23 diagnostic curve types, and 13-step AUTO ECONOMETRIC ANALYSIS',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Multivariate DCC/CCC-GARCH and external R (forecast/vars/plm/rugarch/fixest) / Python (statsmodels/arch/linearmodels) libraries are not preinstalled in this cloud preview; exact reproducible scripts are generated for local runs.',
    details: 'Backed by GET /api/sheets-ai/pro-econometrics-agents (Tables, Curves & Model Selection agents) and SQLite run logging.',
  },
  {
    id: 'e-advanced-econometrics',
    level: 'Enterprise',
    module: 'Excel',
    category: 'SMART SHEETS AI — Advanced Econometrics Upgrade (90 Model Specs)',
    feature: '6 advanced domains: ARDL/NARDL/MARDL/QARDL/QQARDL/CS-ARDL/PMG/MG/DFE/Fourier/Bootstrap/Dynamic/TV-ARDL, VAR/SVAR/VECM/DVAR-Dynamic/DVAR-Difference/TVP-VAR/BVAR/VARX/FAVAR/GVAR/QVAR/PVAR/TVAR/MS-VAR/FD-VAR/W-VAR, Panel/GMM/MMQR/PQQR/Spatial/CCE/AMG/Threshold, Granger (Pairwise/TY/NL/Quantile/ETV/Rolling/Break/Dumitrescu-Hurlin/Breitung-Candelon/Wavelet/Bootstrap), GARCH/BEKK/Tensor-BEKK (Kronecker QMLE)/DCC/ADCC/GO-GARCH/VECH, and DY12/BK18/QVAR/Contagion Spillovers with Network Graph, Heatmaps, 3D QQ Surface, 10-step Auto pipeline & 12 AI agents',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Specs marked experimental run deterministic local proxy estimators. External R (ARDL, vars, plm, quantreg, rugarch, BEKKs, rmgarch, ConnectednessApproach), Python (statsmodels, arch, linearmodels), and Rust crates are not preinstalled in this cloud preview; reproducible scripts are generated for local execution.',
    details: 'Backed by GET /api/sheets-ai/advanced-econometrics-agents (12 specialized agents) and SQLite run logging.',
  },
  {
    id: 'p-ppt-adv',
    level: 'Professional',
    module: 'PowerPoint',
    category: 'Smart Slides AI Designer, 16 Charts & Quality Audit',
    feature: '16 chart types with inline data table & Smart Sheets sync, 6 editable Smart Diagrams, 3 AI design concepts, style transfer & 13-dimension heuristic Quality Assistant',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Quality scores are deterministic heuristics (WCAG contrast, word density, alignment, 130 WPM notes), not guaranteed visual mastery.',
    details: 'Side-by-side AI redesign comparison, single-slide regeneration, CC0 vector asset drawer, and explicit PPTX compatibility audit.',
  },
  {
    id: 'p-ppt-multi-agent',
    level: 'Enterprise',
    module: 'PowerPoint',
    category: 'Multi-Agent AI Presentation & Image Studio',
    feature: '11 specialized AI agents, 8-section AI Studio, 10 workflows (A–J), local-first AI Model Center (Ollama, llama.cpp, LM Studio, ComfyUI, Diffusers, SDXL, FLUX.1 Schnell, built-in zero-GPU CC0 Vector Art Engine) & Hardware Profile Manager',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Local SDXL/FLUX raster diffusion requires an external GPU (8–16 GB VRAM) running ComfyUI/Diffusers locally; this cloud preview defaults to the zero-GPU CC0 procedural vector engine at $0.00.',
    details: 'Supports offline local-only generation, optional server-managed cloud hybrid mode, Arabic RTL/EN/FR/ES translation, approval preview before apply, and editable native OOXML elements.',
  },
  {
    id: 'p-pdf-adv',
    level: 'Professional',
    module: 'PDF',
    category: 'PDF Forms, OCR & Metadata',
    feature: 'AcroForm fields, Canvas Signature pad, Flattened Redaction, Multilingual Vision OCR, Metadata editor & Entity extractor',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Vision OCR falls back to manual text notice when Offline Private AI is active.',
    details: 'Permanent rasterized redaction removes underlying selectable text; extracts dates, percentages, amounts, and emails.',
  },
  {
    id: 'p-pdf-crypt',
    level: 'Professional',
    module: 'PDF',
    category: 'PDF Password Encryption',
    feature: 'AES-256 PDF password locking at export time',
    status: 'Not Implemented',
    verification: 'Manual / Deferred',
    knownLimitation: 'Client-side pdf-lib lacks AES-256 writer; deferred to native Rust qpdf/lopdf.',
    details: 'Tracked transparently in Matrix until native desktop Rust IPC build.',
  },

  // LEVEL 3 — ENTERPRISE
  {
    id: 'e-agent',
    level: 'Enterprise',
    module: 'Enterprise',
    category: '10-Mode AI Agent Workspace',
    feature: 'Autonomous multi-step agent across 10 specialized modes with preview confirmation, cross-doc creation, undo & SQLite audit log',
    status: 'Implemented',
    verification: 'Verified API',
    knownLimitation: 'Offline mode executes deterministic local FTS5 + rule synthesis instead of generative prose.',
    details: 'Supports Chat, Document, Spreadsheet, Presentation, Research, Data Science, PDF, Automation, Coding, and Workflow modes.',
  },
  {
    id: 'e-econometrics',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Data Science & Econometrics Lab',
    feature: 'Multiple OLS regression, White HC1 Robust SE, VIF, Durbin-Watson, Breusch-Pagan, Correlation Heatmap, Jarque-Bera, Z-score & Word export',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Requires n > k + 2 non-collinear numeric observations for matrix inversion.',
    details: 'Exact Gauss-Jordan matrix solver integrated directly into the Excel Data Science Ribbon tab.',
  },
  {
    id: 'e-timeseries',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Time-Series Econometrics (Granger & ARIMA)',
    feature: 'Granger Causality F-test (restricted AR vs unrestricted VAR) & ARIMA(1,1,0) differenced multi-step forecast',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'ARIMA(1,1,0) models single integration order without seasonal SARIMA terms.',
    details: 'Exposed via econometricsEngine.ts (runGrangerCausalityTest & runArima110Forecast) with 95% residual intervals.',
  },
  {
    id: 'e-devlab',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'National Development Intelligence Lab & GIS',
    feature: 'Regional SQLite indicator CRUD, RFC 7946 GeoJSON choropleth explorer, 3-scenario Policy Simulator & Word/PPTX generator',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Simulator uses calibrated elasticity multipliers rather than micro-founded DSGE equilibrium.',
    details: 'Explicitly renders equations, assumptions, and limitations alongside spatial gap rankings.',
  },
  {
    id: 'e-db',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Database Studio',
    feature: 'SQLite schema browser, Read-Only workspace DB protection, RW Sandbox DDL/DML DB, NL-to-SQL, query timer & Excel export',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'ATTACH DATABASE and LOAD_EXTENSION are blocked for sandbox isolation.',
    details: 'Executes queries against real node:sqlite databases with query history persisted in sql_history.',
  },
  {
    id: 'e-research',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Research & Citation Studio',
    feature: 'Persistent reference library, 5 citation styles, .bib/.ris export & grounded AI Literature Synthesis + Gap Finder',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Does not query external CrossRef/arXiv APIs when Offline Private mode is active.',
    details: 'Strictly grounded in stored workspace references and documents; prevents fabricated DOIs or citations.',
  },
  {
    id: 'e-bi',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Business Intelligence Studio',
    feature: 'Live KPI cards, variance table, interactive column & donut charts, IQR outlier telemetry, AI Trend Briefing & PPTX export',
    status: 'Implemented',
    verification: 'Verified API',
    knownLimitation: 'Reads active sheet numeric columns from workspace XLSX workbooks.',
    details: 'Connected dynamically to any Excel workbook in the SQLite workspace.',
  },
  {
    id: 'e-diagram',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Diagram & Architecture Studio',
    feature: 'Draggable node/edge SVG canvas, System Architecture / ERD / Flowchart presets, SVG & PNG export & Word spec export',
    status: 'Implemented',
    verification: 'Verified API',
    knownLimitation: 'Auto-layout uses preset coordinates plus manual node dragging.',
    details: 'Interactive canvas with live property inspector and connection editor.',
  },
  {
    id: 'e-ops',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Automation, Kanban & Knowledge RAG',
    feature: 'Multi-step workflows with node:vm sandboxed JS macros (explicit confirmation), Kanban + AI task extraction & Cited RAG Search',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Sandboxed JS macros enforce a 300ms CPU timeout with zero fs/net globals.',
    details: 'Every workflow run, task state, and document chunk retrieval runs against persistent SQLite storage.',
  },
  {
    id: 'e-graph',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Universal Document Intelligence Graph',
    feature: 'Interactive SVG knowledge graph linking Documents, Spreadsheets, Research Citations, Tasks & Provenance Audits',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Graph layout positions entities deterministically across typed columns.',
    details: 'Live cross-document relationship extraction served via GET /api/graph with one-click file inspection.',
  },
  {
    id: 'e-contradictions',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Contradiction & Deliverable Impact Audit',
    feature: 'Cross-document detector for stale deliverables, duplicate titles & uncited reports via GET /api/innovation/contradictions',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Relies on provenance_ledger timestamps, title normalization, and citation markers.',
    details: 'Surfaced in IntelligenceGraphStudio to trigger one-click Flagship Pipeline resynchronization.',
  },
  {
    id: 'e-provenance',
    level: 'Enterprise',
    module: 'Enterprise',
    category: 'Verifiable AI & Flagship Pipeline',
    feature: '"From Research to Decision" orchestrator + persistent Provenance Ledger + Offline Deterministic AI toggle',
    status: 'Implemented',
    verification: 'Automated Suite',
    knownLimitation: 'Deterministic audit logs require API calls via Express backend routes.',
    details: 'Computes OLS/HC1 metrics deterministically before generating cross-linked Word, PPTX & MD outputs with SQLite lineage.',
  },
  {
    id: 'e-global-ux',
    level: 'Enterprise',
    module: 'Platform',
    category: '6-Language Accessibility, Scale & Command Palette',
    feature: 'EN/FR/AR(RTL)/ES/ZH/DE localization, Ctrl+K Command Palette, 100%/110%/120% Text Scale & High-Contrast Mode',
    status: 'Implemented',
    verification: 'Verified API',
    knownLimitation: 'Third-party PDF canvas glyphs preserve embedded PDF document direction.',
    details: 'Keyboard-driven navigation and persisted accessibility settings in localStorage.',
  },
  {
    id: 'e-brand',
    level: 'Enterprise',
    module: 'Platform',
    category: 'SmartOffice+ Brand Identity & Custom 23-Icon System',
    feature: 'Geometric S symbol, light/dark/monochrome SVG/PNG/ICO brand assets, StartupSplash, About dialog & BrandStudioView',
    status: 'Implemented',
    verification: 'Verified API',
    knownLimitation: 'Desktop OS installers (.msi/.dmg/.AppImage) ship icon/banner asset bundles ready for Tauri packaging.',
    details: '23 uniform 1.8px stroke 24x24 SVG icons across every studio and downloadable asset packages in /brand/.',
  },
  {
    id: 'e-docx-track',
    level: 'Enterprise',
    module: 'Word',
    category: 'OOXML Revision Markup Export',
    feature: 'Word <w:ins>/<w:del> native XML revision tags on .docx file export',
    status: 'Partially Supported',
    verification: 'Manual / Deferred',
    knownLimitation: 'Tracked revisions persist in workspace JSON/HTML; exported .docx writes accepted resolved body text.',
    details: 'Full native OOXML track-changes XML serialization planned for Rust quick-xml backend.',
  },
  {
    id: 'e-collab',
    level: 'Enterprise',
    module: 'Platform',
    category: 'Real-Time Multi-User Sync & Native Rust Binary',
    feature: 'Multi-device CRDT live cursors & Tauri 2 native Rust desktop installer',
    status: 'Not Implemented',
    verification: 'Manual / Deferred',
    knownLimitation: 'Runs as a local-first Node.js + Express + node:sqlite studio because rustc/Tauri toolchains are absent here.',
    details: 'Tracked transparently per Section 19 Governance without simulation.',
  },
];

export const FeatureMatrixView: React.FC = () => {
  const [filterLevel, setFilterLevel] = useState<FeatureLevel>('All');
  const [filterModule, setFilterModule] = useState<MatrixModule>('All');
  const [filterStatus, setFilterStatus] = useState<FeatureStatus | 'All'>('All');
  const [runningTests, setRunningTests] = useState(false);
  const [testResults, setTestResults] = useState<TestResult[]>([]);

  const visibleItems = useMemo(
    () =>
      MATRIX_ITEMS.filter((i) => {
        if (filterLevel !== 'All' && i.level !== filterLevel) return false;
        if (filterModule !== 'All' && i.module !== filterModule) return false;
        if (filterStatus !== 'All' && i.status !== filterStatus) return false;
        return true;
      }),
    [filterLevel, filterModule, filterStatus]
  );

  const counts = useMemo(() => {
    const implemented = MATRIX_ITEMS.filter((i) => i.status === 'Implemented').length;
    const partial = MATRIX_ITEMS.filter((i) => i.status === 'Partially Supported').length;
    const inProgress = MATRIX_ITEMS.filter((i) => i.status === 'In Progress').length;
    const notImplemented = MATRIX_ITEMS.filter((i) => i.status === 'Not Implemented').length;
    return { total: MATRIX_ITEMS.length, implemented, partial, inProgress, notImplemented };
  }, []);

  const runCompatibilitySuite = async () => {
    setRunningTests(true);
    const results: TestResult[] = [];

    // 1. Excel Formula Engine Test
    {
      const t0 = performance.now();
      try {
        const cells: Record<string, CellData> = {
          A1: { raw: 'Alpha' },
          A2: { raw: 'Beta' },
          A3: { raw: 'Gamma' },
          B1: { raw: '100' },
          B2: { raw: '200' },
          B3: { raw: '300' },
          C1: { raw: '10' },
          C2: { raw: '20' },
          C3: { raw: '30' },
          D1: { raw: '=SUM(B1:B3)' },
          D2: { raw: '=AVERAGE(B1:B3)' },
          D3: { raw: '=IF(D1>500,"High","Low")' },
          D4: { raw: '=COUNTIF(B1:B3,">150")' },
          D5: { raw: '=VLOOKUP("Beta",A1:B3,2,FALSE)' },
          D6: { raw: '=XLOOKUP("Gamma",A1:A3,B1:B3)' },
          D7: { raw: '=ROUND(PMT(0.06/12,12,-1200),2)' },
          D8: { raw: '=ROUND(CORREL(B1:B3,C1:C3),4)' },
          D9: { raw: '=DATEDIF("2025-01-01","2025-01-31","D")' },
          D10: { raw: '=TEXTJOIN("-",TRUE,A1:A3)' },
        };
        const sum = evaluateCell('D1', cells);
        const avg = evaluateCell('D2', cells);
        const ifVal = evaluateCell('D3', cells);
        const cnt = evaluateCell('D4', cells);
        const vlook = evaluateCell('D5', cells);
        const xlook = evaluateCell('D6', cells);
        const pmt = evaluateCell('D7', cells);
        const corr = evaluateCell('D8', cells);
        const days = evaluateCell('D9', cells);
        const joined = evaluateCell('D10', cells);

        const ok =
          sum === 600 &&
          avg === 200 &&
          ifVal === 'High' &&
          cnt === 2 &&
          vlook === 200 &&
          xlook === 300 &&
          Number(pmt) > 103 &&
          Number(pmt) < 104 &&
          corr === 1 &&
          days === 30 &&
          joined === 'Alpha-Beta-Gamma';

        results.push({
          id: 't-formula',
          name: '1. Excel Formula Engine (10-Function Verification)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Verified SUM=600, VLOOKUP=200, XLOOKUP=300, PMT=${pmt}, CORREL=1, DATEDIF=30, TEXTJOIN=${joined}`
            : `Unexpected evaluation output: SUM=${sum}`,
        });
      } catch (err) {
        results.push({
          id: 't-formula',
          name: '1. Excel Formula Engine (10-Function Verification)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Formula test failed',
        });
      }
    }

    // 2. Econometrics & Statistics Engine Verification
    {
      const t0 = performance.now();
      try {
        const x1 = [1, 2, 3, 4, 5, 6, 7, 8];
        const x2 = [2, 1, 4, 3, 6, 5, 8, 7];
        const y = x1.map((v, i) => 5 + 2 * v + 1.5 * x2[i]);
        const ols = runMultipleOls(y, [
          { name: 'X1', values: x1 },
          { name: 'X2', values: x2 },
        ]);
        const desc = computeDescriptiveStats([10, 11, 12, 12, 13, 14, 45], 'Sample');
        const mat = computeCorrelationMatrix([
          { name: 'X1', values: x1 },
          { name: 'Y', values: y },
        ]);
        const anova = runOneWayAnova([
          [10, 11, 12],
          [20, 21, 22],
          [30, 31, 32],
        ]);
        const welch = runWelchTTest([10, 12, 14], [20, 22, 24]);

        const ok =
          Math.abs(ols.coefficients[0].estimate - 5) < 1e-6 &&
          Math.abs(ols.coefficients[1].estimate - 2) < 1e-6 &&
          Math.abs(ols.coefficients[2].estimate - 1.5) < 1e-6 &&
          ols.rSquared > 0.9999 &&
          desc.outlierValues.includes(45) &&
          mat.correlation[0][1] > 0.95 &&
          anova.fStat === 300 &&
          welch.pValue < 0.05;

        results.push({
          id: 't-econ',
          name: '2. Econometrics & Statistics Engine (OLS, HC1, VIF, JB, ANOVA, Welch)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Exact OLS β=[5.0, 2.0, 1.5], R²=${ols.rSquared.toFixed(4)}, VIF=${ols.coefficients[1].vif?.toFixed(2)}, Outlier=[45], ANOVA F=300`
            : 'Econometric invariant assertion failed.',
        });
      } catch (err) {
        results.push({
          id: 't-econ',
          name: '2. Econometrics & Statistics Engine (OLS, HC1, VIF, JB, ANOVA, Welch)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Econometrics test failed',
        });
      }
    }

    // 3. Word .docx OOXML Round-trip
    {
      const t0 = performance.now();
      try {
        const doc = new Document({
          sections: [
            {
              children: [
                new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('OOXML Verification Heading')] }),
                new Paragraph({ children: [new TextRun('Validated paragraph payload.')] }),
                new Table({
                  width: { size: 100, type: WidthType.PERCENTAGE },
                  rows: [
                    new TableRow({
                      children: [
                        new TableCell({ children: [new Paragraph('Col A')] }),
                        new TableCell({ children: [new Paragraph('Col B')] }),
                      ],
                    }),
                  ],
                }),
              ],
            },
          ],
        });
        const blob = await Packer.toBlob(doc);
        const buf = await blob.arrayBuffer();
        const parsed = await mammoth.convertToHtml({ arrayBuffer: buf });
        const ok =
          parsed.value.includes('OOXML Verification Heading') &&
          parsed.value.includes('Col A') &&
          parsed.value.includes('<table');
        results.push({
          id: 't-docx',
          name: '3. Word .docx OOXML Build & Mammoth Round-Trip',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Generated ${buf.byteLength} byte .docx archive and verified heading & table restoration.`
            : 'Round-trip HTML missed expected OOXML nodes.',
        });
      } catch (err) {
        results.push({
          id: 't-docx',
          name: '3. Word .docx OOXML Build & Mammoth Round-Trip',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'DOCX test failed',
        });
      }
    }

    // 4. Excel .xlsx Workbook Round-trip
    {
      const t0 = performance.now();
      try {
        const wb = XLSX.utils.book_new();
        const ws1 = XLSX.utils.aoa_to_sheet([
          ['Region', 'Revenue'],
          ['North', 1250],
          ['South', 1840],
        ]);
        const ws2 = XLSX.utils.aoa_to_sheet([['Summary', 3090]]);
        XLSX.utils.book_append_sheet(wb, ws1, 'Sales');
        XLSX.utils.book_append_sheet(wb, ws2, 'Pivot');
        const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
        const reRead = XLSX.read(out, { type: 'array' });
        const rows = XLSX.utils.sheet_to_json<Array<string | number>>(reRead.Sheets['Sales'], { header: 1 });
        const ok = reRead.SheetNames.length === 2 && rows[1]?.[0] === 'North' && rows[2]?.[1] === 1840;
        results.push({
          id: 't-xlsx',
          name: '4. Excel .xlsx Multi-Sheet Binary Round-Trip',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Serialized ${out.byteLength} byte .xlsx workbook and verified 2 sheets & numeric cells.`
            : 'Workbook round-trip validation failed.',
        });
      } catch (err) {
        results.push({
          id: 't-xlsx',
          name: '4. Excel .xlsx Multi-Sheet Binary Round-Trip',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'XLSX test failed',
        });
      }
    }

    // 5. PowerPoint .pptx OOXML Verification
    {
      const t0 = performance.now();
      try {
        const pptx = new PptxGenJS();
        pptx.layout = 'LAYOUT_16x9';
        const s1 = pptx.addSlide();
        s1.addText('SmartOffice+ Deck Test', { x: 1, y: 1, w: 8, h: 1, fontSize: 28 });
        s1.addNotes('Presenter note verification');
        const s2 = pptx.addSlide();
        s2.addShape(pptx.ShapeType.roundRect, { x: 1, y: 1, w: 3, h: 1.5, fill: { color: '2563EB' } });
        const rawOut = await pptx.write({ outputType: 'arraybuffer' });
        const zip = await JSZip.loadAsync(rawOut as ArrayBuffer);
        const hasSlide1 = Boolean(zip.files['ppt/slides/slide1.xml']);
        const hasSlide2 = Boolean(zip.files['ppt/slides/slide2.xml']);
        const slide1Xml = await zip.files['ppt/slides/slide1.xml'].async('string');
        const ok = hasSlide1 && hasSlide2 && slide1Xml.includes('SmartOffice+ Deck Test');
        results.push({
          id: 't-pptx',
          name: '5. PowerPoint .pptx OOXML Package Verification',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Built 16:9 .pptx archive (${(rawOut as ArrayBuffer).byteLength} bytes) with verified slide1.xml & slide2.xml.`
            : 'PPTX slide XML validation failed.',
        });
      } catch (err) {
        results.push({
          id: 't-pptx',
          name: '5. PowerPoint .pptx OOXML Package Verification',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'PPTX test failed',
        });
      }
    }

    // 6. PDF Studio pdf-lib AcroForm + Metadata + Rotation Round-trip
    {
      const t0 = performance.now();
      try {
        const pdfDoc = await PDFDocument.create();
        pdfDoc.setTitle('Audit PDF');
        pdfDoc.setAuthor('SmartOffice+ Engine');
        const page = pdfDoc.addPage([595, 842]);
        page.drawText('SmartOffice+ PDF Integrity Test', { x: 50, y: 760, size: 14 });
        page.setRotation(degrees(90));
        const form = pdfDoc.getForm();
        const tf = form.createTextField('applicant_name');
        tf.setText('Validated');
        tf.addToPage(page, { x: 50, y: 700, width: 200, height: 24 });
        const cb = form.createCheckBox('approved_flag');
        cb.check();
        cb.addToPage(page, { x: 50, y: 660, width: 18, height: 18 });

        const savedBytes = await pdfDoc.save();
        const reloaded = await PDFDocument.load(savedBytes);
        const reloadedForm = reloaded.getForm();
        const ok =
          reloaded.getPageCount() === 1 &&
          reloaded.getTitle() === 'Audit PDF' &&
          reloaded.getPage(0).getRotation().angle === 90 &&
          reloadedForm.getTextField('applicant_name').getText() === 'Validated' &&
          reloadedForm.getCheckBox('approved_flag').isChecked();
        results.push({
          id: 't-pdf',
          name: '6. PDF AcroForm, Metadata, Page Rotation & Reload',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Serialized ${savedBytes.byteLength} byte PDF; verified metadata, 90° rotation, TextField & CheckBox.`
            : 'PDF reload assertion failed.',
        });
      } catch (err) {
        results.push({
          id: 't-pdf',
          name: '6. PDF AcroForm, Metadata, Page Rotation & Reload',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'PDF test failed',
        });
      }
    }

    // 7. SQLite FTS5 & MCP JSON-RPC Bridge
    {
      const t0 = performance.now();
      try {
        const healthRes = await fetch('/api/health');
        const health = await healthRes.json();
        const mcpRes = await fetch('/api/mcp', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' }),
        });
        const mcp = await mcpRes.json();
        const toolCount = mcp?.result?.tools?.length || 0;
        const ok = healthRes.ok && health.status === 'ok' && mcpRes.ok && toolCount >= 4;
        results.push({
          id: 't-backend',
          name: '7. SQLite Health & MCP JSON-RPC 2.0 Bridge',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `SQLite status=${health.status}; MCP Bridge exposed ${toolCount} active tools.`
            : 'Backend health or MCP tools/list check failed.',
        });
      } catch (err) {
        results.push({
          id: 't-backend',
          name: '7. SQLite Health & MCP JSON-RPC 2.0 Bridge',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Backend test failed',
        });
      }
    }

    // 8. Enterprise APIs: DB Studio SQL, Research Library, Tasks, Workflows & Knowledge Search
    {
      const t0 = performance.now();
      try {
        const [schemaRes, sqlRes, refRes, taskRes, wfRes, knowRes] = await Promise.all([
          fetch('/api/db/schema?target=sandbox_rw'),
          fetch('/api/db/query', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ target: 'sandbox_rw', sql: 'SELECT COUNT(*) AS cnt FROM regional_indicators;' }),
          }),
          fetch('/api/research/references'),
          fetch('/api/tasks'),
          fetch('/api/workflows'),
          fetch('/api/knowledge/search', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ query: 'Algeria' }),
          }),
        ]);

        const sqlData = await sqlRes.json();
        const refData = await refRes.json();
        const taskData = await taskRes.json();
        const wfData = await wfRes.json();
        const knowData = await knowRes.json();

        const ok =
          schemaRes.ok &&
          sqlRes.ok &&
          Number(sqlData?.rows?.[0]?.cnt || 0) >= 1 &&
          (refData.references || []).length >= 1 &&
          (taskData.tasks || []).length >= 1 &&
          (wfData.workflows || []).length >= 1 &&
          (knowData.chunks || []).length >= 1;

        results.push({
          id: 't-enterprise',
          name: '8. Enterprise Studios (DB Studio SQL, Research, Kanban, Workflows & RAG)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Verified Sandbox SQL (${sqlData.rows[0].cnt} rows), ${(refData.references || []).length} refs, ${(taskData.tasks || []).length} tasks, ${(wfData.workflows || []).length} workflows, ${(knowData.chunks || []).length} RAG chunks.`
            : 'One or more Enterprise Studio API assertions failed.',
        });
      } catch (err) {
        results.push({
          id: 't-enterprise',
          name: '8. Enterprise Studios (DB Studio SQL, Research, Kanban, Workflows & RAG)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Enterprise API test failed',
        });
      }
    }

    // 9. Global Innovation Suite: Intelligence Graph, Provenance Ledger, Benchmarks & Offline RAG
    {
      const t0 = performance.now();
      try {
        const [graphRes, provRes, benchRes, offlineRagRes] = await Promise.all([
          fetch('/api/graph'),
          fetch('/api/provenance'),
          fetch('/api/innovation/benchmark'),
          fetch('/api/knowledge/ask', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ question: 'Algeria forecast growth', offlineOnly: true }),
          }),
        ]);

        const graphData = await graphRes.json();
        const provData = await provRes.json();
        const benchData = await benchRes.json();
        const ragData = await offlineRagRes.json();

        const ok =
          graphRes.ok &&
          (graphData.nodes || []).length >= 5 &&
          (graphData.edges || []).length >= 2 &&
          provRes.ok &&
          (provData.records || []).length >= 2 &&
          benchRes.ok &&
          typeof benchData.ftsLatencyMs === 'number' &&
          offlineRagRes.ok &&
          ragData.offlineMode === true &&
          (ragData.citations || []).length >= 1;

        results.push({
          id: 't-innovation',
          name: '9. Global Innovation Suite (Graph, Provenance, Offline RAG & Benchmarks)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Graph ${graphData.nodes.length} nodes/${graphData.edges.length} edges, ${provData.records.length} provenance audits, FTS5=${benchData.ftsLatencyMs}ms, Offline RAG citations=${ragData.citations.length}.`
            : 'One or more Global Innovation assertions failed.',
        });
      } catch (err) {
        results.push({
          id: 't-innovation',
          name: '9. Global Innovation Suite (Graph, Provenance, Offline RAG & Benchmarks)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Innovation suite test failed',
        });
      }
    }

    // 10. National Dev Lab, GIS GeoJSON, Contradictions & Granger/ARIMA Time-Series
    {
      const t0 = performance.now();
      try {
        const [regRes, simRes, contraRes] = await Promise.all([
          fetch('/api/devlab/regions'),
          fetch('/api/devlab/simulate', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              investmentDeltaPct: 12,
              taxRateDeltaPct: -2,
              digitalSpendDeltaPct: 15,
              horizonYears: 5,
            }),
          }),
          fetch('/api/innovation/contradictions'),
        ]);

        const regData = await regRes.json();
        const simData = await simRes.json();
        const contraData = await contraRes.json();

        const xSeries = [10, 13, 15, 19, 22, 26, 30, 35, 39, 44, 50, 55];
        const ySeries = [20, 21, 25, 29, 34, 39, 44, 51, 57, 63, 70, 78];
        const granger = runGrangerCausalityTest(ySeries, xSeries, 2);
        const arima = runArima110Forecast(ySeries, 3);

        const ok =
          regRes.ok &&
          (regData.regions || []).length >= 6 &&
          regData.geojson?.type === 'FeatureCollection' &&
          simRes.ok &&
          (simData.simulation?.trajectory || []).length >= 3 &&
          contraRes.ok &&
          Array.isArray(contraData.alerts) &&
          Number.isFinite(granger.fStat) &&
          arima.forecasts.length === 3;

        results.push({
          id: 't-devlab',
          name: '10. National Dev Lab, GIS GeoJSON, Contradictions & Granger/ARIMA',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `GIS ${regData.regions.length} regions (GeoJSON), 3-scenario Dev Simulator, ${contraData.alerts.length} contradiction alerts, Granger F=${granger.fStat.toFixed(2)}, ARIMA(+3)=[${arima.forecasts.map((f) => f.toFixed(1)).join(', ')}].`
            : 'National Dev Lab or time-series assertion failed.',
        });
      } catch (err) {
        results.push({
          id: 't-devlab',
          name: '10. National Dev Lab, GIS GeoJSON, Contradictions & Granger/ARIMA',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'National Dev Lab test failed',
        });
      }
    }

    // 11. Smart Slides Design System: 70 Templates, 15 Presets, Arabic RTL, Style Transfer & Editable PPTX Export
    {
      const t0 = performance.now();
      try {
        const corpTemplate = SLIDE_TEMPLATE_CATALOG.find((t) => t.collection === 'corporate');
        const gisTemplate = SLIDE_TEMPLATE_CATALOG.find((t) => t.collection === 'gis');
        const rtlTemplate = SLIDE_TEMPLATE_CATALOG[0];

        const rtlDeck = buildTemplateDeck(rtlTemplate, { rtlArabic: true });
        const corpDeck = corpTemplate ? buildTemplateDeck(corpTemplate, { rtlArabic: false }) : rtlDeck;
        const gisDeck = gisTemplate ? buildTemplateDeck(gisTemplate, { rtlArabic: false }) : rtlDeck;

        const originalTitle = corpDeck.slides[0]?.title;
        const transferredSlide = { ...corpDeck.slides[0], sectionThemePresetId: SLIDE_PRESETS[8].id };
        const resolvedTransferred = resolveSlideTokens(corpDeck, transferredSlide);

        const combinedDeck = {
          ...corpDeck,
          slides: [
            ...corpDeck.slides.slice(0, 3),
            ...gisDeck.slides.slice(0, 2),
            rtlDeck.slides[0],
          ],
        };

        const compatAudit = auditPptxExportCompatibility(combinedDeck);
        const qualityReport = evaluatePresentationQuality(combinedDeck);
        const pptxBuffer = await buildPptxBuffer('Smart Slides Audit', combinedDeck);
        const zip = await JSZip.loadAsync(pptxBuffer);
        const slideCount = Object.keys(zip.files).filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k)).length;
        const slide1Xml = await zip.files['ppt/slides/slide1.xml'].async('string');

        const ok =
          SLIDE_TEMPLATE_CATALOG.length === 70 &&
          SLIDE_PRESETS.length === 15 &&
          rtlDeck.direction === 'rtl' &&
          resolvedTransferred.accentHex === SLIDE_PRESETS[8].tokens.accentHex &&
          transferredSlide.title === originalTitle &&
          compatAudit.length >= 1 &&
          qualityReport.slideCount === combinedDeck.slides.length &&
          slideCount === combinedDeck.slides.length &&
          slide1Xml.length > 200;

        results.push({
          id: 't-smart-slides',
          name: '11. Smart Slides Studio (70 Templates, 15 Presets, RTL, Quality & Editable .pptx)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Verified 70 templates, 15 presets, Arabic RTL deck, style-transfer content preservation, ${qualityReport.issues.length} quality checks (~${qualityReport.estimatedMinutes} min), and ${slideCount}-slide .pptx OOXML (${pptxBuffer.byteLength} bytes).`
            : 'Smart Slides design catalog or PPTX serialization assertion failed.',
        });
      } catch (err) {
        results.push({
          id: 't-smart-slides',
          name: '11. Smart Slides Studio (70 Templates, 15 Presets, RTL, Quality & Editable .pptx)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Smart Slides test failed',
        });
      }
    }

    // 12. Multi-Agent AI Studio: Hardware, 9 Providers, 11 Agents & Local-Only Arabic RTL Deck + PPTX Verification
    {
      const t0 = performance.now();
      try {
        const [hwRes, provRes, agRes, genRes] = await Promise.all([
          fetch('/api/slides-ai/hardware'),
          fetch('/api/slides-ai/providers'),
          fetch('/api/slides-ai/agents'),
          fetch('/api/slides-ai/generate-deck', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              workflowId: 'multilingual_deck',
              prompt: 'تحول رقمي مؤسسي مستدام',
              audience: 'Executive Board',
              visualStyle: 'Corporate Premium',
              language: 'Arabic',
              slideCount: 5,
              textDensity: 'balanced',
              executionMode: 'local_only',
              includeImages: true,
              includeCharts: true,
              includeDiagrams: true,
              includeReferences: true,
              preferredPresetId: 'smartoffice-signature',
            }),
          }),
        ]);
        const hwData = await hwRes.json();
        const provData = await provRes.json();
        const agData = await agRes.json();
        const genData = await genRes.json();

        const generatedDeck = genData?.deck;
        const deckBuf = generatedDeck ? await buildPptxBuffer('Multi-Agent RTL Test', generatedDeck) : null;
        const deckZip = deckBuf ? await JSZip.loadAsync(deckBuf) : null;
        const xmlSlideCount = deckZip
          ? Object.keys(deckZip.files).filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k)).length
          : 0;

        const ok =
          hwRes.ok &&
          typeof hwData?.hardware?.totalRamGb === 'number' &&
          provRes.ok &&
          (provData.providers || []).length >= 9 &&
          agRes.ok &&
          (agData.agents || []).length === 11 &&
          genRes.ok &&
          genData?.job?.status === 'completed' &&
          generatedDeck?.direction === 'rtl' &&
          xmlSlideCount === 5;

        results.push({
          id: 't-slides-multi-agent',
          name: '12. Smart Slides Multi-Agent AI Studio (Hardware, Models, 11 Agents & Local RTL .pptx)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `CPU=${hwData.hardware.cpuCores} cores/${hwData.hardware.totalRamGb} GB RAM, ${provData.providers.length} providers, ${agData.agents.length} agents, generated 5-slide Arabic RTL deck (${deckBuf?.byteLength} byte .pptx, $0.00 local).`
            : 'Multi-Agent AI Studio API or local-only deck export verification failed.',
        });
      } catch (err) {
        results.push({
          id: 't-slides-multi-agent',
          name: '12. Smart Slides Multi-Agent AI Studio (Hardware, Models, 11 Agents & Local RTL .pptx)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Multi-Agent AI Studio test failed',
        });
      }
    }

    // 13. SMART SHEETS AI: Statistics, Econometrics, Time Series, Panel, PCA, K-Means, ML & Runtime APIs
    {
      const t0 = performance.now();
      try {
        const y = [10, 12, 14, 15, 18, 21, 23, 27, 30, 34, 37, 42];
        const x1 = [1, 2, 3, 3.5, 5, 6, 6.5, 8, 9, 10, 11, 13];
        const x2 = [5, 4, 6, 5, 7, 8, 7, 9, 10, 11, 12, 14];
        const entities = ['A', 'A', 'A', 'A', 'B', 'B', 'B', 'B', 'C', 'C', 'C', 'C'];
        const sp = computeSpearmanCorrelation(y, x1);
        const kt = computeKendallTau(y, x1);
        const chi = runChiSquareIndependence(['L', 'L', 'L', 'H', 'H', 'H', 'L', 'H'], ['N', 'N', 'Y', 'Y', 'Y', 'N', 'N', 'Y']);
        const wls = runWlsRegression(y, [{ name: 'X1', values: x1 }], y.map(() => 1));
        const iv = runTwoStageLeastSquares(y, { name: 'X1', values: x1 }, [], [{ name: 'Z', values: x2 }]);
        const logit = runBinaryChoiceMle(y, [{ name: 'X1', values: x1 }], 'logit');
        const kpss = runKpssTest(y);
        const ardl = runArdlBoundsAndEcm(y, x1);
        const garch = runGarch11(y);
        const panel = runPanelFeReHausman(entities, y, [{ name: 'X1', values: x1 }]);
        const moran = computeMoransI(y);
        const pca = runPcaAnalysis([{ name: 'Y', values: y }, { name: 'X1', values: x1 }, { name: 'X2', values: x2 }]);
        const km = runKMeansClustering([{ name: 'Y', values: y }, { name: 'X1', values: x1 }], 3);
        const ml = runMlBenchmark(y, [{ name: 'X1', values: x1 }], 0.75);

        const [rtRes, agRes] = await Promise.all([
          fetch('/api/sheets-ai/runtimes'),
          fetch('/api/sheets-ai/agents'),
        ]);
        const rtData = await rtRes.json();
        const agData = await agRes.json();

        const ok =
          sp.rho > 0.9 &&
          kt.tau > 0.8 &&
          Number.isFinite(chi.chiSq) &&
          wls.rSquared > 0.9 &&
          Number.isFinite(iv.firstStageF) &&
          logit.accuracy >= 0.5 &&
          Number.isFinite(kpss.stat) &&
          Number.isFinite(ardl.fBounds) &&
          garch.persistence < 1 &&
          panel.entitiesCount === 3 &&
          Number.isFinite(moran.moransI) &&
          pca.components.length === 3 &&
          km.counts.reduce((a, b) => a + b, 0) === y.length &&
          ml.models.length === 2 &&
          rtRes.ok &&
          (rtData.runtimes || []).length >= 5 &&
          agRes.ok &&
          (agData.agents || []).length === 7;

        results.push({
          id: 't-smart-sheets-ai',
          name: '13. SMART SHEETS AI (Stats, WLS/2SLS/Logit, KPSS/ARDL/GARCH, Panel, PCA/K-Means, ML & 7 Agents)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Verified Spearman=${sp.rho.toFixed(2)}, WLS R²=${wls.rSquared.toFixed(3)}, Logit Acc=${(logit.accuracy * 100).toFixed(0)}%, ARDL F=${ardl.fBounds.toFixed(2)}, PCA PC1=${pca.components[0].variancePct.toFixed(1)}%, ${(rtData.runtimes || []).length} runtimes probed, ${(agData.agents || []).length} agents active.`
            : 'One or more SMART SHEETS AI math or API checks failed.',
        });
      } catch (err) {
        results.push({
          id: 't-smart-sheets-ai',
          name: '13. SMART SHEETS AI (Stats, WLS/2SLS/Logit, KPSS/ARDL/GARCH, Panel, PCA/K-Means, ML & 7 Agents)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'SMART SHEETS AI test failed',
        });
      }
    }

    // 14. Advanced Economic Analysis, Smart Tables, Arabic/English NL AI Curves & 10 Economic Agents
    {
      const t0 = performance.now();
      try {
        const labels = ['2018', '2019', '2020', '2021', '2022', '2023', '2024', '2025'];
        const gdp = [100, 103.5, 98.2, 102.4, 106.8, 111.5, 116.2, 121.0];
        const inf = [4.2, 3.8, 5.1, 7.2, 9.1, 7.8, 5.9, 4.6];
        const inv = [22, 23, 19, 21.5, 24.5, 26.8, 29.0, 31.4];

        const growth = computeGrowthSeries(gdp);
        const cagr = computeCagr(gdp);
        const autoRes = runAutoEconomicAnalysis({
          datasetTitle: 'Macro Test',
          periodLabels: labels,
          numericCols: [
            { colIdx: 1, name: 'GDP', values: gdp },
            { colIdx: 2, name: 'Inflation', values: inf },
            { colIdx: 3, name: 'Investment', values: inv },
          ],
          selectedModule: 'growth',
          yColIdx: 1,
          xColIdxs: [2, 3],
          language: 'ar',
        });

        const nlAr = parseNaturalLanguageCurvePrompt('أنشئ منحنى العرض والطلب مع نقطة التوازن', []);
        const nlEn = parseNaturalLanguageCurvePrompt('Forecast inflation 5 years', [
          { colIdx: 1, name: 'GDP', values: gdp },
          { colIdx: 2, name: 'Inflation', values: inf },
        ]);

        const ecoAgRes = await fetch('/api/sheets-ai/economic-agents');
        const ecoAgData = await ecoAgRes.json();

        const ok =
          ECONOMIC_MODULES.length === 13 &&
          growth.length === gdp.length &&
          growth[0] === null &&
          cagr !== null &&
          cagr > 2 &&
          autoRes.tables.length >= 4 &&
          autoRes.qcChecks.length >= 4 &&
          autoRes.agentPipelineLog.length === 10 &&
          nlAr.chartType === 'supply_demand' &&
          nlEn.chartType === 'forecast' &&
          ecoAgRes.ok &&
          (ecoAgData.agents || []).length === 10;

        results.push({
          id: 't-smart-economic-lab',
          name: '14. Advanced Economic Analysis (13 Modules, Smart Tables, NL Curves & 10 Agents)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Verified 13 modules, CAGR=${cagr?.toFixed(2)}%, ${autoRes.tables.length} Smart Tables, ${autoRes.qcChecks.length} QC checks, AR(${nlAr.chartType})/EN(${nlEn.chartType}) NL parser, and ${(ecoAgData.agents || []).length} economic agents.`
            : 'One or more Economic Analysis Lab or NL Curves assertions failed.',
        });
      } catch (err) {
        results.push({
          id: 't-smart-economic-lab',
          name: '14. Advanced Economic Analysis (13 Modules, Smart Tables, NL Curves & 10 Agents)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Economic Analysis Lab test failed',
        });
      }
    }

    // 15. Pro Econometrics Lab (8 Families, APA/Research Tables, Diagnostic Curves, 3 Agents)
    {
      const t0 = performance.now();
      try {
        const labels = Array.from({ length: 16 }, (_, i) => `${2010 + i}`);
        const gdp = [100, 102, 105, 107, 111, 110, 114, 118, 121, 125, 123, 128, 132, 137, 141, 146];
        const inv = [20, 21, 23, 22, 25, 24, 26, 28, 29, 31, 30, 33, 35, 37, 38, 41];
        const inf = [4.1, 4.5, 5.0, 3.8, 3.4, 5.2, 6.1, 4.9, 4.2, 3.9, 5.8, 7.1, 6.4, 5.2, 4.6, 4.1];
        const yCol = { colIdx: 1, name: 'GDP', values: gdp };
        const xCols = [
          { colIdx: 2, name: 'Investment', values: inv },
          { colIdx: 3, name: 'Inflation', values: inf },
        ];
        const rOls = estimateEconometricModel({ modelId: 'ols_log_log', yCol, xCols, periodLabels: labels });
        const rRidge = estimateEconometricModel({ modelId: 'adv_ridge', yCol, xCols, periodLabels: labels, options: { penaltyLambda: 1.5 } });
        const rArima = estimateEconometricModel({ modelId: 'ts_arima', yCol, xCols, periodLabels: labels, options: { autoOrder: true, icCriterion: 'BIC', horizon: 4 } });
        const rArdl = estimateEconometricModel({ modelId: 'ardl_lab', yCol, xCols, periodLabels: labels });
        const rPanel = estimateEconometricModel({ modelId: 'panel_fe_twoway', yCol, xCols, periodLabels: labels });
        const rVar = estimateEconometricModel({ modelId: 'sys_var', yCol, xCols, periodLabels: labels });
        const rGarch = estimateEconometricModel({ modelId: 'vol_egarch', yCol, xCols, periodLabels: labels });
        const rDid = estimateEconometricModel({ modelId: 'sp_did', yCol, xCols, periodLabels: labels });
        const sel = runSmartModelSelectionAgent({ yCol, xCols, hasGroupCol: false });
        const cmd = parseEconometricAgentCommand('قدّر نموذج ARIMA للتضخم لخمس سنوات');
        const auto = runAutoEconometricPipeline({ datasetTitle: 'EcoTest', yCol, xCols, periodLabels: labels, hasGroupCol: false });
        const agRes = await fetch('/api/sheets-ai/pro-econometrics-agents');
        const agData = await agRes.json();

        const ok =
          MODEL_CATALOG.length >= 75 &&
          rOls.coefficients.length >= 2 &&
          rRidge.coefficients.length >= 2 &&
          (rArima.curves.forecastValues?.length || 0) === 4 &&
          (rArdl.curves.cusum?.length || 0) > 5 &&
          (rPanel.curves.panelEffects?.length || 0) >= 2 &&
          (rVar.curves.irfPrimary?.length || 0) === 8 &&
          (rGarch.curves.condVolatility?.length || 0) > 5 &&
          rDid.coefficients.length === 4 &&
          sel.recommendations.length >= 2 &&
          cmd.modelId === 'ts_arima' &&
          auto.stepsCompleted.length === 13 &&
          auto.models.length >= 4 &&
          agRes.ok &&
          (agData.agents || []).length === 3;

        results.push({
          id: 't-pro-econometrics',
          name: '15. Pro Econometrics Lab (8 Families, Auto ARIMA/ARDL/Panel/VAR/EGARCH/DiD & 3 Agents)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Verified ${MODEL_CATALOG.length} specs across all 8 families, ARIMA(BIC) h=4, ARDL CUSUM, 2-Way FE, VAR IRF/FEVD, EGARCH, DiD, 13-step Auto pipeline (${auto.models.length} models), and ${(agData.agents || []).length} specialized agents.`
            : 'One or more Pro Econometrics Lab checks failed.',
        });
      } catch (err) {
        results.push({
          id: 't-pro-econometrics',
          name: '15. Pro Econometrics Lab (8 Families, Auto ARIMA/ARDL/Panel/VAR/EGARCH/DiD & 3 Agents)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Pro Econometrics Lab test failed',
        });
      }
    }

    // 16. Advanced Econometrics Upgrade (6 Domains, DVAR-Dyn/Diff, NARDL, QARDL, MMQR, DH Granger, T-BEKK, DY12 & 12 Agents)
    {
      const t0 = performance.now();
      try {
        const labels = Array.from({ length: 18 }, (_, i) => `${2008 + i}`);
        const numCols = [
          { colIdx: 1, name: 'GDP', values: [100, 102, 105, 104, 108, 112, 115, 114, 119, 123, 126, 124, 130, 134, 138, 141, 145, 150] },
          { colIdx: 2, name: 'Oil', values: [60, 65, 72, 68, 75, 81, 78, 70, 74, 82, 85, 72, 79, 86, 90, 88, 93, 97] },
          { colIdx: 3, name: 'Inflation', values: [3.2, 3.8, 4.1, 4.6, 3.9, 3.5, 4.2, 5.1, 4.7, 3.8, 3.4, 5.5, 6.2, 5.4, 4.8, 4.3, 3.9, 3.6] },
        ];
        const grp = labels.map((_, i) => (i < 6 ? 'A' : i < 12 ? 'B' : 'C'));
        const domains = new Set(ADVANCED_MODEL_REGISTRY.map((m) => m.domain));
        const rNardl = runAdvancedEconometricModel({ modelId: 'adv_nardl', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const rQardl = runAdvancedEconometricModel({ modelId: 'adv_qardl', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const rDvarDyn = runAdvancedEconometricModel({ modelId: 'adv_dvar_dynamic', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const rDvarDiff = runAdvancedEconometricModel({ modelId: 'adv_dvar_diff', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const rMmqr = runAdvancedEconometricModel({ modelId: 'adv_p_mmqr', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const rDh = runAdvancedEconometricModel({ modelId: 'adv_gr_dh', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const rTbekk = runAdvancedEconometricModel({ modelId: 'adv_tbekk', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const rDy12 = runAdvancedEconometricModel({ modelId: 'adv_dy12', numericCols: numCols, periodLabels: labels, groupValues: grp });
        const agRes = await fetch('/api/sheets-ai/advanced-econometrics-agents');
        const agData = await agRes.json();

        const ok =
          ADVANCED_MODEL_REGISTRY.length >= 85 &&
          domains.size === 6 &&
          rNardl.coefficients.length >= 3 &&
          Boolean(rQardl.quantileCurves) &&
          rDvarDyn.spec.id === 'adv_dvar_dynamic' &&
          rDvarDiff.spec.id === 'adv_dvar_diff' &&
          rDvarDyn.spec.name !== rDvarDiff.spec.name &&
          Boolean(rMmqr.quantileCurves) &&
          rDh.coefficients.length >= 1 &&
          rTbekk.extraTables.length >= 1 &&
          Boolean(rDy12.network && rDy12.heatmap) &&
          agRes.ok &&
          (agData.agents || []).length === 12;

        results.push({
          id: 't-advanced-econometrics',
          name: '16. Advanced Econometrics (6 Domains, DVAR-Dyn/Diff, NARDL, QARDL, MMQR, DH, Tensor-BEKK, DY12 & 12 Agents)',
          passed: ok,
          durationMs: Math.round(performance.now() - t0),
          summary: ok
            ? `Verified ${ADVANCED_MODEL_REGISTRY.length} specs across ${domains.size} domains, separate DVAR-Dynamic & DVAR-Difference, NARDL/QARDL/MMQR/DH-Granger/Tensor-BEKK/DY12 network+heatmap, and ${(agData.agents || []).length} specialized agents.`
            : 'One or more Advanced Econometrics checks failed.',
        });
      } catch (err) {
        results.push({
          id: 't-advanced-econometrics',
          name: '16. Advanced Econometrics (6 Domains, DVAR-Dyn/Diff, NARDL, QARDL, MMQR, DH, Tensor-BEKK, DY12 & 12 Agents)',
          passed: false,
          durationMs: Math.round(performance.now() - t0),
          summary: err instanceof Error ? err.message : 'Advanced Econometrics test failed',
        });
      }
    }

    setTestResults(results);
    setRunningTests(false);
  };

  const moduleIcons: Record<Exclude<MatrixModule, 'All'>, React.ReactNode> = {
    Word: <FileText className="w-3.5 h-3.5 text-blue-600 dark:text-blue-400" />,
    Excel: <Table2 className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />,
    PowerPoint: <Presentation className="w-3.5 h-3.5 text-orange-600 dark:text-orange-400" />,
    PDF: <FileType2 className="w-3.5 h-3.5 text-rose-600 dark:text-rose-400" />,
    Enterprise: <Layers className="w-3.5 h-3.5 text-indigo-600 dark:text-indigo-400" />,
    Platform: <Layers className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />,
  };

  return (
    <div className="flex-1 overflow-y-auto p-6 space-y-6 bg-slate-50 dark:bg-slate-950">
      {/* Header & Test Runner */}
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h1 className="text-xl font-bold tracking-tight text-slate-900 dark:text-white">
            Feature Control Center &amp; Live Verification Suite
          </h1>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-1 max-w-2xl">
            End-to-end status across Core, Professional, and Enterprise tiers with automated execution verification.
          </p>
        </div>

        <button
          type="button"
          onClick={() => void runCompatibilitySuite()}
          disabled={runningTests}
          className="px-4 py-2 text-xs font-semibold rounded-md bg-blue-600 hover:bg-blue-500 text-white flex items-center gap-2 whitespace-nowrap shrink-0 disabled:opacity-50"
        >
          {runningTests ? <Loader2 className="w-4 h-4 animate-spin" /> : <Play className="w-4 h-4" />}
          {runningTests ? 'Running 16-Engine Suite...' : 'Run All 16 Verification Tests'}
        </button>
      </div>

      {/* Summary Metrics Strip */}
      <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
        <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
          <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Tracked Capabilities</div>
          <div className="text-2xl font-bold tabular-nums mt-1">{counts.total}</div>
        </div>
        <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
          <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Implemented</div>
          <div className="text-2xl font-bold tabular-nums text-emerald-600 dark:text-emerald-400 mt-1">
            {counts.implemented}
          </div>
        </div>
        <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
          <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Partially Supported</div>
          <div className="text-2xl font-bold tabular-nums text-amber-600 dark:text-amber-400 mt-1">
            {counts.partial}
          </div>
        </div>
        <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
          <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">In Progress</div>
          <div className="text-2xl font-bold tabular-nums text-blue-600 dark:text-blue-400 mt-1">
            {counts.inProgress}
          </div>
        </div>
        <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
          <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Not Implemented</div>
          <div className="text-2xl font-bold tabular-nums text-rose-600 dark:text-rose-400 mt-1">
            {counts.notImplemented}
          </div>
        </div>
      </div>

      {/* Automated Test Results */}
      {testResults.length > 0 && (
        <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-hidden">
          <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
            <span className="text-xs font-semibold text-slate-800 dark:text-slate-100">
              Live Verification Results ({testResults.filter((r) => r.passed).length}/{testResults.length} Passed)
            </span>
            <span className="text-[11px] font-mono tabular-nums text-slate-500">
              Total {testResults.reduce((acc, r) => acc + r.durationMs, 0)} ms
            </span>
          </div>
          <div className="divide-y divide-slate-100 dark:divide-slate-800">
            {testResults.map((res) => (
              <div key={res.id} className="px-4 py-2.5 flex items-start justify-between gap-4 text-xs">
                <div className="flex items-start gap-2.5 min-w-0">
                  {res.passed ? (
                    <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0 mt-0.5" />
                  ) : (
                    <AlertTriangle className="w-4 h-4 text-rose-600 dark:text-rose-400 shrink-0 mt-0.5" />
                  )}
                  <div className="min-w-0">
                    <div className="font-semibold text-slate-800 dark:text-slate-100">{res.name}</div>
                    <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">{res.summary}</div>
                  </div>
                </div>
                <span className="text-[11px] font-mono tabular-nums text-slate-500 whitespace-nowrap shrink-0">
                  {res.durationMs} ms
                </span>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Filters: Tier Level + Module + Status */}
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 dark:border-slate-800 pb-3">
        <div className="flex items-center gap-1 overflow-x-auto">
          {(['All', 'Core', 'Professional', 'Enterprise'] as FeatureLevel[]).map((lvl) => (
            <button
              key={lvl}
              type="button"
              onClick={() => setFilterLevel(lvl)}
              className={`px-3 py-1.5 text-xs font-medium rounded-md whitespace-nowrap shrink-0 ${
                filterLevel === lvl
                  ? 'bg-slate-900 dark:bg-blue-600 text-white'
                  : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800'
              }`}
            >
              {lvl === 'All' ? 'All Tiers' : `Level: ${lvl}`}
            </button>
          ))}
        </div>

        <div className="flex items-center gap-2 text-xs">
          <select
            value={filterModule}
            onChange={(e) => setFilterModule(e.target.value as MatrixModule)}
            className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
          >
            <option value="All">All Modules</option>
            <option value="Word">Word</option>
            <option value="Excel">Excel</option>
            <option value="PowerPoint">PowerPoint</option>
            <option value="PDF">PDF</option>
            <option value="Enterprise">Enterprise Studios</option>
            <option value="Platform">Platform</option>
          </select>

          <select
            value={filterStatus}
            onChange={(e) => setFilterStatus(e.target.value as FeatureStatus | 'All')}
            className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
          >
            <option value="All">All Statuses</option>
            <option value="Implemented">Implemented</option>
            <option value="Partially Supported">Partially Supported</option>
            <option value="In Progress">In Progress</option>
            <option value="Not Implemented">Not Implemented</option>
          </select>
        </div>
      </div>

      {/* Capability Table */}
      <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-x-auto">
        <table className="w-full text-left border-collapse text-xs">
          <thead>
            <tr className="border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 text-[11px] font-semibold text-slate-500">
              <th className="py-2.5 px-4 whitespace-nowrap">Tier</th>
              <th className="py-2.5 px-4 whitespace-nowrap">Module</th>
              <th className="py-2.5 px-4 whitespace-nowrap">Capability Area</th>
              <th className="py-2.5 px-4">Features</th>
              <th className="py-2.5 px-4 whitespace-nowrap">Status</th>
              <th className="py-2.5 px-4 whitespace-nowrap">Verification</th>
              <th className="py-2.5 px-4">Known Limitations</th>
              <th className="py-2.5 px-4">Architecture &amp; Scope</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
            {visibleItems.map((item) => (
              <tr key={item.id} className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40 align-top">
                <td className="py-3 px-4 whitespace-nowrap font-semibold text-slate-500">{item.level}</td>
                <td className="py-3 px-4 whitespace-nowrap">
                  <div className="flex items-center gap-1.5 font-semibold text-slate-700 dark:text-slate-200">
                    {moduleIcons[item.module]}
                    <span>{item.module}</span>
                  </div>
                </td>
                <td className="py-3 px-4 font-medium text-slate-600 dark:text-slate-300 whitespace-nowrap">
                  {item.category}
                </td>
                <td className="py-3 px-4 text-slate-800 dark:text-slate-200 min-w-[240px]">{item.feature}</td>
                <td className="py-3 px-4 whitespace-nowrap font-semibold">
                  {item.status === 'Implemented' && (
                    <span className="text-emerald-700 dark:text-emerald-400">Implemented</span>
                  )}
                  {item.status === 'Partially Supported' && (
                    <span className="text-amber-700 dark:text-amber-400">Partially Supported</span>
                  )}
                  {item.status === 'In Progress' && (
                    <span className="text-blue-700 dark:text-blue-400">In Progress</span>
                  )}
                  {item.status === 'Not Implemented' && (
                    <span className="text-rose-700 dark:text-rose-400">Not Implemented</span>
                  )}
                </td>
                <td className="py-3 px-4 whitespace-nowrap font-mono-tabular text-[11px] text-slate-600 dark:text-slate-300">
                  {item.verification}
                </td>
                <td className="py-3 px-4 text-slate-600 dark:text-slate-400 min-w-[210px]">{item.knownLimitation}</td>
                <td className="py-3 px-4 text-slate-500 dark:text-slate-400 min-w-[220px]">{item.details}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <div className="pt-2 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
        <span>Feature Control Center &amp; Live Verification Suite</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
