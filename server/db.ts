import { DatabaseSync } from 'node:sqlite';
import path from 'node:path';
import fs from 'node:fs';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import type {
  WorkspaceDocument,
  DocumentSummary,
  DocumentVersion,
  AiUsageLog,
  DocModuleType,
  DocumentContent,
  ResearchReference,
  WorkspaceTask,
  TaskStatus,
  TaskPriority,
  WorkflowDefinition,
  WorkflowStep,
  WorkflowLog,
  SqlQueryHistoryItem,
  AiAgentLogEntry,
  AiAgentMode,
  ProvenanceRecord,
  DocumentIntelligenceGraph,
  IntelGraphNode,
  IntelGraphEdge,
  RegionalDevIndicator,
  ContradictionAlert,
  SlideBrandKit,
  SlideUserTemplate,
  PptxContent,
  SlideAiProviderProfile,
  SlideAiAgentSetting,
  SlideGeneratedAsset,
  SlideAgentJob,
  SlideAiAgentId,
} from '../src/types/office.ts';

const dataDir = path.resolve(process.cwd(), 'data');
if (!fs.existsSync(dataDir)) {
  fs.mkdirSync(dataDir, { recursive: true });
}

const dbPath = path.join(dataDir, 'rustoffice.db');
const db = new DatabaseSync(dbPath);

// Dedicated Read/Write sandbox SQLite file for Database Studio DDL/DML experiments
const sandboxDbPath = path.join(dataDir, 'sandbox_studio.db');
const sandboxDb = new DatabaseSync(sandboxDbPath);

db.exec(`
  PRAGMA journal_mode = WAL;

  CREATE TABLE IF NOT EXISTS documents (
    id TEXT PRIMARY KEY,
    title TEXT NOT NULL,
    type TEXT NOT NULL,
    folder TEXT NOT NULL DEFAULT 'Workspace',
    is_favorite INTEGER NOT NULL DEFAULT 0,
    content_json TEXT NOT NULL,
    plain_text TEXT NOT NULL DEFAULT '',
    word_count INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
  );

  CREATE VIRTUAL TABLE IF NOT EXISTS documents_fts USING fts5(
    id UNINDEXED,
    title,
    plain_text,
    tokenize='unicode61'
  );

  CREATE TABLE IF NOT EXISTS document_versions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    document_id TEXT NOT NULL,
    summary TEXT NOT NULL,
    content_json TEXT NOT NULL,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS ai_usage_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    model TEXT NOT NULL,
    task TEXT NOT NULL,
    input_tokens INTEGER NOT NULL DEFAULT 0,
    output_tokens INTEGER NOT NULL DEFAULT 0,
    estimated_cost_usd REAL NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS research_references (
    id TEXT PRIMARY KEY,
    citation_key TEXT NOT NULL,
    title TEXT NOT NULL,
    authors TEXT NOT NULL,
    year TEXT NOT NULL,
    journal TEXT NOT NULL DEFAULT '',
    doi TEXT NOT NULL DEFAULT '',
    abstract TEXT NOT NULL DEFAULT '',
    tags TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS workspace_tasks (
    id TEXT PRIMARY KEY,
    title TEXT NOT NULL,
    description TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'todo',
    priority TEXT NOT NULL DEFAULT 'medium',
    due_date TEXT NOT NULL DEFAULT '',
    linked_doc_id TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS workflows (
    id TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    description TEXT NOT NULL DEFAULT '',
    trigger_type TEXT NOT NULL DEFAULT 'manual',
    steps_json TEXT NOT NULL,
    last_run_at TEXT,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS workflow_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    workflow_id TEXT NOT NULL,
    workflow_name TEXT NOT NULL,
    status TEXT NOT NULL,
    output_summary TEXT NOT NULL,
    executed_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS sql_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    database_target TEXT NOT NULL,
    sql_text TEXT NOT NULL,
    row_count INTEGER NOT NULL DEFAULT 0,
    duration_ms REAL NOT NULL DEFAULT 0,
    executed_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS agent_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    mode TEXT NOT NULL,
    prompt TEXT NOT NULL,
    steps_summary TEXT NOT NULL,
    status TEXT NOT NULL,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS provenance_ledger (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    source_type TEXT NOT NULL,
    source_ref TEXT NOT NULL,
    target_doc_id TEXT NOT NULL,
    calculation_summary TEXT NOT NULL,
    model_used TEXT NOT NULL,
    confidence_note TEXT NOT NULL DEFAULT '',
    offline_mode INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS national_dev_regions (
    id TEXT PRIMARY KEY,
    region_code TEXT NOT NULL,
    region_name TEXT NOT NULL,
    corridor TEXT NOT NULL,
    gdp_growth_pct REAL NOT NULL,
    unemployment_pct REAL NOT NULL,
    inflation_pct REAL NOT NULL,
    public_investment_m REAL NOT NULL,
    digital_index REAL NOT NULL,
    population_m REAL NOT NULL,
    lat REAL NOT NULL,
    lon REAL NOT NULL,
    map_x REAL NOT NULL,
    map_y REAL NOT NULL,
    updated_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS slide_brand_kits (
    id TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    organization TEXT NOT NULL,
    primary_hex TEXT NOT NULL,
    secondary_hex TEXT NOT NULL,
    accent_hex TEXT NOT NULL,
    bg_hex TEXT NOT NULL,
    fg_hex TEXT NOT NULL,
    heading_font TEXT NOT NULL,
    body_font TEXT NOT NULL,
    logo_data_url TEXT NOT NULL DEFAULT '',
    logo_position TEXT NOT NULL DEFAULT 'top-right',
    footer_text TEXT NOT NULL DEFAULT '',
    is_system INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS slide_user_templates (
    id TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    category TEXT NOT NULL,
    industry TEXT NOT NULL,
    style TEXT NOT NULL,
    scope TEXT NOT NULL DEFAULT 'my_design',
    preset_id TEXT NOT NULL,
    deck_json TEXT NOT NULL,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS slide_ai_providers (
    id TEXT PRIMARY KEY,
    adapter TEXT NOT NULL,
    name TEXT NOT NULL,
    kind TEXT NOT NULL,
    category TEXT NOT NULL,
    license TEXT NOT NULL,
    hardware_requirement TEXT NOT NULL,
    endpoint_url TEXT NOT NULL DEFAULT '',
    default_model TEXT NOT NULL,
    supported_models_json TEXT NOT NULL,
    pricing_note TEXT NOT NULL,
    privacy_note TEXT NOT NULL,
    enabled INTEGER NOT NULL DEFAULT 1,
    status TEXT NOT NULL DEFAULT 'untested',
    last_message TEXT NOT NULL DEFAULT '',
    last_checked_at TEXT
  );

  CREATE TABLE IF NOT EXISTS slide_ai_agents (
    id TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    role TEXT NOT NULL,
    kind TEXT NOT NULL,
    enabled INTEGER NOT NULL DEFAULT 1,
    preferred_provider_id TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'idle',
    last_task TEXT NOT NULL DEFAULT '',
    last_updated_at TEXT
  );

  CREATE TABLE IF NOT EXISTS slide_generated_assets (
    id TEXT PRIMARY KEY,
    prompt TEXT NOT NULL,
    negative_prompt TEXT NOT NULL DEFAULT '',
    style_preset TEXT NOT NULL,
    aspect_ratio TEXT NOT NULL,
    resolution TEXT NOT NULL,
    seed INTEGER NOT NULL DEFAULT 42,
    provider_id TEXT NOT NULL,
    model_name TEXT NOT NULL,
    asset_kind TEXT NOT NULL,
    data_url TEXT NOT NULL,
    svg_code TEXT NOT NULL DEFAULT '',
    license TEXT NOT NULL,
    attribution TEXT NOT NULL,
    is_favorite INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS slide_agent_jobs (
    id TEXT PRIMARY KEY,
    title TEXT NOT NULL,
    workflow_id TEXT NOT NULL,
    execution_mode TEXT NOT NULL,
    status TEXT NOT NULL,
    progress_pct INTEGER NOT NULL DEFAULT 0,
    slide_count INTEGER NOT NULL DEFAULT 0,
    generated_assets_count INTEGER NOT NULL DEFAULT 0,
    estimated_cost_note TEXT NOT NULL DEFAULT '',
    steps_json TEXT NOT NULL DEFAULT '[]',
    warnings_json TEXT NOT NULL DEFAULT '[]',
    created_at TEXT NOT NULL,
    finished_at TEXT
  );

  CREATE TABLE IF NOT EXISTS sheets_analysis_runs (
    id TEXT PRIMARY KEY,
    doc_title TEXT NOT NULL,
    section TEXT NOT NULL,
    method TEXT NOT NULL,
    engine_used TEXT NOT NULL,
    research_question TEXT NOT NULL DEFAULT '',
    params_json TEXT NOT NULL DEFAULT '{}',
    results_json TEXT NOT NULL DEFAULT '{}',
    reproducible_script TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
  );
`);

sandboxDb.exec(`
  PRAGMA journal_mode = WAL;
  CREATE TABLE IF NOT EXISTS regional_indicators (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    region TEXT NOT NULL,
    year INTEGER NOT NULL,
    gdp_growth_pct REAL NOT NULL,
    digital_index REAL NOT NULL,
    exports_usd_m REAL NOT NULL
  );
`);

function syncFts(id: string, title: string, plainText: string): void {
  const del = db.prepare('DELETE FROM documents_fts WHERE id = ?');
  del.run(id);
  const ins = db.prepare('INSERT INTO documents_fts (id, title, plain_text) VALUES (?, ?, ?)');
  ins.run(id, title, plainText);
}

export function extractPlainText(type: DocModuleType, content: DocumentContent): string {
  try {
    if (type === 'docx') {
      const c = content as { html?: string };
      return (c.html || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    }
    if (type === 'xlsx') {
      const c = content as { sheets?: Array<{ name: string; cells: Record<string, { raw: string }> }> };
      return (c.sheets || [])
        .map((s) => `${s.name} ` + Object.values(s.cells || {}).map((cell) => cell.raw).join(' '))
        .join(' ')
        .trim();
    }
    if (type === 'pptx') {
      const c = content as {
        slides?: Array<{
          title: string;
          subtitle?: string;
          bullets?: string[];
          rightBullets?: string[];
          notes?: string;
        }>;
      };
      return (c.slides || [])
        .map((s) => [s.title, s.subtitle, ...(s.bullets || []), ...(s.rightBullets || []), s.notes].filter(Boolean).join(' '))
        .join(' ')
        .trim();
    }
    if (type === 'pdf') {
      const c = content as { extractedText?: string; fileName?: string };
      return `${c.fileName || ''} ${c.extractedText || ''}`.trim();
    }
    if (type === 'md') {
      const c = content as { source?: string };
      return (c.source || '').replace(/[#*_`<>]/g, ' ').replace(/\s+/g, ' ').trim();
    }
  } catch {
    return '';
  }
  return '';
}

export function computeWordCount(text: string): number {
  const trimmed = text.trim();
  if (!trimmed) return 0;
  return trimmed.split(/\s+/).length;
}

async function generateSamplePdfBase64(): Promise<{ base64: string; text: string; pageCount: number }> {
  const pdfDoc = await PDFDocument.create();
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const page1 = pdfDoc.addPage([595.28, 841.89]);
  page1.drawText('SmartOffice+ — 2026 Macroeconomic & AI Adoption Brief', {
    x: 50,
    y: 770,
    size: 18,
    font: fontBold,
    color: rgb(0.06, 0.09, 0.16),
  });
  page1.drawText('Executive Summary & Digital Infrastructure Indicators', {
    x: 50,
    y: 742,
    size: 12,
    font: font,
    color: rgb(0.28, 0.33, 0.41),
  });

  const p1Lines = [
    '1. Strategic Overview: Enterprise AI productivity tools are accelerating digital',
    'transformation across North Africa and Mediterranean corridors. Organizations adopting',
    'local-first document automation report 34% faster quarterly reporting cycles.',
    '',
    '2. Key Quantitative Benchmarks (2024 - 2026):',
    '  - Cloud & Edge AI Adoption Rate: 41.8% across mid-to-large enterprises',
    '  - Multilingual NLP Coverage (Arabic, French, English): 92.4% accuracy',
    '  - Document Processing Cost Reduction: 28.5% year-over-year',
    '  - Sovereign Data Compliance Readiness: 87.0% audited workspaces',
    '',
    '3. Strategic Recommendations:',
    '  a) Standardize interoperable OOXML (DOCX/XLSX/PPTX) and PDF/A archiving.',
    '  b) Deploy multilingual RTL-aware tooling for Arabic and French executive briefs.',
    '  c) Maintain strict local-first data governance with explicit AI context approval.',
  ];

  let y = 690;
  for (const line of p1Lines) {
    page1.drawText(line, { x: 50, y, size: 11, font, color: rgb(0.12, 0.16, 0.23) });
    y -= 20;
  }

  const page2 = pdfDoc.addPage([595.28, 841.89]);
  page2.drawText('Page 2 — Sectoral Breakdown & Implementation Roadmap', {
    x: 50,
    y: 770,
    size: 16,
    font: fontBold,
    color: rgb(0.06, 0.09, 0.16),
  });
  const p2Lines = [
    'Sectoral Productivity Gains (Estimated Annual Impact):',
    '  - Energy & Industrial Logistics: +18.4% operational throughput',
    '  - Financial Services & Treasury: +26.1% audit reconciliation speed',
    '  - Public Administration & Legal: +31.0% bilingual drafting efficiency',
    '  - Higher Education & Research: +22.7% literature synthesis output',
    '',
    'Implementation Phases:',
    '  Phase I (Q1-Q2): Local workspace indexing with SQLite FTS5 search.',
    '  Phase II (Q3-Q4): Automated XLSX analytics, PPTX briefing decks, and PDF OCR.',
  ];
  let y2 = 720;
  for (const line of p2Lines) {
    page2.drawText(line, { x: 50, y: y2, size: 11, font, color: rgb(0.12, 0.16, 0.23) });
    y2 -= 20;
  }

  const bytes = await pdfDoc.save();
  const base64 = Buffer.from(bytes).toString('base64');
  const text = [...p1Lines, '', ...p2Lines].join('\n');
  return { base64, text, pageCount: 2 };
}

function seedEnterpriseTables(): void {
  const now = new Date().toISOString();

  const refCount = (db.prepare('SELECT COUNT(*) as c FROM research_references').get() as { c: number }).c;
  if (refCount === 0) {
    const insRef = db.prepare(
      'INSERT INTO research_references (id, citation_key, title, authors, year, journal, doi, abstract, tags, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)'
    );
    insRef.run(
      'ref-1',
      'Brynjolfsson2025',
      'Generative AI at Work: Productivity Effects in Enterprise Knowledge Workflows',
      'Brynjolfsson, E., Li, D., & Raymond, L.',
      '2025',
      'Quarterly Journal of Economics',
      '10.1093/qje/qjae042',
      'Empirical field study measuring output acceleration and quality convergence when knowledge workers use integrated AI assistants.',
      'AI Productivity, Econometrics, Knowledge Work',
      now
    );
    insRef.run(
      'ref-2',
      'White1980',
      'A Heteroskedasticity-Consistent Covariance Matrix Estimator and a Direct Test for Heteroskedasticity',
      'White, H.',
      '1980',
      'Econometrica',
      '10.2307/1912934',
      'Foundational estimator for robust standard errors (HC0/HC1) in linear regression models under unknown error variance.',
      'Econometrics, Robust SE, OLS',
      now
    );
    insRef.run(
      'ref-3',
      'DickeyFuller1979',
      'Distribution of the Estimators for Autoregressive Time Series With a Unit Root',
      'Dickey, D. A., & Fuller, W. A.',
      '1979',
      'Journal of the American Statistical Association',
      '10.1080/01621459.1979.10482531',
      'Formal unit-root hypothesis test for determining stationarity in macroeconomic and financial time series.',
      'Time Series, Unit Root, Stationarity',
      now
    );
  }

  const taskCount = (db.prepare('SELECT COUNT(*) as c FROM workspace_tasks').get() as { c: number }).c;
  if (taskCount === 0) {
    const insTask = db.prepare(
      'INSERT INTO workspace_tasks (id, title, description, status, priority, due_date, linked_doc_id, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)'
    );
    insTask.run(
      'task-1',
      'Verify Q4 econometric regression diagnostics',
      'Run OLS + HC1 Robust Standard Errors and Durbin-Watson checks on Q4 Macro Forecast.',
      'in_progress',
      'high',
      '2026-12-18',
      'sheet-q4-forecast',
      now
    );
    insTask.run(
      'task-2',
      'Finalize French & Arabic executive summary',
      'Translate Algeria Digital Economy 2026 Report with preserved OOXML formatting.',
      'review',
      'medium',
      '2026-12-20',
      'doc-algeria-report',
      now
    );
    insTask.run(
      'task-3',
      'Export board briefing deck to PPTX & PDF',
      'Audit text density and speaker notes timing before board rehearsal.',
      'todo',
      'medium',
      '2026-12-22',
      'deck-ai-algeria',
      now
    );
  }

  const wfCount = (db.prepare('SELECT COUNT(*) as c FROM workflows').get() as { c: number }).c;
  if (wfCount === 0) {
    const insWf = db.prepare(
      'INSERT INTO workflows (id, name, description, trigger_type, steps_json, last_run_at, created_at) VALUES (?, ?, ?, ?, ?, ?, ?)'
    );
    insWf.run(
      'wf-1',
      'Quarterly Economic Audit & Briefing Pipeline',
      'Searches workspace reports, audits Excel formula integrity, and generates a summary memo in Word.',
      'manual',
      JSON.stringify([
        { id: 's1', kind: 'search_docs', label: 'Index & retrieve workspace documents matching "Forecast"', config: { query: 'Forecast' } },
        { id: 's2', kind: 'run_formula_audit', label: 'Audit numeric cells and formula references across workbooks', config: {} },
        { id: 's3', kind: 'ai_report_docx', label: 'Compile executive audit findings into a new DOCX report', config: { title: 'Automated Audit Briefing' } },
      ]),
      null,
      now
    );
    insWf.run(
      'wf-2',
      'Spreadsheet Normalization Sandbox Macro',
      'Executes a sandboxed JavaScript calculation transform over workspace metrics and logs outputs.',
      'manual',
      JSON.stringify([
        {
          id: 's1',
          kind: 'js_transform',
          label: 'Run sandboxed CAGR & portfolio growth summary',
          config: {
            code: 'const growth = ((271.2 - 218.7) / 218.7) * 100;\n({ portfolio2025: 218.7, portfolio2026: 271.2, growthPct: Number(growth.toFixed(2)) });',
          },
        },
      ]),
      null,
      now
    );
  }

  const sbCount = (sandboxDb.prepare('SELECT COUNT(*) as c FROM regional_indicators').get() as { c: number }).c;
  if (sbCount === 0) {
    const insSb = sandboxDb.prepare(
      'INSERT INTO regional_indicators (region, year, gdp_growth_pct, digital_index, exports_usd_m) VALUES (?, ?, ?, ?, ?)'
    );
    insSb.run('North Africa', 2024, 3.8, 54.2, 48200);
    insSb.run('North Africa', 2025, 4.1, 59.8, 53400);
    insSb.run('North Africa', 2026, 4.5, 65.4, 59800);
    insSb.run('Mediterranean West', 2024, 2.1, 74.0, 112500);
    insSb.run('Mediterranean West', 2025, 2.3, 77.6, 119200);
    insSb.run('Mediterranean West', 2026, 2.6, 81.3, 127900);
  }

  const provCount = (db.prepare('SELECT COUNT(*) as c FROM provenance_ledger').get() as { c: number }).c;
  if (provCount === 0) {
    const insProv = db.prepare(
      'INSERT INTO provenance_ledger (source_type, source_ref, target_doc_id, calculation_summary, model_used, confidence_note, offline_mode, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)'
    );
    insProv.run(
      'econometrics',
      'sheet-q4-forecast, ref-1 (Brynjolfsson2025)',
      'doc-algeria-report',
      'Portfolio sum verified at $218.7M (2025) -> $271.2M (2026 forecast); YoY growth +24.0% across 5 segments.',
      'deterministic-formula-engine',
      'Exact spreadsheet cell evaluation (no LLM estimation)',
      1,
      now
    );
    insProv.run(
      'ai_agent',
      'doc-algeria-report, pdf-macro-brief',
      'deck-ai-algeria',
      'Executive deck aligned with sector efficiency figures (Energy 18.4%, Finance 26.1%, Public Admin 31.0%).',
      'gemini-4-hydrogen',
      'Verified against PDF benchmark page 2 & Word report table',
      0,
      now
    );
  }

  const regCount = (db.prepare('SELECT COUNT(*) as c FROM national_dev_regions').get() as { c: number }).c;
  if (regCount === 0) {
    const insReg = db.prepare(
      `INSERT INTO national_dev_regions
       (id, region_code, region_name, corridor, gdp_growth_pct, unemployment_pct, inflation_pct, public_investment_m, digital_index, population_m, lat, lon, map_x, map_y, updated_at)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    insReg.run('reg-16', 'DZ-16', 'Algiers North-Center', 'North', 4.6, 8.9, 4.1, 2450, 78.4, 3.45, 36.75, 3.06, 250, 72, now);
    insReg.run('reg-31', 'DZ-31', 'Oran West Corridor', 'West', 4.3, 9.8, 3.9, 1680, 71.2, 1.85, 35.70, -0.63, 125, 96, now);
    insReg.run('reg-25', 'DZ-25', 'Constantine East Hub', 'East', 3.9, 10.6, 4.0, 1420, 67.5, 1.32, 36.36, 6.61, 375, 84, now);
    insReg.run('reg-19', 'DZ-19', 'Setif Industrial Highland', 'Highlands', 3.6, 11.4, 4.2, 1180, 61.8, 1.78, 36.19, 5.41, 315, 138, now);
    insReg.run('reg-30', 'DZ-30', 'Ouargla Energy Belt', 'South', 5.1, 12.1, 4.3, 1950, 56.4, 0.72, 31.95, 5.33, 338, 225, now);
    insReg.run('reg-11', 'DZ-11', 'Tamanrasset South Corridor', 'South', 3.1, 14.8, 4.5, 890, 44.2, 0.28, 22.79, 5.52, 295, 345, now);
  }
}

export async function initializeDatabase(): Promise<void> {
  seedEnterpriseTables();

  const countRow = db.prepare('SELECT COUNT(*) as cnt FROM documents').get() as { cnt: number };
  if (countRow.cnt > 0) return;

  const now = new Date().toISOString();
  const samplePdf = await generateSamplePdfBase64();

  const seeds: Array<Omit<WorkspaceDocument, 'plainText' | 'wordCount'>> = [
    {
      id: 'doc-algeria-report',
      title: 'Algeria Digital Economy 2026 Report',
      type: 'docx',
      folder: 'Reports',
      isFavorite: true,
      createdAt: now,
      updatedAt: now,
      content: {
        headerText: 'SmartOffice+ · Strategic Economic Briefing',
        footerText: 'Confidential Draft · Multilingual Edition',
        showPageNumbers: true,
        margins: 'normal',
        direction: 'ltr',
        html: `<h1>Artificial Intelligence & Economic Modernization in Algeria (2026)</h1>
<p>Executive summary examining sovereign digital infrastructure, industrial automation, and multilingual enterprise productivity across key growth corridors.</p>
<h2>1. Macroeconomic Context & Digital Readiness</h2>
<p>Public and private investment in fiber backbones, university AI incubators, and fintech interoperability has accelerated measurable productivity across energy, logistics, and public administration.</p>
<table>
  <thead>
    <tr><th>Sector</th><th>2024 Baseline</th><th>2026 Target</th><th>Primary Catalyst</th></tr>
  </thead>
  <tbody>
    <tr><td>Energy &amp; Smart Grids</td><td>14.2% digitized</td><td>29.5% digitized</td><td>Predictive maintenance telemetry</td></tr>
    <tr><td>Financial Services</td><td>22.0% automated</td><td>46.8% automated</td><td>Real-time treasury reconciliation</td></tr>
    <tr><td>Logistics &amp; Ports</td><td>11.5% automated</td><td>27.0% automated</td><td>Automated customs &amp; routing</td></tr>
  </tbody>
</table>
<h2>2. Multilingual Office Automation (Arabic, French, English)</h2>
<p>Cross-border trade and domestic governance require seamless bilingual and trilingual document workflows. Native RTL Arabic typesetting alongside French and English technical annexes reduces translation turnaround by over 40%.</p>
<h2>3. Policy & Enterprise Recommendations</h2>
<ul>
  <li>Establish open OOXML and PDF/A standards across administrative ministries.</li>
  <li>Prioritize local-first document indexing to protect sensitive corporate and fiscal data.</li>
  <li>Integrate AI-assisted statistical forecasting directly into financial spreadsheet workflows.</li>
</ul>`,
      },
    },
    {
      id: 'sheet-q4-forecast',
      title: 'Smart Sheets Workbook',
      type: 'xlsx',
      folder: 'Finance',
      isFavorite: true,
      createdAt: now,
      updatedAt: now,
      content: {
        activeSheetId: 'sheet-1',
        sheets: [
          {
            id: 'sheet-1',
            name: 'Sheet 1',
            conditionalRules: [],
            cells: {},
          },
        ],
      },
    },
    {
      id: 'deck-ai-algeria',
      title: 'Smart Slides Presentation',
      type: 'pptx',
      folder: 'Presentations',
      isFavorite: true,
      createdAt: now,
      updatedAt: now,
      content: {
        theme: 'ivory',
        direction: 'ltr',
        aspectRatio: '16:9',
        slides: [
          {
            id: 's1',
            layout: 'blank',
            title: '',
            subtitle: '',
            customBgColor: '#FFFFFF',
            elements: [],
            notes: '',
          },
        ],
      },
    },
    {
      id: 'pdf-macro-brief',
      title: 'Macroeconomic AI Brief 2026.pdf',
      type: 'pdf',
      folder: 'PDF Library',
      isFavorite: false,
      createdAt: now,
      updatedAt: now,
      content: {
        pdfBase64: samplePdf.base64,
        fileName: 'Macroeconomic AI Brief 2026.pdf',
        pageCount: samplePdf.pageCount,
        extractedText: samplePdf.text,
        annotations: [
          {
            id: 'ann-1',
            page: 1,
            text: 'Key benchmark: 34% faster quarterly reporting cycles with local-first automation.',
            color: 'amber',
            createdAt: now,
          },
        ],
      },
    },
    {
      id: 'md-architecture-spec',
      title: 'SmartOffice+ Architecture & MCP Spec',
      type: 'md',
      folder: 'Engineering',
      isFavorite: false,
      createdAt: now,
      updatedAt: now,
      content: {
        mode: 'markdown',
        source: `# SmartOffice+ — Technical Architecture & MCP Specification

## 1. Local-First Storage & Indexing

All workspace documents are persisted locally in **SQLite** with an **FTS5** virtual index (\`documents_fts\`) supporting sub-millisecond full-text retrieval across DOCX, XLSX, PPTX, PDF, and Markdown artifacts.

## 2. Supported Office Formats

| Format | Engine | Capabilities |
| :--- | :--- | :--- |
| \`.docx\` | OOXML Document Engine | Rich formatting, tables, headers/footers, RTL Arabic, PDF export |
| \`.xlsx\` | SheetJS + Formula Engine | \`SUM\`, \`AVERAGE\`, \`IF\`, \`COUNTIF\`, \`VLOOKUP\`, \`XLOOKUP\`, live charts |
| \`.pptx\` | OOXML Slide Studio | Editable layouts, tables, vector charts, speaker notes, presenter mode |
| \`.pdf\` | PDF-Lib + PDF.js | Render, search, extract text, annotate, merge, split, convert |
| \`.md\` / \`.html\` | Live Split Studio | Sanitized live HTML preview, export to PDF and DOCX |

## 3. MCP JSON-RPC 2.0 Endpoint

External AI coding agents can invoke workspace tools over \`POST /api/mcp\`:

\`\`\`json
{
  "jsonrpc": "2.0",
  "id": 1,
  "method": "tools/call",
  "params": {
    "name": "search_documents",
    "arguments": { "query": "Algeria" }
  }
}
\`\`\`
`,
      },
    },
  ];

  const insertDoc = db.prepare(`
    INSERT INTO documents (id, title, type, folder, is_favorite, content_json, plain_text, word_count, created_at, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `);

  for (const doc of seeds) {
    const plain = extractPlainText(doc.type, doc.content);
    const words = computeWordCount(plain);
    insertDoc.run(
      doc.id,
      doc.title,
      doc.type,
      doc.folder,
      doc.isFavorite ? 1 : 0,
      JSON.stringify(doc.content),
      plain,
      words,
      doc.createdAt,
      doc.updatedAt
    );
    syncFts(doc.id, doc.title, plain);
  }
}

export function listDocuments(filterType?: string, folder?: string): DocumentSummary[] {
  let sql = 'SELECT id, title, type, folder, is_favorite, word_count, created_at, updated_at FROM documents';
  const conditions: string[] = [];
  const params: Array<string> = [];

  if (filterType && filterType !== 'all') {
    conditions.push('type = ?');
    params.push(filterType);
  }
  if (folder && folder !== 'All') {
    conditions.push('folder = ?');
    params.push(folder);
  }
  if (conditions.length > 0) {
    sql += ' WHERE ' + conditions.join(' AND ');
  }
  sql += ' ORDER BY is_favorite DESC, updated_at DESC';

  const rows = db.prepare(sql).all(...params) as Array<{
    id: string;
    title: string;
    type: DocModuleType;
    folder: string;
    is_favorite: number;
    word_count: number;
    created_at: string;
    updated_at: string;
  }>;

  return rows.map((r) => ({
    id: r.id,
    title: r.title,
    type: r.type,
    folder: r.folder,
    isFavorite: Boolean(r.is_favorite),
    wordCount: r.word_count,
    createdAt: r.created_at,
    updatedAt: r.updated_at,
  }));
}

export function searchDocumentsFts(query: string): DocumentSummary[] {
  const sanitized = query.trim().replace(/[^\p{L}\p{N}\s_-]/gu, ' ').trim();
  if (!sanitized) return listDocuments();

  const ftsQuery = sanitized
    .split(/\s+/)
    .filter(Boolean)
    .map((term) => `"${term}"*`)
    .join(' ');

  const rows = db
    .prepare(
      `SELECT d.id, d.title, d.type, d.folder, d.is_favorite, d.word_count, d.created_at, d.updated_at,
              snippet(documents_fts, 2, '[', ']', '...', 18) AS snippet
       FROM documents_fts
       JOIN documents d ON d.id = documents_fts.id
       WHERE documents_fts MATCH ?
       ORDER BY rank`
    )
    .all(ftsQuery) as Array<{
    id: string;
    title: string;
    type: DocModuleType;
    folder: string;
    is_favorite: number;
    word_count: number;
    snippet: string;
    created_at: string;
    updated_at: string;
  }>;

  return rows.map((r) => ({
    id: r.id,
    title: r.title,
    type: r.type,
    folder: r.folder,
    isFavorite: Boolean(r.is_favorite),
    wordCount: r.word_count,
    snippet: r.snippet,
    createdAt: r.created_at,
    updatedAt: r.updated_at,
  }));
}

export function getDocumentById(id: string): WorkspaceDocument | null {
  const row = db
    .prepare(
      'SELECT id, title, type, folder, is_favorite, content_json, plain_text, word_count, created_at, updated_at FROM documents WHERE id = ?'
    )
    .get(id) as
    | {
        id: string;
        title: string;
        type: DocModuleType;
        folder: string;
        is_favorite: number;
        content_json: string;
        plain_text: string;
        word_count: number;
        created_at: string;
        updated_at: string;
      }
    | undefined;

  if (!row) return null;
  return {
    id: row.id,
    title: row.title,
    type: row.type,
    folder: row.folder,
    isFavorite: Boolean(row.is_favorite),
    content: JSON.parse(row.content_json) as DocumentContent,
    plainText: row.plain_text,
    wordCount: row.word_count,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  };
}

export function createDocument(input: {
  id?: string;
  title: string;
  type: DocModuleType;
  folder?: string;
  content: DocumentContent;
}): WorkspaceDocument {
  const id = input.id || `${input.type}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const now = new Date().toISOString();
  const plainText = extractPlainText(input.type, input.content);
  const wordCount = computeWordCount(plainText);
  const folder = input.folder || 'Workspace';

  db.prepare(
    `INSERT INTO documents (id, title, type, folder, is_favorite, content_json, plain_text, word_count, created_at, updated_at)
     VALUES (?, ?, ?, ?, 0, ?, ?, ?, ?, ?)`
  ).run(id, input.title, input.type, folder, JSON.stringify(input.content), plainText, wordCount, now, now);

  syncFts(id, input.title, plainText);
  return getDocumentById(id)!;
}

export function updateDocument(
  id: string,
  patch: {
    title?: string;
    folder?: string;
    isFavorite?: boolean;
    content?: DocumentContent;
    saveVersionSummary?: string;
  }
): WorkspaceDocument | null {
  const existing = getDocumentById(id);
  if (!existing) return null;

  const title = patch.title ?? existing.title;
  const folder = patch.folder ?? existing.folder;
  const isFavorite = patch.isFavorite ?? existing.isFavorite;
  const content = patch.content ?? existing.content;
  const plainText = extractPlainText(existing.type, content);
  const wordCount = computeWordCount(plainText);
  const now = new Date().toISOString();

  if (patch.saveVersionSummary) {
    db.prepare(
      'INSERT INTO document_versions (document_id, summary, content_json, created_at) VALUES (?, ?, ?, ?)'
    ).run(id, patch.saveVersionSummary, JSON.stringify(existing.content), now);
  }

  db.prepare(
    `UPDATE documents
     SET title = ?, folder = ?, is_favorite = ?, content_json = ?, plain_text = ?, word_count = ?, updated_at = ?
     WHERE id = ?`
  ).run(title, folder, isFavorite ? 1 : 0, JSON.stringify(content), plainText, wordCount, now, id);

  syncFts(id, title, plainText);
  return getDocumentById(id);
}

export function deleteDocument(id: string): boolean {
  db.prepare('DELETE FROM documents_fts WHERE id = ?').run(id);
  db.prepare('DELETE FROM document_versions WHERE document_id = ?').run(id);
  const res = db.prepare('DELETE FROM documents WHERE id = ?').run(id);
  return Number(res.changes) > 0;
}

export function listDocumentVersions(documentId: string): DocumentVersion[] {
  const rows = db
    .prepare(
      'SELECT id, document_id, summary, content_json, created_at FROM document_versions WHERE document_id = ? ORDER BY id DESC LIMIT 20'
    )
    .all(documentId) as Array<{
    id: number;
    document_id: string;
    summary: string;
    content_json: string;
    created_at: string;
  }>;

  return rows.map((r) => ({
    id: r.id,
    documentId: r.document_id,
    summary: r.summary,
    content: JSON.parse(r.content_json) as DocumentContent,
    createdAt: r.created_at,
  }));
}

export function logAiUsage(entry: {
  model: string;
  task: string;
  inputTokens: number;
  outputTokens: number;
}): void {
  const ratePer1kInput =
    entry.model === 'gemini-3.5-flash-lite' ? 0.0001 : entry.model === 'gemini-helium' ? 0.0002 : 0.0003;
  const ratePer1kOutput =
    entry.model === 'gemini-3.5-flash-lite' ? 0.0004 : entry.model === 'gemini-helium' ? 0.0008 : 0.0012;
  const estimatedCostUsd =
    (entry.inputTokens / 1000) * ratePer1kInput + (entry.outputTokens / 1000) * ratePer1kOutput;

  db.prepare(
    'INSERT INTO ai_usage_logs (model, task, input_tokens, output_tokens, estimated_cost_usd, created_at) VALUES (?, ?, ?, ?, ?, ?)'
  ).run(
    entry.model,
    entry.task,
    entry.inputTokens,
    entry.outputTokens,
    Number(estimatedCostUsd.toFixed(6)),
    new Date().toISOString()
  );
}

export function getAiUsageLogs(): { logs: AiUsageLog[]; totals: { requests: number; tokens: number; costUsd: number } } {
  const rows = db
    .prepare(
      'SELECT id, model, task, input_tokens, output_tokens, estimated_cost_usd, created_at FROM ai_usage_logs ORDER BY id DESC LIMIT 50'
    )
    .all() as Array<{
    id: number;
    model: string;
    task: string;
    input_tokens: number;
    output_tokens: number;
    estimated_cost_usd: number;
    created_at: string;
  }>;

  const totalsRow = db
    .prepare(
      'SELECT COUNT(*) as requests, COALESCE(SUM(input_tokens + output_tokens), 0) as tokens, COALESCE(SUM(estimated_cost_usd), 0) as costUsd FROM ai_usage_logs'
    )
    .get() as { requests: number; tokens: number; costUsd: number };

  return {
    logs: rows.map((r) => ({
      id: r.id,
      model: r.model,
      task: r.task,
      inputTokens: r.input_tokens,
      outputTokens: r.output_tokens,
      estimatedCostUsd: r.estimated_cost_usd,
      createdAt: r.created_at,
    })),
    totals: {
      requests: totalsRow.requests,
      tokens: totalsRow.tokens,
      costUsd: Number(totalsRow.costUsd.toFixed(5)),
    },
  };
}

// ---------- Research References CRUD ----------

export function listResearchReferences(): ResearchReference[] {
  const rows = db
    .prepare(
      'SELECT id, citation_key, title, authors, year, journal, doi, abstract, tags, created_at FROM research_references ORDER BY year DESC, created_at DESC'
    )
    .all() as Array<Record<string, string>>;
  return rows.map((r) => ({
    id: r.id,
    citationKey: r.citation_key,
    title: r.title,
    authors: r.authors,
    year: r.year,
    journal: r.journal,
    doi: r.doi,
    abstract: r.abstract,
    tags: r.tags,
    createdAt: r.created_at,
  }));
}

export function createResearchReference(input: Omit<ResearchReference, 'id' | 'createdAt'>): ResearchReference {
  const id = `ref-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  const now = new Date().toISOString();
  db.prepare(
    'INSERT INTO research_references (id, citation_key, title, authors, year, journal, doi, abstract, tags, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)'
  ).run(
    id,
    input.citationKey,
    input.title,
    input.authors,
    input.year,
    input.journal || '',
    input.doi || '',
    input.abstract || '',
    input.tags || '',
    now
  );
  return { id, ...input, createdAt: now };
}

export function deleteResearchReference(id: string): boolean {
  const res = db.prepare('DELETE FROM research_references WHERE id = ?').run(id);
  return Number(res.changes) > 0;
}

// ---------- Workspace Tasks CRUD ----------

export function listTasks(): WorkspaceTask[] {
  const rows = db
    .prepare(
      'SELECT id, title, description, status, priority, due_date, linked_doc_id, created_at FROM workspace_tasks ORDER BY created_at DESC'
    )
    .all() as Array<Record<string, string>>;
  return rows.map((r) => ({
    id: r.id,
    title: r.title,
    description: r.description,
    status: (r.status as TaskStatus) || 'todo',
    priority: (r.priority as TaskPriority) || 'medium',
    dueDate: r.due_date,
    linkedDocId: r.linked_doc_id,
    createdAt: r.created_at,
  }));
}

export function createTask(input: {
  title: string;
  description?: string;
  status?: TaskStatus;
  priority?: TaskPriority;
  dueDate?: string;
  linkedDocId?: string;
}): WorkspaceTask {
  const id = `task-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  const now = new Date().toISOString();
  const status = input.status || 'todo';
  const priority = input.priority || 'medium';
  db.prepare(
    'INSERT INTO workspace_tasks (id, title, description, status, priority, due_date, linked_doc_id, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)'
  ).run(id, input.title, input.description || '', status, priority, input.dueDate || '', input.linkedDocId || '', now);
  return {
    id,
    title: input.title,
    description: input.description || '',
    status,
    priority,
    dueDate: input.dueDate || '',
    linkedDocId: input.linkedDocId || '',
    createdAt: now,
  };
}

export function updateTask(
  id: string,
  patch: Partial<{ title: string; description: string; status: TaskStatus; priority: TaskPriority; dueDate: string; linkedDocId: string }>
): WorkspaceTask | null {
  const existing = listTasks().find((t) => t.id === id);
  if (!existing) return null;
  const next = { ...existing, ...patch };
  db.prepare(
    'UPDATE workspace_tasks SET title = ?, description = ?, status = ?, priority = ?, due_date = ?, linked_doc_id = ? WHERE id = ?'
  ).run(next.title, next.description, next.status, next.priority, next.dueDate, next.linkedDocId, id);
  return next;
}

export function deleteTask(id: string): boolean {
  const res = db.prepare('DELETE FROM workspace_tasks WHERE id = ?').run(id);
  return Number(res.changes) > 0;
}

// ---------- Workflows & Logs CRUD ----------

export function listWorkflows(): WorkflowDefinition[] {
  const rows = db
    .prepare('SELECT id, name, description, trigger_type, steps_json, last_run_at, created_at FROM workflows ORDER BY created_at DESC')
    .all() as Array<{
    id: string;
    name: string;
    description: string;
    trigger_type: 'manual' | 'on_import' | 'scheduled';
    steps_json: string;
    last_run_at: string | null;
    created_at: string;
  }>;
  return rows.map((r) => ({
    id: r.id,
    name: r.name,
    description: r.description,
    triggerType: r.trigger_type,
    steps: JSON.parse(r.steps_json) as WorkflowStep[],
    lastRunAt: r.last_run_at,
    createdAt: r.created_at,
  }));
}

export function createWorkflow(input: {
  name: string;
  description: string;
  triggerType?: 'manual' | 'on_import' | 'scheduled';
  steps: WorkflowStep[];
}): WorkflowDefinition {
  const id = `wf-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  const now = new Date().toISOString();
  const triggerType = input.triggerType || 'manual';
  db.prepare(
    'INSERT INTO workflows (id, name, description, trigger_type, steps_json, last_run_at, created_at) VALUES (?, ?, ?, ?, ?, NULL, ?)'
  ).run(id, input.name, input.description, triggerType, JSON.stringify(input.steps), now);
  return { id, name: input.name, description: input.description, triggerType, steps: input.steps, lastRunAt: null, createdAt: now };
}

export function deleteWorkflow(id: string): boolean {
  const res = db.prepare('DELETE FROM workflows WHERE id = ?').run(id);
  return Number(res.changes) > 0;
}

export function recordWorkflowRun(workflowId: string, workflowName: string, status: 'success' | 'error', outputSummary: string): void {
  const now = new Date().toISOString();
  db.prepare('UPDATE workflows SET last_run_at = ? WHERE id = ?').run(now, workflowId);
  db.prepare(
    'INSERT INTO workflow_logs (workflow_id, workflow_name, status, output_summary, executed_at) VALUES (?, ?, ?, ?, ?)'
  ).run(workflowId, workflowName, status, outputSummary, now);
}

export function listWorkflowLogs(): WorkflowLog[] {
  const rows = db
    .prepare('SELECT id, workflow_id, workflow_name, status, output_summary, executed_at FROM workflow_logs ORDER BY id DESC LIMIT 30')
    .all() as Array<{
    id: number;
    workflow_id: string;
    workflow_name: string;
    status: 'success' | 'error';
    output_summary: string;
    executed_at: string;
  }>;
  return rows.map((r) => ({
    id: r.id,
    workflowId: r.workflow_id,
    workflowName: r.workflow_name,
    status: r.status,
    outputSummary: r.output_summary,
    executedAt: r.executed_at,
  }));
}

// ---------- Database Studio SQLite Execution (Read-Only Workspace + RW Sandbox) ----------

export function listDatabaseSchema(target: 'workspace_ro' | 'sandbox_rw'): Array<{
  table: string;
  columns: Array<{ name: string; type: string; pk: boolean }>;
  rowCount: number;
}> {
  const handle = target === 'sandbox_rw' ? sandboxDb : db;
  const tables = handle
    .prepare("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '%_fts%' ORDER BY name")
    .all() as Array<{ name: string }>;

  return tables.map((t) => {
    const safeName = t.name.replace(/"/g, '""');
    const cols = handle.prepare(`PRAGMA table_info("${safeName}")`).all() as Array<{
      name: string;
      type: string;
      pk: number;
    }>;
    const cnt = (handle.prepare(`SELECT COUNT(*) as c FROM "${safeName}"`).get() as { c: number })?.c ?? 0;
    return {
      table: t.name,
      columns: cols.map((c) => ({ name: c.name, type: c.type || 'TEXT', pk: Boolean(c.pk) })),
      rowCount: cnt,
    };
  });
}

export function executeStudioSql(
  target: 'workspace_ro' | 'sandbox_rw',
  sqlText: string
): { columns: string[]; rows: Array<Record<string, unknown>>; changes: number; durationMs: number } {
  const trimmed = sqlText.trim();
  if (!trimmed) throw new Error('SQL query cannot be empty.');
  const started = performance.now();

  if (target === 'workspace_ro') {
    const firstWord = trimmed.split(/\s+/)[0]?.toUpperCase() || '';
    if (!['SELECT', 'WITH', 'PRAGMA', 'EXPLAIN'].includes(firstWord)) {
      throw new Error('Workspace database is strictly read-only in Database Studio (SELECT / WITH / PRAGMA / EXPLAIN only). Switch to Sandbox DB for CREATE/INSERT/UPDATE.');
    }
    if (/;\s*(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|ATTACH|DETACH)/i.test(trimmed)) {
      throw new Error('Mutating statements are not allowed against the workspace metadata DB.');
    }
    const stmt = db.prepare(trimmed);
    const rows = stmt.all() as Array<Record<string, unknown>>;
    const columns = rows.length ? Object.keys(rows[0]) : [];
    const durationMs = Number((performance.now() - started).toFixed(2));
    db.prepare(
      'INSERT INTO sql_history (database_target, sql_text, row_count, duration_ms, executed_at) VALUES (?, ?, ?, ?, ?)'
    ).run(target, trimmed.slice(0, 1000), rows.length, durationMs, new Date().toISOString());
    return { columns, rows: rows.slice(0, 500), changes: 0, durationMs };
  }

  // sandbox_rw supports full SQL DDL/DML (blocking ATTACH/LOAD_EXTENSION for safety)
  if (/\b(ATTACH|DETACH|LOAD_EXTENSION)\b/i.test(trimmed)) {
    throw new Error('ATTACH/DETACH/LOAD_EXTENSION statements are disabled in sandbox mode.');
  }

  const parts = trimmed
    .split(';')
    .map((p) => p.trim())
    .filter(Boolean);
  let lastRows: Array<Record<string, unknown>> = [];
  let totalChanges = 0;

  for (const part of parts) {
    const head = part.split(/\s+/)[0]?.toUpperCase() || '';
    if (['SELECT', 'WITH', 'PRAGMA', 'EXPLAIN'].includes(head)) {
      lastRows = sandboxDb.prepare(part).all() as Array<Record<string, unknown>>;
    } else {
      const info = sandboxDb.prepare(part).run();
      totalChanges += Number(info.changes || 0);
    }
  }

  const columns = lastRows.length ? Object.keys(lastRows[0]) : [];
  const durationMs = Number((performance.now() - started).toFixed(2));
  db.prepare(
    'INSERT INTO sql_history (database_target, sql_text, row_count, duration_ms, executed_at) VALUES (?, ?, ?, ?, ?)'
  ).run(target, trimmed.slice(0, 1000), lastRows.length, durationMs, new Date().toISOString());

  return { columns, rows: lastRows.slice(0, 500), changes: totalChanges, durationMs };
}

export function listSqlHistory(): SqlQueryHistoryItem[] {
  const rows = db
    .prepare('SELECT id, database_target, sql_text, row_count, duration_ms, executed_at FROM sql_history ORDER BY id DESC LIMIT 25')
    .all() as Array<{
    id: number;
    database_target: 'workspace_ro' | 'sandbox_rw';
    sql_text: string;
    row_count: number;
    duration_ms: number;
    executed_at: string;
  }>;
  return rows.map((r) => ({
    id: r.id,
    databaseTarget: r.database_target,
    sqlText: r.sql_text,
    rowCount: r.row_count,
    durationMs: r.duration_ms,
    executedAt: r.executed_at,
  }));
}

// ---------- AI Agent Logs & Knowledge Chunk Retrieval ----------

export function logAgentRun(entry: { mode: AiAgentMode; prompt: string; stepsSummary: string; status: 'completed' | 'rolled_back' | 'error' }): void {
  db.prepare('INSERT INTO agent_logs (mode, prompt, steps_summary, status, created_at) VALUES (?, ?, ?, ?, ?)').run(
    entry.mode,
    entry.prompt.slice(0, 500),
    entry.stepsSummary,
    entry.status,
    new Date().toISOString()
  );
}

export function listAgentLogs(): AiAgentLogEntry[] {
  const rows = db
    .prepare('SELECT id, mode, prompt, steps_summary, status, created_at FROM agent_logs ORDER BY id DESC LIMIT 30')
    .all() as Array<{
    id: number;
    mode: AiAgentMode;
    prompt: string;
    steps_summary: string;
    status: 'completed' | 'rolled_back' | 'error';
    created_at: string;
  }>;
  return rows.map((r) => ({
    id: r.id,
    mode: r.mode,
    prompt: r.prompt,
    stepsSummary: r.steps_summary,
    status: r.status,
    createdAt: r.created_at,
  }));
}

export function retrieveKnowledgeChunks(query: string, limit = 8): Array<{
  docId: string;
  title: string;
  type: DocModuleType;
  chunk: string;
  score: number;
}> {
  const terms = query
    .toLowerCase()
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .split(/\s+/)
    .filter((t) => t.length > 1);

  const allDocs = db
    .prepare('SELECT id, title, type, plain_text FROM documents')
    .all() as Array<{ id: string; title: string; type: DocModuleType; plain_text: string }>;

  const chunks: Array<{ docId: string; title: string; type: DocModuleType; chunk: string; score: number }> = [];

  for (const doc of allDocs) {
    const text = doc.plain_text || '';
    const windowSize = 650;
    for (let offset = 0; offset < Math.max(1, text.length); offset += 500) {
      const slice = text.slice(offset, offset + windowSize).trim();
      if (!slice) continue;
      const lowerSlice = `${doc.title.toLowerCase()} ${slice.toLowerCase()}`;
      let score = 0;
      for (const term of terms) {
        if (lowerSlice.includes(term)) score += 1;
      }
      if (score > 0 || terms.length === 0) {
        chunks.push({ docId: doc.id, title: doc.title, type: doc.type, chunk: slice, score });
      }
      if (offset + windowSize >= text.length) break;
    }
  }

  return chunks.sort((a, b) => b.score - a.score).slice(0, limit);
}

// ---------- Verifiable Provenance Ledger & Universal Document Intelligence Graph ----------

export function recordProvenance(input: {
  sourceType: ProvenanceRecord['sourceType'];
  sourceRef: string;
  targetDocId: string;
  calculationSummary: string;
  modelUsed: string;
  confidenceNote?: string;
  offlineMode: boolean;
}): ProvenanceRecord {
  const createdAt = new Date().toISOString();
  const info = db
    .prepare(
      'INSERT INTO provenance_ledger (source_type, source_ref, target_doc_id, calculation_summary, model_used, confidence_note, offline_mode, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)'
    )
    .run(
      input.sourceType,
      input.sourceRef,
      input.targetDocId,
      input.calculationSummary,
      input.modelUsed,
      input.confidenceNote || '',
      input.offlineMode ? 1 : 0,
      createdAt
    );

  return {
    id: Number(info.lastInsertRowid),
    sourceType: input.sourceType,
    sourceRef: input.sourceRef,
    targetDocId: input.targetDocId,
    calculationSummary: input.calculationSummary,
    modelUsed: input.modelUsed,
    confidenceNote: input.confidenceNote || '',
    offlineMode: input.offlineMode,
    createdAt,
  };
}

export function listProvenance(limit = 50): ProvenanceRecord[] {
  const rows = db
    .prepare(
      'SELECT id, source_type, source_ref, target_doc_id, calculation_summary, model_used, confidence_note, offline_mode, created_at FROM provenance_ledger ORDER BY id DESC LIMIT ?'
    )
    .all(limit) as Array<{
    id: number;
    source_type: ProvenanceRecord['sourceType'];
    source_ref: string;
    target_doc_id: string;
    calculation_summary: string;
    model_used: string;
    confidence_note: string;
    offline_mode: number;
    created_at: string;
  }>;

  return rows.map((r) => ({
    id: r.id,
    sourceType: r.source_type,
    sourceRef: r.source_ref,
    targetDocId: r.target_doc_id,
    calculationSummary: r.calculation_summary,
    modelUsed: r.model_used,
    confidenceNote: r.confidence_note,
    offlineMode: Boolean(r.offline_mode),
    createdAt: r.created_at,
  }));
}

export function buildDocumentIntelligenceGraph(): DocumentIntelligenceGraph {
  const docs = listDocuments();
  const refs = listResearchReferences();
  const tasks = listTasks();
  const prov = listProvenance(20);

  const nodes: IntelGraphNode[] = [];
  const edges: IntelGraphEdge[] = [];
  const edgeKeys = new Set<string>();

  const pushEdge = (from: string, to: string, relation: string) => {
    if (from === to) return;
    const key = `${from}->${to}:${relation}`;
    if (edgeKeys.has(key)) return;
    edgeKeys.add(key);
    edges.push({ id: `e-${edges.length + 1}`, from, to, relation });
  };

  const mapDocKind = (t: DocModuleType): IntelGraphNode['kind'] => {
    if (t === 'xlsx') return 'spreadsheet';
    if (t === 'pptx') return 'presentation';
    if (t === 'pdf') return 'pdf';
    if (t === 'md') return 'markdown';
    return 'document';
  };

  // Layout docs in left-center columns
  docs.forEach((doc, idx) => {
    const col = idx % 2;
    const row = Math.floor(idx / 2);
    const full = getDocumentById(doc.id);
    nodes.push({
      id: `doc:${doc.id}`,
      kind: mapDocKind(doc.type),
      label: doc.title,
      subtitle: `${doc.type.toUpperCase()} · ${doc.wordCount} words`,
      docId: doc.id,
      excerpt: (full?.plainText || '').slice(0, 220),
      x: 90 + col * 240,
      y: 70 + row * 115,
    });
  });

  // Layout research citations on upper right
  refs.forEach((ref, idx) => {
    nodes.push({
      id: `ref:${ref.id}`,
      kind: 'citation',
      label: `[${ref.citationKey}]`,
      subtitle: `${ref.journal || 'Citation'} (${ref.year})`,
      excerpt: `${ref.title} — ${ref.authors}`,
      x: 640,
      y: 65 + idx * 95,
    });
  });

  // Layout tasks on lower right
  tasks.slice(0, 6).forEach((task, idx) => {
    nodes.push({
      id: `task:${task.id}`,
      kind: 'task',
      label: task.title,
      subtitle: `Task · ${task.status.replace('_', ' ')}`,
      docId: task.linkedDocId || undefined,
      excerpt: task.description,
      x: 880,
      y: 65 + idx * 95,
    });
    if (task.linkedDocId && docs.some((d) => d.id === task.linkedDocId)) {
      pushEdge(`task:${task.id}`, `doc:${task.linkedDocId}`, 'tracks');
    }
  });

  // Layout recent provenance audits along bottom band
  prov.slice(0, 5).forEach((p, idx) => {
    const pNodeId = `prov:${p.id}`;
    nodes.push({
      id: pNodeId,
      kind: 'provenance',
      label: `Audit #${p.id} (${p.offlineMode ? 'Offline' : 'Hybrid'})`,
      subtitle: p.modelUsed,
      docId: p.targetDocId || undefined,
      excerpt: p.calculationSummary,
      x: 110 + idx * 210,
      y: Math.max(460, Math.ceil(docs.length / 2) * 115 + 65),
    });

    if (p.targetDocId && docs.some((d) => d.id === p.targetDocId)) {
      pushEdge(pNodeId, `doc:${p.targetDocId}`, 'verified_output');
    }

    for (const d of docs) {
      if (p.sourceRef.includes(d.id) || p.sourceRef.toLowerCase().includes(d.title.toLowerCase())) {
        pushEdge(`doc:${d.id}`, pNodeId, 'input_source');
      }
    }
    for (const r of refs) {
      if (p.sourceRef.includes(r.citationKey) || p.sourceRef.includes(r.id)) {
        pushEdge(`ref:${r.id}`, pNodeId, 'cited_evidence');
      }
    }
  });

  // Cross-document & citation entity co-reference linking
  const docFullMap = new Map(docs.map((d) => [d.id, getDocumentById(d.id)]));
  for (const d of docs) {
    const plain = (docFullMap.get(d.id)?.plainText || '').toLowerCase();
    for (const r of refs) {
      const surname = r.citationKey.replace(/\d+/g, '').toLowerCase();
      if (plain.includes(r.citationKey.toLowerCase()) || (surname.length > 4 && plain.includes(surname))) {
        pushEdge(`doc:${d.id}`, `ref:${r.id}`, 'cites');
      }
    }
    // Link decks/reports/sheets sharing domain anchors
    for (const other of docs) {
      if (other.id <= d.id) continue;
      const otherPlain = (docFullMap.get(other.id)?.plainText || '').toLowerCase();
      const sharedAnchors = ['algeria', 'forecast', 'productivity', 'north africa', 'mediterranean'].filter(
        (kw) => plain.includes(kw) && otherPlain.includes(kw)
      );
      if (sharedAnchors.length >= 2) {
        pushEdge(`doc:${d.id}`, `doc:${other.id}`, `shared:${sharedAnchors[0]}`);
      }
    }
  }

  return {
    nodes,
    edges,
    stats: {
      documents: docs.length,
      citations: refs.length,
      tasks: tasks.length,
      provenanceRecords: prov.length,
      edges: edges.length,
    },
  };
}

// ---------- National Development Lab CRUD & Cross-Document Contradiction Detector ----------

export function listRegionalIndicators(): RegionalDevIndicator[] {
  const rows = db
    .prepare(
      `SELECT id, region_code, region_name, corridor, gdp_growth_pct, unemployment_pct, inflation_pct,
              public_investment_m, digital_index, population_m, lat, lon, map_x, map_y, updated_at
       FROM national_dev_regions ORDER BY digital_index DESC`
    )
    .all() as Array<Record<string, unknown>>;

  return rows.map((r) => ({
    id: String(r.id),
    regionCode: String(r.region_code),
    regionName: String(r.region_name),
    corridor: String(r.corridor) as RegionalDevIndicator['corridor'],
    gdpGrowthPct: Number(r.gdp_growth_pct),
    unemploymentPct: Number(r.unemployment_pct),
    inflationPct: Number(r.inflation_pct),
    publicInvestmentM: Number(r.public_investment_m),
    digitalIndex: Number(r.digital_index),
    populationM: Number(r.population_m),
    lat: Number(r.lat),
    lon: Number(r.lon),
    mapX: Number(r.map_x),
    mapY: Number(r.map_y),
    updatedAt: String(r.updated_at),
  }));
}

export function upsertRegionalIndicator(input: {
  id?: string;
  regionCode: string;
  regionName: string;
  corridor: RegionalDevIndicator['corridor'];
  gdpGrowthPct: number;
  unemploymentPct: number;
  inflationPct: number;
  publicInvestmentM: number;
  digitalIndex: number;
  populationM: number;
  lat?: number;
  lon?: number;
  mapX?: number;
  mapY?: number;
}): RegionalDevIndicator {
  const id = input.id || `reg-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`;
  const updatedAt = new Date().toISOString();
  const lat = input.lat ?? 34.0;
  const lon = input.lon ?? 3.0;
  const mapX = input.mapX ?? 240;
  const mapY = input.mapY ?? 180;

  db.prepare(
    `INSERT INTO national_dev_regions
     (id, region_code, region_name, corridor, gdp_growth_pct, unemployment_pct, inflation_pct, public_investment_m, digital_index, population_m, lat, lon, map_x, map_y, updated_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
     ON CONFLICT(id) DO UPDATE SET
       region_code = excluded.region_code,
       region_name = excluded.region_name,
       corridor = excluded.corridor,
       gdp_growth_pct = excluded.gdp_growth_pct,
       unemployment_pct = excluded.unemployment_pct,
       inflation_pct = excluded.inflation_pct,
       public_investment_m = excluded.public_investment_m,
       digital_index = excluded.digital_index,
       population_m = excluded.population_m,
       lat = excluded.lat,
       lon = excluded.lon,
       map_x = excluded.map_x,
       map_y = excluded.map_y,
       updated_at = excluded.updated_at`
  ).run(
    id,
    input.regionCode,
    input.regionName,
    input.corridor,
    input.gdpGrowthPct,
    input.unemploymentPct,
    input.inflationPct,
    input.publicInvestmentM,
    input.digitalIndex,
    input.populationM,
    lat,
    lon,
    mapX,
    mapY,
    updatedAt
  );

  return {
    id,
    regionCode: input.regionCode,
    regionName: input.regionName,
    corridor: input.corridor,
    gdpGrowthPct: input.gdpGrowthPct,
    unemploymentPct: input.unemploymentPct,
    inflationPct: input.inflationPct,
    publicInvestmentM: input.publicInvestmentM,
    digitalIndex: input.digitalIndex,
    populationM: input.populationM,
    lat,
    lon,
    mapX,
    mapY,
    updatedAt,
  };
}

export function deleteRegionalIndicator(id: string): boolean {
  const res = db.prepare('DELETE FROM national_dev_regions WHERE id = ?').run(id);
  return Number(res.changes) > 0;
}

export function detectWorkspaceContradictions(): ContradictionAlert[] {
  const docs = listDocuments();
  const prov = listProvenance(40);
  const refs = listResearchReferences();
  const alerts: ContradictionAlert[] = [];
  const docMap = new Map(docs.map((d) => [d.id, d]));

  // 1. Stale deliverable detection: source updated after target deliverable creation
  for (const p of prov) {
    const targetDoc = docMap.get(p.targetDocId);
    if (!targetDoc) continue;
    for (const d of docs) {
      if (d.id === targetDoc.id) continue;
      if (p.sourceRef.includes(d.id) && new Date(d.updatedAt).getTime() > new Date(targetDoc.updatedAt).getTime() + 1500) {
        alerts.push({
          id: `stale-${p.id}-${d.id}`,
          severity: 'warning',
          category: 'stale_deliverable',
          sourceTitle: d.title,
          targetTitle: targetDoc.title,
          sourceDocId: d.id,
          targetDocId: targetDoc.id,
          description: `Source "${d.title}" was modified after "${targetDoc.title}" was generated (Provenance #${p.id}). Re-run pipeline to synchronize figures.`,
        });
      }
    }
  }

  // 2. Duplicate or near-identical title check
  const seenTitles = new Map<string, DocumentSummary>();
  for (const d of docs) {
    const norm = d.title.trim().toLowerCase();
    const prev = seenTitles.get(norm);
    if (prev) {
      alerts.push({
        id: `dup-${prev.id}-${d.id}`,
        severity: 'info',
        category: 'numeric_drift',
        sourceTitle: prev.title,
        targetTitle: d.title,
        sourceDocId: prev.id,
        targetDocId: d.id,
        description: `Duplicate document title detected ("${d.title}") across folders "${prev.folder}" and "${d.folder}". Consolidate to prevent stale versions.`,
      });
    } else {
      seenTitles.set(norm, d);
    }
  }

  // 3. Uncited academic report check (Word docs > 80 words with zero matching citation keys)
  for (const d of docs.filter((x) => x.type === 'docx' && x.wordCount > 80)) {
    const full = getDocumentById(d.id);
    const plain = (full?.plainText || '').toLowerCase();
    const hasRef = refs.some(
      (r) =>
        plain.includes(r.citationKey.toLowerCase()) ||
        plain.includes(r.citationKey.replace(/\d+/g, '').toLowerCase())
    );
    if (!hasRef && refs.length > 0) {
      alerts.push({
        id: `cite-${d.id}`,
        severity: 'info',
        category: 'citation_gap',
        sourceTitle: d.title,
        targetTitle: 'Research Reference Library',
        sourceDocId: d.id,
        description: `"${d.title}" (${d.wordCount} words) has no linked citations from your ${refs.length}-item Research Library.`,
      });
    }
  }

  return alerts;
}

export function listSlideBrandKits(): SlideBrandKit[] {
  const countRow = db.prepare('SELECT COUNT(*) AS cnt FROM slide_brand_kits').get() as { cnt: number };
  if (countRow.cnt === 0) {
    const now = new Date().toISOString();
    const ins = db.prepare(
      `INSERT INTO slide_brand_kits (id, name, organization, primary_hex, secondary_hex, accent_hex, bg_hex, fg_hex, heading_font, body_font, logo_data_url, logo_position, footer_text, is_system, created_at)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, ?, 1, ?)`
    );
    ins.run(
      'kit-smartoffice',
      'SmartOffice+ Corporate Kit',
      'SmartOffice+ Global',
      '#1677FF',
      '#773BFF',
      '#F5B942',
      '#07152F',
      '#FFFFFF',
      '"Plus Jakarta Sans", sans-serif',
      '"Plus Jakarta Sans", sans-serif',
      'top-right',
      'SmartOffice+ · Work Smarter. Create More.',
      now
    );
    ins.run(
      'kit-university',
      'National University Research Kit',
      'Faculty of Economics & AI Research',
      '#1D4ED8',
      '#0F766E',
      '#B45309',
      '#FFFFFF',
      '#0F172A',
      '"Source Serif 4", Georgia, serif',
      '"Plus Jakarta Sans", sans-serif',
      'top-left',
      'Academic Symposium Series · Open Research',
      now
    );
  }
  const rows = db.prepare('SELECT * FROM slide_brand_kits ORDER BY is_system DESC, created_at DESC').all() as Array<Record<string, unknown>>;
  return rows.map((r) => ({
    id: String(r.id),
    name: String(r.name),
    organization: String(r.organization),
    primaryHex: String(r.primary_hex),
    secondaryHex: String(r.secondary_hex),
    accentHex: String(r.accent_hex),
    bgHex: String(r.bg_hex),
    fgHex: String(r.fg_hex),
    headingFont: String(r.heading_font),
    bodyFont: String(r.body_font),
    logoDataUrl: String(r.logo_data_url || ''),
    logoPosition: (String(r.logo_position || 'top-right') as SlideBrandKit['logoPosition']),
    footerText: String(r.footer_text || ''),
    isSystem: Boolean(r.is_system),
    createdAt: String(r.created_at),
  }));
}

export function saveSlideBrandKit(kit: Omit<SlideBrandKit, 'id' | 'createdAt'> & { id?: string }): SlideBrandKit {
  const id = kit.id || `kit-${Date.now()}`;
  const createdAt = new Date().toISOString();
  db.prepare(
    `INSERT INTO slide_brand_kits (id, name, organization, primary_hex, secondary_hex, accent_hex, bg_hex, fg_hex, heading_font, body_font, logo_data_url, logo_position, footer_text, is_system, created_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)
     ON CONFLICT(id) DO UPDATE SET
       name = excluded.name,
       organization = excluded.organization,
       primary_hex = excluded.primary_hex,
       secondary_hex = excluded.secondary_hex,
       accent_hex = excluded.accent_hex,
       bg_hex = excluded.bg_hex,
       fg_hex = excluded.fg_hex,
       heading_font = excluded.heading_font,
       body_font = excluded.body_font,
       logo_data_url = excluded.logo_data_url,
       logo_position = excluded.logo_position,
       footer_text = excluded.footer_text`
  ).run(
    id,
    kit.name,
    kit.organization,
    kit.primaryHex,
    kit.secondaryHex,
    kit.accentHex,
    kit.bgHex,
    kit.fgHex,
    kit.headingFont,
    kit.bodyFont,
    kit.logoDataUrl || '',
    kit.logoPosition || 'top-right',
    kit.footerText || '',
    createdAt
  );
  return { ...kit, id, createdAt };
}

export function deleteSlideBrandKit(id: string): boolean {
  const res = db.prepare('DELETE FROM slide_brand_kits WHERE id = ? AND is_system = 0').run(id);
  return Number(res.changes) > 0;
}

export function listSlideUserTemplates(): SlideUserTemplate[] {
  const rows = db.prepare('SELECT * FROM slide_user_templates ORDER BY created_at DESC').all() as Array<Record<string, unknown>>;
  return rows.map((r) => ({
    id: String(r.id),
    name: String(r.name),
    category: String(r.category),
    industry: String(r.industry),
    style: String(r.style),
    scope: (String(r.scope) === 'organization' ? 'organization' : 'my_design'),
    presetId: String(r.preset_id),
    deck: JSON.parse(String(r.deck_json)) as PptxContent,
    createdAt: String(r.created_at),
  }));
}

export function saveSlideUserTemplate(tpl: {
  id?: string;
  name: string;
  category: string;
  industry: string;
  style: string;
  scope: 'my_design' | 'organization';
  presetId: string;
  deck: PptxContent;
}): SlideUserTemplate {
  const id = tpl.id || `utpl-${Date.now()}`;
  const createdAt = new Date().toISOString();
  db.prepare(
    `INSERT INTO slide_user_templates (id, name, category, industry, style, scope, preset_id, deck_json, created_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
  ).run(
    id,
    tpl.name,
    tpl.category,
    tpl.industry,
    tpl.style,
    tpl.scope,
    tpl.presetId,
    JSON.stringify(tpl.deck),
    createdAt
  );
  return { ...tpl, id, createdAt };
}

export function deleteSlideUserTemplate(id: string): boolean {
  const res = db.prepare('DELETE FROM slide_user_templates WHERE id = ?').run(id);
  return Number(res.changes) > 0;
}

// ============================================================================
// SMART SLIDES AI — PROVIDERS, AGENTS, GENERATED ASSETS & JOBS
// ============================================================================

const SEEDED_SLIDE_PROVIDERS: SlideAiProviderProfile[] = [
  {
    id: 'prov-ollama',
    adapter: 'ollama',
    name: 'Ollama (Local Open-Source LLMs)',
    kind: 'llm',
    category: 'free_local_oss',
    license: 'MIT Runtime · Model-specific weights (Apache-2.0 / Llama / Gemma / Qwen)',
    hardwareRequirement: '8 GB RAM min (7B Q4) · 16+ GB RAM or GPU for 14B+',
    endpointUrl: 'http://127.0.0.1:11434',
    defaultModel: 'qwen2.5:7b',
    supportedModels: ['qwen2.5:7b', 'llama3.3:8b', 'gemma2:9b', 'mistral:7b', 'qwen2.5:14b'],
    pricingNote: 'Free local inference ($0/token). No subscription required.',
    privacyNote: '100% local on-device execution; prompts never leave your machine.',
    enabled: true,
    status: 'untested',
  },
  {
    id: 'prov-llamacpp',
    adapter: 'llamacpp',
    name: 'llama.cpp Server (GGUF Quantized)',
    kind: 'llm',
    category: 'free_local_oss',
    license: 'MIT Runtime · Verify GGUF model license before redistribution',
    hardwareRequirement: '4–8 GB RAM for quantized Q4_K_M models (CPU or Metal/CUDA)',
    endpointUrl: 'http://127.0.0.1:8080',
    defaultModel: 'qwen2.5-7b-instruct-q4_k_m.gguf',
    supportedModels: ['qwen2.5-7b-instruct-q4_k_m.gguf', 'mistral-7b-instruct-q4_k_m.gguf', 'llama-3.2-3b-q4_k_m.gguf'],
    pricingNote: 'Free local CPU/GPU inference ($0/token).',
    privacyNote: 'Fully offline local process.',
    enabled: true,
    status: 'untested',
  },
  {
    id: 'prov-openai-local',
    adapter: 'openai_local',
    name: 'Local OpenAI-Compatible Endpoint (LM Studio)',
    kind: 'llm',
    category: 'free_local_oss',
    license: 'Runtime/Model dependent — verify individual weights license',
    hardwareRequirement: '8+ GB RAM depending on loaded model size',
    endpointUrl: 'http://127.0.0.1:1234',
    defaultModel: 'local-model',
    supportedModels: ['local-model', 'qwen2.5-instruct', 'gemma-2-9b-it'],
    pricingNote: 'Free when connected to your own local runtime.',
    privacyNote: 'Local loopback only.',
    enabled: false,
    status: 'untested',
  },
  {
    id: 'prov-procedural-svg',
    adapter: 'procedural_svg',
    name: 'SmartOffice+ Local Vector Art Engine (Zero-GPU)',
    kind: 'image',
    category: 'free_local_oss',
    license: 'SmartOffice+ Original Procedural Vector Output (CC0 / Royalty-Free)',
    hardwareRequirement: 'Runs on any CPU in <15ms · Zero GPU/VRAM required',
    endpointUrl: 'local://builtin-vector-engine',
    defaultModel: 'vector-synth-v2',
    supportedModels: ['vector-synth-v2', 'gis-topo-svg', 'scientific-lattice-svg'],
    pricingNote: 'Always free, offline, and instantly available with zero API cost.',
    privacyNote: '100% local in-process generation.',
    enabled: true,
    status: 'connected',
    lastMessage: 'Built-in zero-GPU vector engine ready.',
  },
  {
    id: 'prov-comfyui',
    adapter: 'comfyui',
    name: 'ComfyUI (Local Workflow Orchestrator)',
    kind: 'image',
    category: 'free_local_oss',
    license: 'GPL-3.0 Orchestrator · Checkpoint license depends on workflow model',
    hardwareRequirement: 'Dedicated GPU recommended (8–16 GB VRAM for SDXL / FLUX)',
    endpointUrl: 'http://127.0.0.1:8188',
    defaultModel: 'sd_xl_base_1.0.safetensors',
    supportedModels: ['sd_xl_base_1.0.safetensors', 'flux1-schnell-fp8.safetensors', 'juggernautXL.safetensors'],
    pricingNote: 'Free local GPU inference; electricity & hardware only.',
    privacyNote: '100% local; renders stored locally in workspace.',
    enabled: true,
    status: 'untested',
  },
  {
    id: 'prov-diffusers',
    adapter: 'diffusers',
    name: 'Hugging Face Diffusers (Local Pipeline)',
    kind: 'image',
    category: 'free_local_oss',
    license: 'Apache-2.0 Library · Verify each Hugging Face checkpoint license',
    hardwareRequirement: '6–12 GB VRAM (FP16) or Apple Silicon MPS (16 GB unified RAM)',
    endpointUrl: 'http://127.0.0.1:7860',
    defaultModel: 'stabilityai/stable-diffusion-xl-base-1.0',
    supportedModels: ['stabilityai/stable-diffusion-xl-base-1.0', 'black-forest-labs/FLUX.1-schnell'],
    pricingNote: 'Free local Python inference runtime.',
    privacyNote: 'Local inference after initial model download.',
    enabled: false,
    status: 'untested',
  },
  {
    id: 'prov-sdxl',
    adapter: 'sdxl',
    name: 'Stable Diffusion XL (Local Checkpoint)',
    kind: 'image',
    category: 'free_local_oss',
    license: 'CreativeML Open RAIL++-M (review commercial use clauses)',
    hardwareRequirement: '8 GB VRAM min (1024×1024) · 12 GB+ recommended',
    endpointUrl: 'http://127.0.0.1:8188',
    defaultModel: 'sd_xl_base_1.0.safetensors',
    supportedModels: ['sd_xl_base_1.0.safetensors', 'sd_xl_refiner_1.0.safetensors'],
    pricingNote: 'Free open-weights local execution via ComfyUI/Diffusers.',
    privacyNote: 'Local GPU execution only.',
    enabled: false,
    status: 'untested',
  },
  {
    id: 'prov-flux',
    adapter: 'flux_schnell',
    name: 'FLUX.1 Schnell (Local High-Fidelity Diffusion)',
    kind: 'image',
    category: 'free_local_oss',
    license: 'Apache-2.0 (FLUX.1 Schnell weights — check FP8 repo terms)',
    hardwareRequirement: '12–24 GB VRAM recommended (8–12 GB with FP8/GGUF quantization)',
    endpointUrl: 'http://127.0.0.1:8188',
    defaultModel: 'flux1-schnell-fp8.safetensors',
    supportedModels: ['flux1-schnell-fp8.safetensors', 'flux1-schnell-Q4_K_S.gguf'],
    pricingNote: 'Free open-weights local execution when hardware supports VRAM needs.',
    privacyNote: 'Local GPU execution only.',
    enabled: false,
    status: 'untested',
  },
  {
    id: 'prov-gemini-cloud',
    adapter: 'gemini_cloud',
    name: 'Gemini Cloud Service (Optional Hybrid)',
    kind: 'llm',
    category: 'free_tier_cloud',
    license: 'Proprietary Cloud API — governed by Google AI terms & quotas',
    hardwareRequirement: 'Zero local GPU needed · Requires internet & server secret',
    endpointUrl: 'cloud://server-gemini-proxy',
    defaultModel: 'gemini-helium',
    supportedModels: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
    pricingNote: 'Optional cloud tier: subject to free-tier rate limits or paid billing; NOT guaranteed unlimited.',
    privacyNote: 'Prompts sent to cloud API only when Cloud Hybrid mode is explicitly selected.',
    enabled: true,
    status: 'untested',
  },
];

const SEEDED_SLIDE_AGENTS: SlideAiAgentSetting[] = [
  { id: 'presentation', name: 'Smart Presentation Agent', role: 'Master orchestrator: outline, audience, storyline & end-to-end slide synthesis', kind: 'hybrid', enabled: true, preferredProviderId: 'prov-gemini-cloud', status: 'idle' },
  { id: 'research', name: 'Smart Research Agent', role: 'Reads DOCX/PDF/XLSX & citations, verifies evidence & flags unsupported claims', kind: 'hybrid', enabled: true, preferredProviderId: 'prov-ollama', status: 'idle' },
  { id: 'content', name: 'Smart Content Agent', role: 'Writes concise slide copy, summaries, glossary, scripts & speaker notes', kind: 'llm', enabled: true, preferredProviderId: 'prov-gemini-cloud', status: 'idle' },
  { id: 'image', name: 'Smart Image Agent', role: 'Generates slide illustrations, backgrounds, GIS visuals & vector assets', kind: 'image', enabled: true, preferredProviderId: 'prov-procedural-svg', status: 'idle' },
  { id: 'design', name: 'Smart Design Agent', role: 'Chooses presets, layouts, palettes, typography, whitespace & Arabic RTL balance', kind: 'engine', enabled: true, preferredProviderId: 'prov-ollama', status: 'idle' },
  { id: 'charts', name: 'Smart Charts Agent', role: 'Transforms spreadsheets & numeric series into 16 editable chart types', kind: 'engine', enabled: true, preferredProviderId: 'prov-ollama', status: 'idle' },
  { id: 'diagram', name: 'Smart Diagram Agent', role: 'Builds editable flowcharts, org charts, mind maps, timelines & GIS diagrams', kind: 'engine', enabled: true, preferredProviderId: 'prov-ollama', status: 'idle' },
  { id: 'animation', name: 'Smart Animation Agent', role: 'Assigns cohesive transitions, animation timing & storytelling sequences', kind: 'engine', enabled: true, preferredProviderId: 'prov-ollama', status: 'idle' },
  { id: 'translation', name: 'Smart Translation Agent', role: 'Translates decks (AR/EN/FR/ES), preserves technical terms & RTL direction', kind: 'llm', enabled: true, preferredProviderId: 'prov-gemini-cloud', status: 'idle' },
  { id: 'quality', name: 'Smart Quality Agent', role: 'Evaluates density, WCAG contrast, duplicates, attribution & consistency', kind: 'engine', enabled: true, preferredProviderId: 'prov-ollama', status: 'idle' },
  { id: 'export', name: 'Smart Export Agent', role: 'Validates editable PPTX/PDF/PNG export structure & compatibility report', kind: 'engine', enabled: true, preferredProviderId: 'prov-ollama', status: 'idle' },
];

export function listSlideAiProviders(): SlideAiProviderProfile[] {
  const countRow = db.prepare('SELECT COUNT(*) AS cnt FROM slide_ai_providers').get() as { cnt: number };
  if (countRow.cnt === 0) {
    const ins = db.prepare(
      `INSERT INTO slide_ai_providers (id, adapter, name, kind, category, license, hardware_requirement, endpoint_url, default_model, supported_models_json, pricing_note, privacy_note, enabled, status, last_message, last_checked_at)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    for (const p of SEEDED_SLIDE_PROVIDERS) {
      ins.run(
        p.id,
        p.adapter,
        p.name,
        p.kind,
        p.category,
        p.license,
        p.hardwareRequirement,
        p.endpointUrl,
        p.defaultModel,
        JSON.stringify(p.supportedModels),
        p.pricingNote,
        p.privacyNote,
        p.enabled ? 1 : 0,
        p.status,
        p.lastMessage || '',
        p.lastCheckedAt || null
      );
    }
  }
  const rows = db.prepare('SELECT * FROM slide_ai_providers ORDER BY kind DESC, category ASC, name ASC').all() as Array<Record<string, unknown>>;
  return rows.map((r) => ({
    id: String(r.id),
    adapter: String(r.adapter) as SlideAiProviderProfile['adapter'],
    name: String(r.name),
    kind: String(r.kind) === 'image' ? 'image' : 'llm',
    category: String(r.category) as SlideAiProviderProfile['category'],
    license: String(r.license),
    hardwareRequirement: String(r.hardware_requirement),
    endpointUrl: String(r.endpoint_url),
    defaultModel: String(r.default_model),
    supportedModels: JSON.parse(String(r.supported_models_json || '[]')) as string[],
    pricingNote: String(r.pricing_note),
    privacyNote: String(r.privacy_note),
    enabled: Boolean(r.enabled),
    status: String(r.status) as SlideAiProviderProfile['status'],
    lastMessage: r.last_message ? String(r.last_message) : undefined,
    lastCheckedAt: r.last_checked_at ? String(r.last_checked_at) : undefined,
  }));
}

export function updateSlideAiProvider(
  id: string,
  patch: Partial<Pick<SlideAiProviderProfile, 'endpointUrl' | 'defaultModel' | 'enabled' | 'status' | 'lastMessage' | 'lastCheckedAt'>>
): SlideAiProviderProfile | null {
  const list = listSlideAiProviders();
  const current = list.find((p) => p.id === id);
  if (!current) return null;
  const next: SlideAiProviderProfile = {
    ...current,
    endpointUrl: patch.endpointUrl !== undefined ? patch.endpointUrl : current.endpointUrl,
    defaultModel: patch.defaultModel !== undefined ? patch.defaultModel : current.defaultModel,
    enabled: patch.enabled !== undefined ? patch.enabled : current.enabled,
    status: patch.status !== undefined ? patch.status : current.status,
    lastMessage: patch.lastMessage !== undefined ? patch.lastMessage : current.lastMessage,
    lastCheckedAt: patch.lastCheckedAt !== undefined ? patch.lastCheckedAt : current.lastCheckedAt,
  };
  db.prepare(
    `UPDATE slide_ai_providers
     SET endpoint_url = ?, default_model = ?, enabled = ?, status = ?, last_message = ?, last_checked_at = ?
     WHERE id = ?`
  ).run(
    next.endpointUrl,
    next.defaultModel,
    next.enabled ? 1 : 0,
    next.status,
    next.lastMessage || '',
    next.lastCheckedAt || null,
    id
  );
  return next;
}

export function listSlideAiAgents(): SlideAiAgentSetting[] {
  const countRow = db.prepare('SELECT COUNT(*) AS cnt FROM slide_ai_agents').get() as { cnt: number };
  if (countRow.cnt === 0) {
    const ins = db.prepare(
      `INSERT INTO slide_ai_agents (id, name, role, kind, enabled, preferred_provider_id, status, last_task, last_updated_at)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    for (const a of SEEDED_SLIDE_AGENTS) {
      ins.run(a.id, a.name, a.role, a.kind, a.enabled ? 1 : 0, a.preferredProviderId, a.status, '', null);
    }
  }
  const orderMap = new Map(SEEDED_SLIDE_AGENTS.map((a, idx) => [a.id, idx]));
  const rows = db.prepare('SELECT * FROM slide_ai_agents').all() as Array<Record<string, unknown>>;
  return rows
    .map((r) => ({
      id: String(r.id) as SlideAiAgentId,
      name: String(r.name),
      role: String(r.role),
      kind: String(r.kind) as SlideAiAgentSetting['kind'],
      enabled: Boolean(r.enabled),
      preferredProviderId: String(r.preferred_provider_id),
      status: String(r.status) as SlideAiAgentSetting['status'],
      lastTask: r.last_task ? String(r.last_task) : undefined,
      lastUpdatedAt: r.last_updated_at ? String(r.last_updated_at) : undefined,
    }))
    .sort((a, b) => (orderMap.get(a.id) ?? 99) - (orderMap.get(b.id) ?? 99));
}

export function updateSlideAiAgent(
  id: SlideAiAgentId,
  patch: Partial<Pick<SlideAiAgentSetting, 'enabled' | 'preferredProviderId' | 'status' | 'lastTask'>>
): SlideAiAgentSetting | null {
  const current = listSlideAiAgents().find((a) => a.id === id);
  if (!current) return null;
  const now = new Date().toISOString();
  const next: SlideAiAgentSetting = {
    ...current,
    enabled: patch.enabled !== undefined ? patch.enabled : current.enabled,
    preferredProviderId: patch.preferredProviderId !== undefined ? patch.preferredProviderId : current.preferredProviderId,
    status: patch.status !== undefined ? patch.status : current.status,
    lastTask: patch.lastTask !== undefined ? patch.lastTask : current.lastTask,
    lastUpdatedAt: now,
  };
  db.prepare(
    `UPDATE slide_ai_agents
     SET enabled = ?, preferred_provider_id = ?, status = ?, last_task = ?, last_updated_at = ?
     WHERE id = ?`
  ).run(next.enabled ? 1 : 0, next.preferredProviderId, next.status, next.lastTask || '', now, id);
  return next;
}

export function listSlideGeneratedAssets(limit = 60): SlideGeneratedAsset[] {
  const rows = db
    .prepare('SELECT * FROM slide_generated_assets ORDER BY is_favorite DESC, created_at DESC LIMIT ?')
    .all(limit) as Array<Record<string, unknown>>;
  return rows.map((r) => ({
    id: String(r.id),
    prompt: String(r.prompt),
    negativePrompt: r.negative_prompt ? String(r.negative_prompt) : undefined,
    stylePreset: String(r.style_preset) as SlideGeneratedAsset['stylePreset'],
    aspectRatio: String(r.aspect_ratio) as SlideGeneratedAsset['aspectRatio'],
    resolution: String(r.resolution),
    seed: Number(r.seed || 42),
    providerId: String(r.provider_id),
    modelName: String(r.model_name),
    assetKind: String(r.asset_kind) === 'raster' ? 'raster' : 'svg',
    dataUrl: String(r.data_url),
    svgCode: r.svg_code ? String(r.svg_code) : undefined,
    license: String(r.license),
    attribution: String(r.attribution),
    isFavorite: Boolean(r.is_favorite),
    createdAt: String(r.created_at),
  }));
}

export function saveSlideGeneratedAsset(asset: Omit<SlideGeneratedAsset, 'id' | 'createdAt'> & { id?: string }): SlideGeneratedAsset {
  const id = asset.id || `genimg-${Date.now()}-${Math.floor(Math.random() * 10000)}`;
  const createdAt = new Date().toISOString();
  db.prepare(
    `INSERT INTO slide_generated_assets (id, prompt, negative_prompt, style_preset, aspect_ratio, resolution, seed, provider_id, model_name, asset_kind, data_url, svg_code, license, attribution, is_favorite, created_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  ).run(
    id,
    asset.prompt,
    asset.negativePrompt || '',
    asset.stylePreset,
    asset.aspectRatio,
    asset.resolution,
    asset.seed,
    asset.providerId,
    asset.modelName,
    asset.assetKind,
    asset.dataUrl,
    asset.svgCode || '',
    asset.license,
    asset.attribution,
    asset.isFavorite ? 1 : 0,
    createdAt
  );
  return { ...asset, id, createdAt };
}

export function toggleSlideGeneratedAssetFavorite(id: string): SlideGeneratedAsset | null {
  const row = db.prepare('SELECT is_favorite FROM slide_generated_assets WHERE id = ?').get(id) as { is_favorite: number } | undefined;
  if (!row) return null;
  const nextFav = row.is_favorite ? 0 : 1;
  db.prepare('UPDATE slide_generated_assets SET is_favorite = ? WHERE id = ?').run(nextFav, id);
  return listSlideGeneratedAssets(100).find((a) => a.id === id) || null;
}

export function deleteSlideGeneratedAsset(id: string): boolean {
  const res = db.prepare('DELETE FROM slide_generated_assets WHERE id = ?').run(id);
  return Number(res.changes) > 0;
}

export function listSlideAgentJobs(limit = 30): SlideAgentJob[] {
  const rows = db
    .prepare('SELECT * FROM slide_agent_jobs ORDER BY created_at DESC LIMIT ?')
    .all(limit) as Array<Record<string, unknown>>;
  return rows.map((r) => ({
    id: String(r.id),
    title: String(r.title),
    workflowId: String(r.workflow_id) as SlideAgentJob['workflowId'],
    executionMode: String(r.execution_mode) as SlideAgentJob['executionMode'],
    status: String(r.status) as SlideAgentJob['status'],
    progressPct: Number(r.progress_pct || 0),
    slideCount: Number(r.slide_count || 0),
    generatedAssetsCount: Number(r.generated_assets_count || 0),
    estimatedCostNote: String(r.estimated_cost_note || ''),
    steps: JSON.parse(String(r.steps_json || '[]')) as SlideAgentJob['steps'],
    warnings: JSON.parse(String(r.warnings_json || '[]')) as string[],
    createdAt: String(r.created_at),
    finishedAt: r.finished_at ? String(r.finished_at) : undefined,
  }));
}

export function saveSlideAgentJob(job: SlideAgentJob): SlideAgentJob {
  db.prepare(
    `INSERT INTO slide_agent_jobs (id, title, workflow_id, execution_mode, status, progress_pct, slide_count, generated_assets_count, estimated_cost_note, steps_json, warnings_json, created_at, finished_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
     ON CONFLICT(id) DO UPDATE SET
       status = excluded.status,
       progress_pct = excluded.progress_pct,
       slide_count = excluded.slide_count,
       generated_assets_count = excluded.generated_assets_count,
       estimated_cost_note = excluded.estimated_cost_note,
       steps_json = excluded.steps_json,
       warnings_json = excluded.warnings_json,
       finished_at = excluded.finished_at`
  ).run(
    job.id,
    job.title,
    job.workflowId,
    job.executionMode,
    job.status,
    job.progressPct,
    job.slideCount,
    job.generatedAssetsCount,
    job.estimatedCostNote,
    JSON.stringify(job.steps),
    JSON.stringify(job.warnings),
    job.createdAt,
    job.finishedAt || null
  );
  return job;
}

// ---------- Smart Sheets AI Reproducible Analysis Runs ----------

export interface SheetsAnalysisRunRecord {
  id: string;
  docTitle: string;
  section: string;
  method: string;
  engineUsed: string;
  researchQuestion: string;
  paramsJson: Record<string, unknown>;
  resultsJson: Record<string, unknown>;
  reproducibleScript: string;
  createdAt: string;
}

export function listSheetsAnalysisRuns(limit = 40): SheetsAnalysisRunRecord[] {
  const rows = db
    .prepare('SELECT * FROM sheets_analysis_runs ORDER BY created_at DESC LIMIT ?')
    .all(Math.max(1, Math.min(limit, 100))) as Array<Record<string, unknown>>;
  return rows.map((r) => ({
    id: String(r.id),
    docTitle: String(r.doc_title),
    section: String(r.section),
    method: String(r.method),
    engineUsed: String(r.engine_used),
    researchQuestion: String(r.research_question || ''),
    paramsJson: JSON.parse(String(r.params_json || '{}')),
    resultsJson: JSON.parse(String(r.results_json || '{}')),
    reproducibleScript: String(r.reproducible_script || ''),
    createdAt: String(r.created_at),
  }));
}

export function saveSheetsAnalysisRun(
  run: Omit<SheetsAnalysisRunRecord, 'id' | 'createdAt'>
): SheetsAnalysisRunRecord {
  const id = `srun-${Date.now()}-${Math.floor(Math.random() * 10000)}`;
  const createdAt = new Date().toISOString();
  db.prepare(
    `INSERT INTO sheets_analysis_runs (id, doc_title, section, method, engine_used, research_question, params_json, results_json, reproducible_script, created_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  ).run(
    id,
    run.docTitle.slice(0, 200),
    run.section.slice(0, 100),
    run.method.slice(0, 160),
    run.engineUsed.slice(0, 120),
    (run.researchQuestion || '').slice(0, 600),
    JSON.stringify(run.paramsJson || {}),
    JSON.stringify(run.resultsJson || {}),
    String(run.reproducibleScript || '').slice(0, 16000),
    createdAt
  );
  return { ...run, id, createdAt };
}

export function deleteSheetsAnalysisRun(id: string): boolean {
  const info = db.prepare('DELETE FROM sheets_analysis_runs WHERE id = ?').run(id);
  return Number(info.changes) > 0;
}

