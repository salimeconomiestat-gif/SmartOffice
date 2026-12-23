import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  X,
  Sparkles,
  Database,
  BarChart2,
  FlaskConical,
  TrendingUp,
  Layers,
  Clock,
  Table2,
  GitBranch,
  Cpu,
  LineChart,
  Compass,
  FileText,
  Presentation,
  Download,
  Bot,
  Play,
  Upload,
  CheckCircle2,
  AlertTriangle,
  Trash2,
  Loader2,
  Copy,
  ShieldCheck,
  MessageSquare,
  Globe,
} from 'lucide-react';
import type {
  DocModuleType,
  DocumentContent,
  DocxContent,
  PptxContent,
  SheetTab,
  XlsxContent,
} from '../../types/office';
import { colIndexToLetter, evaluateCell } from '../../engines/formulaEngine';
import {
  computeCorrelationMatrix,
  runAdfUnitRoot,
  runMultipleOls,
  runOneWayAnova,
  runWelchTTest,
} from '../../engines/econometricsEngine';
import {
  cleanNumericColumn,
  computeExtendedDescriptive,
  computeKendallTau,
  computeMoransI,
  computePearsonCorrelation,
  computeSpearmanCorrelation,
  generateReproducibleScripts,
  profileDataset,
  recommendStatisticalMethods,
  runAncova,
  runArdlBoundsAndEcm,
  runBinaryChoiceMle,
  runChiSquareIndependence,
  runDiagnosticSuite,
  runEconometricsAutoLab,
  runEngleGrangerCointegration,
  runForecastComparison,
  runGarch11,
  runKMeansClustering,
  runKpssTest,
  runManovaWilks,
  runMlBenchmark,
  runOneSampleZTest,
  runPairedTTest,
  runPanelFeReHausman,
  runPcaAnalysis,
  runPhillipsPerronTest,
  runTobitSummary,
  runTwoStageLeastSquares,
  runVar1AndIrf,
  runVarianceFTest,
  runWlsRegression,
  type AutoLabResult,
} from '../../engines/smartSheetsAiEngine';
import { SmartCurvesPanel } from './SmartCurvesPanel';
import { EconomicAnalysisCenter } from './EconomicAnalysisCenter';
import { SmartAiCurvesChat } from './SmartAiCurvesChat';
import { ProEconometricsLab } from './ProEconometricsLab';
import { AdvancedEconometricsLab } from './AdvancedEconometricsLab';

export type SheetsAiSection =
  | 'autolab'
  | 'advanced_econometrics'
  | 'pro_econometrics'
  | 'auto_economic'
  | 'economic_modules'
  | 'smart_tables'
  | 'spreadsheet_gen'
  | 'data_mgmt'
  | 'descriptive'
  | 'tests'
  | 'regression'
  | 'econometrics'
  | 'timeseries'
  | 'panel'
  | 'multivariate'
  | 'ml'
  | 'curves'
  | 'ai_curves_chat'
  | 'forecasting'
  | 'advisor'
  | 'report'
  | 'agents'
  | 'economic_agents';

interface SmartSheetsAiModalProps {
  open: boolean;
  initialSection?: SheetsAiSection;
  title: string;
  content: XlsxContent;
  activeSheet: SheetTab;
  onClose: () => void;
  onReplaceWorkbook: (next: XlsxContent) => void;
  onUpdateActiveSheetCells: (updater: (sheet: SheetTab) => SheetTab) => void;
  onCreateDocument?: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
}

const NAV: Array<{ id: SheetsAiSection; label: string; icon: React.ReactNode }> = [
  { id: 'autolab', label: 'Auto-Lab (10 Steps)', icon: <Sparkles className="w-4 h-4" /> },
  { id: 'advanced_econometrics', label: 'Advanced Econometrics (90)', icon: <Sparkles className="w-4 h-4 text-amber-500" /> },
  { id: 'pro_econometrics', label: 'Pro Econometrics Lab', icon: <Layers className="w-4 h-4" /> },
  { id: 'auto_economic', label: 'Auto Economic Analysis', icon: <ShieldCheck className="w-4 h-4" /> },
  { id: 'economic_modules', label: 'Economic Modules (13)', icon: <Globe className="w-4 h-4" /> },
  { id: 'smart_tables', label: 'Smart Economic Tables', icon: <Table2 className="w-4 h-4" /> },
  { id: 'spreadsheet_gen', label: 'AI Spreadsheet Generator', icon: <Table2 className="w-4 h-4" /> },
  { id: 'data_mgmt', label: 'Data Management', icon: <Database className="w-4 h-4" /> },
  { id: 'descriptive', label: 'Descriptive Statistics', icon: <BarChart2 className="w-4 h-4" /> },
  { id: 'tests', label: 'Statistical Tests', icon: <FlaskConical className="w-4 h-4" /> },
  { id: 'regression', label: 'Regression Studio', icon: <TrendingUp className="w-4 h-4" /> },
  { id: 'econometrics', label: 'Econometrics Lab', icon: <Layers className="w-4 h-4" /> },
  { id: 'timeseries', label: 'Time Series', icon: <Clock className="w-4 h-4" /> },
  { id: 'panel', label: 'Panel Data', icon: <Table2 className="w-4 h-4" /> },
  { id: 'multivariate', label: 'Multivariate Analysis', icon: <GitBranch className="w-4 h-4" /> },
  { id: 'ml', label: 'Machine Learning', icon: <Cpu className="w-4 h-4" /> },
  { id: 'curves', label: 'Smart Curves', icon: <LineChart className="w-4 h-4" /> },
  { id: 'ai_curves_chat', label: 'AI Curves Chat (NL)', icon: <MessageSquare className="w-4 h-4" /> },
  { id: 'forecasting', label: 'Forecasting', icon: <TrendingUp className="w-4 h-4" /> },
  { id: 'advisor', label: 'Statistical Advisor', icon: <Compass className="w-4 h-4" /> },
  { id: 'report', label: 'Research Report', icon: <FileText className="w-4 h-4" /> },
  { id: 'agents', label: 'Agents & Engines', icon: <Bot className="w-4 h-4" /> },
  { id: 'economic_agents', label: '10 Economic Agents', icon: <Bot className="w-4 h-4" /> },
];

interface SavedRun {
  id: string;
  docTitle: string;
  section: string;
  method: string;
  engineUsed: string;
  researchQuestion: string;
  reproducibleScript: string;
  createdAt: string;
}

interface RuntimeStatus {
  id: string;
  name: string;
  installed: boolean;
  version: string;
  license: string;
  cost: string;
  notes: string;
}

interface AgentMeta {
  id: string;
  name: string;
  arabicName: string;
  role: string;
  capabilities: string[];
  primaryEngine: string;
}

export const SmartSheetsAiModal: React.FC<SmartSheetsAiModalProps> = ({
  open,
  initialSection = 'autolab',
  title,
  content,
  activeSheet,
  onClose,
  onReplaceWorkbook,
  onUpdateActiveSheetCells,
  onCreateDocument,
}) => {
  const fileRef = useRef<HTMLInputElement>(null);
  const [section, setSection] = useState<SheetsAiSection>(initialSection);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  // Sync initialSection on open
  useEffect(() => {
    if (open) setSection(initialSection);
  }, [open, initialSection]);

  // Extract tabular columns from active worksheet
  const extracted = useMemo(() => {
    let maxCol = 0;
    let maxRow = 1;
    for (const ref of Object.keys(activeSheet.cells)) {
      const m = /^([A-Z]+)(\d+)$/.exec(ref);
      if (!m) continue;
      const letters = m[1];
      let c = 0;
      for (let i = 0; i < letters.length; i++) c = c * 26 + (letters.charCodeAt(i) - 64);
      maxCol = Math.max(maxCol, c);
      maxRow = Math.max(maxRow, Number(m[2]));
    }
    const rawColumns: Array<{ colIdx: number; name: string; rawValues: Array<string | number> }> = [];
    for (let c = 0; c < Math.min(20, maxCol); c++) {
      const letter = colIndexToLetter(c);
      const header = String(evaluateCell(`${letter}1`, activeSheet.cells) || letter).trim();
      const rawValues: Array<string | number> = [];
      for (let r = 2; r <= maxRow; r++) {
        const val = evaluateCell(`${letter}${r}`, activeSheet.cells);
        rawValues.push(val === undefined || val === null ? '' : val);
      }
      rawColumns.push({ colIdx: c, name: header, rawValues });
    }
    const parseSheetNum = (v: string | number): number | null => {
      if (typeof v === 'number') return Number.isFinite(v) ? v : null;
      let s = String(v).replace(/[$€£¥%\s\u00A0]/g, '').trim();
      if (!s) return null;
      // Handle European decimal comma (e.g. "12,45") vs thousands separator ("1,234.56")
      if (s.includes(',') && !s.includes('.')) {
        const parts = s.split(',');
        if (parts.length === 2 && parts[1].length <= 3 && parts[0].length <= 3 && !/^\d{1,3}$/.test(parts[1])) {
          s = s.replace(',', '.');
        } else if (parts.length === 2 && parts[1].length !== 3) {
          s = s.replace(',', '.');
        } else {
          s = s.replace(/,/g, '');
        }
      } else {
        s = s.replace(/,/g, '');
      }
      const n = Number(s);
      return Number.isFinite(n) ? n : null;
    };
    const numericCols = rawColumns
      .map((col) => {
        const values = col.rawValues
          .map(parseSheetNum)
          .filter((v): v is number => v !== null);
        return { colIdx: col.colIdx, name: col.name, values };
      })
      .filter((c) => c.values.length >= 2);
    const catCols = rawColumns.filter((c) => {
      const nonEmpty = c.rawValues.map((v) => String(v).trim()).filter(Boolean);
      if (!nonEmpty.length) return false;
      const unique = new Set(nonEmpty).size;
      return unique >= 2 && unique <= Math.min(20, nonEmpty.length);
    });
    return { rawColumns, numericCols, catCols, maxRow };
  }, [activeSheet]);

  const datasetProfile = useMemo(() => profileDataset(extracted.rawColumns), [extracted.rawColumns]);

  const periodLabels = useMemo(
    () => (extracted.rawColumns[0]?.rawValues || []).map((v, i) => String(v || `T${i + 1}`)),
    [extracted.rawColumns]
  );

  // Selection state
  const [yIdx, setYIdx] = useState(0);
  const [xIdxs, setXIdxs] = useState<number[]>([]);
  const [groupColIdx, setGroupColIdx] = useState(0);
  const [researchQuestion, setResearchQuestion] = useState(
    'What factors drive outcome performance and do the model diagnostics hold?'
  );
  const [lang, setLang] = useState<'Arabic' | 'English' | 'French'>('Arabic');

  useEffect(() => {
    if (extracted.numericCols.length > 0 && !extracted.numericCols.some((c) => c.colIdx === yIdx)) {
      setYIdx(extracted.numericCols[0].colIdx);
      setXIdxs(extracted.numericCols.slice(1, 3).map((c) => c.colIdx));
    }
    if (extracted.catCols.length > 0 && !extracted.catCols.some((c) => c.colIdx === groupColIdx)) {
      setGroupColIdx(extracted.catCols[0].colIdx);
    }
  }, [extracted.numericCols, extracted.catCols, yIdx, groupColIdx]);

  const yCol = extracted.numericCols.find((c) => c.colIdx === yIdx) || extracted.numericCols[0];
  const xCols = extracted.numericCols.filter((c) => xIdxs.includes(c.colIdx) && c.colIdx !== yCol?.colIdx);
  const effXCols = xCols.length ? xCols : extracted.numericCols.filter((c) => c.colIdx !== yCol?.colIdx).slice(0, 2);
  const groupCol = extracted.rawColumns.find((c) => c.colIdx === groupColIdx) || extracted.catCols[0] || extracted.rawColumns[0];

  // Auto-Lab & Section Output States
  const [autoLabResult, setAutoLabResult] = useState<AutoLabResult | null>(null);
  const [regMethod, setRegMethod] = useState<'ols' | 'wls' | '2sls' | 'logit' | 'probit' | 'tobit'>('ols');
  const [regOutput, setRegOutput] = useState<string>('');
  const [testOutput, setTestOutput] = useState<string>('');
  const [econOutput, setEconOutput] = useState<string>('');
  const [tsOutput, setTsOutput] = useState<string>('');
  const [panelOutput, setPanelOutput] = useState<string>('');
  const [multiOutput, setMultiOutput] = useState<string>('');
  const [mlOutput, setMlOutput] = useState<string>('');
  const [forecastOutput, setForecastOutput] = useState<string>('');
  const [reportText, setReportText] = useState<string>('');
  const [aiInterpretation, setAiInterpretation] = useState<string>('');
  const [useCloudAi, setUseCloudAi] = useState(false);

  // AI Spreadsheet Generator state
  const [genPrompt, setGenPrompt] = useState('Macroeconomic GDP, Investment, Digital Index & Inflation Panel');
  const [genTemplate, setGenTemplate] = useState<'econometrics' | 'macro_panel' | 'finance' | 'survey' | 'sales'>('econometrics');

  // Backend Agents, Runtimes & Run History
  const [runtimes, setRuntimes] = useState<RuntimeStatus[]>([]);
  const [agents, setAgents] = useState<AgentMeta[]>([]);
  const [runs, setRuns] = useState<SavedRun[]>([]);

  const loadBackendMeta = async () => {
    try {
      const [rtRes, agRes, rnRes] = await Promise.all([
        fetch('/api/sheets-ai/runtimes'),
        fetch('/api/sheets-ai/agents'),
        fetch('/api/sheets-ai/runs'),
      ]);
      if (rtRes.ok) setRuntimes((await rtRes.json()).runtimes || []);
      if (agRes.ok) setAgents((await agRes.json()).agents || []);
      if (rnRes.ok) setRuns((await rnRes.json()).runs || []);
    } catch {
      // silent
    }
  };

  useEffect(() => {
    if (open) void loadBackendMeta();
  }, [open]);

  if (!open) return null;

  const persistRun = async (sec: string, method: string, summaryObj: Record<string, unknown>, script = '') => {
    try {
      await fetch('/api/sheets-ai/runs', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          docTitle: title,
          section: sec,
          method,
          engineUsed: 'SmartOffice+ Pure TS Engine',
          researchQuestion,
          paramsJson: { y: yCol?.name, xs: effXCols.map((c) => c.name) },
          resultsJson: summaryObj,
          reproducibleScript: script,
        }),
      });
      await loadBackendMeta();
    } catch {
      // ignore persistence failure
    }
  };

  const handleUploadFileToSheet = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const firstName = wb.SheetNames[0];
      const rows = XLSX.utils.sheet_to_json<Array<string | number>>(wb.Sheets[firstName], { header: 1 });
      const cells: SheetTab['cells'] = {};
      rows.slice(0, 500).forEach((row, r) => {
        row.slice(0, 20).forEach((val, c) => {
          cells[`${colIndexToLetter(c)}${r + 1}`] = {
            raw: val === undefined || val === null ? '' : String(val),
            bold: r === 0,
          };
        });
      });
      onReplaceWorkbook({
        activeSheetId: 's1',
        sheets: [{ id: 's1', name: (firstName || 'Imported').slice(0, 28), cells, conditionalRules: [] }],
      });
      setStatusMsg(`Imported "${file.name}" (${Math.min(500, rows.length)} rows). Ready for econometric analysis & curves.`);
      setErrorMsg(null);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Failed to import file.');
    }
    e.target.value = '';
  };

  const runSafe = (fn: () => void) => {
    setErrorMsg(null);
    setStatusMsg(null);
    try {
      fn();
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Calculation failed — check selected variables.');
    }
  };

  const handleRunAutoLab = () => {
    runSafe(() => {
      if (!yCol) throw new Error('Need at least one numeric column in the active worksheet.');
      const res = runEconometricsAutoLab({
        datasetTitle: title,
        question: researchQuestion,
        rawColumns: extracted.rawColumns,
        yColIdx: yCol.colIdx,
        xColIdxs: effXCols.map((c) => c.colIdx),
      });
      setAutoLabResult(res);
      setReportText(res.reportMarkdown);
      setStatusMsg('Auto-Lab 10-step econometric pipeline completed with real computed statistics.');
      void persistRun('Auto-Lab', '10-Step Econometrics Auto-Lab', { r2: res.olsModel?.rSquared, n: res.profile.rowCount }, res.scripts.python);
    });
  };

  const handleGenerateWorkbook = async () => {
    setBusy(true);
    setErrorMsg(null);
    try {
      const res = await fetch('/api/sheets-ai/generate-spreadsheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ prompt: genPrompt, templateKind: genTemplate, useCloud: useCloudAi }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Generation failed');
      onReplaceWorkbook(data.content);
      setStatusMsg(`${data.title}: ${data.sourceNote}`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Spreadsheet generation error');
    } finally {
      setBusy(false);
    }
  };

  const handleInterpret = async (methodName: string, summary: string) => {
    setBusy(true);
    try {
      const res = await fetch('/api/sheets-ai/interpret', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ method: methodName, computedSummary: summary, language: lang, useCloud: useCloudAi }),
      });
      const data = await res.json();
      if (res.ok) {
        setAiInterpretation(`${data.interpretation}\n\n[${data.engineNote}]`);
      }
    } finally {
      setBusy(false);
    }
  };

  const handleSendToSmartWriter = async () => {
    if (!onCreateDocument) return;
    const text = reportText || autoLabResult?.reportMarkdown || `Smart Sheets AI Analysis Report for ${title}`;
    const html = `<h1>Smart Sheets AI — Scientific & Econometric Report</h1><p><strong>Workbook:</strong> ${title}</p><pre style="white-space:pre-wrap;font-family:inherit;font-size:13px;line-height:1.6;">${text
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')}</pre>`;
    await onCreateDocument(`${title} — Scientific Report`, 'docx', { html } as DocxContent);
    setStatusMsg('Sent scientific report directly to Smart Writer.');
  };

  const handleSendToSmartSlides = async (customChartTitle?: string, svgMarkup?: string) => {
    if (!onCreateDocument) return;
    const slides: PptxContent['slides'] = [
      {
        id: `s-${Date.now()}-1`,
        layout: 'title',
        kicker: 'Smart Sheets AI · Econometrics Lab',
        title: customChartTitle ? `${title} — ${customChartTitle}` : `${title} — Quantitative Findings`,
        subtitle: researchQuestion || 'Empirical Estimation & Diagnostic Audit',
        transition: 'fade',
        notes: 'Auto-generated from real computed statistics in Smart Sheets AI.',
      },
    ];
    if (svgMarkup) {
      const dataUrl = `data:image/svg+xml;base64,${btoa(unescape(encodeURIComponent(svgMarkup)))}`;
      slides.push({
        id: `s-${Date.now()}-2`,
        layout: 'full-bleed',
        title: customChartTitle || 'Statistical Curve',
        attribution: `Generated by Smart Curves Agent from ${title}`,
        elements: [{ id: `el-${Date.now()}`, kind: 'image', x: 8, y: 16, w: 84, h: 72, imageDataUrl: dataUrl }],
        transition: 'fade',
        notes: 'Linked vector chart exported directly from Smart Sheets AI.',
      });
    } else if (autoLabResult?.olsModel) {
      slides.push({
        id: `s-${Date.now()}-2`,
        layout: 'kpi',
        title: 'Key Model Fit Indicators',
        kpis: [
          { label: 'R-Squared', value: autoLabResult.olsModel.rSquared.toFixed(4), delta: `Adj ${autoLabResult.olsModel.adjRSquared.toFixed(4)}` },
          { label: 'F-Statistic', value: autoLabResult.olsModel.fStat.toFixed(2), delta: `p=${autoLabResult.olsModel.fPValue.toFixed(4)}` },
          { label: 'Durbin-Watson', value: autoLabResult.olsModel.durbinWatson.toFixed(2), delta: `n=${autoLabResult.olsModel.n}` },
        ],
        transition: 'fade',
        notes: 'Estimated via Multiple OLS with White HC1 robust standard errors.',
      });
      slides.push({
        id: `s-${Date.now()}-3`,
        layout: 'table',
        title: 'Regression Coefficient Table (HC1 Robust)',
        tableData: [
          ['Variable', 'Coef', 'Std Err', 't-Stat', 'p-Value', 'VIF'],
          ...autoLabResult.olsModel.coefficients.map((c) => [
            c.name,
            c.estimate.toFixed(4),
            c.robustStdError.toFixed(4),
            c.tStat.toFixed(3),
            c.pValue.toFixed(4),
            c.vif ? c.vif.toFixed(2) : '—',
          ]),
        ],
        transition: 'fade',
        notes: 'Exact Gauss-Jordan OLS estimates computed in Smart Sheets AI.',
      });
    }
    slides.push({
      id: `s-${Date.now()}-end`,
      layout: 'bullets',
      title: 'Diagnostics & Limitations',
      bullets: autoLabResult?.diagnostics
        ? [
            `Breusch-Pagan χ² = ${autoLabResult.diagnostics.breuschPaganStat.toFixed(2)} (p=${autoLabResult.diagnostics.breuschPaganP.toFixed(3)})`,
            `White Heteroskedasticity p = ${autoLabResult.diagnostics.whiteP.toFixed(3)} · BG LM(2) p = ${autoLabResult.diagnostics.bgP.toFixed(3)}`,
            `Ramsey RESET F = ${autoLabResult.diagnostics.resetF.toFixed(2)} (p=${autoLabResult.diagnostics.resetP.toFixed(3)}) · Max VIF = ${autoLabResult.diagnostics.maxVif.toFixed(2)}`,
            'All figures computed deterministically with zero AI fabrication.',
          ]
        : ['Verify unit-root stationarity and classical assumptions before policy claims.', 'Reproduce locally with attached R/Python/Stata scripts.'],
      transition: 'fade',
      notes: 'Limitations and reproducibility checklist.',
    });
    await onCreateDocument(`${title} — Analysis Deck`, 'pptx', {
      theme: 'smartoffice-signature',
      presetId: 'smartoffice-signature',
      aspectRatio: '16:9',
      slides,
    } as PptxContent);
    setStatusMsg('Created editable presentation in Smart Slides!');
  };

  const handleExportHtmlReport = () => {
    const bodyText = reportText || autoLabResult?.reportMarkdown || `No report compiled yet for ${title}. Run Auto-Lab first.`;
    const htmlDoc = `<!DOCTYPE html><html lang="${lang === 'Arabic' ? 'ar" dir="rtl' : 'en'}"><head><meta charset="utf-8"><title>${title} — Scientific Report</title><style>body{font-family:system-ui,-apple-system,sans-serif;max-width:900px;margin:40px auto;padding:0 24px;color:#0f172a;line-height:1.65;}pre{white-space:pre-wrap;font-family:inherit;}h1{color:#07152f;border-bottom:2px solid #1677ff;padding-bottom:8px;}@media print{button{display:none;}}</style></head><body><button onclick="window.print()">Print / Save as PDF</button><pre>${bodyText.replace(/</g, '&lt;').replace(/>/g, '&gt;')}</pre></body></html>`;
    const blob = new Blob([htmlDoc], { type: 'text/html;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${title.replace(/\s+/g, '_')}_scientific_report.html`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const toggleX = (cIdx: number) => {
    setXIdxs((prev) => (prev.includes(cIdx) ? prev.filter((x) => x !== cIdx) : [...prev, cIdx]));
  };

  const scripts = generateReproducibleScripts({
    datasetTitle: title,
    yName: yCol?.name || 'Y',
    xNames: effXCols.map((c) => c.name),
  });

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/70 backdrop-blur-xs flex items-center justify-center p-3">
      <div className="w-full max-w-[1380px] h-[92vh] bg-white dark:bg-slate-900 rounded-xl border border-slate-200 dark:border-slate-800 shadow-2xl flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-3 bg-slate-50 dark:bg-slate-950">
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <span className="font-bold text-sm text-slate-900 dark:text-white tracking-tight">SMART SHEETS AI</span>
              <span className="text-[11px] text-slate-500 dark:text-slate-400">
                Statistics · Econometrics · Time Series · Panel · ML · Smart Curves
              </span>
            </div>
            <div className="text-[11px] text-slate-500 truncate">
              Active Workbook: <strong>{title}</strong> ({activeSheet.name} · {datasetProfile.rowCount} rows · {extracted.numericCols.length} numeric vars)
            </div>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <label className="flex items-center gap-1.5 text-[11px] text-slate-600 dark:text-slate-300 cursor-pointer">
              <input type="checkbox" checked={useCloudAi} onChange={(e) => setUseCloudAi(e.target.checked)} />
              Cloud Hybrid Narrative
            </label>
            <select
              aria-label="Report Language"
              value={lang}
              onChange={(e) => setLang(e.target.value as 'Arabic' | 'English' | 'French')}
              className="h-7 px-2 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="Arabic">العربية</option>
              <option value="English">English</option>
              <option value="French">Français</option>
            </select>
            <button type="button" onClick={onClose} className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800">
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex flex-1 min-h-0">
          {/* Sidebar */}
          <aside className="w-56 shrink-0 border-r border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 overflow-y-auto p-2 space-y-0.5">
            {NAV.map((item) => (
              <button
                key={item.id}
                type="button"
                onClick={() => setSection(item.id)}
                className={`w-full flex items-center gap-2 px-2.5 py-2 rounded-md text-xs text-left transition ${
                  section === item.id
                    ? 'bg-blue-600 text-white font-medium'
                    : 'text-slate-700 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800'
                }`}
              >
                {item.icon}
                <span className="truncate">{item.label}</span>
              </button>
            ))}
          </aside>

          {/* Main Workspace */}
          <main className="flex-1 overflow-y-auto p-5 space-y-4">
            {/* Variable Selector Bar */}
            {!['spreadsheet_gen', 'agents', 'curves', 'ai_curves_chat', 'economic_agents'].includes(section) && extracted.numericCols.length > 0 && (
              <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700 flex flex-wrap items-center gap-3 text-xs">
                <label className="flex items-center gap-1.5">
                  <span className="font-semibold text-slate-600 dark:text-slate-300">Y (Target):</span>
                  <select
                    value={yCol?.colIdx ?? 0}
                    onChange={(e) => setYIdx(Number(e.target.value))}
                    className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
                  >
                    {extracted.numericCols.map((c) => (
                      <option key={c.colIdx} value={c.colIdx}>{c.name} (n={c.values.length})</option>
                    ))}
                  </select>
                </label>
                <div className="flex flex-wrap items-center gap-1">
                  <span className="font-semibold text-slate-600 dark:text-slate-300">X (Predictors):</span>
                  {extracted.numericCols
                    .filter((c) => c.colIdx !== yCol?.colIdx)
                    .map((c) => {
                      const active = effXCols.some((x) => x.colIdx === c.colIdx);
                      return (
                        <button
                          key={c.colIdx}
                          type="button"
                          onClick={() => toggleX(c.colIdx)}
                          className={`px-2 py-0.5 rounded border text-[11px] ${
                            active
                              ? 'bg-emerald-600 border-emerald-600 text-white'
                              : 'border-slate-300 dark:border-slate-600 text-slate-600 dark:text-slate-300'
                          }`}
                        >
                          {c.name}
                        </button>
                      );
                    })}
                </div>
                {extracted.catCols.length > 0 && (
                  <label className="flex items-center gap-1.5">
                    <span className="font-semibold text-slate-600 dark:text-slate-300">Group/Entity:</span>
                    <select
                      value={groupCol?.colIdx ?? 0}
                      onChange={(e) => setGroupColIdx(Number(e.target.value))}
                      className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
                    >
                      {extracted.catCols.map((c) => (
                        <option key={c.colIdx} value={c.colIdx}>{c.name}</option>
                      ))}
                    </select>
                  </label>
                )}
              </div>
            )}

            {statusMsg && (
              <div className="p-2.5 rounded-lg bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200 text-xs flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 shrink-0" />
                {statusMsg}
              </div>
            )}
            {errorMsg && (
              <div className="p-2.5 rounded-lg bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-800 text-rose-800 dark:text-rose-200 text-xs flex items-center gap-2">
                <AlertTriangle className="w-4 h-4 shrink-0" />
                {errorMsg}
              </div>
            )}

            {/* 1. AUTO-LAB */}
            {section === 'autolab' && (
              <div className="space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h2 className="text-base font-bold">Smart Econometrics Auto-Lab (10 Steps)</h2>
                    <p className="text-xs text-slate-500">Upload CSV/XLSX or use the active worksheet, enter your research question, and execute all 10 real econometric steps automatically.</p>
                  </div>
                  <div className="flex items-center gap-2">
                    <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" onChange={handleUploadFileToSheet} className="hidden" />
                    <button type="button" onClick={() => fileRef.current?.click()} className="px-3 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1.5">
                      <Upload className="w-3.5 h-3.5" /> Import CSV/XLSX
                    </button>
                    <button type="button" onClick={handleRunAutoLab} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white hover:bg-blue-500 flex items-center gap-1.5">
                      <Play className="w-3.5 h-3.5" /> Run Full 10-Step Pipeline
                    </button>
                  </div>
                </div>
                <textarea
                  rows={2}
                  value={researchQuestion}
                  onChange={(e) => setResearchQuestion(e.target.value)}
                  placeholder="Enter your empirical research question (Arabic or English)..."
                  className="w-full p-2.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                />
                {autoLabResult && (
                  <div className="space-y-4">
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700">
                        <h3 className="text-xs font-semibold mb-2">Pipeline Execution Log (Real Engine)</h3>
                        <ul className="space-y-1 text-[11px] text-slate-600 dark:text-slate-300">
                          {autoLabResult.stepsCompleted.map((s) => (
                            <li key={s} className="flex items-center gap-1.5"><CheckCircle2 className="w-3 h-3 text-emerald-500 shrink-0" />{s}</li>
                          ))}
                        </ul>
                      </div>
                      <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700">
                        <h3 className="text-xs font-semibold mb-2">Model Comparison</h3>
                        <table className="w-full text-[11px]">
                          <thead><tr className="text-left text-slate-500 border-b border-slate-200 dark:border-slate-700"><th className="py-1">Model</th><th>R²</th><th>AIC</th><th>Note</th></tr></thead>
                          <tbody>
                            {autoLabResult.modelComparison.map((m) => (
                              <tr key={m.model} className="border-b border-slate-100 dark:border-slate-800">
                                <td className="py-1 font-medium">{m.model}</td>
                                <td className="font-mono tabular-nums">{m.r2.toFixed(3)}</td>
                                <td className="font-mono tabular-nums">{m.aic ? m.aic.toFixed(1) : '—'}</td>
                                <td className="text-slate-500">{m.note}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {onCreateDocument && (
                        <>
                          <button type="button" onClick={handleSendToSmartWriter} className="px-3 py-1.5 text-xs rounded bg-emerald-700 text-white flex items-center gap-1.5"><FileText className="w-3.5 h-3.5" /> Send Report to Smart Writer</button>
                          <button type="button" onClick={() => void handleSendToSmartSlides()} className="px-3 py-1.5 text-xs rounded bg-indigo-600 text-white flex items-center gap-1.5"><Presentation className="w-3.5 h-3.5" /> Auto-Build Smart Slides Deck</button>
                        </>
                      )}
                      <button type="button" onClick={handleExportHtmlReport} className="px-3 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1.5"><Download className="w-3.5 h-3.5" /> Export HTML / Smart PDF</button>
                      <button type="button" disabled={busy} onClick={() => void handleInterpret('Auto-Lab OLS & Diagnostics', autoLabResult.reportMarkdown.slice(0, 2000))} className="px-3 py-1.5 text-xs rounded border border-blue-300 text-blue-700 dark:text-blue-300 flex items-center gap-1.5">
                        {busy ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Bot className="w-3.5 h-3.5" />} Interpret Computed Results
                      </button>
                    </div>
                    {aiInterpretation && (
                      <div className="p-3 rounded-lg bg-blue-50 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-800 text-xs whitespace-pre-wrap">{aiInterpretation}</div>
                    )}
                    <pre className="p-4 rounded-lg bg-slate-950 text-slate-100 text-[11px] overflow-x-auto max-h-72">{autoLabResult.reportMarkdown}</pre>
                  </div>
                )}
              </div>
            )}

            {/* 2. AI SPREADSHEET GENERATOR */}
            {section === 'spreadsheet_gen' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Smart Spreadsheet Agent — Workbook Generator</h2>
                <p className="text-xs text-slate-500">Creates a structured Excel workbook with live formulas (`=AVERAGE`, `=STDEV`, growth ratios) and embedded chart settings.</p>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <select value={genTemplate} onChange={(e) => setGenTemplate(e.target.value as typeof genTemplate)} className="h-9 px-3 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
                    <option value="econometrics">Time-Series Econometrics (12 periods + growth formulas)</option>
                    <option value="macro_panel">Regional Macro Panel Data (3 Regions × 4 Years)</option>
                    <option value="finance">Financial Performance & Variance</option>
                    <option value="survey">Academic Survey Dataset</option>
                    <option value="sales">BI Sales Dashboard</option>
                  </select>
                  <button type="button" disabled={busy} onClick={() => void handleGenerateWorkbook()} className="h-9 px-4 text-xs font-semibold rounded bg-blue-600 text-white hover:bg-blue-500 flex items-center justify-center gap-1.5">
                    {busy ? <Loader2 className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />} Generate Workbook into Active Sheet
                  </button>
                </div>
                <textarea rows={3} value={genPrompt} onChange={(e) => setGenPrompt(e.target.value)} className="w-full p-2.5 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800" />
              </div>
            )}

            {/* 3. DATA MANAGEMENT */}
            {section === 'data_mgmt' && (
              <div className="space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h2 className="text-base font-bold">Data Management & Smart Data Cleaning Agent</h2>
                    <p className="text-xs text-slate-500">Rows: {datasetProfile.rowCount} · Duplicate Rows: {datasetProfile.duplicateRowCount}</p>
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {(['mean', 'median', 'ffill', 'winsorize', 'zscore', 'log', 'diff'] as const).map((strat) => (
                      <button
                        key={strat}
                        type="button"
                        onClick={() => runSafe(() => {
                          if (!yCol) return;
                          const letter = colIndexToLetter(yCol.colIdx);
                          const raw = extracted.rawColumns.find((c) => c.colIdx === yCol.colIdx)?.rawValues || [];
                          const parsed = raw.map((v) => {
                            const n = Number(String(v).replace(/[$,%]/g, '').trim());
                            return String(v).trim() !== '' && Number.isFinite(n) ? n : null;
                          });
                          const res = cleanNumericColumn(parsed, strat);
                          onUpdateActiveSheetCells((sheet) => {
                            const nextCells = { ...sheet.cells };
                            const outLetter = strat === 'zscore' || strat === 'log' || strat === 'diff'
                              ? colIndexToLetter(extracted.rawColumns.length)
                              : letter;
                            if (outLetter !== letter) {
                              nextCells[`${outLetter}1`] = { raw: `${yCol.name}_${strat}`, bold: true };
                            }
                            res.cleaned.forEach((v, i) => {
                              nextCells[`${outLetter}${i + 2}`] = { raw: v === null ? '' : String(v) };
                            });
                            return { ...sheet, cells: nextCells };
                          });
                          setStatusMsg(`${yCol.name} (${strat}): ${res.note}`);
                        })}
                        className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 capitalize"
                      >
                        {strat} ({yCol?.name || 'Y'})
                      </button>
                    ))}
                  </div>
                </div>
                <table className="w-full text-xs border border-slate-200 dark:border-slate-700 rounded-lg overflow-hidden">
                  <thead className="bg-slate-100 dark:bg-slate-800">
                    <tr><th className="p-2 text-left">Variable</th><th>Type</th><th>Missing</th><th>Unique</th><th>IQR Outliers</th><th>Min / Max</th></tr>
                  </thead>
                  <tbody>
                    {datasetProfile.profiles.map((p) => (
                      <tr key={p.colIdx} className="border-t border-slate-200 dark:border-slate-700">
                        <td className="p-2 font-medium">{p.name}</td>
                        <td className="text-center capitalize">{p.inferredType}</td>
                        <td className="text-center font-mono tabular-nums">{p.missingCount} ({p.missingPct}%)</td>
                        <td className="text-center font-mono tabular-nums">{p.uniqueCount}</td>
                        <td className="text-center font-mono tabular-nums">{p.outliersIqr}</td>
                        <td className="text-center font-mono tabular-nums">{p.min !== undefined ? `${p.min.toFixed(2)} / ${p.max?.toFixed(2)}` : '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {/* 4. DESCRIPTIVE STATISTICS */}
            {section === 'descriptive' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Descriptive Statistics, Normality & 95% Confidence Intervals</h2>
                <div className="overflow-x-auto">
                  <table className="w-full text-xs border border-slate-200 dark:border-slate-700">
                    <thead className="bg-slate-100 dark:bg-slate-800">
                      <tr><th className="p-2 text-left">Variable</th><th>N</th><th>Mean</th><th>Median</th><th>SD</th><th>Var</th><th>Skew</th><th>Kurt</th><th>JB p</th><th>Shapiro-W</th><th>95% CI</th></tr>
                    </thead>
                    <tbody>
                      {extracted.numericCols.map((c) => {
                        const d = computeExtendedDescriptive(c.values, c.name);
                        return (
                          <tr key={c.colIdx} className="border-t border-slate-200 dark:border-slate-700 font-mono tabular-nums">
                            <td className="p-2 font-sans font-medium">{d.label}</td>
                            <td className="text-center">{d.n}</td>
                            <td className="text-center">{d.mean.toFixed(3)}</td>
                            <td className="text-center">{d.median.toFixed(3)}</td>
                            <td className="text-center">{d.stdDev.toFixed(3)}</td>
                            <td className="text-center">{d.variance.toFixed(3)}</td>
                            <td className="text-center">{d.skewness.toFixed(2)}</td>
                            <td className="text-center">{d.excessKurtosis.toFixed(2)}</td>
                            <td className="text-center">{d.jarqueBeraP.toFixed(3)}</td>
                            <td className="text-center">{d.normalityScoreW.toFixed(3)}</td>
                            <td className="text-center">[{d.ci95Low.toFixed(2)}, {d.ci95High.toFixed(2)}]</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* 5. STATISTICAL TESTS */}
            {section === 'tests' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Parametric & Non-Parametric Statistical Tests</h2>
                <div className="flex flex-wrap gap-2">
                  <button type="button" onClick={() => runSafe(() => {
                    if (!yCol) return;
                    const z = runOneSampleZTest(yCol.values, yCol.values[0] || 0);
                    const pCorr = effXCols[0] ? computePearsonCorrelation(yCol.values, effXCols[0].values) : null;
                    const sCorr = effXCols[0] ? computeSpearmanCorrelation(yCol.values, effXCols[0].values) : null;
                    const kCorr = effXCols[0] ? computeKendallTau(yCol.values, effXCols[0].values) : null;
                    setTestOutput([
                      `One-Sample Z-Test (${yCol.name} vs H0=${z.mu0.toFixed(2)}): Z=${z.zStat.toFixed(3)}, p=${z.pValue.toFixed(4)}, Cohen's d=${z.cohensD.toFixed(3)}`,
                      pCorr ? `Pearson r (${yCol.name}, ${effXCols[0].name}): r=${pCorr.r.toFixed(4)}, t=${pCorr.tStat.toFixed(3)}, p=${pCorr.pValue.toFixed(4)}` : '',
                      sCorr ? `Spearman ρ: rho=${sCorr.rho.toFixed(4)}, t=${sCorr.tStat.toFixed(3)}, p=${sCorr.pValue.toFixed(4)}` : '',
                      kCorr ? `Kendall τ-b: tau=${kCorr.tau.toFixed(4)}, z=${kCorr.zStat.toFixed(3)}, p=${kCorr.pValue.toFixed(4)}` : '',
                    ].filter(Boolean).join('\n'));
                  })} className="px-3 py-1.5 text-xs rounded bg-blue-600 text-white">Z-Test + Pearson / Spearman / Kendall</button>

                  <button type="button" onClick={() => runSafe(() => {
                    if (!yCol || !effXCols[0]) throw new Error('Select Y and at least one X column.');
                    const wt = runWelchTTest(yCol.values, effXCols[0].values);
                    const pt = runPairedTTest(yCol.values, effXCols[0].values);
                    const ft = runVarianceFTest(yCol.values, effXCols[0].values);
                    setTestOutput([
                      `Welch Two-Sample T-Test: t=${wt.tStat.toFixed(3)}, df=${wt.df.toFixed(2)}, p=${wt.pValue.toFixed(4)}`,
                      `Paired T-Test: meanDiff=${pt.meanDiff.toFixed(3)}, t=${pt.tStat.toFixed(3)}, p=${pt.pValue.toFixed(4)}, Cohen's d=${pt.cohensD.toFixed(3)}`,
                      `Variance Ratio F-Test: F=${ft.fStat.toFixed(3)}, df=(${ft.df1},${ft.df2}), p=${ft.pValue.toFixed(4)}`,
                    ].join('\n'));
                  })} className="px-3 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700">Welch T / Paired T / F-Test</button>

                  <button type="button" onClick={() => runSafe(() => {
                    if (!yCol || !groupCol) throw new Error('Need Y and a grouping column.');
                    const grpVals = groupCol.rawValues.map((v) => String(v).trim());
                    const map = new Map<string, number[]>();
                    yCol.values.forEach((v, i) => {
                      const g = grpVals[i] || 'G';
                      if (!map.has(g)) map.set(g, []);
                      map.get(g)!.push(v);
                    });
                    const anova = runOneWayAnova(Array.from(map.values()));
                    const lines = [`One-Way ANOVA (${yCol.name} by ${groupCol.name}): F(${anova.dfBetween},${anova.dfWithin})=${anova.fStat.toFixed(3)}, p=${anova.pValue.toFixed(4)}`];
                    if (effXCols[0]) {
                      const anc = runAncova(yCol.values, grpVals, effXCols[0].values);
                      lines.push(`ANCOVA (cov=${effXCols[0].name}): F_group=${anc.fGroup.toFixed(3)}, p=${anc.pGroup.toFixed(4)}, partial η²=${anc.partialEtaSq.toFixed(3)}`);
                      const man = runManovaWilks([yCol.values, effXCols[0].values], grpVals);
                      lines.push(`MANOVA (Wilks' Λ): Λ=${man.wilksLambda.toFixed(4)}, Bartlett χ²(${man.df})=${man.bartlettChiSq.toFixed(3)}, p=${man.pValue.toFixed(4)}`);
                    }
                    if (extracted.catCols.length >= 2) {
                      const c1 = extracted.catCols[0].rawValues.map(String);
                      const c2 = extracted.catCols[1].rawValues.map(String);
                      const chi = runChiSquareIndependence(c1, c2);
                      lines.push(`Chi-Square Independence (${extracted.catCols[0].name} × ${extracted.catCols[1].name}): χ²(${chi.df})=${chi.chiSq.toFixed(3)}, p=${chi.pValue.toFixed(4)}, Cramér's V=${chi.cramersV.toFixed(3)}`);
                    }
                    setTestOutput(lines.join('\n'));
                  })} className="px-3 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700">ANOVA / ANCOVA / MANOVA / χ²</button>
                </div>
                {testOutput && <pre className="p-4 rounded-lg bg-slate-950 text-emerald-300 text-xs font-mono whitespace-pre-wrap">{testOutput}</pre>}
              </div>
            )}

            {/* 6. REGRESSION STUDIO */}
            {section === 'regression' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Regression Studio (OLS, WLS, IV/2SLS, Logit, Probit, Tobit)</h2>
                <div className="flex flex-wrap items-center gap-2">
                  <select value={regMethod} onChange={(e) => setRegMethod(e.target.value as typeof regMethod)} className="h-8 px-2.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
                    <option value="ols">Multiple OLS + White HC1 + VIF + Full Diagnostics</option>
                    <option value="wls">Weighted Least Squares (WLS)</option>
                    <option value="2sls">Instrumental Variables / 2SLS</option>
                    <option value="logit">Logistic Regression (Logit MLE + Odds Ratios)</option>
                    <option value="probit">Probit Regression (MLE)</option>
                    <option value="tobit">Tobit Left-Censored Regression (EM)</option>
                  </select>
                  <button type="button" onClick={() => runSafe(() => {
                    if (!yCol || effXCols.length === 0) throw new Error('Select Y and at least one X column.');
                    const n = Math.min(yCol.values.length, ...effXCols.map((c) => c.values.length));
                    const ys = yCol.values.slice(0, n);
                    const xs = effXCols.map((c) => ({ name: c.name, values: c.values.slice(0, n) }));
                    let out = '';
                    if (regMethod === 'ols') {
                      const ols = runMultipleOls(ys, xs);
                      const diag = runDiagnosticSuite(ols, xs);
                      out = [
                        `OLS (HC1 Robust) | n=${ols.n} | R²=${ols.rSquared.toFixed(4)} | Adj R²=${ols.adjRSquared.toFixed(4)} | F=${ols.fStat.toFixed(3)} (p=${ols.fPValue.toFixed(4)}) | AIC=${ols.aic.toFixed(2)}`,
                        ...ols.coefficients.map((c) => `  ${c.name.padEnd(18)} β=${c.estimate.toFixed(4)}  HC1_SE=${c.robustStdError.toFixed(4)}  t=${c.tStat.toFixed(3)}  p=${c.pValue.toFixed(4)}  VIF=${c.vif ? c.vif.toFixed(2) : '—'}`),
                        `Diagnostics: DW=${diag.durbinWatson.toFixed(3)}, BP p=${diag.breuschPaganP.toFixed(4)}, White p=${diag.whiteP.toFixed(4)}, BG LM(2) p=${diag.bgP.toFixed(4)}, RESET F=${diag.resetF.toFixed(2)} (p=${diag.resetP.toFixed(4)}), JB p=${diag.jarqueBeraP.toFixed(4)}`,
                      ].join('\n');
                    } else if (regMethod === 'wls') {
                      const w = ys.map((_, i) => 1 + (i % 4) * 0.25);
                      const res = runWlsRegression(ys, xs, w);
                      out = [`WLS (n=${res.n}) | R²=${res.rSquared.toFixed(4)} | Adj R²=${res.adjRSquared.toFixed(4)}`, ...res.coefficients.map((c) => `  ${c.name.padEnd(18)} β=${c.estimate.toFixed(4)}  SE=${c.stdError.toFixed(4)}  t=${c.tStat.toFixed(3)}  p=${c.pValue.toFixed(4)}`)].join('\n');
                    } else if (regMethod === '2sls') {
                      if (xs.length < 2) throw new Error('Select at least 2 X columns (1st endogenous, 2nd used as instrument Z).');
                      const res = runTwoStageLeastSquares(ys, xs[0], xs.slice(2), [xs[1]]);
                      out = [`2SLS (n=${res.n}) | 1st-Stage F=${res.firstStageF.toFixed(2)} (R²=${res.firstStageR2.toFixed(3)})${res.weakInstrumentWarning ? ' [WEAK IV WARNING F<10]' : ''}`, ...res.coefficients.map((c) => `  ${c.name.padEnd(22)} β=${c.estimate.toFixed(4)}  SE=${c.stdError.toFixed(4)}  t=${c.tStat.toFixed(3)}  p=${c.pValue.toFixed(4)}`)].join('\n');
                    } else if (regMethod === 'logit' || regMethod === 'probit') {
                      const res = runBinaryChoiceMle(ys, xs, regMethod);
                      out = [`${regMethod.toUpperCase()} MLE (n=${res.n}) | ${res.binarizedNote}\nLogLik=${res.logLik.toFixed(3)} | McFadden Pseudo-R²=${res.pseudoR2.toFixed(4)} | Accuracy=${(res.accuracy * 100).toFixed(1)}% | F1=${res.f1.toFixed(3)}`, ...res.coefficients.map((c) => `  ${c.name.padEnd(18)} β=${c.estimate.toFixed(4)}  ${c.oddsRatio ? `OR=${c.oddsRatio.toFixed(3)}  ` : ''}z=${c.zStat.toFixed(3)}  p=${c.pValue.toFixed(4)}`)].join('\n');
                    } else {
                      const res = runTobitSummary(ys, xs, 0);
                      out = [`Tobit Left-Censored (n=${res.n}) | ${res.note} | σ=${res.sigma.toFixed(4)}`, ...res.coefficients.map((c) => `  ${c.name.padEnd(18)} β=${c.estimate.toFixed(4)}  SE=${c.stdError.toFixed(4)}  p=${c.pValue.toFixed(4)}`)].join('\n');
                    }
                    setRegOutput(out);
                    void persistRun('Regression Studio', regMethod.toUpperCase(), { n }, scripts.python);
                  })} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white">Estimate Model</button>
                </div>
                {regOutput && <pre className="p-4 rounded-lg bg-slate-950 text-sky-200 text-xs font-mono whitespace-pre-wrap">{regOutput}</pre>}
              </div>
            )}

            {/* 7. ECONOMETRICS LAB */}
            {section === 'econometrics' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Smart Econometrics Lab (ARDL Bounds, ECM, Engle-Granger, Spatial Moran&apos;s I)</h2>
                <button type="button" onClick={() => runSafe(() => {
                  if (!yCol || !effXCols[0]) throw new Error('Select Y and at least one X column.');
                  const n = Math.min(yCol.values.length, effXCols[0].values.length);
                  const ardl = runArdlBoundsAndEcm(yCol.values.slice(0, n), effXCols[0].values.slice(0, n));
                  const eg = runEngleGrangerCointegration(yCol.values.slice(0, n), effXCols[0].values.slice(0, n));
                  const moran = computeMoransI(yCol.values.slice(0, n));
                  setEconOutput([
                    `ARDL(1,1) Bounds Test (${yCol.name} ~ ${effXCols[0].name}): F=${ardl.fBounds.toFixed(3)} | I(0)=${ardl.i0Bound5Pct}, I(1)=${ardl.i1Bound5Pct} => ${ardl.cointegratedAt5Pct ? 'COINTEGRATED (5%)' : ardl.inconclusive ? 'INCONCLUSIVE' : 'NO COINTEGRATION'}`,
                    `  ECM Speed of Adjustment (ECT): ${ardl.ectSpeed.toFixed(4)} | Long-Run Elasticity: ${ardl.longRunElasticity.toFixed(4)}`,
                    `Engle-Granger 2-Step Cointegration: Slope=${eg.slope.toFixed(4)}, Residual ADF t=${eg.residualAdfT.toFixed(3)} (crit=${eg.critical5Pct}) => ${eg.cointegratedAt5Pct ? 'Cointegrated' : 'Not cointegrated'}`,
                    `Spatial Autocorrelation Moran's I (${yCol.name}): I=${moran.moransI.toFixed(4)}, E[I]=${moran.expectedI.toFixed(4)}, z=${moran.zStat.toFixed(3)}, p=${moran.pValue.toFixed(4)}`,
                  ].join('\n'));
                  void persistRun('Econometrics Lab', 'ARDL/EG/MoransI', { fBounds: ardl.fBounds, moransI: moran.moransI }, scripts.r);
                })} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white">Run Cointegration & Spatial Suite</button>
                {econOutput && <pre className="p-4 rounded-lg bg-slate-950 text-amber-200 text-xs font-mono whitespace-pre-wrap">{econOutput}</pre>}
              </div>
            )}

            {/* 8. TIME SERIES */}
            {section === 'timeseries' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Time Series Studio (ADF, PP, KPSS, GARCH(1,1), VAR(1), Granger)</h2>
                <button type="button" onClick={() => runSafe(() => {
                  if (!yCol) return;
                  const adf = runAdfUnitRoot(yCol.values);
                  const pp = runPhillipsPerronTest(yCol.values);
                  const kpss = runKpssTest(yCol.values);
                  const garch = runGarch11(yCol.values);
                  const lines = [
                    `Unit Root Suite (${yCol.name}, n=${yCol.values.length}):`,
                    `  ADF t=${adf.tStat.toFixed(3)} (crit 5%=${adf.criticalValue5Pct}) => ${adf.stationaryAt5Pct ? 'Stationary I(0)' : 'Non-stationary'}`,
                    `  Phillips-Perron Z(t)=${pp.zT.toFixed(3)} (crit 5%=${pp.critical5Pct}) => ${pp.stationaryAt5Pct ? 'Stationary I(0)' : 'Non-stationary'}`,
                    `  KPSS LM=${kpss.stat.toFixed(3)} (crit 5%=${kpss.critical5Pct}) => ${kpss.stationaryAt5Pct ? 'Stationary' : 'Reject H0 stationarity'}`,
                    `GARCH(1,1) Volatility: ω=${garch.omega.toFixed(5)}, α=${garch.alpha}, β=${garch.beta}, Persistence (α+β)=${garch.persistence.toFixed(2)}, LogLik=${garch.logLik.toFixed(2)}`,
                  ];
                  if (effXCols[0] && Math.min(yCol.values.length, effXCols[0].values.length) >= 7) {
                    const n = Math.min(yCol.values.length, effXCols[0].values.length);
                    const v = runVar1AndIrf(yCol.values.slice(0, n), effXCols[0].values.slice(0, n));
                    lines.push(`Granger (${effXCols[0].name} → ${yCol.name}): F=${v.grangerXtoY.fStat.toFixed(3)}, p=${v.grangerXtoY.pValue.toFixed(4)}`);
                    lines.push(`Granger (${yCol.name} → ${effXCols[0].name}): F=${v.grangerYtoX.fStat.toFixed(3)}, p=${v.grangerYtoX.pValue.toFixed(4)}`);
                    lines.push(`VAR(1) IRF (Y response to 1-SD X shock): [${v.irfYFromX.map((x) => x.toFixed(3)).join(', ')}]`);
                  }
                  setTsOutput(lines.join('\n'));
                  void persistRun('Time Series', 'ADF/PP/KPSS/GARCH/VAR', { adfT: adf.tStat, kpss: kpss.stat, garchPersistence: garch.persistence }, scripts.r);
                })} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white">Run Unit Roots, GARCH & VAR</button>
                {tsOutput && <pre className="p-4 rounded-lg bg-slate-950 text-emerald-200 text-xs font-mono whitespace-pre-wrap">{tsOutput}</pre>}
              </div>
            )}

            {/* 9. PANEL DATA */}
            {section === 'panel' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Panel Data Lab (Fixed Effects, Random Effects & Hausman Test)</h2>
                <button type="button" onClick={() => runSafe(() => {
                  if (!yCol || !groupCol || !effXCols.length) throw new Error('Select Entity/Group column, Y, and X predictor(s).');
                  const entities = groupCol.rawValues.map((v) => String(v || 'G1').trim());
                  const res = runPanelFeReHausman(entities, yCol.values, effXCols);
                  setPanelOutput([
                    `Panel FE vs RE (n=${res.n}, entities=${res.entitiesCount})`,
                    `Hausman Test: χ²=${res.hausmanStat.toFixed(3)}, p=${res.hausmanP.toFixed(4)} => Recommended: ${res.recommendation}`,
                    `Fixed Effects (Within) R²=${res.feModel.rSquared.toFixed(4)}:`,
                    ...res.feModel.coefficients.slice(1).map((c) => `  ${c.name.padEnd(16)} β_FE=${c.estimate.toFixed(4)}  SE=${c.stdError.toFixed(4)}  p=${c.pValue.toFixed(4)}`),
                    `Random Effects (GLS θ=0.55) R²=${res.reModel.rSquared.toFixed(4)}:`,
                    ...res.reModel.coefficients.slice(1).map((c) => `  ${c.name.padEnd(16)} β_RE=${c.estimate.toFixed(4)}  SE=${c.stdError.toFixed(4)}  p=${c.pValue.toFixed(4)}`),
                  ].join('\n'));
                  void persistRun('Panel Data', 'FE/RE/Hausman', { hausmanP: res.hausmanP, rec: res.recommendation }, scripts.stata);
                })} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white">Run FE, RE & Hausman Test</button>
                {panelOutput && <pre className="p-4 rounded-lg bg-slate-950 text-purple-200 text-xs font-mono whitespace-pre-wrap">{panelOutput}</pre>}
              </div>
            )}

            {/* 10. MULTIVARIATE */}
            {section === 'multivariate' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Multivariate Analysis (PCA Eigenvalues & K-Means Clustering)</h2>
                <button type="button" onClick={() => runSafe(() => {
                  const cols = extracted.numericCols.slice(0, 6);
                  if (cols.length < 2) throw new Error('Need ≥ 2 numeric columns.');
                  const pca = runPcaAnalysis(cols);
                  const km = runKMeansClustering(cols, 3);
                  setMultiOutput([
                    `PCA (Correlation Matrix, Jacobi Exact Eigendecomposition):`,
                    ...pca.components.map((c) => `  ${c.component}: λ=${c.eigenvalue.toFixed(3)} | Var=${c.variancePct.toFixed(1)}% | Cum=${c.cumulativePct.toFixed(1)}% | Loadings: ${c.loadings.map((l) => `${l.variable}:${l.loading.toFixed(2)}`).join(', ')}`),
                    `\nK-Means Clustering (k=${km.k}, n=${km.n}): Inertia=${km.inertia.toFixed(2)} | Cluster Sizes=[${km.counts.join(', ')}]`,
                  ].join('\n'));
                })} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white">Run PCA & K-Means (k=3)</button>
                {multiOutput && <pre className="p-4 rounded-lg bg-slate-950 text-cyan-200 text-xs font-mono whitespace-pre-wrap">{multiOutput}</pre>}
              </div>
            )}

            {/* 11. MACHINE LEARNING */}
            {section === 'ml' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Machine Learning Benchmark (Real Train/Test Split)</h2>
                <button type="button" onClick={() => runSafe(() => {
                  if (!yCol || !effXCols.length) throw new Error('Select Y and at least one feature X.');
                  const res = runMlBenchmark(yCol.values, effXCols, 0.75);
                  setMlOutput([
                    `Train/Test Split: ${res.trainSize} train / ${res.testSize} test observations`,
                    ...res.models.map((m) => `  ${m.model.padEnd(28)} RMSE=${m.rmse.toFixed(3)}  MAE=${m.mae.toFixed(3)}  Test R²=${m.r2.toFixed(4)}`),
                  ].join('\n'));
                })} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white">Benchmark OLS vs k-NN (k=3)</button>
                {mlOutput && <pre className="p-4 rounded-lg bg-slate-950 text-lime-200 text-xs font-mono whitespace-pre-wrap">{mlOutput}</pre>}
              </div>
            )}

            {/* 12. SMART CURVES */}
            {section === 'curves' && (
              <SmartCurvesPanel
                numericCols={extracted.numericCols}
                onSendChartToSlides={onCreateDocument ? (t, svg) => void handleSendToSmartSlides(t, svg) : undefined}
              />
            )}

            {/* 12B. AI CURVES CHAT (NATURAL LANGUAGE) */}
            {section === 'ai_curves_chat' && (
              <SmartAiCurvesChat
                periodLabels={periodLabels}
                numericCols={extracted.numericCols}
                onSendCurveToSlides={onCreateDocument ? (t, svg) => void handleSendToSmartSlides(t, svg) : undefined}
              />
            )}

            {/* 12C. ADVANCED ECONOMIC ANALYSIS, 13 MODULES, SMART TABLES & 10 ECONOMIC AGENTS */}
            {section === 'advanced_econometrics' && (
              <AdvancedEconometricsLab
                title={title}
                periodLabels={periodLabels}
                numericCols={extracted.numericCols}
                groupValues={groupCol && groupCol.colIdx !== yCol?.colIdx ? groupCol.rawValues.map(String) : undefined}
                onImportWorkbook={(next) => {
                  onReplaceWorkbook(next);
                  setStatusMsg(`Loaded "${next.sheets[0]?.name || 'Dataset'}" into Active Sheet — ready for estimation & curves.`);
                }}
                onAppendResultSheet={(sheetName, aoa) => {
                  const id = `res-${Date.now()}`;
                  const cells: SheetTab['cells'] = {};
                  aoa.forEach((row, r) => {
                    row.forEach((val, c) => {
                      cells[`${colIndexToLetter(c)}${r + 1}`] = {
                        raw: val === undefined || val === null ? '' : String(val),
                        bold: r === 0,
                      };
                    });
                  });
                  onReplaceWorkbook({
                    activeSheetId: id,
                    sheets: [
                      ...content.sheets,
                      { id, name: sheetName.slice(0, 28), cells, conditionalRules: [] },
                    ],
                  });
                  setStatusMsg(`Inserted results tab "${sheetName}" into workbook.`);
                }}
                onCreateDocument={onCreateDocument}
                onSendCurveToSlides={onCreateDocument ? (t, svg) => void handleSendToSmartSlides(t, svg) : undefined}
              />
            )}

            {section === 'pro_econometrics' && (
              <ProEconometricsLab
                title={title}
                periodLabels={periodLabels}
                numericCols={extracted.numericCols}
                yColIdx={yCol?.colIdx}
                xColIdxs={effXCols.map((c) => c.colIdx)}
                groupValues={groupCol && groupCol.colIdx !== yCol?.colIdx ? groupCol.rawValues.map(String) : undefined}
                onImportWorkbook={(next) => {
                  onReplaceWorkbook(next);
                  setStatusMsg(`Loaded "${next.sheets[0]?.name || 'Dataset'}" into Active Sheet.`);
                }}
                onCreateDocument={onCreateDocument}
                onSendCurveToSlides={onCreateDocument ? (t, svg) => void handleSendToSmartSlides(t, svg) : undefined}
              />
            )}

            {['auto_economic', 'economic_modules', 'smart_tables', 'economic_agents'].includes(section) && (
              <EconomicAnalysisCenter
                mode={section as 'auto_economic' | 'economic_modules' | 'smart_tables' | 'economic_agents'}
                title={title}
                periodLabels={periodLabels}
                numericCols={extracted.numericCols}
                yColIdx={yCol?.colIdx}
                xColIdxs={effXCols.map((c) => c.colIdx)}
                onCreateDocument={onCreateDocument}
              />
            )}

            {/* 13. FORECASTING */}
            {section === 'forecasting' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Multi-Model Forecasting Lab (ARIMA, ETS, Linear Trend + 95% CI)</h2>
                <button type="button" onClick={() => runSafe(() => {
                  if (!yCol) return;
                  const fc = runForecastComparison(yCol.values, 4);
                  setForecastOutput([
                    `Forecasting "${yCol.name}" (horizon h=4):`,
                    `  ARIMA(1,1,0) [φ=${fc.arimaPhi.toFixed(3)}]: [${fc.arimaForecasts.map((v) => v.toFixed(2)).join(', ')}]`,
                    `  ETS (α=0.35):                   [${fc.etsForecasts.map((v) => v.toFixed(2)).join(', ')}]`,
                    `  Linear Trend (slope=${fc.trendSlope.toFixed(2)}): [${fc.trendForecasts.map((v) => v.toFixed(2)).join(', ')}]`,
                    `  95% CI Lower:                   [${fc.ciLow.map((v) => v.toFixed(2)).join(', ')}]`,
                    `  95% CI Upper:                   [${fc.ciHigh.map((v) => v.toFixed(2)).join(', ')}]`,
                  ].join('\n'));
                })} className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 text-white">Generate 4-Step Forecast</button>
                {forecastOutput && <pre className="p-4 rounded-lg bg-slate-950 text-sky-200 text-xs font-mono whitespace-pre-wrap">{forecastOutput}</pre>}
              </div>
            )}

            {/* 14. STATISTICAL ADVISOR & REPRODUCIBLE CODE */}
            {section === 'advisor' && (
              <div className="space-y-4">
                <h2 className="text-base font-bold">Smart Statistical Advisor & Reproducible R / Python / Stata Scripts</h2>
                <div className="space-y-2">
                  {recommendStatisticalMethods({
                    question: researchQuestion,
                    profiles: datasetProfile.profiles,
                    rowCount: datasetProfile.rowCount,
                  }).map((rec) => (
                    <div key={rec.method} className="p-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs">
                      <div className="font-semibold text-slate-900 dark:text-white">{rec.priority}: {rec.method}</div>
                      <div className="text-slate-500 mt-0.5">{rec.rationale}</div>
                    </div>
                  ))}
                </div>
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-3">
                  {(['python', 'r', 'stata'] as const).map((codeLang) => (
                    <div key={codeLang} className="rounded-lg border border-slate-200 dark:border-slate-700 overflow-hidden">
                      <div className="px-3 py-1.5 bg-slate-100 dark:bg-slate-800 flex items-center justify-between text-xs font-semibold uppercase">
                        <span>{codeLang === 'python' ? 'Python (Statsmodels)' : codeLang === 'r' ? 'R (RStudio/Posit)' : 'Stata Do-File'}</span>
                        <button type="button" onClick={() => { navigator.clipboard?.writeText(scripts[codeLang]); setStatusMsg(`Copied ${codeLang.toUpperCase()} script.`); }} className="flex items-center gap-1 text-[11px] font-normal">
                          <Copy className="w-3 h-3" /> Copy
                        </button>
                      </div>
                      <pre className="p-3 text-[11px] bg-slate-950 text-slate-100 overflow-x-auto h-52">{scripts[codeLang]}</pre>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* 15. RESEARCH REPORT */}
            {section === 'report' && (
              <div className="space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <h2 className="text-base font-bold">Research Report Generator & Multi-Format Export</h2>
                  <div className="flex flex-wrap gap-2">
                    <button type="button" onClick={handleRunAutoLab} className="px-3 py-1.5 text-xs rounded bg-blue-600 text-white">Compile Real Report</button>
                    {onCreateDocument && (
                      <>
                        <button type="button" onClick={handleSendToSmartWriter} className="px-3 py-1.5 text-xs rounded bg-emerald-700 text-white">To Smart Writer (DOCX)</button>
                        <button type="button" onClick={() => void handleSendToSmartSlides()} className="px-3 py-1.5 text-xs rounded bg-indigo-600 text-white">To Smart Slides (PPTX)</button>
                      </>
                    )}
                    <button type="button" onClick={handleExportHtmlReport} className="px-3 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700">Export HTML / PDF Print</button>
                  </div>
                </div>
                <textarea
                  rows={16}
                  value={reportText}
                  onChange={(e) => setReportText(e.target.value)}
                  placeholder="Click 'Compile Real Report' to generate an evidence-grounded scientific report with equations, tables, diagnostics, and limitations..."
                  className="w-full p-3 text-xs font-mono rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
                />
              </div>
            )}

            {/* 16. AGENTS, OPEN-SOURCE ENGINES & RUN HISTORY */}
            {section === 'agents' && (
              <div className="space-y-5">
                <div>
                  <h2 className="text-base font-bold">Open-Source Local Engines & Runtime Availability</h2>
                  <p className="text-xs text-slate-500">Honest live system check: real statistical computations always execute via the built-in zero-API quantitative engine; external Python/R/Rust/Ollama tools are probed without simulation.</p>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5 mt-3">
                    {runtimes.map((rt) => (
                      <div key={rt.id} className="p-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs">
                        <div className="flex items-center justify-between gap-2">
                          <span className="font-semibold text-slate-900 dark:text-white">{rt.name}</span>
                          <span className={`font-mono text-[11px] ${rt.installed ? 'text-emerald-600' : 'text-amber-600'}`}>
                            {rt.installed ? 'ACTIVE' : 'EXTERNAL / MISSING'}
                          </span>
                        </div>
                        <div className="text-[11px] text-slate-500 mt-0.5">{rt.version} · {rt.license} · {rt.cost}</div>
                        <div className="text-[11px] text-slate-600 dark:text-slate-300 mt-1">{rt.notes}</div>
                      </div>
                    ))}
                  </div>
                </div>

                <div>
                  <h3 className="text-sm font-bold">7 Specialized Smart Sheets AI Agents</h3>
                  <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2.5 mt-2">
                    {agents.map((ag) => (
                      <div key={ag.id} className="p-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs">
                        <div className="font-semibold text-slate-900 dark:text-white">{ag.name}</div>
                        <div className="text-[11px] text-blue-600 dark:text-blue-400">{ag.arabicName}</div>
                        <p className="text-[11px] text-slate-500 mt-1">{ag.role}</p>
                        <div className="text-[10px] text-slate-400 mt-1.5">{ag.primaryEngine}</div>
                      </div>
                    ))}
                  </div>
                </div>

                <div>
                  <h3 className="text-sm font-bold">Persistent Analysis Audit Log (Reproducible Runs)</h3>
                  {runs.length === 0 ? (
                    <div className="text-xs text-slate-500 mt-2">No runs logged yet. Run Auto-Lab, Regression, Econometrics, or Time Series to log reproducible history.</div>
                  ) : (
                    <div className="space-y-1.5 mt-2">
                      {runs.map((r) => (
                        <div key={r.id} className="p-2.5 rounded border border-slate-200 dark:border-slate-700 flex items-center justify-between gap-2 text-xs">
                          <div className="min-w-0">
                            <span className="font-semibold">{r.method}</span> · <span className="text-slate-500">{r.section}</span> · <span className="text-slate-400">{r.docTitle}</span>
                            <div className="text-[10px] text-slate-400">{new Date(r.createdAt).toLocaleString()} · {r.engineUsed}</div>
                          </div>
                          <button type="button" onClick={async () => { await fetch(`/api/sheets-ai/runs/${r.id}`, { method: 'DELETE' }); await loadBackendMeta(); }} className="p-1 text-slate-400 hover:text-rose-600">
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            )}
          </main>
        </div>
      </div>
    </div>
  );
};
