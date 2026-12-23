import React, { useEffect, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Play,
  Sparkles,
  Table2,
  LineChart,
  Layers,
  Copy,
  Download,
  FileText,
  Presentation,
  Bot,
  CheckCircle2,
  AlertTriangle,
  Send,
} from 'lucide-react';
import {
  MODEL_CATALOG,
  estimateEconometricModel,
  parseEconometricAgentCommand,
  runAutoEconometricPipeline,
  runSmartModelSelectionAgent,
  type AutoEconometricResult,
  type EconometricFamily,
  type EconometricLang,
  type EconometricModelResult,
  type EconometricVarCol,
} from '../../engines/proEconometricsEngine';
import { EconometricModelCharts } from './EconometricModelCharts';
import { EconometricDataUploadPrompt } from './EconometricDataUploadPrompt';
import type { DocModuleType, DocumentContent, DocxContent, PptxContent, XlsxContent } from '../../types/office';

interface ProEconometricsLabProps {
  title: string;
  periodLabels: string[];
  numericCols: EconometricVarCol[];
  yColIdx?: number;
  xColIdxs?: number[];
  groupValues?: string[];
  onImportWorkbook?: (next: XlsxContent) => void;
  onCreateDocument?: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
  onSendCurveToSlides?: (title: string, svgMarkup: string) => void;
}

type LabTab = 'auto' | 'estimate' | 'results' | 'charts' | 'compare';

const FAMILY_META: Array<{ id: EconometricFamily; label: string; arabic: string }> = [
  { id: 'ols', label: 'A. OLS Family', arabic: 'انحدار OLS' },
  { id: 'advanced', label: 'B. Advanced (GLS/IV/ML)', arabic: 'متقدم' },
  { id: 'timeseries', label: 'C. Time Series', arabic: 'سلاسل زمنية' },
  { id: 'ardl', label: 'D. ARDL / ECM', arabic: 'ARDL / ECM' },
  { id: 'panel', label: 'E. Panel Data', arabic: 'بيانات البانل' },
  { id: 'systems', label: 'F. VAR / VECM', arabic: 'أنظمة VAR' },
  { id: 'volatility', label: 'G. GARCH Volatility', arabic: 'التقلبات' },
  { id: 'specialized', label: 'H. Discrete / Causal / Spatial', arabic: 'نماذج متخصصة' },
];

interface ProAgentMeta {
  id: string;
  name: string;
  arabicName: string;
  role: string;
  capabilities: string[];
  primaryEngine: string;
}

export const ProEconometricsLab: React.FC<ProEconometricsLabProps> = ({
  title,
  periodLabels,
  numericCols,
  yColIdx,
  xColIdxs,
  groupValues,
  onImportWorkbook,
  onCreateDocument,
  onSendCurveToSlides,
}) => {
  const [tab, setTab] = useState<LabTab>('estimate');
  const [lang, setLang] = useState<EconometricLang>('en');
  const [tableStyle, setTableStyle] = useState<'research' | 'apa'>('research');
  const [decimals, setDecimals] = useState(4);
  const [family, setFamily] = useState<EconometricFamily>('ols');
  const [modelId, setModelId] = useState('ols_multiple');
  const [scriptLang, setScriptLang] = useState<'r' | 'python' | 'stata'>('r');

  // Configurable specification options (EViews/Stata style)
  const [p, setP] = useState(1);
  const [d, setD] = useState(1);
  const [q, setQ] = useState(0);
  const [sP, setSP] = useState(1);
  const [sD, setSD] = useState(0);
  const [sQ, setSQ] = useState(0);
  const [seasonS, setSeasonS] = useState(4);
  const [autoOrder, setAutoOrder] = useState(true);
  const [icCrit, setIcCrit] = useState<'AIC' | 'BIC' | 'HQIC'>('AIC');
  const [horizon, setHorizon] = useState(5);
  const [polyDegree, setPolyDegree] = useState(2);
  const [tau, setTau] = useState(0.5);
  const [lambda, setLambda] = useState(1.0);
  const [nlCmd, setNlCmd] = useState('Estimate ARIMA for inflation, plot Actual vs Forecast with 95% CI, and interpret the results');
  const [showUploadPrompt, setShowUploadPrompt] = useState(false);

  // Results & Session Comparison History
  const [activeResult, setActiveResult] = useState<EconometricModelResult | null>(null);
  const [history, setHistory] = useState<EconometricModelResult[]>([]);
  const [autoPipeline, setAutoPipeline] = useState<AutoEconometricResult | null>(null);
  const [proAgents, setProAgents] = useState<ProAgentMeta[]>([]);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    fetch('/api/sheets-ai/pro-econometrics-agents')
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (data?.agents) setProAgents(data.agents);
      })
      .catch(() => {
        // silent
      });
  }, []);

  const yCol = numericCols.find((c) => c.colIdx === yColIdx) || numericCols[0];
  const xCols = numericCols.filter((c) => (xColIdxs || []).includes(c.colIdx) && c.colIdx !== yCol?.colIdx);
  const effXCols = xCols.length ? xCols : numericCols.filter((c) => c.colIdx !== yCol?.colIdx).slice(0, 2);
  const familyModels = MODEL_CATALOG.filter((m) => m.family === family);

  const persistRun = (res: EconometricModelResult) => {
    void fetch('/api/sheets-ai/runs', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        docTitle: title,
        section: 'Pro Econometrics Lab',
        method: res.modelName,
        engineUsed: res.engineBadge,
        researchQuestion: res.equationText,
        paramsJson: { modelId: res.modelId, y: res.dependentVar, n: res.nObs },
        resultsJson: res.comp,
        reproducibleScript: res.scripts.r,
      }),
    }).catch(() => {
      // silent
    });
  };

  const runEstimate = (targetModelId = modelId, customHorizon = horizon, customAuto = autoOrder) => {
    setErrorMsg(null);
    setStatusMsg(null);
    if (!yCol || yCol.values.length < 4) {
      setShowUploadPrompt(true);
      setErrorMsg('Data required: please upload an Excel / CSV / TSV dataset (or load the illustrative sample) below.');
      return;
    }
    setShowUploadPrompt(false);
    try {
      const res = estimateEconometricModel({
        modelId: targetModelId,
        yCol,
        xCols: effXCols,
        periodLabels,
        options: {
          p, d, q, P: sP, D: sD, Q: sQ, s: seasonS,
          autoOrder: customAuto, icCriterion: icCrit, horizon: customHorizon,
          polyDegree, quantileTau: tau, penaltyLambda: lambda, lang,
          groupValues, tableStyle,
        },
      });
      setActiveResult(res);
      setHistory((prev) => [res, ...prev.slice(0, 14)]);
      setStatusMsg(`Estimated ${res.modelName} (n=${res.nObs}).`);
      persistRun(res);
      setTab('results');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Estimation failed.');
    }
  };

  const runAutoPipeline = () => {
    setErrorMsg(null);
    if (!yCol || yCol.values.length < 4) {
      setShowUploadPrompt(true);
      setErrorMsg('Data required: upload your Excel / CSV / TSV dataset below to run Auto Econometric Analysis.');
      return;
    }
    setShowUploadPrompt(false);
    try {
      const auto = runAutoEconometricPipeline({
        datasetTitle: title,
        yCol,
        xCols: effXCols,
        periodLabels,
        hasGroupCol: Boolean(groupValues && new Set(groupValues).size >= 2),
        groupValues,
        lang,
      });
      setAutoPipeline(auto);
      if (auto.models[0]) {
        setActiveResult(auto.models[0]);
        setHistory((prev) => [...auto.models, ...prev].slice(0, 16));
      }
      setStatusMsg(`AUTO ECONOMETRIC ANALYSIS completed: ${auto.models.length} models estimated across 13 steps.`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Auto analysis failed.');
    }
  };

  const handleNlAgentCommand = (e: React.FormEvent) => {
    e.preventDefault();
    const parsed = parseEconometricAgentCommand(nlCmd);
    const meta = MODEL_CATALOG.find((m) => m.id === parsed.modelId);
    if (meta) setFamily(meta.family);
    setModelId(parsed.modelId);
    setHorizon(parsed.horizon);
    setAutoOrder(parsed.autoOrder);
    if (!yCol || yCol.values.length < 4) {
      setShowUploadPrompt(true);
      setErrorMsg('Data required: please upload your dataset below before running the Curves Agent.');
      return;
    }
    setShowUploadPrompt(false);
    try {
      const res = estimateEconometricModel({
        modelId: parsed.modelId,
        yCol,
        xCols: effXCols,
        periodLabels,
        options: {
          p, d, q, P: sP, D: sD, Q: sQ, s: seasonS,
          autoOrder: parsed.autoOrder, icCriterion: icCrit, horizon: parsed.horizon, lang, groupValues,
        },
      });
      setActiveResult(res);
      setHistory((prev) => [res, ...prev.slice(0, 14)]);
      setStatusMsg(`Smart Econometric Curves Agent executed ${res.modelName} & built linked diagnostic curves.`);
      persistRun(res);
      setTab('charts');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Command estimation failed.');
    }
  };

  const exportExcelResult = (res: EconometricModelResult) => {
    const wb = XLSX.utils.book_new();
    const coefAoa = [
      [res.modelName],
      [`Equation: ${res.equationText}`],
      [],
      ['Variable', 'Coefficient', 'Std. Error', res.coefficients[0]?.statLabel || 't-Stat', 'p-Value', '95% CI Low', '95% CI High', 'Sig'],
      ...res.coefficients.map((c) => [c.variable, Number(c.estimate.toFixed(decimals)), Number(c.stdError.toFixed(decimals)), Number(c.stat.toFixed(3)), Number(c.pValue.toFixed(4)), Number(c.ciLow.toFixed(decimals)), Number(c.ciHigh.toFixed(decimals)), c.stars]),
      [],
      ['Summary Indicators'],
      ...res.summaryMetrics.map((m) => [m.label, m.value]),
      [],
      ['Diagnostics', 'Statistic', 'p-Value', 'Result'],
      ...res.diagnostics.map((dg) => [dg.test, dg.statistic, dg.pValue, dg.result]),
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(coefAoa), 'Estimation');
    if (history.length > 1) {
      const cmp = [
        ['Model', 'n', 'R2', 'Adj R2', 'AIC', 'BIC', 'HQIC', 'RMSE', 'DW'],
        ...history.map((m) => [m.modelName, m.nObs, m.comp.r2 ?? '', m.comp.adjR2 ?? '', m.comp.aic ?? '', m.comp.bic ?? '', m.comp.hqic ?? '', m.comp.rmse ?? '', m.comp.dw ?? '']),
      ];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cmp), 'Comparison');
    }
    XLSX.writeFile(wb, `${res.modelId}_${title.replace(/\s+/g, '_')}.xlsx`);
  };

  const exportWordResult = async (res: EconometricModelResult) => {
    if (!onCreateDocument) return;
    const rowsHtml = res.coefficients.map((c) =>
      `<tr><td>${c.variable}</td><td>${c.estimate.toFixed(decimals)}${c.stars}</td><td>${c.stdError.toFixed(decimals)}</td><td>${c.stat.toFixed(3)}</td><td>${c.pValue.toFixed(4)}</td><td>[${c.ciLow.toFixed(3)}, ${c.ciHigh.toFixed(3)}]</td></tr>`
    ).join('');
    const html = `<h1>${res.modelName}</h1><p><strong>Dependent Variable:</strong> ${res.dependentVar} · <strong>Method:</strong> ${res.methodLabel} · <strong>n =</strong> ${res.nObs}</p><p><code>${res.equationText}</code></p><table border="1" cellpadding="5" style="border-collapse:collapse;width:100%;font-size:12px;"><thead><tr><th>Variable</th><th>Coef.</th><th>Std. Err.</th><th>${res.coefficients[0]?.statLabel || 't'}</th><th>p-Value</th><th>95% CI</th></tr></thead><tbody>${rowsHtml}</tbody></table><p><em>${res.footnotes.join(' ')}</em></p><h2>Economic Interpretation</h2><p>${res.interpretation}</p>`;
    await onCreateDocument(`${title} — ${res.modelName}`, 'docx', { html } as DocxContent);
    setStatusMsg('Sent formatted academic econometric table to Smart Writer (DOCX).');
  };

  const exportSlidesResult = async (res: EconometricModelResult) => {
    if (!onCreateDocument) return;
    const slides: PptxContent['slides'] = [
      { id: `ec-1-${Date.now()}`, layout: 'title', kicker: 'SmartOffice+ Pro Econometrics Lab', title: res.modelName, subtitle: `${res.dependentVar} · n=${res.nObs} · ${res.methodLabel}`, transition: 'fade', notes: res.equationText },
      {
        id: `ec-2-${Date.now()}`, layout: 'table', title: 'Estimation Results',
        tableData: [
          ['Variable', 'Coef', 'Std Err', res.coefficients[0]?.statLabel || 't', 'p-Value', '95% CI'],
          ...res.coefficients.map((c) => [c.variable, `${c.estimate.toFixed(decimals)}${c.stars}`, c.stdError.toFixed(decimals), c.stat.toFixed(3), c.pValue.toFixed(4), `[${c.ciLow.toFixed(2)}, ${c.ciHigh.toFixed(2)}]`]),
        ],
        transition: 'fade', notes: res.footnotes.join(' '),
      },
      { id: `ec-3-${Date.now()}`, layout: 'bullets', title: 'Interpretation & Diagnostics', bullets: [res.interpretation, ...res.diagnostics.slice(0, 4).map((dg) => `${dg.test}: ${dg.statistic} — ${dg.result}`)], transition: 'fade', notes: 'Generated deterministically.' },
    ];
    await onCreateDocument(`${title} — ${res.modelName} Deck`, 'pptx', { theme: 'smartoffice-signature', presetId: 'smartoffice-signature', aspectRatio: '16:9', slides } as PptxContent);
    setStatusMsg('Sent econometric deck to Smart Slides (PPTX).');
  };

  const exportHtmlPrint = (res: EconometricModelResult) => {
    const dir = lang === 'ar' ? 'rtl' : 'ltr';
    const doc = `<!DOCTYPE html><html dir="${dir}"><head><meta charset="utf-8"><title>${res.modelName}</title><style>body{font-family:Georgia,serif;max-width:920px;margin:32px auto;padding:0 24px;color:#0f172a;}table{width:100%;border-collapse:collapse;margin:12px 0;font-size:12px;}th{border-top:2px solid #0f172a;border-bottom:1px solid #0f172a;padding:6px;text-align:left;}td{padding:5px 6px;border-bottom:1px solid #e2e8f0;}tfoot td{border-top:2px solid #0f172a;border-bottom:none;font-size:11px;font-style:italic;}@media print{button{display:none;}}</style></head><body><button onclick="window.print()">Print / Save PDF</button><h2>${res.modelName}</h2><p>${res.equationText}</p><table><thead><tr><th>Variable</th><th>Coef</th><th>Std. Err.</th><th>${res.coefficients[0]?.statLabel || 't'}</th><th>p-Value</th><th>95% CI</th></tr></thead><tbody>${res.coefficients.map((c) => `<tr><td>${c.variable}</td><td>${c.estimate.toFixed(decimals)}${c.stars}</td><td>${c.stdError.toFixed(decimals)}</td><td>${c.stat.toFixed(3)}</td><td>${c.pValue.toFixed(4)}</td><td>[${c.ciLow.toFixed(3)}, ${c.ciHigh.toFixed(3)}]</td></tr>`).join('')}</tbody><tfoot><tr><td colspan="6">${res.footnotes.join(' ')}</td></tr></tfoot></table><p><strong>Interpretation:</strong> ${res.interpretation}</p></body></html>`;
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([doc], { type: 'text/html;charset=utf-8' }));
    a.download = `${res.modelId}_academic_table.html`;
    a.click();
  };

  const advisor = yCol
    ? runSmartModelSelectionAgent({ yCol, xCols: effXCols, hasGroupCol: Boolean(groupValues && new Set(groupValues).size >= 2), lang })
    : null;

  return (
    <div className="space-y-4">
      {/* Header Bar (EViews / Stata Workbench Style) */}
      <div className="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-slate-200 dark:border-slate-700">
        <div>
          <h2 className="text-base font-bold text-slate-900 dark:text-white tracking-tight">
            Pro Econometrics &amp; Modeling Workbench
          </h2>
          <p className="text-[11px] text-slate-500">
            {MODEL_CATALOG.length} econometric specifications across 8 families (OLS, Advanced, ARIMA/SARIMA, ARDL, Panel, VAR/VECM, GARCH, Discrete/Causal/Spatial) — real deterministic estimation.
          </p>
        </div>
        <div className="flex items-center gap-2 text-xs">
          <select value={lang} onChange={(e) => setLang(e.target.value as EconometricLang)} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900">
            <option value="ar">العربية</option>
            <option value="en">English</option>
            <option value="fr">Français</option>
          </select>
          <button type="button" onClick={runAutoPipeline} className="px-3 py-1.5 rounded bg-emerald-600 text-white hover:bg-emerald-500 font-semibold flex items-center gap-1.5">
            <Sparkles className="w-3.5 h-3.5" /> AUTO ECONOMETRIC ANALYSIS
          </button>
        </div>
      </div>

      {/* Natural-Language Smart Econometric Curves Agent Bar */}
      <form onSubmit={handleNlAgentCommand} className="flex gap-2">
        <input
          value={nlCmd}
          onChange={(e) => setNlCmd(e.target.value)}
          placeholder="Ask Smart Econometric Curves Agent (e.g., Estimate ARIMA for inflation with 95% CI forecast & interpret)..."
          className="flex-1 h-9 px-3 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
        />
        <button type="submit" className="px-3.5 h-9 rounded-lg bg-indigo-600 text-white text-xs font-medium flex items-center gap-1.5 shrink-0 hover:bg-indigo-500">
          <Send className="w-3.5 h-3.5" /> Run Agent
        </button>
      </form>

      {/* Sub-Tabs */}
      <div className="flex flex-wrap gap-1 border-b border-slate-200 dark:border-slate-700 pb-1.5">
        {([
          { id: 'auto', label: 'Data & Auto-Analysis', icon: <Sparkles className="w-3.5 h-3.5" /> },
          { id: 'estimate', label: `Estimation (${MODEL_CATALOG.length} Models)`, icon: <Play className="w-3.5 h-3.5" /> },
          { id: 'results', label: 'Academic Results & Tables', icon: <Table2 className="w-3.5 h-3.5" /> },
          { id: 'charts', label: 'Model Diagnostic Curves', icon: <LineChart className="w-3.5 h-3.5" /> },
          { id: 'compare', label: `Comparison (${history.length}) & Agents`, icon: <Layers className="w-3.5 h-3.5" /> },
        ] as const).map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => setTab(t.id)}
            className={`px-3 py-1.5 rounded-md text-xs flex items-center gap-1.5 transition ${
              tab === t.id ? 'bg-slate-900 dark:bg-blue-600 text-white font-medium' : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
            }`}
          >
            {t.icon} {t.label}
          </button>
        ))}
      </div>

      {statusMsg && (
        <div className="p-2 rounded bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200 text-xs flex items-center gap-2">
          <CheckCircle2 className="w-4 h-4 shrink-0" /> {statusMsg}
        </div>
      )}
      {errorMsg && (
        <div className="p-2 rounded bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-800 text-rose-800 dark:text-rose-200 text-xs flex items-center gap-2">
          <AlertTriangle className="w-4 h-4 shrink-0" /> {errorMsg}
        </div>
      )}
      {(!yCol || yCol.values.length < 4 || showUploadPrompt) && (
        <EconometricDataUploadPrompt
          onImportWorkbook={onImportWorkbook}
          onLoaded={() => {
            setShowUploadPrompt(false);
            setErrorMsg(null);
            setStatusMsg('Dataset loaded into Active Sheet. Ready to estimate & plot diagnostic curves.');
          }}
        />
      )}

      {/* TAB 1: AUTO-ANALYSIS & SMART MODEL SELECTION AGENT */}
      {tab === 'auto' && (
        <div className="space-y-4">
          {advisor && (
            <div className="p-3.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800/40 space-y-2">
              <div className="flex items-center justify-between text-xs">
                <span className="font-bold text-slate-900 dark:text-white flex items-center gap-1.5">
                  <Bot className="w-4 h-4 text-blue-600" /> Smart Model Selection Agent — {advisor.dataNature}
                </span>
                <span className="text-[11px] font-mono text-slate-500">{advisor.stationaritySummary}</span>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2">
                {advisor.recommendations.map((rec) => (
                  <div key={rec.modelId} className="p-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs space-y-1">
                    <div className="flex items-center justify-between">
                      <span className="font-semibold">{rec.modelName}</span>
                      <span className="font-mono text-[11px] text-emerald-600">{rec.score}/100</span>
                    </div>
                    <p className="text-[11px] text-slate-500">{rec.rationale}</p>
                    <button
                      type="button"
                      onClick={() => runEstimate(rec.modelId)}
                      className="text-[11px] text-blue-600 dark:text-blue-400 font-medium hover:underline"
                    >
                      Estimate now →
                    </button>
                  </div>
                ))}
              </div>
            </div>
          )}

          {autoPipeline && (
            <div className="space-y-3">
              <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700">
                <h3 className="text-xs font-bold mb-2">13-Step Auto Econometric Execution Log</h3>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-1 text-[11px]">
                  {autoPipeline.stepsCompleted.map((s) => (
                    <div key={s} className="flex items-start gap-1.5 text-slate-700 dark:text-slate-300">
                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500 shrink-0 mt-0.5" />
                      <span>{s}</span>
                    </div>
                  ))}
                </div>
              </div>
              <pre className="p-3 rounded-lg bg-slate-950 text-slate-100 text-[11px] overflow-x-auto max-h-64">{autoPipeline.reportMarkdown}</pre>
            </div>
          )}
        </div>
      )}

      {/* TAB 2: ESTIMATION (8 Families A–H) */}
      {tab === 'estimate' && (
        <div className="space-y-3">
          <div className="flex flex-wrap gap-1.5">
            {FAMILY_META.map((fm) => (
              <button
                key={fm.id}
                type="button"
                onClick={() => {
                  setFamily(fm.id);
                  const first = MODEL_CATALOG.find((m) => m.family === fm.id);
                  if (first) setModelId(first.id);
                }}
                className={`px-2.5 py-1.5 rounded text-xs border transition ${
                  family === fm.id ? 'bg-blue-600 border-blue-600 text-white font-medium' : 'border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300'
                }`}
              >
                {fm.label}
              </button>
            ))}
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2">
            {familyModels.map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => setModelId(m.id)}
                className={`p-2.5 rounded-lg border text-left text-xs transition ${
                  modelId === m.id
                    ? 'border-blue-600 bg-blue-50/70 dark:bg-blue-950/40'
                    : 'border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800/50'
                }`}
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="font-semibold text-slate-900 dark:text-white">{m.name}</span>
                  <span className="font-mono text-[10px] text-slate-500">{m.shortTag}</span>
                </div>
                <div className="text-[11px] text-blue-600 dark:text-blue-400">{m.arabicName}</div>
                <div className="text-[10px] text-slate-400 mt-1">R: {m.rPackage} · Py: {m.pyPackage}</div>
              </button>
            ))}
          </div>

          {/* Model Parameters Panel */}
          <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/40 flex flex-wrap items-end gap-3 text-xs">
            {(family === 'timeseries' || family === 'systems') && (
              <>
                <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">p</span><input type="number" min={0} max={4} value={p} onChange={(e) => setP(Number(e.target.value))} className="w-14 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" /></label>
                <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">d</span><input type="number" min={0} max={2} value={d} onChange={(e) => setD(Number(e.target.value))} className="w-14 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" /></label>
                <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">q</span><input type="number" min={0} max={3} value={q} onChange={(e) => setQ(Number(e.target.value))} className="w-14 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" /></label>
                <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">P,D,Q,s</span>
                  <div className="flex gap-1">
                    <input type="number" min={0} max={2} value={sP} onChange={(e) => setSP(Number(e.target.value))} className="w-10 h-7 px-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" />
                    <input type="number" min={0} max={1} value={sD} onChange={(e) => setSD(Number(e.target.value))} className="w-10 h-7 px-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" />
                    <input type="number" min={0} max={2} value={sQ} onChange={(e) => setSQ(Number(e.target.value))} className="w-10 h-7 px-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" />
                    <input type="number" min={2} max={12} value={seasonS} onChange={(e) => setSeasonS(Number(e.target.value))} className="w-11 h-7 px-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" />
                  </div>
                </label>
                <label className="flex items-center gap-1 h-7"><input type="checkbox" checked={autoOrder} onChange={(e) => setAutoOrder(e.target.checked)} /> Auto</label>
                <select value={icCrit} onChange={(e) => setIcCrit(e.target.value as 'AIC' | 'BIC' | 'HQIC')} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900">
                  <option value="AIC">AIC</option><option value="BIC">BIC</option><option value="HQIC">HQIC</option>
                </select>
                <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">Horizon h</span><input type="number" min={2} max={12} value={horizon} onChange={(e) => setHorizon(Number(e.target.value))} className="w-14 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" /></label>
              </>
            )}
            {modelId === 'ols_polynomial' && (
              <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">Degree</span><input type="number" min={2} max={4} value={polyDegree} onChange={(e) => setPolyDegree(Number(e.target.value))} className="w-14 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" /></label>
            )}
            {modelId === 'adv_quantile' && (
              <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">Quantile τ</span><input type="number" min={0.1} max={0.9} step={0.1} value={tau} onChange={(e) => setTau(Number(e.target.value))} className="w-16 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" /></label>
            )}
            {['adv_ridge', 'adv_lasso', 'adv_elastic'].includes(modelId) && (
              <label className="flex flex-col gap-0.5"><span className="text-[10px] text-slate-500">Penalty λ</span><input type="number" min={0.05} max={50} step={0.5} value={lambda} onChange={(e) => setLambda(Number(e.target.value))} className="w-16 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" /></label>
            )}
            <button type="button" onClick={() => runEstimate()} className="ml-auto px-4 h-8 rounded bg-blue-600 hover:bg-blue-500 text-white font-semibold flex items-center gap-1.5">
              <Play className="w-3.5 h-3.5" /> Estimate Model
            </button>
          </div>
        </div>
      )}

      {/* TAB 3: ACADEMIC RESULTS & TABLES */}
      {tab === 'results' && (
        activeResult ? (
          <div className="space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-bold text-slate-900 dark:text-white">{activeResult.modelName}</h3>
                <p className="text-[11px] font-mono text-slate-500">{activeResult.equationText}</p>
              </div>
              <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                <select value={tableStyle} onChange={(e) => setTableStyle(e.target.value as 'apa' | 'research')} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900">
                  <option value="research">Econometric Research Table</option>
                  <option value="apa">APA 7th Style</option>
                </select>
                <select value={decimals} onChange={(e) => setDecimals(Number(e.target.value))} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900">
                  <option value={2}>2 dec</option><option value={3}>3 dec</option><option value={4}>4 dec</option>
                </select>
                <button type="button" onClick={() => { navigator.clipboard?.writeText(activeResult.coefficients.map((c) => `${c.variable}\t${c.estimate.toFixed(decimals)}${c.stars}\t${c.stdError.toFixed(decimals)}\t${c.stat.toFixed(3)}\t${c.pValue.toFixed(4)}`).join('\n')); setStatusMsg('Copied coefficient table (TSV) to clipboard.'); }} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1"><Copy className="w-3 h-3" /> Copy</button>
                <button type="button" onClick={() => exportExcelResult(activeResult)} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1"><Download className="w-3 h-3" /> XLSX</button>
                {onCreateDocument && (
                  <>
                    <button type="button" onClick={() => void exportWordResult(activeResult)} className="h-7 px-2 rounded bg-emerald-700 text-white flex items-center gap-1"><FileText className="w-3 h-3" /> Word</button>
                    <button type="button" onClick={() => void exportSlidesResult(activeResult)} className="h-7 px-2 rounded bg-indigo-600 text-white flex items-center gap-1"><Presentation className="w-3 h-3" /> Slides</button>
                  </>
                )}
                <button type="button" onClick={() => exportHtmlPrint(activeResult)} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700">PDF/HTML</button>
              </div>
            </div>

            {activeResult.limitations && (
              <div className="p-2 rounded border border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/30 text-[11px] text-amber-800 dark:text-amber-200">
                {activeResult.limitations}
              </div>
            )}

            {/* Coefficient Table (APA / Econometric Research styling) */}
            <div className="overflow-x-auto">
              <table className={`w-full text-xs ${tableStyle === 'apa' ? 'border-t-2 border-b-2 border-slate-900 dark:border-slate-100 font-serif' : 'border border-slate-200 dark:border-slate-700 rounded-lg'}`}>
                <thead className={tableStyle === 'apa' ? 'border-b border-slate-900 dark:border-slate-100' : 'bg-slate-100 dark:bg-slate-800'}>
                  <tr>
                    <th className="p-2 text-left">Variable</th>
                    <th className="p-2 text-right">Coefficient</th>
                    <th className="p-2 text-right">Std. Error</th>
                    <th className="p-2 text-right">{activeResult.coefficients[0]?.statLabel || 't-Stat'}</th>
                    <th className="p-2 text-right">p-Value</th>
                    <th className="p-2 text-right">95% CI</th>
                  </tr>
                </thead>
                <tbody>
                  {activeResult.coefficients.map((c) => (
                    <tr key={c.variable} className="border-t border-slate-100 dark:border-slate-800 tabular-nums">
                      <td className="p-2 font-medium">{c.variable}</td>
                      <td className="p-2 text-right font-mono">{c.estimate.toFixed(decimals)}{c.stars}</td>
                      <td className="p-2 text-right font-mono text-slate-600 dark:text-slate-300">{c.stdError.toFixed(decimals)}</td>
                      <td className="p-2 text-right font-mono">{c.stat.toFixed(3)}</td>
                      <td className={`p-2 text-right font-mono ${c.pValue < 0.05 ? 'text-emerald-600 dark:text-emerald-400 font-semibold' : ''}`}>{c.pValue.toFixed(4)}</td>
                      <td className="p-2 text-right font-mono text-slate-500">[{c.ciLow.toFixed(3)}, {c.ciHigh.toFixed(3)}]</td>
                    </tr>
                  ))}
                </tbody>
              </table>
              <div className="text-[11px] italic text-slate-500 mt-1">{activeResult.footnotes.join(' ')}</div>
            </div>

            {/* Model Summary + Diagnostics Grid */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-3">
              <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700">
                <h4 className="text-xs font-bold mb-2">Model Summary (Valid Metrics Only)</h4>
                <div className="grid grid-cols-2 gap-x-4 gap-y-1 text-xs">
                  {activeResult.summaryMetrics.map((m) => (
                    <div key={m.label} className="flex justify-between gap-2 border-b border-slate-100 dark:border-slate-800 py-1">
                      <span className="text-slate-500">{m.label}</span>
                      <span className="font-mono font-medium text-right">{m.value}</span>
                    </div>
                  ))}
                </div>
              </div>
              <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700">
                <h4 className="text-xs font-bold mb-2">Diagnostic Tests</h4>
                <table className="w-full text-[11px]">
                  <thead><tr className="text-left text-slate-500 border-b border-slate-200 dark:border-slate-700"><th className="py-1">Test</th><th>Statistic</th><th>p-Value</th><th>Result</th></tr></thead>
                  <tbody>
                    {activeResult.diagnostics.map((dg, i) => (
                      <tr key={`${dg.test}-${i}`} className="border-b border-slate-100 dark:border-slate-800">
                        <td className="py-1 font-medium">{dg.test}</td>
                        <td className="font-mono">{dg.statistic}</td>
                        <td className="font-mono">{dg.pValue}</td>
                        <td className={dg.verdict === 'pass' ? 'text-emerald-600' : dg.verdict === 'fail' ? 'text-rose-600' : 'text-amber-600'}>{dg.result}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Extra Model-Specific Tables */}
            {activeResult.extraTables.map((et) => (
              <div key={et.id} className="p-3 rounded-lg border border-slate-200 dark:border-slate-700 overflow-x-auto">
                <h4 className="text-xs font-bold mb-2">{et.title}</h4>
                <table className="w-full text-[11px]">
                  <thead><tr className="text-left text-slate-500 border-b border-slate-200 dark:border-slate-700">{et.columns.map((c) => <th key={c} className="py-1 px-2">{c}</th>)}</tr></thead>
                  <tbody>{et.rows.map((r, ri) => <tr key={ri} className="border-b border-slate-100 dark:border-slate-800 font-mono">{r.map((val, ci) => <td key={ci} className="py-1 px-2">{val}</td>)}</tr>)}</tbody>
                </table>
              </div>
            ))}

            {/* Economic Interpretation */}
            <div className="p-3 rounded-lg bg-blue-50/70 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-800 text-xs">
              <strong className="block mb-1 text-blue-900 dark:text-blue-200">Economic &amp; Scientific Interpretation</strong>
              {activeResult.interpretation}
            </div>

            {/* Reproducible R / Python / Stata Script */}
            <div className="rounded-lg border border-slate-200 dark:border-slate-700 overflow-hidden">
              <div className="px-3 py-1.5 bg-slate-100 dark:bg-slate-800 flex items-center justify-between text-xs">
                <div className="flex gap-1">
                  {(['r', 'python', 'stata'] as const).map((sl) => (
                    <button key={sl} type="button" onClick={() => setScriptLang(sl)} className={`px-2 py-0.5 rounded uppercase text-[11px] ${scriptLang === sl ? 'bg-slate-900 text-white' : 'text-slate-600 dark:text-slate-300'}`}>{sl}</button>
                  ))}
                </div>
                <button type="button" onClick={() => { navigator.clipboard?.writeText(activeResult.scripts[scriptLang]); setStatusMsg(`Copied ${scriptLang.toUpperCase()} script.`); }} className="flex items-center gap-1 text-[11px]"><Copy className="w-3 h-3" /> Copy Script</button>
              </div>
              <pre className="p-3 text-[11px] bg-slate-950 text-slate-100 overflow-x-auto max-h-44">{activeResult.scripts[scriptLang]}</pre>
            </div>
          </div>
        ) : (
          <div className="text-xs text-slate-500 p-6 text-center border border-dashed border-slate-300 dark:border-slate-700 rounded-lg">
            Select any model in the Estimation tab or click AUTO ECONOMETRIC ANALYSIS to generate academic tables.
          </div>
        )
      )}

      {/* TAB 4: MODEL DIAGNOSTIC CURVES */}
      {tab === 'charts' && (
        activeResult ? (
          <EconometricModelCharts result={activeResult} onSendCurveToSlides={onSendCurveToSlides} />
        ) : (
          <div className="text-xs text-slate-500 p-6 text-center border border-dashed border-slate-300 dark:border-slate-700 rounded-lg">
            Estimate a model first to view its dedicated diagnostic curves (OLS Residuals/Q-Q/Partial, ARIMA ACF/PACF/Forecast CI, ARDL CUSUM, VAR IRF/FEVD/Roots, GARCH Volatility).
          </div>
        )
      )}

      {/* TAB 5: SIDE-BY-SIDE MODEL COMPARISON & 3 PRO AGENTS */}
      {tab === 'compare' && (
        <div className="space-y-4">
          <div className="overflow-x-auto rounded-lg border border-slate-200 dark:border-slate-700">
            <table className="w-full text-xs">
              <thead className="bg-slate-100 dark:bg-slate-800">
                <tr><th className="p-2 text-left">Model</th><th>n</th><th>R²</th><th>Adj R²</th><th>AIC</th><th>BIC</th><th>HQIC</th><th>RMSE</th><th>DW</th><th>Action</th></tr>
              </thead>
              <tbody>
                {history.length === 0 ? (
                  <tr><td colSpan={10} className="p-4 text-center text-slate-500">Estimate multiple models or run AUTO ECONOMETRIC ANALYSIS to compare them side by side.</td></tr>
                ) : history.map((m) => (
                  <tr key={m.runId} className="border-t border-slate-100 dark:border-slate-800 font-mono tabular-nums">
                    <td className="p-2 font-sans font-medium">{m.modelName}</td>
                    <td className="text-center">{m.nObs}</td>
                    <td className="text-center">{m.comp.r2 !== undefined && m.comp.r2 !== null ? m.comp.r2.toFixed(4) : '—'}</td>
                    <td className="text-center">{m.comp.adjR2 !== undefined && m.comp.adjR2 !== null ? m.comp.adjR2.toFixed(4) : '—'}</td>
                    <td className="text-center">{m.comp.aic !== undefined && m.comp.aic !== null ? m.comp.aic.toFixed(2) : '—'}</td>
                    <td className="text-center">{m.comp.bic !== undefined && m.comp.bic !== null ? m.comp.bic.toFixed(2) : '—'}</td>
                    <td className="text-center">{m.comp.hqic !== undefined && m.comp.hqic !== null ? m.comp.hqic.toFixed(2) : '—'}</td>
                    <td className="text-center">{m.comp.rmse !== undefined && m.comp.rmse !== null ? m.comp.rmse.toFixed(4) : '—'}</td>
                    <td className="text-center">{m.comp.dw !== undefined && m.comp.dw !== null ? m.comp.dw.toFixed(2) : '—'}</td>
                    <td className="text-center">
                      <button type="button" onClick={() => { setActiveResult(m); setTab('results'); }} className="text-blue-600 font-sans hover:underline">Open</button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
            {proAgents.map((ag) => (
              <div key={ag.id} className="p-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs space-y-1">
                <div className="font-bold text-slate-900 dark:text-white">{ag.name}</div>
                <div className="text-[11px] text-blue-600 dark:text-blue-400">{ag.arabicName}</div>
                <p className="text-[11px] text-slate-500">{ag.role}</p>
                <div className="text-[10px] text-slate-400 pt-1">{ag.primaryEngine}</div>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};
