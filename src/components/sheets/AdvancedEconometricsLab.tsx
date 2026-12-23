import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Activity,
  AlertTriangle,
  Bot,
  CheckCircle2,
  Code2,
  Copy,
  Download,
  FileSpreadsheet,
  FileText,
  FlaskConical,
  Layers,
  Network,
  Play,
  Presentation,
  Search,
  Sparkles,
  Table2,
  Wand2,
} from 'lucide-react';
import {
  ADVANCED_MODEL_REGISTRY,
  runAdvancedEconometricModel,
  type AdvDomain,
  type AdvLang,
  type AdvVarCol,
  type AdvancedModelResult,
  type AdvancedModelSpec,
  type ImplStatus,
} from '../../engines/advancedEconometricsRegistry';
import { runAdfUnitRoot } from '../../engines/econometricsEngine';
import { runKpssTest } from '../../engines/smartSheetsAiEngine';
import { AdvancedChartsSuite } from './AdvancedChartsSuite';
import { EconometricDataUploadPrompt } from './EconometricDataUploadPrompt';
import type { DocModuleType, DocumentContent, DocxContent, PptxContent, XlsxContent } from '../../types/office';

interface AdvancedEconometricsLabProps {
  title: string;
  periodLabels: string[];
  numericCols: AdvVarCol[];
  groupValues?: string[];
  onImportWorkbook?: (next: XlsxContent) => void;
  onAppendResultSheet?: (sheetName: string, rows: Array<Array<string | number>>) => void;
  onCreateDocument?: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
  onSendCurveToSlides?: (title: string, svgMarkup: string) => void;
}

type LabTab = 'registry' | 'results' | 'charts' | 'auto10' | 'agents';

interface AgentMeta {
  id: string;
  name: string;
  arabicName: string;
  role: string;
  capabilities: string[];
  primaryEngine: string;
  localReady: boolean;
}

interface AutoStepResult {
  step: number;
  title: string;
  status: 'done' | 'warn';
  summary: string;
  modelId?: string;
}

const DOMAIN_META: Array<{ id: AdvDomain; en: string; ar: string; fr: string }> = [
  { id: 'ardl', en: '1. Advanced ARDL', ar: '1. ARDL المتقدمة', fr: '1. ARDL Avancé' },
  { id: 'var', en: '2. Advanced VAR & DVAR', ar: '2. VAR و DVAR', fr: '2. VAR & DVAR' },
  { id: 'panel', en: '3. Panel & MMQR', ar: '3. البانل و MMQR', fr: '3. Panel & MMQR' },
  { id: 'granger', en: '4. Granger Causality', ar: '4. سببية غرانجر', fr: '4. Causalité Granger' },
  { id: 'garch_bekk', en: '5. GARCH / BEKK / T-BEKK', ar: '5. GARCH و BEKK و T-BEKK', fr: '5. GARCH / BEKK / T-BEKK' },
  { id: 'spillover', en: '6. Spillover & DY12', ar: '6. العدوى والتداعيات DY12', fr: '6. Débordements DY12' },
];

const LABELS = {
  ar: {
    heading: 'مختبر الاقتصاد القياسي المتقدم (90 مواصفة نموذجية)',
    subtitle: 'ARDL / NARDL / QARDL / QQARDL • VAR / DVAR-Dynamic / DVAR-Difference • MMQR / PQQR • Granger • Tensor-BEKK • Diebold-Yilmaz DY12',
    tabRegistry: 'سجل النماذج والتقدير',
    tabResults: 'الجداول والتشخيصات',
    tabCharts: 'الشبكات والخرائط والكميات',
    tabAuto: 'التحليل الآلي (10 خطوات)',
    tabAgents: 'الوكلاء (12) وسكربتات R/Py/Rust',
    search: 'ابحث عن نموذج (مثل T-BEKK، NARDL، MMQR، DY12)...',
    allStatus: 'الكل',
    implemented: 'منفّذ',
    experimental: 'تجريبي',
    estimate: 'تقدير النموذج',
    runAuto: 'تشغيل خط الأنابيب الآلي (10 خطوات)',
    equation: 'المعادلة',
    reference: 'المرجع العلمي',
    assumptions: 'الافتراضات',
    pkgs: 'حزم R / Python / Rust المحلية',
    runtimeNotice: 'تنبيه الشفافية: جميع الحسابات تُنفَّذ حتمياً داخل المتصفح بالمحرك العددي الأصلي (TypeScript) دون أرقام مختلقة. الحزم الخارجية (ARDL، vars، plm، quantreg، rugarch، BEKKs، rmgarch، ConnectednessApproach، statsmodels، arch، linearmodels) غير مثبّتة مسبقاً في بيئة المعاينة السحابية، لذلك نوفر سكربتات قابلة للتشغيل محلياً.',
    copyTsv: 'نسخ TSV',
    copyScript: 'نسخ السكربت',
    noResult: 'اختر نموذجاً من السجل واضغط "تقدير النموذج" لعرض الجداول والمنحنيات.',
    robustness: 'ملاحظة المتانة (Robustness)',
    interpretation: 'التفسير الاقتصادي',
    openStep: 'فتح النتائج',
  },
  en: {
    heading: 'Advanced Econometrics Workbench (90 Model Specs)',
    subtitle: 'ARDL / NARDL / QARDL / QQARDL • VAR / DVAR-Dynamic / DVAR-Difference • MMQR / PQQR • Granger • Tensor-BEKK • Diebold-Yilmaz DY12',
    tabRegistry: 'Registry & Estimation',
    tabResults: 'Tables & Diagnostics',
    tabCharts: 'Networks, Heatmaps & Surfaces',
    tabAuto: '10-Step Auto Pipeline',
    tabAgents: '12 Agents & R/Py/Rust',
    search: 'Search models (e.g., T-BEKK, NARDL, MMQR, DY12)...',
    allStatus: 'All',
    implemented: 'Implemented',
    experimental: 'Experimental',
    estimate: 'Estimate Model',
    runAuto: 'Run 10-Step Auto Pipeline',
    equation: 'Equation',
    reference: 'Reference',
    assumptions: 'Assumptions',
    pkgs: 'Local R / Python / Rust Crates',
    runtimeNotice: 'Transparency note: All numbers are computed deterministically in-process by the native TypeScript engine with zero fabricated statistics. External packages (ARDL, vars, plm, quantreg, rugarch, BEKKs, rmgarch, ConnectednessApproach, statsmodels, arch, linearmodels) are not preinstalled in this cloud preview; reproducible local scripts are provided.',
    copyTsv: 'Copy TSV',
    copyScript: 'Copy Script',
    noResult: 'Select a model from the registry and click "Estimate Model" to inspect tables and visualizations.',
    robustness: 'Robustness Note',
    interpretation: 'Economic Interpretation',
    openStep: 'Inspect',
  },
  fr: {
    heading: 'Atelier d’Économétrie Avancée (90 spécifications)',
    subtitle: 'ARDL / NARDL / QARDL / QQARDL • VAR / DVAR-Dynamic / DVAR-Difference • MMQR / PQQR • Granger • Tensor-BEKK • Diebold-Yilmaz DY12',
    tabRegistry: 'Registre & Estimation',
    tabResults: 'Tableaux & Diagnostics',
    tabCharts: 'Réseaux, Cartes & Surfaces',
    tabAuto: 'Pipeline Auto (10 étapes)',
    tabAgents: '12 Agents & R/Py/Rust',
    search: 'Rechercher un modèle (T-BEKK, NARDL, MMQR, DY12)...',
    allStatus: 'Tous',
    implemented: 'Implémenté',
    experimental: 'Expérimental',
    estimate: 'Estimer le modèle',
    runAuto: 'Lancer le pipeline 10 étapes',
    equation: 'Équation',
    reference: 'Référence académique',
    assumptions: 'Hypothèses',
    pkgs: 'Packages R / Python / Rust locaux',
    runtimeNotice: 'Note de transparence : tous les calculs sont exécutés de façon déterministe par le moteur TypeScript intégré sans chiffres inventés. Les packages externes (ARDL, vars, plm, quantreg, rugarch, BEKKs, rmgarch, ConnectednessApproach, statsmodels, arch, linearmodels) ne sont pas préinstallés ici ; des scripts reproductibles sont générés.',
    copyTsv: 'Copier TSV',
    copyScript: 'Copier le script',
    noResult: 'Sélectionnez un modèle et cliquez sur « Estimer le modèle » pour afficher les résultats.',
    robustness: 'Note de robustesse',
    interpretation: 'Interprétation économique',
    openStep: 'Voir',
  },
};

function downloadFile(content: BlobPart, filename: string, mime: string) {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

const StatusBadge: React.FC<{ status: ImplStatus; lang: AdvLang }> = ({ status, lang }) => {
  const t = LABELS[lang];
  if (status === 'implemented') {
    return (
      <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300">
        <CheckCircle2 className="w-2.5 h-2.5" /> {t.implemented}
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
      <FlaskConical className="w-2.5 h-2.5" /> {t.experimental}
    </span>
  );
};

export const AdvancedEconometricsLab: React.FC<AdvancedEconometricsLabProps> = ({
  title,
  periodLabels,
  numericCols,
  groupValues,
  onImportWorkbook,
  onAppendResultSheet,
  onCreateDocument,
  onSendCurveToSlides,
}) => {
  const [lang, setLang] = useState<AdvLang>('en');
  const [tab, setTab] = useState<LabTab>('registry');
  const [domain, setDomain] = useState<AdvDomain>('ardl');
  const [statusFilter, setStatusFilter] = useState<'all' | 'implemented' | 'experimental'>('all');
  const [query, setQuery] = useState('');
  const [selectedId, setSelectedId] = useState<string>('adv_nardl');
  const [tau, setTau] = useState<number>(0.5);
  const [scriptLang, setScriptLang] = useState<'r' | 'python' | 'rust'>('r');
  const [selectedYColIdx, setSelectedYColIdx] = useState<number | null>(null);
  const [selectedXColIdx, setSelectedXColIdx] = useState<number | null>(null);
  const [showUploadPrompt, setShowUploadPrompt] = useState(false);

  const rootRef = useRef<HTMLDivElement>(null);
  const [result, setResult] = useState<AdvancedModelResult | null>(null);
  const [autoSteps, setAutoSteps] = useState<AutoStepResult[]>([]);
  const [autoModelCache, setAutoModelCache] = useState<Record<string, AdvancedModelResult>>({});
  const [agents, setAgents] = useState<AgentMeta[]>([]);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);

  // Sync active sheet columns with user's chosen Y & X variables
  const orderedCols: AdvVarCol[] = useMemo(() => {
    if (!numericCols.length) return [];
    const yCol =
      (selectedYColIdx !== null ? numericCols.find((c) => c.colIdx === selectedYColIdx) : undefined) ||
      numericCols[0];
    const xCol =
      (selectedXColIdx !== null
        ? numericCols.find((c) => c.colIdx === selectedXColIdx && c.colIdx !== yCol.colIdx)
        : undefined) || numericCols.find((c) => c.colIdx !== yCol.colIdx);
    const rest = numericCols.filter((c) => c.colIdx !== yCol.colIdx && c.colIdx !== xCol?.colIdx);
    return [yCol, ...(xCol ? [xCol] : []), ...rest];
  }, [numericCols, selectedYColIdx, selectedXColIdx]);

  const effectiveCols = orderedCols;
  const effectiveLabels = periodLabels;
  const effectiveGroups = groupValues;
  const activeObs = effectiveCols[0]?.values.length || 0;
  const hasValidData = effectiveCols.length >= 1 && activeObs >= 4;

  const t = LABELS[lang];
  const isRtl = lang === 'ar';

  useEffect(() => {
    fetch('/api/sheets-ai/advanced-econometrics-agents')
      .then((r) => (r.ok ? r.json() : null))
      .then((d) => {
        if (Array.isArray(d?.agents)) setAgents(d.agents);
      })
      .catch(() => {
        // ignore network error
      });
  }, []);

  const flash = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast(null), 2600);
  };

  const filteredModels = useMemo(() => {
    const q = query.trim().toLowerCase();
    return ADVANCED_MODEL_REGISTRY.filter((m) => {
      if (!q && m.domain !== domain) return false;
      if (statusFilter !== 'all' && m.implementationStatus !== statusFilter) return false;
      if (!q) return true;
      return (
        m.name.toLowerCase().includes(q) ||
        m.arabicName.toLowerCase().includes(q) ||
        m.shortTag.toLowerCase().includes(q) ||
        m.reference.toLowerCase().includes(q) ||
        m.id.toLowerCase().includes(q)
      );
    });
  }, [domain, statusFilter, query]);

  const selectedSpec: AdvancedModelSpec =
    ADVANCED_MODEL_REGISTRY.find((m) => m.id === selectedId) || filteredModels[0] || ADVANCED_MODEL_REGISTRY[0];

  const counts = useMemo(() => {
    const total = ADVANCED_MODEL_REGISTRY.length;
    const impl = ADVANCED_MODEL_REGISTRY.filter((m) => m.implementationStatus === 'implemented').length;
    const exp = ADVANCED_MODEL_REGISTRY.filter((m) => m.implementationStatus === 'experimental').length;
    return { total, impl, exp };
  }, []);

  const persistRun = (res: AdvancedModelResult) => {
    void fetch('/api/sheets-ai/runs', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        docTitle: title,
        section: 'Advanced Econometrics Lab',
        method: `${res.spec.shortTag} — ${res.spec.name}`,
        engineUsed: `Pure TS (${res.spec.implementationStatus})`,
        researchQuestion: res.equationText,
        paramsJson: { modelId: res.spec.id, domain: res.spec.domain, nObs: res.nObs, tau },
        resultsJson: { metrics: res.metrics, diagnosticsCount: res.diagnostics.length },
        reproducibleScript: res.scripts.r,
      }),
    }).catch(() => {
      // silent
    });
  };

  const handleEstimate = (modelId = selectedSpec.id, switchToResults = true) => {
    setErrorMsg(null);
    if (!hasValidData) {
      setShowUploadPrompt(true);
      setErrorMsg(
        lang === 'ar'
          ? 'يلزم تحميل بيانات صالحة أولاً (عمود رقمي بـ 4 مشاهدات على الأقل) — استخدم مربع التحميل أدناه.'
          : 'Data required: please upload an Excel / CSV / TSV dataset in the upload box above (or load the illustrative sample to the sheet).'
      );
      requestAnimationFrame(() => {
        rootRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
      return;
    }
    setShowUploadPrompt(false);
    try {
      const res = runAdvancedEconometricModel({
        modelId,
        numericCols: effectiveCols,
        periodLabels: effectiveLabels,
        groupValues: effectiveGroups,
        lang,
        tau,
      });
      setResult(res);
      setSelectedId(modelId);
      persistRun(res);
      if (switchToResults) {
        setTab('results');
        requestAnimationFrame(() => {
          rootRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
        });
      }
      flash(`${res.spec.shortTag} ✓ (${res.nObs} obs)`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Estimation failed.');
    }
  };

  const handleRunAuto10 = () => {
    setErrorMsg(null);
    if (!hasValidData) {
      setShowUploadPrompt(true);
      setErrorMsg(
        lang === 'ar'
          ? 'البيانات غير متوفرة — يرجى تحميل ملف البيانات في المربع الظاهر أعلى المختبر أولاً.'
          : 'Data required: upload your Excel / CSV / TSV dataset above (or load the illustrative sample) to run the 10-step Auto Pipeline.'
      );
      requestAnimationFrame(() => {
        rootRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
      return;
    }
    setShowUploadPrompt(false);
    const yCol = effectiveCols[0];
    const n = yCol.values.length;
    const steps: AutoStepResult[] = [];
    const cache: Record<string, AdvancedModelResult> = {};

    // 1. Structure detection
    const hasGroups = Boolean(effectiveGroups && new Set(effectiveGroups.filter(Boolean)).size >= 2);
    steps.push({
      step: 1,
      title: lang === 'ar' ? 'كشف بنية البيانات' : 'Data Structure Detection',
      status: 'done',
      summary: `${effectiveCols.length} numeric vars from active sheet, n=${n}, ${hasGroups ? 'Panel groups detected' : 'Time-Series / Cross-Section layout'}.`,
    });

    // 2. Stationarity (ADF & KPSS)
    try {
      if (n >= 8) {
        const adf = runAdfUnitRoot(yCol.values);
        const kpss = runKpssTest(yCol.values);
        steps.push({
          step: 2,
          title: lang === 'ar' ? 'اختبارات الاستقرارية (ADF / KPSS)' : 'Stationarity Tests (ADF / KPSS)',
          status: adf.stationaryAt5Pct ? 'done' : 'warn',
          summary: `ADF t=${adf.tStat.toFixed(3)} (${adf.stationaryAt5Pct ? 'I(0)' : 'non-stationary'}), KPSS=${kpss.stat.toFixed(3)} (${kpss.stationaryAt5Pct ? 'I(0)' : 'non-stationary'}).`,
        });
      } else {
        steps.push({
          step: 2,
          title: lang === 'ar' ? 'اختبارات الاستقرارية (ADF / KPSS)' : 'Stationarity Tests (ADF / KPSS)',
          status: 'warn',
          summary: `Sample n=${n} < 8; ADF lag augmentation requires ≥ 8 observations.`,
        });
      }
    } catch {
      steps.push({ step: 2, title: 'Stationarity (ADF / KPSS)', status: 'warn', summary: 'Sample too short or collinear for ADF lag augmentation.' });
    }

    // 3. Model Selection recommendation
    const rec = hasGroups
      ? 'adv_p_mmqr, adv_cs_ardl, adv_gr_dh'
      : effectiveCols.length >= 3
      ? 'adv_nardl, adv_dvar_dynamic, adv_tbekk, adv_dy12'
      : 'adv_nardl, adv_qardl, adv_g_garch';
    steps.push({
      step: 3,
      title: lang === 'ar' ? 'توصية اختيار النماذج' : 'Model Selection Audit',
      status: 'done',
      summary: `Recommended implemented & proxy suite: ${rec}.`,
    });

    const autoModels: Array<{ step: number; id: string; titleAr: string; titleEn: string }> = [
      { step: 4, id: 'adv_nardl', titleAr: 'تقدير NARDL غير المتماثل', titleEn: 'NARDL Asymmetric Estimation' },
      { step: 5, id: 'adv_qardl', titleAr: 'تقدير QARDL عبر الكميات', titleEn: 'QARDL Quantile Estimation' },
      { step: 6, id: 'adv_dvar_dynamic', titleAr: 'تقدير DVAR الديناميكي', titleEn: 'DVAR-Dynamic System' },
      { step: 7, id: 'adv_p_mmqr', titleAr: 'تقدير MMQR للكميات اللوحية', titleEn: 'MMQR Location-Scale Quantile' },
      { step: 8, id: 'adv_gr_std', titleAr: 'سببية غرانجر المزدوجة (Heatmap)', titleEn: 'Pairwise Granger Causality' },
      { step: 9, id: 'adv_tbekk', titleAr: 'مقارنة Tensor-BEKK و Full BEKK', titleEn: 'Tensor-BEKK Spillover & Benchmark' },
      { step: 10, id: 'adv_dy12', titleAr: 'مؤشر العدوى DY12 والتقرير النهائي', titleEn: 'DY12 Connectedness & Summary' },
    ];

    for (const am of autoModels) {
      try {
        const res = runAdvancedEconometricModel({
          modelId: am.id,
          numericCols: effectiveCols,
          periodLabels: effectiveLabels,
          groupValues: effectiveGroups,
          lang,
          tau,
        });
        cache[am.id] = res;
        const topMetric = res.metrics.slice(0, 3).map((m) => `${m.label}: ${m.value}`).join(' | ');
        steps.push({
          step: am.step,
          title: lang === 'ar' ? am.titleAr : am.titleEn,
          status: 'done',
          summary: topMetric || `${res.spec.shortTag} completed (${res.nObs} obs).`,
          modelId: am.id,
        });
      } catch (e) {
        steps.push({
          step: am.step,
          title: lang === 'ar' ? am.titleAr : am.titleEn,
          status: 'warn',
          summary: e instanceof Error ? e.message : 'Skipped.',
        });
      }
    }

    setAutoSteps(steps);
    setAutoModelCache(cache);
    if (cache.adv_dy12) setResult(cache.adv_dy12);
    setTab('auto10');
    requestAnimationFrame(() => {
      rootRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
    flash(lang === 'ar' ? 'اكتمل التحليل القياسي الآلي (10 خطوات)' : '10-step automatic pipeline completed');
  };

  // ---- Exports ----
  const buildTsv = (res: AdvancedModelResult) => {
    const header = ['Variable', 'Coef', 'Std.Error', 't/z-stat', 'p-value', 'CI_95_Low', 'CI_95_High', 'Sig'].join('\t');
    const body = res.coefficients.map((c) =>
      [c.variable, c.coef.toFixed(4), c.se.toFixed(4), c.stat.toFixed(3), c.pValue.toFixed(4), c.ciLow.toFixed(4), c.ciHigh.toFixed(4), c.stars].join('\t')
    );
    return [header, ...body].join('\n');
  };

  const handleExportXlsx = (res: AdvancedModelResult) => {
    const wb = XLSX.utils.book_new();
    const coefData = [
      ['Model', res.spec.name],
      ['Status', res.spec.implementationStatus],
      ['Equation', res.equationText],
      ['Reference', res.spec.reference],
      [],
      ['Variable', 'Coefficient', 'Std. Error', 't/z-stat', 'p-value', 'CI 95% Low', 'CI 95% High', 'Sig'],
      ...res.coefficients.map((c) => [c.variable, Number(c.coef.toFixed(5)), Number(c.se.toFixed(5)), Number(c.stat.toFixed(4)), Number(c.pValue.toFixed(5)), Number(c.ciLow.toFixed(5)), Number(c.ciHigh.toFixed(5)), c.stars]),
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(coefData), 'Coefficients');
    const diagData = [
      ['Metric', 'Value'],
      ...res.metrics.map((m) => [m.label, m.value]),
      [],
      ['Diagnostic Test', 'Stat', 'p-value', 'Verdict', 'Detail'],
      ...res.diagnostics.map((d) => [d.test, d.stat, d.pValue, d.verdict, d.detail]),
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(diagData), 'Diagnostics');
    res.extraTables.forEach((et, idx) => {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([et.columns, ...et.rows]), et.title.slice(0, 28).replace(/[:\\/?*[\]]/g, '') || `Table_${idx + 1}`);
    });
    XLSX.writeFile(wb, `${res.spec.id}_results.xlsx`);
    flash('XLSX exported');
  };

  const handleExportCsv = (res: AdvancedModelResult) => {
    const rows = [
      ['Variable', 'Coefficient', 'StdError', 'Stat', 'PValue', 'CILow', 'CIHigh', 'Sig'].join(','),
      ...res.coefficients.map((c) =>
        [`"${c.variable.replace(/"/g, '""')}"`, c.coef.toFixed(5), c.se.toFixed(5), c.stat.toFixed(4), c.pValue.toFixed(5), c.ciLow.toFixed(5), c.ciHigh.toFixed(5), c.stars].join(',')
      ),
    ];
    downloadFile(rows.join('\n'), `${res.spec.id}_coefficients.csv`, 'text/csv;charset=utf-8');
    flash('CSV exported');
  };

  const handleExportHtmlPdf = (res: AdvancedModelResult) => {
    const coefRows = res.coefficients
      .map((c) => `<tr><td>${c.variable}</td><td>${c.coef.toFixed(4)}${c.stars}</td><td>${c.se.toFixed(4)}</td><td>${c.stat.toFixed(3)}</td><td>${c.pValue.toFixed(4)}</td><td>[${c.ciLow.toFixed(3)}, ${c.ciHigh.toFixed(3)}]</td></tr>`)
      .join('');
    const html = `<!DOCTYPE html><html lang="${lang}" dir="${isRtl ? 'rtl' : 'ltr'}"><head><meta charset="utf-8"/><title>${res.spec.name}</title>
<style>body{font-family:system-ui,sans-serif;padding:28px;color:#0f172a;max-width:960px;margin:auto}h1{color:#07152F}table{width:100%;border-collapse:collapse;margin:16px 0}th,td{border:1px solid #cbd5e1;padding:6px 10px;text-align:start;font-size:12px}th{background:#f1f5f9}.note{background:#fef3c7;padding:10px;border-radius:6px;font-size:12px}</style></head>
<body><h1>${res.spec.name} (${res.spec.implementationStatus})</h1>
<p><strong>${t.equation}:</strong> ${res.equationText}<br/><strong>${t.reference}:</strong> ${res.spec.reference}</p>
<table><thead><tr><th>Variable</th><th>Coef</th><th>SE</th><th>t/z</th><th>p-value</th><th>95% CI</th></tr></thead><tbody>${coefRows}</tbody></table>
<p><strong>${t.interpretation}:</strong> ${res.interpretation}</p>
<p class="note"><strong>${t.robustness}:</strong> ${res.robustnessNote}</p>
</body></html>`;
    downloadFile(html, `${res.spec.id}_report.html`, 'text/html;charset=utf-8');
    flash('HTML/Print-PDF report exported');
  };

  const handleCreateDocx = async (res: AdvancedModelResult) => {
    if (!onCreateDocument) return;
    const html = `<h1>${res.spec.name}</h1><p><b>${t.equation}:</b> ${res.equationText}<br/><b>${t.reference}:</b> ${res.spec.reference}<br/><b>Status:</b> ${res.spec.implementationStatus}</p>
    <h2>Estimation Results (n = ${res.nObs})</h2>
    <table border="1" cellpadding="6"><tr><th>Variable</th><th>Coef</th><th>SE</th><th>t/z</th><th>p</th><th>95% CI</th></tr>
    ${res.coefficients.map((c) => `<tr><td>${c.variable}</td><td>${c.coef.toFixed(4)}${c.stars}</td><td>${c.se.toFixed(4)}</td><td>${c.stat.toFixed(3)}</td><td>${c.pValue.toFixed(4)}</td><td>[${c.ciLow.toFixed(3)}, ${c.ciHigh.toFixed(3)}]</td></tr>`).join('')}
    </table>
    <p><b>${t.interpretation}:</b> ${res.interpretation}</p>
    <p><b>${t.robustness}:</b> ${res.robustnessNote}</p>`;
    const doc: DocxContent = {
      html,
      headerText: `SmartOffice+ • ${res.spec.shortTag}`,
      footerText: `${res.spec.reference} (${res.spec.implementationStatus})`,
      showPageNumbers: true,
      margins: 'normal',
      direction: isRtl ? 'rtl' : 'ltr',
      pageSize: 'A4',
      orientation: 'portrait',
    };
    await onCreateDocument(`${res.spec.shortTag} — Econometric Report`, 'docx', doc);
    flash('DOCX sent to Smart Writer');
  };

  const handleCreatePptx = async (res: AdvancedModelResult) => {
    if (!onCreateDocument) return;
    const summaryBullets = res.metrics.slice(0, 5).map((m) => `${m.label}: ${m.value}`);
    const deck: PptxContent = {
      theme: 'corporate',
      direction: isRtl ? 'rtl' : 'ltr',
      slides: [
        {
          id: `adv-s1-${Date.now()}`,
          title: res.spec.name,
          subtitle: `${res.spec.reference} • ${res.spec.implementationStatus}`,
          bullets: [`${t.equation}: ${res.equationText}`, `n = ${res.nObs}`],
          layout: 'title',
          notes: `${res.spec.name} — ${res.spec.reference}`,
        },
        {
          id: `adv-s2-${Date.now()}`,
          title: 'Key Statistics & Diagnostics',
          bullets: [...summaryBullets, res.interpretation],
          layout: 'bullets',
          notes: res.robustnessNote,
        },
      ],
    };
    await onCreateDocument(`${res.spec.shortTag} — Presentation`, 'pptx', deck);
    flash('PPTX sent to Smart Slides');
  };

  const copyText = (text: string, label: string) => {
    void navigator.clipboard?.writeText(text);
    flash(`${label} copied`);
  };

  return (
    <div ref={rootRef} dir={isRtl ? 'rtl' : 'ltr'} className="space-y-4 text-slate-900 dark:text-slate-100">
      {/* Header */}
      <div className="rounded-xl bg-gradient-to-r from-[#07152F] via-[#0B2559] to-[#1677FF] text-white p-4 flex flex-wrap items-center justify-between gap-3">
        <div>
          <div className="flex items-center gap-2">
            <Sparkles className="w-4 h-4 text-[#F5B942]" />
            <h3 className="text-sm font-bold">{t.heading}</h3>
          </div>
          <p className="text-[11px] text-sky-100/90 mt-0.5">{t.subtitle}</p>
          <div className="flex flex-wrap items-center gap-2 mt-2 text-[10px]">
            <span className="px-2 py-0.5 rounded bg-white/15 font-semibold">{counts.total} Total Specs</span>
            <span className="px-2 py-0.5 rounded bg-emerald-500/30 font-semibold">{counts.impl} Implemented</span>
            <span className="px-2 py-0.5 rounded bg-amber-500/30 font-semibold">{counts.exp} Experimental Proxies</span>
            <span className="px-2 py-0.5 rounded bg-sky-400/25 font-semibold">{agents.length || 12} AI Agents</span>
          </div>
        </div>
        <div className="flex items-center gap-1.5">
          {(['ar', 'en', 'fr'] as AdvLang[]).map((l) => (
            <button
              key={l}
              type="button"
              onClick={() => setLang(l)}
              className={`px-2.5 py-1 rounded text-[11px] font-semibold transition ${
                lang === l ? 'bg-[#F5B942] text-[#07152F]' : 'bg-white/15 text-white hover:bg-white/25'
              }`}
            >
              {l === 'ar' ? 'العربية' : l === 'en' ? 'English' : 'Français'}
            </button>
          ))}
        </div>
      </div>

      {/* Transparency banner */}
      <div className="flex items-start gap-2 rounded-lg border border-amber-300/60 bg-amber-50 dark:bg-amber-950/30 px-3 py-2 text-[11px] text-amber-900 dark:text-amber-200">
        <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
        <span>{t.runtimeNotice}</span>
      </div>

      {/* Inline Data Upload Panel — always shown immediately when no valid sheet data */}
      {(!hasValidData || showUploadPrompt) && (
        <EconometricDataUploadPrompt
          onImportWorkbook={onImportWorkbook}
          onLoaded={({ sheetName, rows, cols }) => {
            setShowUploadPrompt(false);
            setSelectedYColIdx(null);
            setSelectedXColIdx(null);
            setErrorMsg(null);
            flash(`Loaded ${sheetName} (${rows}×${cols}) into Active Sheet`);
          }}
        />
      )}

      {/* Toast & Error */}
      {toast && (
        <div className="rounded-lg bg-emerald-600 text-white text-xs font-medium px-3 py-1.5 inline-flex items-center gap-1.5">
          <CheckCircle2 className="w-3.5 h-3.5" /> {toast}
        </div>
      )}
      {errorMsg && (
        <div className="rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs px-3 py-2">
          {errorMsg}
        </div>
      )}

      {/* Navigation Tabs */}
      <div className="flex flex-wrap gap-1.5 border-b border-slate-200 dark:border-slate-700 pb-2">
        {[
          { id: 'registry' as LabTab, label: t.tabRegistry, icon: <Layers className="w-3.5 h-3.5" /> },
          { id: 'results' as LabTab, label: result ? `${t.tabResults} (${result.spec.shortTag})` : t.tabResults, icon: <Table2 className="w-3.5 h-3.5" /> },
          { id: 'charts' as LabTab, label: t.tabCharts, icon: <Network className="w-3.5 h-3.5" /> },
          { id: 'auto10' as LabTab, label: t.tabAuto, icon: <Wand2 className="w-3.5 h-3.5" /> },
          { id: 'agents' as LabTab, label: t.tabAgents, icon: <Bot className="w-3.5 h-3.5" /> },
        ].map((item) => (
          <button
            key={item.id}
            type="button"
            onClick={() => setTab(item.id)}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition ${
              tab === item.id
                ? 'bg-[#07152F] text-white dark:bg-sky-600'
                : 'bg-slate-100 text-slate-700 hover:bg-slate-200 dark:bg-slate-800 dark:text-slate-200'
            }`}
          >
            {item.icon} {item.label}
          </button>
        ))}
      </div>

      {/* TAB 1: REGISTRY & ESTIMATION */}
      {tab === 'registry' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
          <div className="lg:col-span-8 space-y-3">
            {/* Domain selector */}
            <div className="flex flex-wrap gap-1.5">
              {DOMAIN_META.map((dm) => (
                <button
                  key={dm.id}
                  type="button"
                  onClick={() => {
                    setDomain(dm.id);
                    setQuery('');
                  }}
                  className={`px-2.5 py-1.5 rounded-lg text-[11px] font-semibold transition ${
                    domain === dm.id && !query.trim()
                      ? 'bg-indigo-600 text-white'
                      : 'bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200'
                  }`}
                >
                  {dm[lang]}
                </button>
              ))}
            </div>

            {/* Search & Status filter */}
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative flex-1 min-w-[200px]">
                <Search className="w-3.5 h-3.5 absolute top-2.5 start-2.5 text-slate-400" />
                <input
                  value={query}
                  onChange={(e) => setQuery(e.target.value)}
                  placeholder={t.search}
                  className="w-full ps-8 pe-3 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                />
              </div>
              {(['all', 'implemented', 'experimental'] as const).map((st) => (
                <button
                  key={st}
                  type="button"
                  onClick={() => setStatusFilter(st)}
                  className={`px-2.5 py-1.5 rounded-lg text-[11px] font-semibold border transition ${
                    statusFilter === st
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white dark:bg-slate-900 border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-300'
                  }`}
                >
                  {st === 'all' ? t.allStatus : st === 'implemented' ? t.implemented : t.experimental}
                </button>
              ))}
            </div>

            {/* Model list */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-2 max-h-[420px] overflow-y-auto pe-1">
              {filteredModels.map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => setSelectedId(m.id)}
                  className={`text-start p-2.5 rounded-lg border transition ${
                    selectedSpec.id === m.id
                      ? 'border-indigo-600 bg-indigo-50/70 dark:bg-indigo-950/40 ring-1 ring-indigo-500'
                      : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 hover:border-slate-400'
                  }`}
                >
                  <div className="flex items-center justify-between gap-1">
                    <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-slate-900 text-white">{m.shortTag}</span>
                    <StatusBadge status={m.implementationStatus} lang={lang} />
                  </div>
                  <div className="text-xs font-semibold mt-1 text-slate-900 dark:text-slate-100">
                    {lang === 'ar' ? m.arabicName : m.name}
                  </div>
                  <div className="text-[10px] text-slate-500 truncate mt-0.5">{m.reference}</div>
                </button>
              ))}
            </div>
          </div>

          {/* Spec card */}
          <div className="lg:col-span-4 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900/70 p-4 space-y-3 h-fit">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold px-2 py-0.5 rounded bg-[#07152F] text-white">{selectedSpec.shortTag}</span>
              <StatusBadge status={selectedSpec.implementationStatus} lang={lang} />
            </div>
            <div>
              <h4 className="text-sm font-bold">{selectedSpec.name}</h4>
              <p className="text-xs text-slate-500">{selectedSpec.arabicName}</p>
            </div>
            <div className="p-2.5 rounded-lg bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 space-y-1">
              <div className="text-[10px] font-bold uppercase text-slate-500">{t.equation}</div>
              <div className="text-xs font-mono text-indigo-700 dark:text-sky-300 break-words">{selectedSpec.equation}</div>
            </div>
            <div className="text-[11px] space-y-1.5">
              <div><strong>{t.reference}:</strong> {selectedSpec.reference}</div>
              <div><strong>{t.assumptions}:</strong> {selectedSpec.assumptions}</div>
            </div>
            <div className="p-2.5 rounded-lg bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-[10px] space-y-1">
              <div className="font-bold text-slate-500 uppercase">{t.pkgs}</div>
              <div><span className="font-semibold text-blue-600">R:</span> <code>{selectedSpec.rPackage}</code></div>
              <div><span className="font-semibold text-emerald-600">Python:</span> <code>{selectedSpec.pyPackage}</code></div>
              <div><span className="font-semibold text-orange-600">Rust:</span> <code>{selectedSpec.rustCrate}</code></div>
            </div>

            {(selectedSpec.id.includes('q') || selectedSpec.id.includes('mmqr')) && (
              <div className="text-[11px] space-y-1">
                <div className="flex justify-between">
                  <span className="font-semibold">Quantile τ</span>
                  <strong>{tau.toFixed(2)}</strong>
                </div>
                <input
                  type="range"
                  min="0.1"
                  max="0.9"
                  step="0.05"
                  value={tau}
                  onChange={(e) => setTau(Number(e.target.value))}
                  className="w-full accent-indigo-600"
                />
              </div>
            )}

            <div className="p-2.5 rounded-lg bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-[11px] space-y-2">
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold uppercase text-[10px] text-slate-500">
                  {lang === 'ar' ? 'بيانات الورقة النشطة' : 'Active Sheet Variables'}
                </span>
                <span className={`font-semibold text-[10px] px-1.5 py-0.5 rounded ${hasValidData ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300' : 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300'}`}>
                  {effectiveCols.length} cols • n={activeObs}
                </span>
              </div>
              {effectiveCols.length > 0 ? (
                <div className="grid grid-cols-1 gap-1.5">
                  <label className="flex items-center gap-2 text-[10.5px]">
                    <span className="w-16 font-semibold text-slate-600 dark:text-slate-300 shrink-0">Y (Dep.)</span>
                    <select
                      value={effectiveCols[0].colIdx}
                      onChange={(e) => setSelectedYColIdx(Number(e.target.value))}
                      className="flex-1 min-w-0 px-2 py-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px]"
                    >
                      {numericCols.map((c) => (
                        <option key={c.colIdx} value={c.colIdx}>
                          {c.name} (n={c.values.length})
                        </option>
                      ))}
                    </select>
                  </label>
                  {numericCols.length >= 2 && (
                    <label className="flex items-center gap-2 text-[10.5px]">
                      <span className="w-16 font-semibold text-slate-600 dark:text-slate-300 shrink-0">X (Indep.)</span>
                      <select
                        value={effectiveCols[1]?.colIdx ?? ''}
                        onChange={(e) => setSelectedXColIdx(Number(e.target.value))}
                        className="flex-1 min-w-0 px-2 py-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px]"
                      >
                        {numericCols
                          .filter((c) => c.colIdx !== effectiveCols[0].colIdx)
                          .map((c) => (
                            <option key={c.colIdx} value={c.colIdx}>
                              {c.name} (n={c.values.length})
                            </option>
                          ))}
                      </select>
                    </label>
                  )}
                </div>
              ) : (
                <div className="text-[10.5px] text-rose-600 dark:text-rose-400">
                  {lang === 'ar' ? 'لا توجد أعمدة رقمية في الورقة النشطة.' : 'No numeric columns detected yet.'}
                </div>
              )}
              <button
                type="button"
                onClick={() => setShowUploadPrompt((prev) => !prev)}
                className="text-[10.5px] font-semibold text-indigo-600 dark:text-sky-400 hover:underline"
              >
                {showUploadPrompt
                  ? (lang === 'ar' ? 'إخفاء مربع التحميل' : 'Hide Upload Panel')
                  : (lang === 'ar' ? 'استيراد / تبديل ملف بيانات (CSV / XLSX)' : 'Upload / Replace Dataset (CSV / XLSX)')}
              </button>
            </div>

            <button
              type="button"
              onClick={() => handleEstimate(selectedSpec.id, true)}
              className="w-full inline-flex items-center justify-center gap-2 py-2.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold transition cursor-pointer"
            >
              <Play className="w-3.5 h-3.5" /> {t.estimate}
            </button>
            <button
              type="button"
              onClick={handleRunAuto10}
              className="w-full inline-flex items-center justify-center gap-2 py-2 rounded-lg bg-[#07152F] hover:bg-slate-800 text-white text-xs font-semibold transition cursor-pointer"
            >
              <Wand2 className="w-3.5 h-3.5 text-[#F5B942]" /> {t.runAuto}
            </button>
            {errorMsg && (
              <div className="rounded-lg bg-rose-50 dark:bg-rose-950/50 border border-rose-300 dark:border-rose-800 text-rose-800 dark:text-rose-200 text-[11px] px-2.5 py-2 leading-relaxed">
                <strong>{lang === 'ar' ? 'تنبيه: ' : 'Notice: '}</strong>{errorMsg}
              </div>
            )}
            {result && !errorMsg && (
              <button
                type="button"
                onClick={() => setTab('results')}
                className="w-full rounded-lg bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-300 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200 text-[11px] px-2.5 py-1.5 font-semibold text-center hover:bg-emerald-100 transition"
              >
                {lang === 'ar' ? `النتيجة جاهزة: ${result.spec.shortTag} (n=${result.nObs}) ← عرض` : `Result ready: ${result.spec.shortTag} (n=${result.nObs}) → View Tables & Curves`}
              </button>
            )}
          </div>
        </div>
      )}

      {/* TAB 2: TABLES, DIAGNOSTICS & ROBUSTNESS */}
      {tab === 'results' && (
        <div className="space-y-4">
          {!result ? (
            <div className="rounded-xl border border-dashed border-slate-300 p-8 text-center text-xs text-slate-500">
              {t.noResult}
            </div>
          ) : (
            <>
              <div className="flex flex-wrap items-center justify-between gap-2 bg-slate-50 dark:bg-slate-900 p-3 rounded-xl border border-slate-200 dark:border-slate-700">
                <div>
                  <div className="flex items-center gap-2">
                    <span className="text-xs font-bold px-2 py-0.5 rounded bg-[#07152F] text-white">{result.spec.shortTag}</span>
                    <span className="text-sm font-bold">{result.spec.name}</span>
                    <StatusBadge status={result.spec.implementationStatus} lang={lang} />
                  </div>
                  <div className="text-[11px] font-mono text-slate-500 mt-1">{result.equationText} (n = {result.nObs})</div>
                </div>
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => setTab('charts')}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-indigo-600 hover:bg-indigo-700 text-white text-[11px] font-semibold"
                  >
                    <Network className="w-3 h-3" /> Generate / View Curves
                  </button>
                  {onAppendResultSheet && (
                    <button
                      type="button"
                      onClick={() => {
                        const aoa: Array<Array<string | number>> = [
                          ['Model', result.spec.name, 'Status', result.spec.implementationStatus, 'n', result.nObs],
                          ['Equation', result.equationText],
                          ['Reference', result.spec.reference],
                          [],
                          ['Variable', 'Coefficient', 'Std. Error', 't/z-stat', 'p-value', 'CI 95% Low', 'CI 95% High', 'Sig'],
                          ...result.coefficients.map((c) => [
                            c.variable,
                            Number(c.coef.toFixed(5)),
                            Number(c.se.toFixed(5)),
                            Number(c.stat.toFixed(4)),
                            Number(c.pValue.toFixed(5)),
                            Number(c.ciLow.toFixed(5)),
                            Number(c.ciHigh.toFixed(5)),
                            c.stars,
                          ]),
                          [],
                          ['Metric', 'Value'],
                          ...result.metrics.map((m) => [m.label, m.value]),
                        ];
                        onAppendResultSheet(`${result.spec.shortTag}_Results`, aoa);
                        flash(`Saved "${result.spec.shortTag}_Results" tab to Sheet`);
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-teal-600 hover:bg-teal-700 text-white text-[11px] font-semibold"
                    >
                      <FileSpreadsheet className="w-3 h-3" /> Save to Sheet
                    </button>
                  )}
                  <button type="button" onClick={() => copyText(buildTsv(result), 'TSV')} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-slate-200 dark:bg-slate-800 text-[11px] font-semibold">
                    <Copy className="w-3 h-3" /> {t.copyTsv}
                  </button>
                  <button type="button" onClick={() => handleExportXlsx(result)} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-emerald-600 text-white text-[11px] font-semibold">
                    <FileSpreadsheet className="w-3 h-3" /> XLSX
                  </button>
                  <button type="button" onClick={() => handleExportCsv(result)} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-sky-600 text-white text-[11px] font-semibold">
                    <Download className="w-3 h-3" /> CSV
                  </button>
                  <button type="button" onClick={() => handleExportHtmlPdf(result)} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-rose-600 text-white text-[11px] font-semibold">
                    <FileText className="w-3 h-3" /> PDF/HTML
                  </button>
                  {onCreateDocument && (
                    <>
                      <button type="button" onClick={() => void handleCreateDocx(result)} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-blue-700 text-white text-[11px] font-semibold">
                        <FileText className="w-3 h-3" /> DOCX
                      </button>
                      <button type="button" onClick={() => void handleCreatePptx(result)} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-orange-600 text-white text-[11px] font-semibold">
                        <Presentation className="w-3 h-3" /> PPTX
                      </button>
                    </>
                  )}
                </div>
              </div>

              {/* Metrics strip */}
              <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-6 gap-2">
                {result.metrics.map((m, i) => (
                  <div key={i} className="rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 p-2.5">
                    <div className="text-[10px] text-slate-500">{m.label}</div>
                    <div className="text-xs font-bold mt-0.5">{m.value}</div>
                  </div>
                ))}
              </div>

              {/* Coefficients table */}
              <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-700">
                <table className="w-full text-xs">
                  <thead className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200">
                    <tr>
                      <th className="px-3 py-2 text-start">Variable</th>
                      <th className="px-3 py-2 text-end">Coef</th>
                      <th className="px-3 py-2 text-end">Std. Error</th>
                      <th className="px-3 py-2 text-end">t / z</th>
                      <th className="px-3 py-2 text-end">p-value</th>
                      <th className="px-3 py-2 text-end">95% CI</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 dark:divide-slate-800 bg-white dark:bg-slate-950">
                    {result.coefficients.map((c, i) => (
                      <tr key={i} className="hover:bg-slate-50 dark:hover:bg-slate-900/50">
                        <td className="px-3 py-1.5 font-medium">{c.variable}</td>
                        <td className="px-3 py-1.5 text-end font-mono font-bold">
                          {c.coef.toFixed(4)}
                          <span className="text-rose-600 ms-0.5">{c.stars}</span>
                        </td>
                        <td className="px-3 py-1.5 text-end font-mono text-slate-500">{c.se.toFixed(4)}</td>
                        <td className="px-3 py-1.5 text-end font-mono">{c.stat.toFixed(3)}</td>
                        <td className="px-3 py-1.5 text-end font-mono">{c.pValue < 0.0001 ? '<0.0001' : c.pValue.toFixed(4)}</td>
                        <td className="px-3 py-1.5 text-end font-mono text-[11px] text-slate-500">[{c.ciLow.toFixed(3)}, {c.ciHigh.toFixed(3)}]</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Extra specialized tables */}
              {result.extraTables.map((et, ti) => (
                <div key={ti} className="space-y-1.5">
                  <h4 className="text-xs font-bold text-slate-700 dark:text-slate-200">{et.title}</h4>
                  <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-700">
                    <table className="w-full text-[11px]">
                      <thead className="bg-slate-100 dark:bg-slate-800">
                        <tr>
                          {et.columns.map((col, ci) => (
                            <th key={ci} className="px-2.5 py-1.5 text-start font-semibold">{col}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200 dark:divide-slate-800 bg-white dark:bg-slate-950">
                        {et.rows.map((r, ri) => (
                          <tr key={ri}>
                            {r.map((cell, ci) => (
                              <td key={ci} className="px-2.5 py-1.5 font-mono">{cell}</td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              ))}

              {/* Diagnostics */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                {result.diagnostics.map((d, i) => (
                  <div key={i} className="rounded-lg border border-slate-200 dark:border-slate-700 p-2.5 bg-white dark:bg-slate-900 flex items-start justify-between gap-2">
                    <div>
                      <div className="text-xs font-bold">{d.test}</div>
                      <div className="text-[11px] text-slate-500 mt-0.5">{d.detail}</div>
                    </div>
                    <div className="text-end shrink-0">
                      <span className={`text-[10px] font-bold px-1.5 py-0.5 rounded uppercase ${
                        d.verdict === 'pass' ? 'bg-emerald-100 text-emerald-800'
                          : d.verdict === 'warn' ? 'bg-amber-100 text-amber-800'
                          : d.verdict === 'fail' ? 'bg-rose-100 text-rose-800'
                          : 'bg-sky-100 text-sky-800'
                      }`}>{d.verdict}</span>
                      <div className="text-[10px] font-mono text-slate-500 mt-1">{d.stat} | p={d.pValue}</div>
                    </div>
                  </div>
                ))}
              </div>

              {/* Interpretation & Robustness */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                <div className="rounded-xl border border-indigo-200 dark:border-indigo-900 bg-indigo-50/60 dark:bg-indigo-950/30 p-3 text-xs space-y-1">
                  <div className="font-bold text-indigo-900 dark:text-indigo-200 flex items-center gap-1.5">
                    <Sparkles className="w-3.5 h-3.5" /> {t.interpretation}
                  </div>
                  <p className="leading-relaxed text-slate-700 dark:text-slate-200">{result.interpretation}</p>
                </div>
                <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900 p-3 text-xs space-y-1">
                  <div className="font-bold text-slate-800 dark:text-slate-100 flex items-center gap-1.5">
                    <Activity className="w-3.5 h-3.5 text-emerald-600" /> {t.robustness}
                  </div>
                  <p className="leading-relaxed text-slate-600 dark:text-slate-300">{result.robustnessNote}</p>
                </div>
              </div>
              {/* Embedded Generated Curves right below the Tables & Interpretation */}
              <div className="space-y-2 pt-2 border-t border-slate-200 dark:border-slate-700">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-bold text-slate-800 dark:text-slate-100 flex items-center gap-1.5">
                    <Network className="w-3.5 h-3.5 text-indigo-600" />
                    {lang === 'ar' ? 'المنحنيات والرسوم المولّدة تلقائياً من بيانات الشيت' : 'Generated Curves & Diagnostic Visuals (from Active Sheet Data)'}
                  </h4>
                  <button
                    type="button"
                    onClick={() => setTab('charts')}
                    className="text-[11px] font-semibold text-indigo-600 hover:underline"
                  >
                    {lang === 'ar' ? 'فتح بملء العرض ←' : 'Open Full View →'}
                  </button>
                </div>
                <AdvancedChartsSuite result={result} lang={lang} onSendToSlides={onSendCurveToSlides} />
              </div>
            </>
          )}
        </div>
      )}

      {/* TAB 3: SPILLOVER, HEATMAP & QUANTILE CURVES */}
      {tab === 'charts' && (
        result ? (
          <AdvancedChartsSuite result={result} lang={lang} onSendToSlides={onSendCurveToSlides} />
        ) : (
          <div className="rounded-xl border border-dashed border-slate-300 p-8 text-center text-xs text-slate-500">
            {t.noResult}
          </div>
        )
      )}

      {/* TAB 4: 10-STEP AUTO PIPELINE */}
      {tab === 'auto10' && (
        <div className="space-y-3">
          <button
            type="button"
            onClick={handleRunAuto10}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-[#07152F] hover:bg-slate-800 text-white text-xs font-bold"
          >
            <Wand2 className="w-4 h-4 text-[#F5B942]" /> {t.runAuto}
          </button>
          <div className="space-y-2">
            {autoSteps.map((s) => (
              <div key={s.step} className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 px-3 py-2.5">
                <div className="flex items-start gap-2.5">
                  <span className={`w-6 h-6 rounded-full text-[11px] font-bold flex items-center justify-center shrink-0 ${
                    s.status === 'done' ? 'bg-emerald-100 text-emerald-800' : 'bg-amber-100 text-amber-800'
                  }`}>{s.step}</span>
                  <div>
                    <div className="text-xs font-bold">{s.title}</div>
                    <div className="text-[11px] text-slate-500 font-mono">{s.summary}</div>
                  </div>
                </div>
                {s.modelId && autoModelCache[s.modelId] && (
                  <button
                    type="button"
                    onClick={() => {
                      setResult(autoModelCache[s.modelId!]);
                      setSelectedId(s.modelId!);
                      setTab('results');
                    }}
                    className="px-2.5 py-1 rounded bg-indigo-600 hover:bg-indigo-700 text-white text-[11px] font-semibold"
                  >
                    {t.openStep}
                  </button>
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {/* TAB 5: 12 SPECIALIZED AGENTS & R/PYTHON/RUST SCRIPTS */}
      {tab === 'agents' && (
        <div className="space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2.5">
            {agents.map((ag) => (
              <div key={ag.id} className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 p-3 space-y-1.5">
                <div className="flex items-center justify-between gap-1">
                  <span className="text-xs font-bold text-[#07152F] dark:text-sky-300">{lang === 'ar' ? ag.arabicName : ag.name}</span>
                  <span className="text-[9px] px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 font-semibold">LOCAL</span>
                </div>
                <p className="text-[11px] text-slate-600 dark:text-slate-300 leading-relaxed">{ag.role}</p>
                <div className="flex flex-wrap gap-1 pt-1">
                  {ag.capabilities.map((cap, ci) => (
                    <span key={ci} className="text-[9.5px] px-1.5 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300">
                      {cap}
                    </span>
                  ))}
                </div>
              </div>
            ))}
          </div>

          <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-950 text-slate-100 p-3.5 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-xs font-bold">
                <Code2 className="w-4 h-4 text-[#16C8F4]" />
                <span>Reproducible Local Script — {result ? result.spec.shortTag : selectedSpec.shortTag}</span>
              </div>
              <div className="flex items-center gap-1.5">
                {(['r', 'python', 'rust'] as const).map((sl) => (
                  <button
                    key={sl}
                    type="button"
                    onClick={() => setScriptLang(sl)}
                    className={`px-2.5 py-1 rounded text-[11px] font-semibold uppercase ${
                      scriptLang === sl ? 'bg-[#1677FF] text-white' : 'bg-slate-800 text-slate-300'
                    }`}
                  >
                    {sl}
                  </button>
                ))}
                <button
                  type="button"
                  onClick={() => {
                    const activeScript =
                      result?.scripts[scriptLang] ||
                      runAdvancedEconometricModel({
                        modelId: selectedSpec.id,
                        numericCols: numericCols.length ? numericCols : [{ colIdx: 0, name: 'Y', values: [1, 2, 3, 4, 5, 6] }],
                        periodLabels: periodLabels.length ? periodLabels : ['T1', 'T2', 'T3', 'T4', 'T5', 'T6'],
                        lang,
                      }).scripts[scriptLang];
                    copyText(activeScript, `${scriptLang.toUpperCase()} script`);
                  }}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-emerald-600 text-white text-[11px] font-semibold"
                >
                  <Copy className="w-3 h-3" /> {t.copyScript}
                </button>
              </div>
            </div>
            <pre className="text-[11px] font-mono overflow-x-auto max-h-64 whitespace-pre-wrap text-sky-100 leading-relaxed">
              {result
                ? result.scripts[scriptLang]
                : `// Estimate "${selectedSpec.name}" or click Copy Script to generate reproducible ${scriptLang.toUpperCase()} code.\n// Packages: R=${selectedSpec.rPackage} | Python=${selectedSpec.pyPackage} | Rust=${selectedSpec.rustCrate}`}
            </pre>
          </div>
        </div>
      )}
    </div>
  );
};
