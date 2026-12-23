import React, { useEffect, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Play,
  Download,
  FileText,
  Presentation,
  CheckCircle2,
  AlertTriangle,
  Bot,
  SlidersHorizontal,
  ShieldCheck,
} from 'lucide-react';
import {
  ECONOMIC_MODULES,
  runAutoEconomicAnalysis,
  type AutoEconomicAnalysisResult,
  type EconomicModuleId,
  type NumericSeries,
  type SmartEconomicTable,
} from '../../engines/economicAnalysisEngine';
import type { DocModuleType, DocumentContent, DocxContent, PptxContent } from '../../types/office';

interface EconomicAnalysisCenterProps {
  title: string;
  periodLabels: string[];
  numericCols: NumericSeries[];
  yColIdx?: number;
  xColIdxs?: number[];
  onCreateDocument?: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
  mode: 'auto_economic' | 'economic_modules' | 'smart_tables' | 'economic_agents';
}

interface EcoAgentMeta {
  id: string;
  name: string;
  arabicName: string;
  role: string;
  capabilities: string[];
  primaryEngine: string;
}

export const EconomicAnalysisCenter: React.FC<EconomicAnalysisCenterProps> = ({
  title,
  periodLabels,
  numericCols,
  yColIdx,
  xColIdxs,
  onCreateDocument,
  mode,
}) => {
  const [selectedModule, setSelectedModule] = useState<EconomicModuleId>('growth');
  const [decimals, setDecimals] = useState(2);
  const [lang, setLang] = useState<'ar' | 'en'>('en');
  const [result, setResult] = useState<AutoEconomicAnalysisResult | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [ecoAgents, setEcoAgents] = useState<EcoAgentMeta[]>([]);

  useEffect(() => {
    fetch('/api/sheets-ai/economic-agents')
      .then((r) => (r.ok ? r.json() : null))
      .then((d) => {
        if (d?.agents) setEcoAgents(d.agents);
      })
      .catch(() => undefined);
  }, []);

  const executeAnalysis = (mod: EconomicModuleId = selectedModule) => {
    setErrorMsg(null);
    setStatusMsg(null);
    try {
      const res = runAutoEconomicAnalysis({
        datasetTitle: title,
        periodLabels,
        numericCols,
        selectedModule: mod,
        yColIdx,
        xColIdxs,
        language: lang,
      });
      setResult(res);
      setStatusMsg(
        lang === 'ar'
          ? `تم تنفيذ التحليل الاقتصادي التلقائي (10 وكلاء، ${res.tables.length} جداول منظمة) بدون أي أرقام مختلقة.`
          : `Auto Economic Analysis complete (10 agents, ${res.tables.length} smart tables, zero fabricated values).`
      );
      void fetch('/api/sheets-ai/runs', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          docTitle: title,
          section: 'Auto Economic Analysis',
          method: `10-Agent Economic Pipeline (${mod})`,
          engineUsed: 'SmartOffice+ Deterministic Economic Engine',
          resultsJson: { tables: res.tables.length, qcPass: res.qcChecks.filter((q) => q.status === 'pass').length },
        }),
      }).catch(() => undefined);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Economic analysis failed.');
    }
  };

  const exportTableToExcel = (tbl: SmartEconomicTable) => {
    const aoa = [
      [tbl.title],
      [tbl.unitNote],
      tbl.columns.map((c) => c.label),
      ...tbl.rows.map((r) => tbl.columns.map((c) => r[c.key] ?? '')),
      [],
      ['Interpretation:', tbl.interpretation],
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, tbl.id.slice(0, 28));
    XLSX.writeFile(wb, `${tbl.id}.xlsx`);
  };

  const exportAllToWord = async () => {
    if (!result || !onCreateDocument) return;
    const htmlTables = result.tables
      .map(
        (t) => `<h2>${t.title}</h2><p><em>${t.unitNote}</em></p><table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;width:100%;"><thead><tr>${t.columns
          .map((c) => `<th>${c.label}</th>`)
          .join('')}</tr></thead><tbody>${t.rows
          .map(
            (r) =>
              `<tr>${t.columns
                .map((c) => {
                  const v = r[c.key];
                  if (v === null || v === undefined) return '<td>—</td>';
                  if (typeof v === 'number') return `<td>${c.kind === 'percent' ? `${v.toFixed(decimals)}%` : v.toFixed(decimals)}</td>`;
                  return `<td>${String(v)}</td>`;
                })
                .join('')}</tr>`
          )
          .join('')}</tbody></table><p><strong>Interpretation:</strong> ${t.interpretation}</p>`
      )
      .join('<hr/>');
    await onCreateDocument(`${title} — Economic Tables & Report`, 'docx', {
      html: `<h1>${title} — Smart Economic Analysis Report</h1>${htmlTables}`,
    } as DocxContent);
    setStatusMsg('Sent formatted economic tables & interpretations to Smart Writer (DOCX).');
  };

  const exportToSmartSlides = async () => {
    if (!result || !onCreateDocument) return;
    const slides: PptxContent['slides'] = [
      {
        id: `es-1-${Date.now()}`,
        layout: 'title',
        kicker: 'SmartOffice+ · Auto Economic Analysis (10 Agents)',
        title: `${title} — Economic Briefing`,
        subtitle: `${result.tables.length} Analytical Tables · Quality-Checked Outputs`,
        transition: 'fade',
        notes: 'Compiled deterministically by 10 coordinated economic & statistical agents.',
      },
      ...result.tables.slice(0, 4).map((t, idx) => ({
        id: `es-t-${idx}-${Date.now()}`,
        layout: 'table' as const,
        title: t.title,
        tableData: [
          t.columns.map((c) => c.label),
          ...t.rows.slice(0, 7).map((r) =>
            t.columns.map((c) => {
              const v = r[c.key];
              if (v === null || v === undefined) return '—';
              if (typeof v === 'number') return c.kind === 'percent' ? `${v.toFixed(decimals)}%` : v.toFixed(decimals);
              return String(v);
            })
          ),
        ],
        transition: 'fade' as const,
        notes: t.interpretation,
      })),
    ];
    await onCreateDocument(`${title} — Economic Deck`, 'pptx', {
      theme: 'smartoffice-signature',
      presetId: 'smartoffice-signature',
      aspectRatio: '16:9',
      direction: lang === 'ar' ? 'rtl' : 'ltr',
      slides,
    } as PptxContent);
    setStatusMsg('Exported economic tables deck directly to Smart Slides (PPTX).');
  };

  const exportHtmlPdf = () => {
    if (!result) return;
    const doc = `<!DOCTYPE html><html lang="${lang}" dir="${lang === 'ar' ? 'rtl' : 'ltr'}"><head><meta charset="utf-8"><title>${title} — Economic Report</title><style>body{font-family:system-ui,sans-serif;max-width:980px;margin:32px auto;padding:0 20px;color:#0f172a}table{width:100%;border-collapse:collapse;margin:12px 0;font-size:12px}th,td{border:1px solid #cbd5e1;padding:6px 8px}th{background:#f1f5f9}@media print{button{display:none}}</style></head><body><button onclick="window.print()">Print / Save PDF</button><h1>${title} — Economic Analysis Report</h1>${result.tables
      .map(
        (t) => `<h2>${t.title}</h2><p>${t.unitNote}</p><table><thead><tr>${t.columns
          .map((c) => `<th>${c.label}</th>`)
          .join('')}</tr></thead><tbody>${t.rows
          .map(
            (r) =>
              `<tr>${t.columns
                .map((c) => {
                  const v = r[c.key];
                  return `<td>${typeof v === 'number' ? (c.kind === 'percent' ? `${v.toFixed(decimals)}%` : v.toFixed(decimals)) : v ?? '—'}</td>`;
                })
                .join('')}</tr>`
          )
          .join('')}</tbody></table><p><strong>${lang === 'ar' ? 'التفسير:' : 'Interpretation:'}</strong> ${t.interpretation}</p>`
      )
      .join('')}</body></html>`;
    const blob = new Blob([doc], { type: 'text/html;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${title.replace(/\s+/g, '_')}_economic_report.html`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const cellStyle = (tbl: SmartEconomicTable, colKind: string, val: unknown) => {
    if (typeof val !== 'number') return '';
    if (tbl.highlightRule === 'corr') {
      if (val >= 0.7 && val < 0.999) return 'bg-blue-50 text-blue-800 dark:bg-blue-950/50 dark:text-blue-300';
      if (val <= -0.7) return 'bg-rose-50 text-rose-800 dark:bg-rose-950/50 dark:text-rose-300';
    }
    if (tbl.highlightRule === 'delta' && colKind === 'percent') {
      if (val > 0) return 'text-emerald-700 dark:text-emerald-400 font-semibold';
      if (val < 0) return 'text-rose-700 dark:text-rose-400 font-semibold';
    }
    if (tbl.highlightRule === 'pvalue' && colKind === 'pvalue') {
      if (val < 0.05) return 'bg-emerald-50 text-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-300 font-semibold';
    }
    return '';
  };

  const renderSmartTables = (tables: SmartEconomicTable[]) => (
    <div className="space-y-4">
      {tables.map((t) => (
        <div key={t.id} className="rounded-lg border border-slate-200 dark:border-slate-700 overflow-hidden bg-white dark:bg-slate-900">
          <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-800/70 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-2">
            <div>
              <div className="text-xs font-bold text-slate-900 dark:text-white">{t.title}</div>
              <div className="text-[11px] text-slate-500">{t.unitNote}</div>
            </div>
            <button
              type="button"
              onClick={() => exportTableToExcel(t)}
              className="px-2.5 py-1 text-[11px] rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-700 flex items-center gap-1"
            >
              <Download className="w-3 h-3" /> XLSX
            </button>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead className="bg-slate-100/70 dark:bg-slate-800/40">
                <tr>
                  {t.columns.map((c) => (
                    <th key={c.key} className={`px-3 py-2 font-semibold ${c.kind === 'text' ? 'text-left' : 'text-right'}`}>
                      {c.label}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {t.rows.map((r, rIdx) => (
                  <tr key={rIdx} className="border-t border-slate-100 dark:border-slate-800">
                    {t.columns.map((c) => {
                      const v = r[c.key];
                      const formatted =
                        v === null || v === undefined
                          ? '—'
                          : typeof v === 'number'
                          ? c.kind === 'percent'
                            ? `${v.toFixed(decimals)}%`
                            : c.kind === 'pvalue'
                            ? v.toFixed(Math.max(3, decimals))
                            : v.toFixed(decimals)
                          : String(v);
                      return (
                        <td
                          key={c.key}
                          className={`px-3 py-1.5 ${c.kind === 'text' ? 'text-left font-medium' : 'text-right font-mono tabular-nums'} ${cellStyle(t, c.kind, v)}`}
                        >
                          {formatted}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="px-4 py-2 bg-slate-50/70 dark:bg-slate-950/60 border-t border-slate-200 dark:border-slate-800 text-[11px] text-slate-600 dark:text-slate-300">
            <strong>{lang === 'ar' ? 'التفسير الاقتصادي:' : 'Interpretation:'}</strong> {t.interpretation}
          </div>
        </div>
      ))}
    </div>
  );

  return (
    <div className="space-y-4">
      {/* Shared Controls Bar */}
      <div className="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-slate-200 dark:border-slate-800">
        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Economic Module"
            value={selectedModule}
            onChange={(e) => setSelectedModule(e.target.value as EconomicModuleId)}
            className="h-8 px-2.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
          >
            {ECONOMIC_MODULES.map((m) => (
              <option key={m.id} value={m.id}>{lang === 'ar' ? m.arabicTitle : m.title}</option>
            ))}
          </select>
          <label className="flex items-center gap-1.5 text-xs text-slate-600 dark:text-slate-300">
            <SlidersHorizontal className="w-3.5 h-3.5" /> Decimals:
            <select value={decimals} onChange={(e) => setDecimals(Number(e.target.value))} className="h-8 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
              {[0, 1, 2, 3, 4].map((d) => <option key={d} value={d}>{d}</option>)}
            </select>
          </label>
          <select value={lang} onChange={(e) => setLang(e.target.value as 'ar' | 'en')} className="h-8 px-2 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
            <option value="ar">العربية</option>
            <option value="en">English</option>
          </select>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => executeAnalysis()}
            className="px-3.5 py-1.5 text-xs font-semibold rounded bg-blue-600 hover:bg-blue-500 text-white flex items-center gap-1.5 whitespace-nowrap"
          >
            <Play className="w-3.5 h-3.5" /> AUTO ECONOMIC ANALYSIS
          </button>
          {result && onCreateDocument && (
            <>
              <button type="button" onClick={() => void exportAllToWord()} className="px-2.5 py-1.5 text-xs rounded bg-emerald-700 text-white flex items-center gap-1">
                <FileText className="w-3.5 h-3.5" /> Word
              </button>
              <button type="button" onClick={() => void exportToSmartSlides()} className="px-2.5 py-1.5 text-xs rounded bg-indigo-600 text-white flex items-center gap-1">
                <Presentation className="w-3.5 h-3.5" /> Slides
              </button>
            </>
          )}
          {result && (
            <button type="button" onClick={exportHtmlPdf} className="px-2.5 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1">
              <Download className="w-3.5 h-3.5" /> PDF / HTML
            </button>
          )}
        </div>
      </div>

      {statusMsg && (
        <div className="p-2.5 rounded-lg bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-800 text-xs text-emerald-800 dark:text-emerald-200 flex items-center gap-2">
          <CheckCircle2 className="w-4 h-4 shrink-0" /> {statusMsg}
        </div>
      )}
      {errorMsg && (
        <div className="p-2.5 rounded-lg bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-800 text-xs text-rose-800 dark:text-rose-200 flex items-center gap-2">
          <AlertTriangle className="w-4 h-4 shrink-0" /> {errorMsg}
        </div>
      )}

      {/* Mode 1: 13 Economic Modules Grid */}
      {mode === 'economic_modules' && (
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2.5">
          {ECONOMIC_MODULES.map((m) => (
            <button
              key={m.id}
              type="button"
              onClick={() => {
                setSelectedModule(m.id);
                executeAnalysis(m.id);
              }}
              className={`p-3 rounded-lg border text-left transition ${
                selectedModule === m.id
                  ? 'border-blue-500 bg-blue-50/50 dark:bg-blue-950/30'
                  : 'border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800/50'
              }`}
            >
              <div className="text-xs font-bold text-slate-900 dark:text-white">{m.arabicTitle}</div>
              <div className="text-[11px] text-slate-500">{m.title}</div>
              <div className="text-[10px] font-mono text-blue-700 dark:text-blue-400 mt-1.5">{m.formulaHint}</div>
            </button>
          ))}
        </div>
      )}

      {/* Mode 4: 10 Specialized Economic & Statistical Agents */}
      {mode === 'economic_agents' && (
        <div className="space-y-4">
          <div>
            <h2 className="text-base font-bold flex items-center gap-1.5">
              <Bot className="w-4 h-4 text-indigo-600" />
              SMART AI ECONOMIC &amp; STATISTICAL AGENTS (10 Agents + Coordinator)
            </h2>
            <p className="text-xs text-slate-500">Each agent executes a specialized analytical task deterministically; click AUTO ECONOMIC ANALYSIS to orchestrate all 10 agents across your active worksheet.</p>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
            {ecoAgents.map((ag, idx) => (
              <div key={ag.id} className="p-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold text-slate-900 dark:text-white">{idx + 1}. {ag.name}</span>
                  <span className="text-[10px] font-mono text-emerald-600">READY</span>
                </div>
                <div className="text-[11px] text-blue-600 dark:text-blue-400">{ag.arabicName}</div>
                <p className="text-[11px] text-slate-500 mt-1">{ag.role}</p>
                <div className="text-[10px] text-slate-400 mt-1">{ag.capabilities.join(' · ')}</div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* QC Audit + Coordinated Agent Pipeline Log (when result exists) */}
      {result && (
        <>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700">
              <div className="text-xs font-bold flex items-center gap-1.5 mb-2">
                <ShieldCheck className="w-4 h-4 text-emerald-600" /> Smart Quality Control Agent Audit
              </div>
              <div className="space-y-1.5 text-[11px]">
                {result.qcChecks.map((qc) => (
                  <div key={qc.id} className="flex items-start gap-2">
                    <span className={`font-mono uppercase font-bold ${qc.status === 'pass' ? 'text-emerald-600' : qc.status === 'warn' ? 'text-amber-600' : 'text-rose-600'}`}>
                      [{qc.status}]
                    </span>
                    <div><strong>{qc.label}:</strong> {qc.detail}</div>
                  </div>
                ))}
              </div>
            </div>
            <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-700">
              <div className="text-xs font-bold mb-2">Coordinator Run Log ({result.agentPipelineLog.length} Agents)</div>
              <div className="space-y-1 text-[11px] max-h-40 overflow-y-auto">
                {result.agentPipelineLog.map((log, i) => (
                  <div key={i} className="flex items-center gap-1.5">
                    <CheckCircle2 className="w-3 h-3 text-emerald-500 shrink-0" />
                    <span className="font-semibold">{log.agent}:</span>
                    <span className="text-slate-500 truncate">{log.summary}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>

          {renderSmartTables(result.tables)}
        </>
      )}

      {!result && mode !== 'economic_agents' && (
        <div className="p-6 rounded-lg border border-dashed border-slate-300 dark:border-slate-700 text-center text-xs text-slate-500">
          Click <strong>AUTO ECONOMIC ANALYSIS</strong> (or select any of the 13 economic modules) to generate formatted tables, YoY growth rates, diagnostics, scenarios, and quality control audits from your real worksheet data.
        </div>
      )}
    </div>
  );
};
