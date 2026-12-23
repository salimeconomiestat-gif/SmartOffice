import React, { useEffect, useMemo, useState } from 'react';
import {
  BarChart3,
  Sparkles,
  Presentation,
  TrendingUp,
  AlertTriangle,
} from 'lucide-react';
import type {
  DocModuleType,
  DocumentContent,
  DocumentSummary,
  PptxContent,
  XlsxContent,
} from '../types/office';
import { colIndexToLetter, evaluateCell, makeCellRef } from '../engines/formulaEngine';
import { computeDescriptiveStats } from '../engines/econometricsEngine';

interface BiDashboardStudioProps {
  documents: DocumentSummary[];
  aiModel: string;
  onCreateDoc: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
}

interface ParsedRow {
  label: string;
  category: string;
  v1: number;
  v2: number;
  delta: number;
  pct: number;
}

export const BiDashboardStudio: React.FC<BiDashboardStudioProps> = ({
  documents,
  aiModel,
  onCreateDoc,
}) => {
  const xlsxDocs = useMemo(() => documents.filter((d) => d.type === 'xlsx'), [documents]);
  const [selectedDocId, setSelectedDocId] = useState<string>('');
  const [loadedTitle, setLoadedTitle] = useState<string>('');
  const [xlsx, setXlsx] = useState<XlsxContent | null>(null);
  const [categoryFilter, setCategoryFilter] = useState<string>('ALL');

  const [aiBrief, setAiBrief] = useState<{ briefing: string; risks: string[]; actions: string[] } | null>(null);
  const [aiBusy, setAiBusy] = useState(false);

  useEffect(() => {
    if (!selectedDocId && xlsxDocs.length > 0) {
      setSelectedDocId(xlsxDocs[0].id);
    }
  }, [xlsxDocs, selectedDocId]);

  useEffect(() => {
    if (!selectedDocId) return;
    fetch(`/api/documents/${encodeURIComponent(selectedDocId)}`)
      .then((r) => r.json())
      .then((d) => {
        if (d.document?.content) {
          setXlsx(d.document.content as XlsxContent);
          setLoadedTitle(d.document.title || 'Workbook');
          setCategoryFilter('ALL');
          setAiBrief(null);
        }
      })
      .catch(() => {});
  }, [selectedDocId]);

  const parsedModel = useMemo(() => {
    const sheet = xlsx?.sheets?.[0];
    if (!sheet) return null;
    const namedRanges = xlsx?.namedRanges || [];
    const headerLabel = String(evaluateCell('A1', sheet.cells, new Set(), namedRanges) || 'Segment');
    const h1 = String(evaluateCell('B1', sheet.cells, new Set(), namedRanges) || 'Baseline');
    const h2 = String(evaluateCell('C1', sheet.cells, new Set(), namedRanges) || 'Forecast');

    const rows: ParsedRow[] = [];
    for (let r = 2; r <= 20; r++) {
      const lbl = String(evaluateCell(makeCellRef(0, r), sheet.cells, new Set(), namedRanges) || '').trim();
      if (!lbl || /total/i.test(lbl)) continue;
      const v1 = Number(evaluateCell(makeCellRef(1, r), sheet.cells, new Set(), namedRanges));
      const v2 = Number(evaluateCell(makeCellRef(2, r), sheet.cells, new Set(), namedRanges));
      const cat = String(evaluateCell(makeCellRef(5, r), sheet.cells, new Set(), namedRanges) || 'Standard').trim();
      if (!Number.isFinite(v1) && !Number.isFinite(v2)) continue;
      const a = Number.isFinite(v1) ? v1 : 0;
      const b = Number.isFinite(v2) ? v2 : a;
      const delta = b - a;
      const pct = a !== 0 ? ((b - a) / Math.abs(a)) * 100 : 0;
      rows.push({ label: lbl, category: cat || 'Standard', v1: a, v2: b, delta, pct });
    }
    return { headerLabel, h1, h2, rows };
  }, [xlsx]);

  const categories = useMemo(() => {
    if (!parsedModel) return [];
    return Array.from(new Set(parsedModel.rows.map((r) => r.category)));
  }, [parsedModel]);

  const filteredRows = useMemo(() => {
    if (!parsedModel) return [];
    if (categoryFilter === 'ALL') return parsedModel.rows;
    return parsedModel.rows.filter((r) => r.category === categoryFilter);
  }, [parsedModel, categoryFilter]);

  const kpis = useMemo(() => {
    if (!filteredRows.length) return null;
    const sum1 = filteredRows.reduce((a, r) => a + r.v1, 0);
    const sum2 = filteredRows.reduce((a, r) => a + r.v2, 0);
    const delta = sum2 - sum1;
    const growthPct = sum1 !== 0 ? (delta / Math.abs(sum1)) * 100 : 0;
    const stats = computeDescriptiveStats(filteredRows.map((r) => r.v2), 'Forecast');
    const top = [...filteredRows].sort((a, b) => b.v2 - a.v2)[0];
    return { sum1, sum2, delta, growthPct, stats, top };
  }, [filteredRows]);

  const runAiBriefing = async () => {
    if (!parsedModel || !kpis) return;
    setAiBusy(true);
    try {
      const kpiSummary = [
        `Dataset: ${loadedTitle} (${categoryFilter})`,
        `${parsedModel.h1} Total: ${kpis.sum1.toFixed(2)}, ${parsedModel.h2} Total: ${kpis.sum2.toFixed(2)}, Net Delta: ${kpis.delta.toFixed(2)} (${kpis.growthPct.toFixed(1)}%)`,
        `Outliers (1.5xIQR): ${kpis.stats.outlierValues.length ? kpis.stats.outlierValues.join(', ') : 'None'}`,
        ...filteredRows.map((r) => `- ${r.label} [${r.category}]: ${r.v1} -> ${r.v2} (${r.pct.toFixed(1)}%)`),
      ].join('\n');
      const res = await fetch('/api/ai/bi/brief', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ kpiSummary, model: aiModel }),
      });
      const data = await res.json();
      if (res.ok) setAiBrief(data);
    } finally {
      setAiBusy(false);
    }
  };

  const exportBiToPptx = async () => {
    if (!parsedModel || !kpis) return;
    const pptx: PptxContent = {
      theme: 'slate',
      direction: 'ltr',
      slides: [
        {
          id: `bi-1-${Date.now()}`,
          layout: 'title',
          title: `${loadedTitle} — Executive BI Briefing`,
          subtitle: `${parsedModel.h2}: ${kpis.sum2.toFixed(1)} (${kpis.growthPct >= 0 ? '+' : ''}${kpis.growthPct.toFixed(1)}% vs ${parsedModel.h1})`,
          notes: 'Generated from live SmartOffice+ Smart Analytics.',
        },
        {
          id: `bi-2-${Date.now()}`,
          layout: 'chart',
          title: `${parsedModel.h2} by ${parsedModel.headerLabel}`,
          chartData: {
            title: parsedModel.h2,
            seriesName: parsedModel.h2,
            chartType: 'column',
            labels: filteredRows.map((r) => r.label),
            values: filteredRows.map((r) => Number(r.v2.toFixed(2))),
          },
          notes: `Top performer: ${kpis.top.label} at ${kpis.top.v2.toFixed(2)}.`,
        },
        {
          id: `bi-3-${Date.now()}`,
          layout: 'table',
          title: 'Segment Variance Breakdown',
          tableData: [
            [parsedModel.headerLabel, parsedModel.h1, parsedModel.h2, 'Delta', 'Growth %'],
            ...filteredRows.map((r) => [
              r.label,
              r.v1.toFixed(1),
              r.v2.toFixed(1),
              r.delta.toFixed(1),
              `${r.pct.toFixed(1)}%`,
            ]),
          ],
          notes: '',
        },
      ],
    };
    await onCreateDoc(`${loadedTitle} — BI Deck`, 'pptx', pptx);
  };

  const maxBar = Math.max(1, ...filteredRows.flatMap((r) => [r.v1, r.v2]));
  const totalV2 = Math.max(1, filteredRows.reduce((a, r) => a + Math.max(0, r.v2), 0));
  const palette = ['#2563eb', '#059669', '#0f172a', '#d97706', '#7c3aed', '#dc2626'];
  let cum = 0;
  const donutSlices = filteredRows
    .map((r, i) => {
      const start = (cum / totalV2) * 100;
      cum += Math.max(0, r.v2);
      const end = (cum / totalV2) * 100;
      return `${palette[i % palette.length]} ${start.toFixed(1)}% ${end.toFixed(1)}%`;
    })
    .join(', ');

  return (
    <div className="flex-1 flex flex-col min-h-0 bg-slate-50 dark:bg-slate-950 overflow-y-auto">
      {/* Top Toolbar */}
      <div className="px-6 py-4 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <BarChart3 className="w-5 h-5 text-blue-600" />
          <div>
            <h1 className="text-sm font-semibold text-slate-900 dark:text-white">
              Business Intelligence Dashboard Studio
            </h1>
            <p className="text-xs text-slate-500">
              Live KPI cards, multi-chart drilldown, outlier telemetry, and AI briefings from Excel models.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 text-xs">
          <select
            value={selectedDocId}
            onChange={(e) => setSelectedDocId(e.target.value)}
            className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
          >
            {xlsxDocs.map((d) => (
              <option key={d.id} value={d.id}>
                Source: {d.title}
              </option>
            ))}
          </select>

          <select
            value={categoryFilter}
            onChange={(e) => setCategoryFilter(e.target.value)}
            className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
          >
            <option value="ALL">All Categories</option>
            {categories.map((c) => (
              <option key={c} value={c}>{c}</option>
            ))}
          </select>

          <button
            type="button"
            onClick={runAiBriefing}
            disabled={aiBusy || !kpis}
            className="flex items-center gap-1.5 h-8 px-3 rounded bg-blue-600 text-white font-medium hover:bg-blue-500 disabled:opacity-50 whitespace-nowrap"
          >
            <Sparkles className="w-3.5 h-3.5" />
            {aiBusy ? 'Analyzing...' : 'AI Trend Briefing'}
          </button>

          <button
            type="button"
            onClick={exportBiToPptx}
            disabled={!kpis}
            className="flex items-center gap-1.5 h-8 px-3 rounded bg-slate-900 dark:bg-slate-800 text-white font-medium whitespace-nowrap"
          >
            <Presentation className="w-3.5 h-3.5" />
            Export BI Deck (.pptx)
          </button>
        </div>
      </div>

      {!parsedModel || !kpis ? (
        <div className="flex-1 flex items-center justify-center text-xs text-slate-400">
          Select an Excel workbook with tabular rows (Col A labels, Col B baseline, Col C forecast) to build dashboards.
        </div>
      ) : (
        <div className="p-6 max-w-6xl w-full mx-auto space-y-6">
          {/* KPI Strip */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="p-4 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
              <div className="text-xs text-slate-500">{parsedModel.h1} Total</div>
              <div className="text-2xl font-bold font-mono-tabular text-slate-900 dark:text-white mt-1">
                {kpis.sum1.toFixed(1)}
              </div>
              <div className="text-[11px] text-slate-400 mt-1">{filteredRows.length} segments active</div>
            </div>
            <div className="p-4 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
              <div className="text-xs text-slate-500">{parsedModel.h2} Total</div>
              <div className="text-2xl font-bold font-mono-tabular text-slate-900 dark:text-white mt-1">
                {kpis.sum2.toFixed(1)}
              </div>
              <div className="text-[11px] text-emerald-600 font-mono-tabular mt-1">
                {kpis.growthPct >= 0 ? '+' : ''}{kpis.growthPct.toFixed(1)}% vs {parsedModel.h1}
              </div>
            </div>
            <div className="p-4 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
              <div className="text-xs text-slate-500">Top Contributor</div>
              <div className="text-lg font-bold text-slate-900 dark:text-white mt-1 truncate">
                {kpis.top.label}
              </div>
              <div className="text-[11px] text-slate-500 font-mono-tabular mt-1">
                Value: {kpis.top.v2.toFixed(1)} ({kpis.top.pct.toFixed(1)}% growth)
              </div>
            </div>
            <div className="p-4 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
              <div className="text-xs text-slate-500">Mean / Outliers (IQR)</div>
              <div className="text-2xl font-bold font-mono-tabular text-slate-900 dark:text-white mt-1">
                {kpis.stats.mean.toFixed(1)}
              </div>
              <div className="text-[11px] text-slate-500 font-mono-tabular mt-1">
                {kpis.stats.outlierValues.length
                  ? `${kpis.stats.outlierValues.length} outlier(s): ${kpis.stats.outlierValues.join(', ')}`
                  : 'No statistical outliers'}
              </div>
            </div>
          </div>

          {aiBrief && (
            <div className="p-4 rounded-lg bg-blue-50/70 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-900 space-y-2 text-xs">
              <div className="flex items-center gap-1.5 font-semibold text-blue-900 dark:text-blue-200">
                <TrendingUp className="w-4 h-4" />
                Executive AI Briefing
              </div>
              <p className="text-slate-700 dark:text-slate-200 leading-relaxed">{aiBrief.briefing}</p>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3 pt-1">
                <div>
                  <div className="font-semibold text-slate-700 dark:text-slate-200 flex items-center gap-1">
                    <AlertTriangle className="w-3.5 h-3.5 text-amber-600" /> Key Risks
                  </div>
                  <ul className="list-disc ps-4 mt-1 space-y-0.5 text-slate-600 dark:text-slate-300">
                    {aiBrief.risks.map((r, i) => <li key={i}>{r}</li>)}
                  </ul>
                </div>
                <div>
                  <div className="font-semibold text-slate-700 dark:text-slate-200">Recommended Actions</div>
                  <ul className="list-disc ps-4 mt-1 space-y-0.5 text-slate-600 dark:text-slate-300">
                    {aiBrief.actions.map((a, i) => <li key={i}>{a}</li>)}
                  </ul>
                </div>
              </div>
            </div>
          )}

          {/* Multi-Chart Grid */}
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
            <div className="lg:col-span-2 p-5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 space-y-4">
              <div className="flex items-center justify-between">
                <h3 className="text-xs font-semibold text-slate-800 dark:text-slate-100">
                  {parsedModel.h1} vs {parsedModel.h2} Comparison
                </h3>
                <span className="text-[11px] text-slate-400">
                  {colIndexToLetter(1)} vs {colIndexToLetter(2)}
                </span>
              </div>
              <div className="h-52 flex items-end gap-4 pt-4">
                {filteredRows.map((row) => (
                  <div key={row.label} className="flex-1 flex flex-col items-center gap-1.5 h-full justify-end">
                    <span className="text-[10px] font-mono-tabular text-slate-500">{row.v2.toFixed(1)}</span>
                    <div className="w-full flex items-end justify-center gap-1 flex-1">
                      <div
                        className="w-4 bg-slate-400 dark:bg-slate-600 rounded-t-xs"
                        style={{ height: `${Math.max(4, (row.v1 / maxBar) * 100)}%` }}
                        title={`${parsedModel.h1}: ${row.v1}`}
                      />
                      <div
                        className="w-4 bg-blue-600 rounded-t-xs"
                        style={{ height: `${Math.max(4, (row.v2 / maxBar) * 100)}%` }}
                        title={`${parsedModel.h2}: ${row.v2}`}
                      />
                    </div>
                    <span className="text-[11px] text-slate-500 truncate max-w-[96px]" title={row.label}>
                      {row.label}
                    </span>
                  </div>
                ))}
              </div>
            </div>

            <div className="p-5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 flex flex-col items-center justify-between gap-4">
              <h3 className="text-xs font-semibold text-slate-800 dark:text-slate-100 w-full">
                Portfolio Share ({parsedModel.h2})
              </h3>
              <div
                className="w-36 h-36 rounded-full flex items-center justify-center"
                style={{ background: `conic-gradient(${donutSlices})` }}
              >
                <div className="w-20 h-20 rounded-full bg-white dark:bg-slate-900 flex items-center justify-center text-xs font-mono-tabular font-semibold">
                  {kpis.sum2.toFixed(0)}
                </div>
              </div>
              <div className="w-full space-y-1 text-[11px]">
                {filteredRows.map((r, i) => (
                  <div key={r.label} className="flex items-center justify-between gap-2">
                    <span className="flex items-center gap-1.5 truncate">
                      <span className="w-2.5 h-2.5 rounded-xs shrink-0" style={{ backgroundColor: palette[i % palette.length] }} />
                      <span className="truncate">{r.label}</span>
                    </span>
                    <span className="font-mono-tabular text-slate-500">
                      {((Math.max(0, r.v2) / totalV2) * 100).toFixed(1)}%
                    </span>
                  </div>
                ))}
              </div>
            </div>
          </div>

          {/* Variance Table */}
          <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 dark:bg-slate-800/70 text-slate-600 dark:text-slate-300">
                <tr>
                  <th className="py-2.5 px-4">{parsedModel.headerLabel}</th>
                  <th className="py-2.5 px-4">Category</th>
                  <th className="py-2.5 px-4 text-right">{parsedModel.h1}</th>
                  <th className="py-2.5 px-4 text-right">{parsedModel.h2}</th>
                  <th className="py-2.5 px-4 text-right">Net Variance</th>
                  <th className="py-2.5 px-4 text-right">Growth %</th>
                </tr>
              </thead>
              <tbody className="font-mono-tabular">
                {filteredRows.map((r) => (
                  <tr key={r.label} className="border-t border-slate-100 dark:border-slate-800">
                    <td className="py-2.5 px-4 font-sans font-medium text-slate-800 dark:text-slate-100">{r.label}</td>
                    <td className="py-2.5 px-4 font-sans text-slate-500">{r.category}</td>
                    <td className="py-2.5 px-4 text-right">{r.v1.toFixed(1)}</td>
                    <td className="py-2.5 px-4 text-right">{r.v2.toFixed(1)}</td>
                    <td className={`py-2.5 px-4 text-right ${r.delta >= 0 ? 'text-emerald-600' : 'text-red-600'}`}>
                      {r.delta >= 0 ? '+' : ''}{r.delta.toFixed(1)}
                    </td>
                    <td className={`py-2.5 px-4 text-right font-semibold ${r.pct >= 0 ? 'text-emerald-600' : 'text-red-600'}`}>
                      {r.pct >= 0 ? '+' : ''}{r.pct.toFixed(1)}%
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      <div className="mt-auto px-6 py-3 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
        <span>Business Intelligence Dashboard Studio</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
