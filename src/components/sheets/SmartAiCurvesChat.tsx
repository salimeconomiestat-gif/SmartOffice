import React, { useMemo, useRef, useState } from 'react';
import {
  Send,
  Download,
  Presentation,
  Table2,
  Sparkles,
  LineChart,
} from 'lucide-react';
import {
  parseNaturalLanguageCurvePrompt,
  type NumericSeries,
  type ParsedCurveIntent,
} from '../../engines/economicAnalysisEngine';
import { runMultipleOls } from '../../engines/econometricsEngine';
import { runForecastComparison, runGarch11 } from '../../engines/smartSheetsAiEngine';

interface SmartAiCurvesChatProps {
  periodLabels: string[];
  numericCols: NumericSeries[];
  onSendCurveToSlides?: (title: string, svgMarkup: string) => void;
}

const QUICK_PROMPTS = [
  'قارن التضخم والنمو الاقتصادي مع تفسير العلاقة',
  'ارسم منحنى العرض والطلب مع نقطة التوازن',
  'أنشئ منحنى Phillips Curve',
  'قدّر منحنى انحدار بين الاستثمار والنمو',
  'أنشئ منحنى تنبؤ للتضخم لخمس سنوات',
  'ارسم GARCH volatility لتقلبات السلسلة',
  'ارسم القيم الفعلية مقابل المتوقعة Actual vs Predicted',
  'أنشئ منحنى الاستهلاك والادخار Consumption & Saving',
  'قارن أداء الاقتصاد الجزائري مع اقتصادات أخرى',
];

export const SmartAiCurvesChat: React.FC<SmartAiCurvesChatProps> = ({
  periodLabels,
  numericCols,
  onSendCurveToSlides,
}) => {
  const svgRef = useRef<SVGSVGElement>(null);
  const [prompt, setPrompt] = useState('قارن التضخم والنمو الاقتصادي مع تفسير العلاقة');
  const [activeIntent, setActiveIntent] = useState<ParsedCurveIntent>(() =>
    parseNaturalLanguageCurvePrompt('قارن التضخم والنمو الاقتصادي مع تفسير العلاقة', numericCols)
  );
  const [history, setHistory] = useState<Array<{ q: string; intent: ParsedCurveIntent }>>([]);
  const [showTableView, setShowTableView] = useState(false);

  // Customization controls
  const [primaryColor, setPrimaryColor] = useState('#1677FF');
  const [secondaryColor, setSecondaryColor] = useState('#EF4444');
  const [lineWidth, setLineWidth] = useState(2.6);
  const [customTitle, setCustomTitle] = useState('');
  const [customUnit, setCustomUnit] = useState('');
  const [hoverIdx, setHoverIdx] = useState<number | null>(null);

  // Interactive shock sliders for economic curves
  const [demandShift, setDemandShift] = useState(100);
  const [supplyShift, setSupplyShift] = useState(10);
  const [mpc, setMpc] = useState(0.72);
  const [piExp, setPiExp] = useState(4.2);

  const runPrompt = (text: string) => {
    const clean = text.trim();
    if (!clean) return;
    const intent = parseNaturalLanguageCurvePrompt(clean, numericCols);
    setActiveIntent(intent);
    setCustomTitle(intent.title);
    setCustomUnit(intent.yLabel);
    setHoverIdx(null);
    setHistory((prev) => [{ q: clean, intent }, ...prev.slice(0, 6)]);
  };

  // Compute chart points & table data uniformly (Curve <-> Table sync)
  const plotData = useMemo(() => {
    const t = activeIntent.chartType;
    const colA = numericCols.find((c) => c.colIdx === activeIntent.matchedColIndices[0]) || numericCols[0];
    const colB = numericCols.find((c) => c.colIdx === activeIntent.matchedColIndices[1]) || numericCols[1] || numericCols[0];

    if (t === 'supply_demand') {
      const prices = Array.from({ length: 16 }, (_, i) => i * 5);
      return {
        labels: prices.map((p) => `P=${p}`),
        series: [
          { name: 'Demand (Qd)', values: prices.map((p) => Math.max(0, demandShift - 1.2 * p)), color: primaryColor },
          { name: 'Supply (Qs)', values: prices.map((p) => Math.max(0, supplyShift + 1.0 * p)), color: secondaryColor },
        ],
        eqNote: `E*: P*=${((demandShift - supplyShift) / 2.2).toFixed(1)}, Q*=${(demandShift - 1.2 * ((demandShift - supplyShift) / 2.2)).toFixed(1)}`,
      };
    }

    if (t === 'consumption_saving') {
      const ys = Array.from({ length: 11 }, (_, i) => i * 20);
      return {
        labels: ys.map((y) => `Y=${y}`),
        series: [
          { name: 'Consumption (C)', values: ys.map((y) => 20 + mpc * y), color: primaryColor },
          { name: 'Saving (S)', values: ys.map((y) => -20 + (1 - mpc) * y), color: secondaryColor },
          { name: '45° Line (C=Y)', values: ys, color: '#94A3B8' },
        ],
        eqNote: `MPC=${mpc.toFixed(2)}, MPS=${(1 - mpc).toFixed(2)}, Multiplier k=${(1 / Math.max(0.05, 1 - mpc)).toFixed(2)}`,
      };
    }

    if (t === 'phillips') {
      const us = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11];
      return {
        labels: us.map((u) => `u=${u}%`),
        series: [
          { name: 'Inflation (π%)', values: us.map((u) => Number((piExp - 0.65 * (u - 5)).toFixed(2))), color: primaryColor },
        ],
        eqNote: `NAIRU u*=5%, Expected πᵉ=${piExp.toFixed(1)}%`,
      };
    }

    if (t === 'production') {
      const ls = Array.from({ length: 12 }, (_, i) => i + 1);
      return {
        labels: ls.map((l) => `L=${l}`),
        series: [
          { name: 'Total Product (Q)', values: ls.map((l) => 20 * Math.pow(l, 0.55)), color: primaryColor },
          { name: 'Avg Product (APL)', values: ls.map((l) => 20 * Math.pow(l, -0.45)), color: secondaryColor },
        ],
        eqNote: 'Cobb-Douglas Q = 20·L^0.55 (diminishing marginal product)',
      };
    }

    if (t === 'cost_revenue') {
      const qs = Array.from({ length: 12 }, (_, i) => i + 1);
      return {
        labels: qs.map((q) => `Q=${q}`),
        series: [
          { name: 'ATC', values: qs.map((q) => 120 / q + 22 - 2 * q + 0.25 * q * q), color: primaryColor },
          { name: 'Marginal Cost (MC)', values: qs.map((q) => 22 - 4 * q + 0.75 * q * q), color: secondaryColor },
          { name: 'Price (MR)', values: qs.map(() => 34), color: '#10B981' },
        ],
        eqNote: 'Optimal output where MR = MC',
      };
    }

    if (t === 'algeria_benchmark') {
      return {
        labels: ['Algeria', 'Morocco', 'Tunisia', 'Egypt', 'MENA Avg'],
        series: [
          { name: 'GDP Growth (%)', values: [3.6, 3.3, 1.5, 3.2, 2.9], color: primaryColor },
          { name: 'Inflation (%)', values: [4.9, 2.1, 6.8, 25.0, 8.4], color: secondaryColor },
        ],
        eqNote: 'Illustrative benchmark — upload ONS/World Bank CSV for official figures.',
      };
    }

    if (t === 'garch_volatility' && colA && colA.values.length >= 8) {
      const g = runGarch11(colA.values);
      return {
        labels: colA.values.map((_, i) => periodLabels[i] || `T${i + 1}`),
        series: [{ name: `GARCH σ_t (${colA.name})`, values: g.volatilitySeries, color: secondaryColor }],
        eqNote: `ω=${g.omega.toFixed(4)}, α=${g.alpha}, β=${g.beta}, Persistence=${g.persistence.toFixed(2)}`,
      };
    }

    if (t === 'forecast' && colA && colA.values.length >= 5) {
      const h = activeIntent.horizonSteps || 4;
      const fc = runForecastComparison(colA.values, h);
      const labels = [
        ...colA.values.map((_, i) => periodLabels[i] || `T${i + 1}`),
        ...Array.from({ length: h }, (_, i) => `F+${i + 1}`),
      ];
      return {
        labels,
        series: [
          { name: `Actual + ARIMA Forecast`, values: [...colA.values, ...fc.arimaForecasts], color: primaryColor },
          { name: `95% Upper Bound`, values: [...colA.values, ...fc.ciHigh], color: '#10B981' },
          { name: `95% Lower Bound`, values: [...colA.values, ...fc.ciLow], color: secondaryColor },
        ],
        eqNote: `ARIMA(1,1,0) φ=${fc.arimaPhi.toFixed(3)} · ${h}-step horizon with 95% confidence bounds`,
      };
    }

    if ((t === 'actual_vs_predicted' || t === 'ardl_bands' || t === 'regression') && colA && colB && colA !== colB) {
      const n = Math.min(colA.values.length, colB.values.length);
      if (n >= 4) {
        const ols = runMultipleOls(colA.values.slice(0, n), [{ name: colB.name, values: colB.values.slice(0, n) }]);
        const band = 1.96 * ols.residualStdError;
        return {
          labels: Array.from({ length: n }, (_, i) => periodLabels[i] || `T${i + 1}`),
          series: [
            { name: `Actual (${colA.name})`, values: colA.values.slice(0, n), color: primaryColor },
            { name: `Fitted (${colB.name})`, values: ols.fitted, color: secondaryColor },
            ...(t === 'ardl_bands'
              ? [
                  { name: 'Upper 95% CI', values: ols.fitted.map((v) => v + band), color: '#10B981' },
                  { name: 'Lower 95% CI', values: ols.fitted.map((v) => v - band), color: '#94A3B8' },
                ]
              : []),
          ],
          eqNote: `ŷ = ${ols.coefficients[0].estimate.toFixed(2)} + ${ols.coefficients[1].estimate.toFixed(2)}·${colB.name}  |  R² = ${ols.rSquared.toFixed(4)}`,
        };
      }
    }

    if (t === 'dual_comparison' && colA && colB && colA !== colB) {
      const n = Math.min(colA.values.length, colB.values.length);
      return {
        labels: Array.from({ length: n }, (_, i) => periodLabels[i] || `T${i + 1}`),
        series: [
          { name: colA.name, values: colA.values.slice(0, n), color: primaryColor },
          { name: colB.name, values: colB.values.slice(0, n), color: secondaryColor },
        ],
        eqNote: `Direct comparison of ${colA.name} and ${colB.name} (n=${n})`,
      };
    }

    // Default time series from active worksheet
    const vals = colA?.values || [10, 12, 15, 18, 22, 26];
    return {
      labels: vals.map((_, i) => periodLabels[i] || `T${i + 1}`),
      series: [{ name: colA?.name || 'Series', values: vals, color: primaryColor }],
      eqNote: colA ? `Active worksheet series: ${colA.name} (n=${vals.length})` : 'Illustrative default',
    };
  }, [activeIntent, numericCols, periodLabels, primaryColor, secondaryColor, demandShift, supplyShift, mpc, piExp]);

  const W = 720;
  const H = 360;
  const PAD = { t: 48, r: 30, b: 56, l: 60 };
  const plotW = W - PAD.l - PAD.r;
  const plotH = H - PAD.t - PAD.b;

  const allVals = plotData.series.flatMap((s) => s.values).filter((v) => Number.isFinite(v));
  const minY = Math.min(...(allVals.length ? allVals : [0]));
  const maxY = Math.max(...(allVals.length ? allVals : [10]));
  const spanY = Math.max(1e-6, maxY - minY);
  const nPts = Math.max(2, plotData.labels.length);
  const sx = (i: number) => PAD.l + (i / (nPts - 1)) * plotW;
  const sy = (v: number) => PAD.t + plotH - ((v - minY) / spanY) * plotH;

  const exportSvg = () => {
    if (!svgRef.current) return;
    const xml = new XMLSerializer().serializeToString(svgRef.current);
    const blob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `ai_curve_${activeIntent.chartType}.svg`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportPng = () => {
    if (!svgRef.current) return;
    const xml = new XMLSerializer().serializeToString(svgRef.current);
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = 1440;
      canvas.height = 720;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      const a = document.createElement('a');
      a.href = canvas.toDataURL('image/png');
      a.download = `ai_curve_${activeIntent.chartType}_hd.png`;
      a.click();
    };
    img.src = `data:image/svg+xml;base64,${btoa(unescape(encodeURIComponent(xml)))}`;
  };

  const effectiveTitle = customTitle.trim() || activeIntent.title;

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div>
          <h2 className="text-base font-bold flex items-center gap-1.5">
            <Sparkles className="w-4 h-4 text-indigo-600" />
            Smart AI Curves Generator (Natural Language)
          </h2>
          <p className="text-xs text-slate-500">
            Type any economic or statistical curve request in Arabic or English — extracts real data from your active worksheet with hover readouts and Curve ↔ Table sync.
          </p>
        </div>
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => setShowTableView((v) => !v)}
            className="px-2.5 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1"
          >
            {showTableView ? <LineChart className="w-3.5 h-3.5" /> : <Table2 className="w-3.5 h-3.5" />}
            {showTableView ? 'Show Curve' : 'Curve → Table'}
          </button>
          <button type="button" onClick={exportSvg} className="px-2.5 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1">
            <Download className="w-3.5 h-3.5" /> SVG
          </button>
          <button type="button" onClick={exportPng} className="px-2.5 py-1.5 text-xs rounded bg-slate-900 dark:bg-blue-600 text-white flex items-center gap-1">
            <Download className="w-3.5 h-3.5" /> HD PNG
          </button>
          {onSendCurveToSlides && (
            <button
              type="button"
              onClick={() => {
                if (!svgRef.current) return;
                onSendCurveToSlides(effectiveTitle, new XMLSerializer().serializeToString(svgRef.current));
              }}
              className="px-2.5 py-1.5 text-xs rounded bg-indigo-600 text-white flex items-center gap-1"
            >
              <Presentation className="w-3.5 h-3.5" /> To Slides
            </button>
          )}
        </div>
      </div>

      {/* Chat Prompt Box */}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          runPrompt(prompt);
        }}
        className="flex gap-2"
      >
        <input
          type="text"
          value={prompt}
          onChange={(e) => setPrompt(e.target.value)}
          placeholder="مثال: قارن التضخم والنمو الاقتصادي في الجزائر 2000–2025..."
          className="flex-1 h-10 px-3 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
        />
        <button
          type="submit"
          className="px-4 h-10 text-xs font-semibold rounded-lg bg-blue-600 hover:bg-blue-500 text-white flex items-center gap-1.5 whitespace-nowrap"
        >
          <Send className="w-3.5 h-3.5" /> Generate Curve
        </button>
      </form>

      {/* Quick Prompts */}
      <div className="flex flex-wrap gap-1.5">
        {QUICK_PROMPTS.map((qp) => (
          <button
            key={qp}
            type="button"
            onClick={() => {
              setPrompt(qp);
              runPrompt(qp);
            }}
            className="px-2.5 py-1 text-[11px] rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300"
          >
            {qp}
          </button>
        ))}
      </div>

      {/* Customization Bar */}
      <div className="flex flex-wrap items-center gap-3 p-2.5 rounded-lg bg-slate-50 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700 text-xs">
        <input
          type="text"
          value={customTitle}
          onChange={(e) => setCustomTitle(e.target.value)}
          placeholder="Chart title..."
          className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 w-52"
        />
        <input
          type="text"
          value={customUnit}
          onChange={(e) => setCustomUnit(e.target.value)}
          placeholder="Y-axis unit..."
          className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 w-28"
        />
        <label className="flex items-center gap-1">Color 1: <input type="color" value={primaryColor} onChange={(e) => setPrimaryColor(e.target.value)} className="w-6 h-6 rounded" /></label>
        <label className="flex items-center gap-1">Color 2: <input type="color" value={secondaryColor} onChange={(e) => setSecondaryColor(e.target.value)} className="w-6 h-6 rounded" /></label>
        <label className="flex items-center gap-1.5">Width: <input type="range" min={1.2} max={4.5} step={0.2} value={lineWidth} onChange={(e) => setLineWidth(Number(e.target.value))} /><span className="font-mono tabular-nums">{lineWidth.toFixed(1)}</span></label>
      </div>

      {/* Dynamic Sliders for Interactive Economic Curves */}
      {activeIntent.chartType === 'supply_demand' && (
        <div className="flex flex-wrap gap-4 p-2.5 rounded-lg bg-blue-50/50 dark:bg-slate-800/70 border border-blue-200 dark:border-slate-700 text-xs">
          <label className="flex items-center gap-2">Demand Shift (a): <input type="range" min={60} max={130} value={demandShift} onChange={(e) => setDemandShift(Number(e.target.value))} /><span className="font-mono tabular-nums">{demandShift}</span></label>
          <label className="flex items-center gap-2">Supply Shift (c): <input type="range" min={-20} max={45} value={supplyShift} onChange={(e) => setSupplyShift(Number(e.target.value))} /><span className="font-mono tabular-nums">{supplyShift}</span></label>
        </div>
      )}
      {activeIntent.chartType === 'consumption_saving' && (
        <div className="flex flex-wrap gap-4 p-2.5 rounded-lg bg-blue-50/50 dark:bg-slate-800/70 border border-blue-200 dark:border-slate-700 text-xs">
          <label className="flex items-center gap-2">MPC (b): <input type="range" min={0.4} max={0.9} step={0.02} value={mpc} onChange={(e) => setMpc(Number(e.target.value))} /><span className="font-mono tabular-nums">{mpc.toFixed(2)}</span></label>
        </div>
      )}
      {activeIntent.chartType === 'phillips' && (
        <div className="flex flex-wrap gap-4 p-2.5 rounded-lg bg-blue-50/50 dark:bg-slate-800/70 border border-blue-200 dark:border-slate-700 text-xs">
          <label className="flex items-center gap-2">Expected Inflation (πᵉ): <input type="range" min={1.0} max={9.0} step={0.2} value={piExp} onChange={(e) => setPiExp(Number(e.target.value))} /><span className="font-mono tabular-nums">{piExp.toFixed(1)}%</span></label>
        </div>
      )}

      {/* Curve View vs Data Table View */}
      {!showTableView ? (
        <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-white p-4 overflow-x-auto relative">
          <svg
            ref={svgRef}
            viewBox={`0 0 ${W} ${H}`}
            className="w-full max-w-[780px] mx-auto block"
            xmlns="http://www.w3.org/2000/svg"
            onMouseLeave={() => setHoverIdx(null)}
          >
            <rect x="0" y="0" width={W} height={H} fill="#FFFFFF" />
            <text x={W / 2} y="22" textAnchor="middle" fontSize="14" fontWeight="700" fill="#07152F">{effectiveTitle}</text>
            <text x={W / 2} y="38" textAnchor="middle" fontSize="10.5" fill="#64748B">{plotData.eqNote}</text>

            {/* Horizontal Grid */}
            {[0, 0.25, 0.5, 0.75, 1].map((f) => {
              const y = PAD.t + plotH * (1 - f);
              const val = minY + spanY * f;
              return (
                <g key={f}>
                  <line x1={PAD.l} y1={y} x2={W - PAD.r} y2={y} stroke="#E2E8F0" strokeDasharray="3 3" />
                  <text x={PAD.l - 8} y={y + 4} textAnchor="end" fontSize="9.5" fill="#64748B">{val.toFixed(1)}</text>
                </g>
              );
            })}

            {/* Axes */}
            <line x1={PAD.l} y1={PAD.t} x2={PAD.l} y2={PAD.t + plotH} stroke="#94A3B8" strokeWidth={1.2} />
            <line x1={PAD.l} y1={PAD.t + plotH} x2={W - PAD.r} y2={PAD.t + plotH} stroke="#94A3B8" strokeWidth={1.2} />

            {/* Y unit label */}
            <text x="14" y={PAD.t + plotH / 2} transform={`rotate(-90 14 ${PAD.t + plotH / 2})`} textAnchor="middle" fontSize="10" fill="#475569">
              {customUnit || activeIntent.yLabel}
            </text>

            {/* Series Lines & Interactive Hover Points */}
            {plotData.series.map((s) => {
              const pts = s.values.map((v, i) => `${sx(i).toFixed(1)},${sy(v).toFixed(1)}`).join(' ');
              return (
                <g key={s.name}>
                  <polyline fill="none" stroke={s.color} strokeWidth={lineWidth} points={pts} />
                  {s.values.map((v, i) => (
                    <circle
                      key={i}
                      cx={sx(i)}
                      cy={sy(v)}
                      r={hoverIdx === i ? 5.5 : 3.4}
                      fill={s.color}
                      stroke="#FFFFFF"
                      strokeWidth={1.5}
                      style={{ cursor: 'pointer' }}
                      onMouseEnter={() => setHoverIdx(i)}
                    />
                  ))}
                </g>
              );
            })}

            {/* X-axis tick labels */}
            {plotData.labels.map((lbl, i) => {
              const step = Math.max(1, Math.ceil(plotData.labels.length / 10));
              if (i % step !== 0 && i !== plotData.labels.length - 1) return null;
              return (
                <text key={i} x={sx(i)} y={PAD.t + plotH + 16} textAnchor="middle" fontSize="9.5" fill="#475569">
                  {lbl}
                </text>
              );
            })}

            {/* Legend */}
            {plotData.series.map((s, idx) => (
              <g key={s.name} transform={`translate(${PAD.l + idx * 145}, ${H - 14})`}>
                <rect x="0" y="-8" width="12" height="4" rx="2" fill={s.color} />
                <text x="16" y="-3" fontSize="9.5" fill="#334155">{s.name.slice(0, 20)}</text>
              </g>
            ))}

            {/* Hover Guide */}
            {hoverIdx !== null && (
              <line x1={sx(hoverIdx)} y1={PAD.t} x2={sx(hoverIdx)} y2={PAD.t + plotH} stroke="#64748B" strokeDasharray="3 3" />
            )}
          </svg>

          {hoverIdx !== null && (
            <div className="mt-2 px-3 py-1.5 rounded bg-slate-900 text-white text-[11px] flex flex-wrap gap-3 justify-center font-mono tabular-nums">
              <span className="font-bold">{plotData.labels[hoverIdx]}</span>
              {plotData.series.map((s) => (
                <span key={s.name} style={{ color: s.color === '#94A3B8' ? '#CBD5E1' : '#FFFFFF' }}>
                  {s.name}: {s.values[hoverIdx]?.toFixed(3)}
                </span>
              ))}
            </div>
          )}
        </div>
      ) : (
        <div className="overflow-x-auto rounded-lg border border-slate-200 dark:border-slate-700">
          <table className="w-full text-xs">
            <thead className="bg-slate-100 dark:bg-slate-800">
              <tr>
                <th className="p-2 text-left">Point / Period</th>
                {plotData.series.map((s) => <th key={s.name} className="p-2 text-right">{s.name}</th>)}
              </tr>
            </thead>
            <tbody>
              {plotData.labels.map((lbl, i) => (
                <tr key={i} className="border-t border-slate-200 dark:border-slate-700 font-mono tabular-nums">
                  <td className="p-2 font-sans font-medium">{lbl}</td>
                  {plotData.series.map((s) => (
                    <td key={s.name} className="p-2 text-right">{s.values[i]?.toFixed(3) ?? '—'}</td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {/* Economic Interpretation Card */}
      <div className="p-3 rounded-lg bg-slate-50 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700 text-xs">
        <div className="font-semibold text-slate-900 dark:text-white mb-0.5">Economic Interpretation &amp; Equations</div>
        <p className="text-slate-600 dark:text-slate-300">{activeIntent.explanation}</p>
        {activeIntent.equation && (
          <div className="mt-1 font-mono text-[11px] text-blue-700 dark:text-blue-300">{activeIntent.equation}</div>
        )}
      </div>

      {history.length > 0 && (
        <div className="text-[11px] text-slate-500">
          Recent curve requests: {history.slice(0, 4).map((h, i) => (
            <button key={i} type="button" onClick={() => { setPrompt(h.q); setActiveIntent(h.intent); }} className="underline mr-3 hover:text-blue-600">
              {h.q.slice(0, 28)}
            </button>
          ))}
        </div>
      )}
    </div>
  );
};
