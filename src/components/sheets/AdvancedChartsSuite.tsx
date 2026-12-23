import React, { useMemo, useRef, useState } from 'react';
import { Download, Image as ImageIcon, Presentation, Grid3x3, Box, Network, Activity } from 'lucide-react';
import type { AdvLang, AdvancedModelResult } from '../../engines/advancedEconometricsRegistry';

interface AdvancedChartsSuiteProps {
  result: AdvancedModelResult;
  lang: AdvLang;
  onSendToSlides?: (title: string, svgMarkup: string) => void;
}

const TXT = {
  ar: {
    noCharts: 'لا توجد بيانات بصرية إضافية لهذا النموذج. جرّب NARDL أو QARDL أو QQARDL أو MMQR أو DY12 أو Granger Pairwise أو Tensor-BEKK أو DCC.',
    network: 'شبكة العدوى والتداعيات (Spillover Network)',
    heatmap: 'خريطة الحرارة (Matrix Heatmap)',
    qCurve: 'منحنى انحدار الكميات β(τ)',
    qqSurface: 'سطح الكمّي على الكمّي (3D Isometric + 2D)',
    series: 'السلسلة الديناميكية / التقلب / المحاكاة',
    transmitter: 'مُرسِل صافي (NET > 0)',
    receiver: 'مُستقبِل صافي (NET < 0)',
    exportSvg: 'SVG',
    exportPng: 'HD PNG',
    sendSlides: 'إرسال إلى Smart Slides',
    olsLine: 'معيار OLS',
    ciBand: 'نطاق ثقة 95%',
    rotate: 'زاوية التدوير',
    mode3d: 'سطح ثلاثي الأبعاد',
    mode2d: 'شبكة ثنائية الأبعاد',
  },
  en: {
    noCharts: 'No specialized curve payload for this specification. Try NARDL, QARDL, QQARDL, MMQR, DY12, Pairwise Granger, Tensor-BEKK, or DCC.',
    network: 'Spillover & Connectedness Network',
    heatmap: 'Matrix Heatmap',
    qCurve: 'Quantile Regression Curve β(τ)',
    qqSurface: 'Quantile-on-Quantile Surface (3D Isometric + 2D)',
    series: 'Dynamic Series / Volatility / Counterfactual',
    transmitter: 'Net Transmitter (NET > 0)',
    receiver: 'Net Receiver (NET < 0)',
    exportSvg: 'SVG',
    exportPng: 'HD PNG',
    sendSlides: 'Send to Smart Slides',
    olsLine: 'OLS Benchmark',
    ciBand: '95% CI Band',
    rotate: 'Azimuth',
    mode3d: '3D Surface',
    mode2d: '2D Color Grid',
  },
  fr: {
    noCharts: 'Aucun graphique avancé pour cette spécification. Essayez NARDL, QARDL, QQARDL, MMQR, DY12, Granger Pairwise, Tensor-BEKK ou DCC.',
    network: 'Réseau de débordement et connexité',
    heatmap: 'Carte thermique matricielle',
    qCurve: 'Courbe quantile β(τ)',
    qqSurface: 'Surface Quantile-on-Quantile (3D + 2D)',
    series: 'Série dynamique / Volatilité / Contrefactuel',
    transmitter: 'Émetteur net (NET > 0)',
    receiver: 'Récepteur net (NET < 0)',
    exportSvg: 'SVG',
    exportPng: 'HD PNG',
    sendSlides: 'Envoyer à Smart Slides',
    olsLine: 'Repère OLS',
    ciBand: 'IC 95 %',
    rotate: 'Azimut',
    mode3d: 'Surface 3D',
    mode2d: 'Grille 2D',
  },
};

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function serializeSvg(svgEl: SVGSVGElement | null): string | null {
  if (!svgEl) return null;
  const clone = svgEl.cloneNode(true) as SVGSVGElement;
  if (!clone.getAttribute('xmlns')) clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
  return new XMLSerializer().serializeToString(clone);
}

function exportSvgAsPng(svgEl: SVGSVGElement | null, filename: string) {
  const markup = serializeSvg(svgEl);
  if (!markup) return;
  const vb = svgEl?.viewBox.baseVal;
  const w = vb && vb.width ? vb.width : 640;
  const h = vb && vb.height ? vb.height : 360;
  const scale = 2;
  const canvas = document.createElement('canvas');
  canvas.width = w * scale;
  canvas.height = h * scale;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  const img = new Image();
  const blob = new Blob([markup], { type: 'image/svg+xml;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  img.onload = () => {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
    URL.revokeObjectURL(url);
    canvas.toBlob((png) => {
      if (png) downloadBlob(png, filename);
    }, 'image/png');
  };
  img.src = url;
}

const ChartToolbar: React.FC<{
  title: string;
  svgRef: React.RefObject<SVGSVGElement | null>;
  lang: AdvLang;
  onSendToSlides?: (title: string, svgMarkup: string) => void;
  extra?: React.ReactNode;
}> = ({ title, svgRef, lang, onSendToSlides, extra }) => {
  const t = TXT[lang];
  const safeName = title.toLowerCase().replace(/[^a-z0-9]+/g, '_').slice(0, 40) || 'econometric_chart';
  return (
    <div className="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-slate-200 dark:border-slate-700/70">
      <h4 className="text-xs font-semibold text-slate-800 dark:text-slate-100">{title}</h4>
      <div className="flex flex-wrap items-center gap-1.5">
        {extra}
        <button
          type="button"
          onClick={() => {
            const m = serializeSvg(svgRef.current);
            if (m) downloadBlob(new Blob([m], { type: 'image/svg+xml;charset=utf-8' }), `${safeName}.svg`);
          }}
          className="inline-flex items-center gap-1 px-2 py-1 rounded text-[11px] font-medium bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 transition"
        >
          <Download className="w-3 h-3" /> {t.exportSvg}
        </button>
        <button
          type="button"
          onClick={() => exportSvgAsPng(svgRef.current, `${safeName}_hd.png`)}
          className="inline-flex items-center gap-1 px-2 py-1 rounded text-[11px] font-medium bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 transition"
        >
          <ImageIcon className="w-3 h-3" /> {t.exportPng}
        </button>
        {onSendToSlides && (
          <button
            type="button"
            onClick={() => {
              const m = serializeSvg(svgRef.current);
              if (m) onSendToSlides(title, m);
            }}
            className="inline-flex items-center gap-1 px-2 py-1 rounded text-[11px] font-medium bg-indigo-600 hover:bg-indigo-700 text-white transition"
          >
            <Presentation className="w-3 h-3" /> {t.sendSlides}
          </button>
        )}
      </div>
    </div>
  );
};

// ---------------- 1. Spillover Network Graph ----------------
const SpilloverNetworkCard: React.FC<{
  data: NonNullable<AdvancedModelResult['network']>;
  lang: AdvLang;
  onSendToSlides?: (title: string, svgMarkup: string) => void;
}> = ({ data, lang, onSendToSlides }) => {
  const t = TXT[lang];
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [hoveredNode, setHoveredNode] = useState<string | null>(null);

  const W = 640;
  const H = 360;
  const cx = W / 2;
  const cy = H / 2;
  const radius = 122;

  const nodePos = useMemo(() => {
    const map: Record<string, { x: number; y: number; node: typeof data.nodes[0] }> = {};
    const n = Math.max(1, data.nodes.length);
    data.nodes.forEach((node, idx) => {
      const ang = (2 * Math.PI * idx) / n - Math.PI / 2;
      map[node.id] = { x: cx + radius * Math.cos(ang), y: cy + radius * Math.sin(ang), node };
    });
    return map;
  }, [data.nodes, cx, cy, radius]);

  const maxW = Math.max(1, ...data.edges.map((e) => e.weight));
  const activeNode = hoveredNode ? nodePos[hoveredNode]?.node : null;

  return (
    <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 p-3.5 space-y-2.5 shadow-xs">
      <ChartToolbar
        title={data.title}
        svgRef={svgRef}
        lang={lang}
        onSendToSlides={onSendToSlides}
        extra={
          <span className="inline-flex items-center gap-1 text-[10px] text-slate-500">
            <Network className="w-3 h-3" /> {data.nodes.length} nodes / {data.edges.length} edges
          </span>
        }
      />
      <div className="relative">
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="w-full h-auto rounded-lg bg-slate-50 dark:bg-slate-950/60">
          <defs>
            <marker id="adv-arrow-pos" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
              <path d="M 0 1 L 10 5 L 0 9 z" fill="#1677FF" />
            </marker>
            <marker id="adv-arrow-dim" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse">
              <path d="M 0 1 L 10 5 L 0 9 z" fill="#94A3B8" />
            </marker>
          </defs>
          <rect width={W} height={H} fill="#F8FAFC" rx="8" />
          <circle cx={cx} cy={cy} r={radius} fill="none" stroke="#E2E8F0" strokeDasharray="4 4" />

          {/* Edges */}
          {data.edges.map((e, i) => {
            const p1 = nodePos[e.from];
            const p2 = nodePos[e.to];
            if (!p1 || !p2 || e.from === e.to) return null;
            const dx = p2.x - p1.x;
            const dy = p2.y - p1.y;
            const dist = Math.hypot(dx, dy) || 1;
            const nx = -dy / dist;
            const ny = dx / dist;
            const curveOffset = 18;
            const mx = (p1.x + p2.x) / 2 + nx * curveOffset;
            const my = (p1.y + p2.y) / 2 + ny * curveOffset;
            const r1 = 22 + Math.min(10, Math.abs(p1.node.net) * 0.25);
            const r2 = 24 + Math.min(10, Math.abs(p2.node.net) * 0.25);
            const sx = p1.x + (dx / dist) * r1;
            const sy = p1.y + (dy / dist) * r1;
            const ex = p2.x - (dx / dist) * r2;
            const ey = p2.y - (dy / dist) * r2;
            const isActive = !hoveredNode || hoveredNode === e.from || hoveredNode === e.to;
            const sw = 1 + (e.weight / maxW) * 3.8;
            return (
              <g key={i} opacity={isActive ? 0.85 : 0.14}>
                <path
                  d={`M ${sx.toFixed(1)} ${sy.toFixed(1)} Q ${mx.toFixed(1)} ${my.toFixed(1)} ${ex.toFixed(1)} ${ey.toFixed(1)}`}
                  fill="none"
                  stroke={isActive ? '#1677FF' : '#94A3B8'}
                  strokeWidth={sw.toFixed(2)}
                  markerEnd={isActive ? 'url(#adv-arrow-pos)' : 'url(#adv-arrow-dim)'}
                />
                {isActive && e.weight >= maxW * 0.35 && (
                  <text
                    x={mx}
                    y={my - 2}
                    textAnchor="middle"
                    fontSize="9"
                    fill="#07152F"
                    fontWeight="600"
                    style={{ paintOrder: 'stroke', stroke: '#F8FAFC', strokeWidth: 3 }}
                  >
                    {e.weight.toFixed(1)}%
                  </text>
                )}
              </g>
            );
          })}

          {/* Nodes */}
          {data.nodes.map((n) => {
            const pos = nodePos[n.id];
            if (!pos) return null;
            const isTx = n.net >= 0;
            const r = 20 + Math.min(11, (n.to + n.from) * 0.08);
            const fill = isTx ? '#059669' : '#E11D48';
            const ring = hoveredNode === n.id ? '#F5B942' : isTx ? '#A7F3D0' : '#FECDD3';
            return (
              <g
                key={n.id}
                transform={`translate(${pos.x.toFixed(1)}, ${pos.y.toFixed(1)})`}
                onMouseEnter={() => setHoveredNode(n.id)}
                onMouseLeave={() => setHoveredNode(null)}
                className="cursor-pointer"
              >
                <circle r={r + 4} fill={ring} opacity={hoveredNode === n.id ? 0.9 : 0.45} />
                <circle r={r} fill={fill} stroke="#FFFFFF" strokeWidth="2" />
                <text textAnchor="middle" y="-2" fontSize="9.5" fill="#FFFFFF" fontWeight="700">
                  {n.id.length > 9 ? n.id.slice(0, 8) + '…' : n.id}
                </text>
                <text textAnchor="middle" y="10" fontSize="8.5" fill="#F8FAFC" fontWeight="600">
                  {n.net >= 0 ? `+${n.net.toFixed(1)}` : n.net.toFixed(1)}
                </text>
              </g>
            );
          })}

          {/* Legend */}
          <g transform="translate(14, 336)">
            <circle cx="6" cy="0" r="5" fill="#059669" />
            <text x="15" y="3" fontSize="10" fill="#334155">{t.transmitter}</text>
            <circle cx="170" cy="0" r="5" fill="#E11D48" />
            <text x="179" y="3" fontSize="10" fill="#334155">{t.receiver}</text>
          </g>
        </svg>

        {activeNode && (
          <div className="mt-2 px-3 py-1.5 rounded-lg bg-slate-900 text-white text-[11px] flex flex-wrap gap-4">
            <span className="font-bold text-amber-300">{activeNode.id}</span>
            <span>TO others: <strong>{activeNode.to.toFixed(2)}%</strong></span>
            <span>FROM others: <strong>{activeNode.from.toFixed(2)}%</strong></span>
            <span>NET: <strong className={activeNode.net >= 0 ? 'text-emerald-400' : 'text-rose-400'}>
              {activeNode.net >= 0 ? `+${activeNode.net.toFixed(2)}` : activeNode.net.toFixed(2)}%
            </strong></span>
          </div>
        )}
      </div>
    </div>
  );
};

// ---------------- 2. Matrix Heatmap ----------------
const HeatmapCard: React.FC<{
  data: NonNullable<AdvancedModelResult['heatmap']>;
  lang: AdvLang;
  onSendToSlides?: (title: string, svgMarkup: string) => void;
}> = ({ data, lang, onSendToSlides }) => {
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [hoverCell, setHoverCell] = useState<{ r: number; c: number; val: number } | null>(null);

  const nR = data.rowLabels.length;
  const nC = data.colLabels.length;
  const flatVals = data.matrix.flat().filter((v) => Number.isFinite(v));
  const minV = Math.min(0, ...flatVals);
  const maxV = Math.max(0.01, ...flatVals);

  const padL = 110;
  const padT = 38;
  const cellW = Math.max(54, Math.min(100, Math.floor(480 / Math.max(1, nC))));
  const cellH = Math.max(32, Math.min(48, Math.floor(240 / Math.max(1, nR))));
  const W = padL + nC * cellW + 24;
  const H = padT + nR * cellH + 28;

  const cellColor = (v: number): { bg: string; fg: string } => {
    if (!Number.isFinite(v)) return { bg: '#E2E8F0', fg: '#475569' };
    if (data.unit === 'p') {
      if (v < 0.01) return { bg: '#047857', fg: '#FFFFFF' };
      if (v < 0.05) return { bg: '#10B981', fg: '#FFFFFF' };
      if (v < 0.1) return { bg: '#A7F3D0', fg: '#064E3B' };
      return { bg: '#F1F5F9', fg: '#475569' };
    }
    if (data.unit === '%') {
      const ratio = Math.max(0, Math.min(1, v / Math.max(1, maxV)));
      if (ratio > 0.7) return { bg: '#07152F', fg: '#FFFFFF' };
      if (ratio > 0.45) return { bg: '#1677FF', fg: '#FFFFFF' };
      if (ratio > 0.2) return { bg: '#60A5FA', fg: '#07152F' };
      if (ratio > 0.08) return { bg: '#DBEAFE', fg: '#1E3A8A' };
      return { bg: '#F8FAFC', fg: '#334155' };
    }
    const maxAbs = Math.max(0.01, Math.abs(minV), Math.abs(maxV));
    const t = Math.max(-1, Math.min(1, v / maxAbs));
    if (t > 0.55) return { bg: '#047857', fg: '#FFFFFF' };
    if (t > 0.18) return { bg: '#A7F3D0', fg: '#064E3B' };
    if (t < -0.55) return { bg: '#BE123C', fg: '#FFFFFF' };
    if (t < -0.18) return { bg: '#FECDD3', fg: '#881337' };
    return { bg: '#F1F5F9', fg: '#334155' };
  };

  return (
    <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 p-3.5 space-y-2.5 shadow-xs">
      <ChartToolbar title={data.title} svgRef={svgRef} lang={lang} onSendToSlides={onSendToSlides} />
      <div className="overflow-x-auto">
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="w-full h-auto max-h-[340px]">
          <rect width={W} height={H} fill="#FFFFFF" rx="8" />
          {data.colLabels.map((lbl, c) => (
            <text
              key={c}
              x={padL + c * cellW + cellW / 2}
              y={padT - 12}
              textAnchor="middle"
              fontSize="10"
              fontWeight="700"
              fill="#334155"
            >
              {lbl.length > 10 ? lbl.slice(0, 9) + '…' : lbl}
            </text>
          ))}
          {data.rowLabels.map((rlbl, r) => (
            <g key={r}>
              <text
                x={padL - 8}
                y={padT + r * cellH + cellH / 2 + 4}
                textAnchor="end"
                fontSize="10"
                fontWeight="700"
                fill="#334155"
              >
                {rlbl.length > 13 ? rlbl.slice(0, 12) + '…' : rlbl}
              </text>
              {data.colLabels.map((_, c) => {
                const val = data.matrix[r]?.[c] ?? 0;
                const { bg, fg } = cellColor(val);
                const isHov = hoverCell?.r === r && hoverCell?.c === c;
                const formatted =
                  data.unit === '%'
                    ? `${val.toFixed(1)}%`
                    : data.unit === 'p'
                    ? val < 0.001
                      ? '<.001'
                      : val.toFixed(3)
                    : val.toFixed(3);
                return (
                  <g
                    key={c}
                    onMouseEnter={() => setHoverCell({ r, c, val })}
                    onMouseLeave={() => setHoverCell(null)}
                    className="cursor-pointer"
                  >
                    <rect
                      x={padL + c * cellW + 1.5}
                      y={padT + r * cellH + 1.5}
                      width={cellW - 3}
                      height={cellH - 3}
                      rx="4"
                      fill={bg}
                      stroke={isHov ? '#F5B942' : '#FFFFFF'}
                      strokeWidth={isHov ? 2.2 : 1}
                    />
                    <text
                      x={padL + c * cellW + cellW / 2}
                      y={padT + r * cellH + cellH / 2 + 4}
                      textAnchor="middle"
                      fontSize="10"
                      fontWeight="600"
                      fill={fg}
                    >
                      {formatted}
                    </text>
                  </g>
                );
              })}
            </g>
          ))}
        </svg>
      </div>
      {hoverCell && (
        <div className="text-[11px] px-2.5 py-1 rounded bg-slate-900 text-slate-100 inline-block">
          <strong>{data.rowLabels[hoverCell.r]}</strong> → <strong>{data.colLabels[hoverCell.c]}</strong> :{' '}
          <span className="text-amber-300 font-semibold">
            {data.unit === '%' ? `${hoverCell.val.toFixed(2)}%` : hoverCell.val.toFixed(4)}
          </span>
        </div>
      )}
    </div>
  );
};

// ---------------- 3. Quantile Regression Curve β(τ) ----------------
const QuantileCurvesCard: React.FC<{
  data: NonNullable<AdvancedModelResult['quantileCurves']>;
  lang: AdvLang;
  onSendToSlides?: (title: string, svgMarkup: string) => void;
}> = ({ data, lang, onSendToSlides }) => {
  const t = TXT[lang];
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [hovIdx, setHovIdx] = useState<number | null>(null);

  const W = 640;
  const H = 290;
  const pad = { l: 56, r: 22, t: 24, b: 36 };
  const iw = W - pad.l - pad.r;
  const ih = H - pad.t - pad.b;

  const allY = [...data.coefs, ...data.ciLow, ...data.ciHigh, data.olsLine, 0];
  const yMin = Math.min(...allY);
  const yMax = Math.max(...allY);
  const spanY = Math.max(1e-6, yMax - yMin) * 1.1;
  const lo = yMin - (spanY - (yMax - yMin)) / 2;
  const hi = lo + spanY;

  const xScale = (i: number) => pad.l + (data.taus.length > 1 ? (i / (data.taus.length - 1)) * iw : iw / 2);
  const yScale = (v: number) => pad.t + (1 - (v - lo) / Math.max(1e-9, hi - lo)) * ih;

  const linePath = data.coefs.map((v, i) => `${i === 0 ? 'M' : 'L'} ${xScale(i).toFixed(1)} ${yScale(v).toFixed(1)}`).join(' ');
  const upperPts = data.ciHigh.map((v, i) => `${xScale(i).toFixed(1)},${yScale(v).toFixed(1)}`);
  const lowerPts = [...data.ciLow].reverse().map((v, i) => `${xScale(data.taus.length - 1 - i).toFixed(1)},${yScale(v).toFixed(1)}`);
  const bandPts = [...upperPts, ...lowerPts].join(' ');

  return (
    <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 p-3.5 space-y-2.5 shadow-xs">
      <ChartToolbar title={data.title} svgRef={svgRef} lang={lang} onSendToSlides={onSendToSlides} />
      <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="w-full h-auto rounded-lg bg-slate-50">
        <rect width={W} height={H} fill="#F8FAFC" rx="8" />
        {[0, 0.25, 0.5, 0.75, 1].map((frac, k) => {
          const val = lo + frac * (hi - lo);
          const y = yScale(val);
          return (
            <g key={k}>
              <line x1={pad.l} x2={W - pad.r} y1={y} y2={y} stroke="#E2E8F0" strokeDasharray="3 3" />
              <text x={pad.l - 7} y={y + 3} textAnchor="end" fontSize="9.5" fill="#475569">{val.toFixed(2)}</text>
            </g>
          );
        })}
        {/* Zero line */}
        {lo < 0 && hi > 0 && (
          <line x1={pad.l} x2={W - pad.r} y1={yScale(0)} y2={yScale(0)} stroke="#94A3B8" strokeWidth="1" />
        )}
        {/* OLS benchmark */}
        <line x1={pad.l} x2={W - pad.r} y1={yScale(data.olsLine)} y2={yScale(data.olsLine)} stroke="#E11D48" strokeWidth="1.5" strokeDasharray="6 4" />
        {/* 95% CI Band */}
        <polygon points={bandPts} fill="#1677FF" opacity="0.16" />
        {/* Coefficient line */}
        <path d={linePath} fill="none" stroke="#1677FF" strokeWidth="2.6" />
        {data.taus.map((tau, i) => (
          <g key={i} onMouseEnter={() => setHovIdx(i)} onMouseLeave={() => setHovIdx(null)} className="cursor-pointer">
            <circle cx={xScale(i)} cy={yScale(data.coefs[i])} r={hovIdx === i ? 6 : 4} fill="#07152F" stroke="#FFFFFF" strokeWidth="1.5" />
            <text x={xScale(i)} y={H - pad.b + 16} textAnchor="middle" fontSize="10" fill="#334155">τ={tau.toFixed(2)}</text>
          </g>
        ))}
        {/* Legend */}
        <g transform={`translate(${pad.l}, 14)`}>
          <rect x="0" y="-7" width="12" height="8" fill="#1677FF" opacity="0.25" />
          <text x="16" y="0" fontSize="9.5" fill="#334155">{t.ciBand}</text>
          <line x1="100" x2="116" y1="-3" y2="-3" stroke="#E11D48" strokeWidth="1.5" strokeDasharray="4 3" />
          <text x="120" y="0" fontSize="9.5" fill="#334155">{t.olsLine} ({data.olsLine.toFixed(3)})</text>
        </g>
      </svg>
      {hovIdx !== null && (
        <div className="text-[11px] px-2.5 py-1 rounded bg-slate-900 text-slate-100 inline-block">
          τ = <strong>{data.taus[hovIdx].toFixed(2)}</strong> | β(τ) = <strong className="text-sky-300">{data.coefs[hovIdx].toFixed(4)}</strong> | 95% CI: [{data.ciLow[hovIdx].toFixed(4)}, {data.ciHigh[hovIdx].toFixed(4)}]
        </div>
      )}
    </div>
  );
};

// ---------------- 4. Quantile-on-Quantile 3D Isometric Surface + 2D Grid ----------------
const QuantileSurfaceCard: React.FC<{
  data: NonNullable<AdvancedModelResult['quantileSurface']>;
  lang: AdvLang;
  onSendToSlides?: (title: string, svgMarkup: string) => void;
}> = ({ data, lang, onSendToSlides }) => {
  const t = TXT[lang];
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [viewMode, setViewMode] = useState<'3d' | '2d'>('3d');
  const [azimuth, setAzimuth] = useState(38);

  const flat = data.zMatrix.flat().filter((v) => Number.isFinite(v));
  const zMin = Math.min(...flat);
  const zMax = Math.max(...flat);
  const zSpan = Math.max(1e-6, zMax - zMin);

  const zColor = (v: number) => {
    const r = Math.max(0, Math.min(1, (v - zMin) / zSpan));
    if (r > 0.8) return '#773BFF';
    if (r > 0.6) return '#1677FF';
    if (r > 0.4) return '#16C8F4';
    if (r > 0.2) return '#34D399';
    return '#F5B942';
  };

  const nX = data.xTaus.length;
  const nY = data.yTaus.length;
  const W = 640;
  const H = 330;
  const rad = (azimuth * Math.PI) / 180;
  const cosA = Math.cos(rad);
  const sinA = Math.sin(rad);

  const project = (ix: number, iy: number, zVal: number) => {
    const nx = nX > 1 ? ix / (nX - 1) - 0.5 : 0;
    const ny = nY > 1 ? iy / (nY - 1) - 0.5 : 0;
    const nz = (zVal - zMin) / zSpan;
    const rx = nx * cosA - ny * sinA;
    const ry = nx * sinA + ny * cosA;
    return {
      sx: W / 2 + rx * 290,
      sy: H * 0.68 + ry * 125 - nz * 120,
      depth: ry,
    };
  };

  const quads = useMemo(() => {
    const out: Array<{ pts: string; color: string; zAvg: number; depth: number; label: string }> = [];
    for (let i = 0; i < nY - 1; i++) {
      for (let j = 0; j < nX - 1; j++) {
        const z00 = data.zMatrix[i]?.[j] ?? 0;
        const z10 = data.zMatrix[i]?.[j + 1] ?? 0;
        const z11 = data.zMatrix[i + 1]?.[j + 1] ?? 0;
        const z01 = data.zMatrix[i + 1]?.[j] ?? 0;
        const p0 = project(j, i, z00);
        const p1 = project(j + 1, i, z10);
        const p2 = project(j + 1, i + 1, z11);
        const p3 = project(j, i + 1, z01);
        const zAvg = (z00 + z10 + z11 + z01) / 4;
        out.push({
          pts: `${p0.sx.toFixed(1)},${p0.sy.toFixed(1)} ${p1.sx.toFixed(1)},${p1.sy.toFixed(1)} ${p2.sx.toFixed(1)},${p2.sy.toFixed(1)} ${p3.sx.toFixed(1)},${p3.sy.toFixed(1)}`,
          color: zColor(zAvg),
          zAvg,
          depth: (p0.depth + p1.depth + p2.depth + p3.depth) / 4,
          label: `${zAvg.toFixed(2)}`,
        });
      }
    }
    return out.sort((a, b) => a.depth - b.depth);
  }, [data, azimuth]);

  return (
    <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 p-3.5 space-y-2.5 shadow-xs">
      <ChartToolbar
        title={data.title}
        svgRef={svgRef}
        lang={lang}
        onSendToSlides={onSendToSlides}
        extra={
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => setViewMode('3d')}
              className={`inline-flex items-center gap-1 px-2 py-1 rounded text-[11px] font-medium transition ${
                viewMode === '3d' ? 'bg-slate-900 text-white' : 'bg-slate-100 text-slate-700'
              }`}
            >
              <Box className="w-3 h-3" /> {t.mode3d}
            </button>
            <button
              type="button"
              onClick={() => setViewMode('2d')}
              className={`inline-flex items-center gap-1 px-2 py-1 rounded text-[11px] font-medium transition ${
                viewMode === '2d' ? 'bg-slate-900 text-white' : 'bg-slate-100 text-slate-700'
              }`}
            >
              <Grid3x3 className="w-3 h-3" /> {t.mode2d}
            </button>
          </div>
        }
      />

      {viewMode === '3d' ? (
        <div className="space-y-2">
          <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="w-full h-auto rounded-lg bg-slate-950">
            <rect width={W} height={H} fill="#07152F" rx="8" />
            {quads.map((q, k) => (
              <polygon key={k} points={q.pts} fill={q.color} fillOpacity="0.88" stroke="#FFFFFF" strokeWidth="0.9" />
            ))}
            <text x="16" y="24" fontSize="10" fill="#CBD5E1">
              Z range: [{zMin.toFixed(3)} → {zMax.toFixed(3)}] | X(θ) × Y(τ)
            </text>
          </svg>
          <div className="flex items-center gap-2 text-[11px] text-slate-600 dark:text-slate-300">
            <span>{t.rotate}: {azimuth}°</span>
            <input
              type="range"
              min="10"
              max="80"
              value={azimuth}
              onChange={(e) => setAzimuth(Number(e.target.value))}
              className="w-40 accent-indigo-600"
            />
          </div>
        </div>
      ) : (
        <svg ref={svgRef} viewBox={`0 0 560 280`} className="w-full h-auto rounded-lg bg-white">
          <rect width="560" height="280" fill="#FFFFFF" rx="8" />
          {data.xTaus.map((xt, j) => (
            <text key={j} x={100 + j * 82 + 39} y={24} textAnchor="middle" fontSize="10" fontWeight="700" fill="#334155">
              θ={xt.toFixed(2)}
            </text>
          ))}
          {data.yTaus.map((yt, i) => (
            <g key={i}>
              <text x={90} y={40 + i * 44 + 25} textAnchor="end" fontSize="10" fontWeight="700" fill="#334155">
                τ={yt.toFixed(2)}
              </text>
              {data.xTaus.map((_, j) => {
                const v = data.zMatrix[i]?.[j] ?? 0;
                const fill = zColor(v);
                return (
                  <g key={j}>
                    <rect x={100 + j * 82} y={40 + i * 44} width="78" height="40" rx="5" fill={fill} opacity="0.92" />
                    <text x={100 + j * 82 + 39} y={40 + i * 44 + 24} textAnchor="middle" fontSize="10.5" fontWeight="700" fill="#07152F">
                      {v.toFixed(3)}
                    </text>
                  </g>
                );
              })}
            </g>
          ))}
        </svg>
      )}
    </div>
  );
};

// ---------------- 5. Dynamic Series / Volatility / Counterfactual Chart ----------------
const SeriesChartCard: React.FC<{
  data: NonNullable<AdvancedModelResult['seriesChart']>;
  lang: AdvLang;
  onSendToSlides?: (title: string, svgMarkup: string) => void;
}> = ({ data, lang, onSendToSlides }) => {
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [hovIdx, setHovIdx] = useState<number | null>(null);

  const W = 640;
  const H = 285;
  const pad = { l: 56, r: 22, t: 28, b: 36 };
  const iw = W - pad.l - pad.r;
  const ih = H - pad.t - pad.b;

  const allVals = data.lines.flatMap((l) => l.values).filter((v) => Number.isFinite(v));
  const minV = allVals.length ? Math.min(...allVals) : 0;
  const maxV = allVals.length ? Math.max(...allVals) : 1;
  const span = Math.max(1e-6, maxV - minV) * 1.1;
  const lo = minV - (span - (maxV - minV)) / 2;
  const hi = lo + span;
  const len = Math.max(1, data.labels.length);

  const xScale = (i: number) => pad.l + (len > 1 ? (i / (len - 1)) * iw : iw / 2);
  const yScale = (v: number) => pad.t + (1 - (v - lo) / Math.max(1e-9, hi - lo)) * ih;
  const stepLbl = Math.max(1, Math.ceil(len / 8));

  return (
    <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 p-3.5 space-y-2.5 shadow-xs">
      <ChartToolbar
        title={data.title}
        svgRef={svgRef}
        lang={lang}
        onSendToSlides={onSendToSlides}
        extra={
          <span className="inline-flex items-center gap-1 text-[10px] text-slate-500">
            <Activity className="w-3 h-3" /> {data.lines.length} series
          </span>
        }
      />
      <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="w-full h-auto rounded-lg bg-slate-50">
        <rect width={W} height={H} fill="#F8FAFC" rx="8" />
        {[0, 0.25, 0.5, 0.75, 1].map((f, k) => {
          const val = lo + f * (hi - lo);
          const y = yScale(val);
          return (
            <g key={k}>
              <line x1={pad.l} x2={W - pad.r} y1={y} y2={y} stroke="#E2E8F0" strokeDasharray="3 3" />
              <text x={pad.l - 7} y={y + 3} textAnchor="end" fontSize="9.5" fill="#475569">{val.toFixed(2)}</text>
            </g>
          );
        })}

        {data.lines.map((line, li) => {
          const path = line.values
            .map((v, i) => `${i === 0 ? 'M' : 'L'} ${xScale(i).toFixed(1)} ${yScale(v).toFixed(1)}`)
            .join(' ');
          return (
            <path
              key={li}
              d={path}
              fill="none"
              stroke={line.color}
              strokeWidth="2.3"
              strokeDasharray={line.dashed ? '6 4' : undefined}
            />
          );
        })}

        {hovIdx !== null && (
          <line x1={xScale(hovIdx)} x2={xScale(hovIdx)} y1={pad.t} y2={H - pad.b} stroke="#94A3B8" strokeDasharray="3 3" />
        )}

        {data.labels.map((lbl, i) => (
          <g key={i}>
            {i % stepLbl === 0 && (
              <text x={xScale(i)} y={H - pad.b + 16} textAnchor="middle" fontSize="9" fill="#475569">
                {lbl.length > 8 ? lbl.slice(0, 8) : lbl}
              </text>
            )}
            <rect
              x={xScale(i) - iw / (len * 2)}
              y={pad.t}
              width={Math.max(6, iw / len)}
              height={ih}
              fill="transparent"
              onMouseEnter={() => setHovIdx(i)}
              onMouseLeave={() => setHovIdx(null)}
            />
          </g>
        ))}

        {/* Legend */}
        <g transform={`translate(${pad.l}, 14)`}>
          {data.lines.slice(0, 4).map((l, idx) => (
            <g key={idx} transform={`translate(${idx * 145}, 0)`}>
              <line x1="0" x2="14" y1="-3" y2="-3" stroke={l.color} strokeWidth="2.4" strokeDasharray={l.dashed ? '4 2' : undefined} />
              <text x="18" y="0" fontSize="9" fill="#334155">
                {l.name.length > 18 ? l.name.slice(0, 17) + '…' : l.name}
              </text>
            </g>
          ))}
        </g>
      </svg>
      {hovIdx !== null && (
        <div className="text-[11px] px-2.5 py-1 rounded bg-slate-900 text-slate-100 flex flex-wrap gap-3">
          <strong className="text-amber-300">{data.labels[hovIdx]}</strong>
          {data.lines.map((l, li) => (
            <span key={li}>
              {l.name}: <strong>{(l.values[hovIdx] ?? 0).toFixed(4)}</strong>
            </span>
          ))}
        </div>
      )}
    </div>
  );
};

// ---------------- Main Suite ----------------
export const AdvancedChartsSuite: React.FC<AdvancedChartsSuiteProps> = ({ result, lang, onSendToSlides }) => {
  const t = TXT[lang];
  const hasAny = Boolean(result.network || result.heatmap || result.quantileCurves || result.quantileSurface || result.seriesChart);

  if (!hasAny) {
    return (
      <div className="rounded-xl border border-dashed border-slate-300 dark:border-slate-700 p-6 text-center text-xs text-slate-500">
        {t.noCharts}
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {result.network && <SpilloverNetworkCard data={result.network} lang={lang} onSendToSlides={onSendToSlides} />}
      {result.heatmap && <HeatmapCard data={result.heatmap} lang={lang} onSendToSlides={onSendToSlides} />}
      {result.quantileCurves && <QuantileCurvesCard data={result.quantileCurves} lang={lang} onSendToSlides={onSendToSlides} />}
      {result.quantileSurface && <QuantileSurfaceCard data={result.quantileSurface} lang={lang} onSendToSlides={onSendToSlides} />}
      {result.seriesChart && <SeriesChartCard data={result.seriesChart} lang={lang} onSendToSlides={onSendToSlides} />}
    </div>
  );
};
