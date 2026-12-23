import React from 'react';
import type { SlideChartData, SlideChartType, SlideDesignTokens } from '../../types/office';

interface SlideChartRendererProps {
  chart: SlideChartData;
  tokens: SlideDesignTokens;
  compact?: boolean;
}

export const ALL_CHART_TYPES: Array<{ id: SlideChartType; label: string }> = [
  { id: 'column', label: 'Column' },
  { id: 'bar', label: 'Horizontal Bar' },
  { id: 'line', label: 'Line' },
  { id: 'area', label: 'Area' },
  { id: 'pie', label: 'Pie' },
  { id: 'doughnut', label: 'Doughnut' },
  { id: 'scatter', label: 'Scatter Plot' },
  { id: 'bubble', label: 'Bubble' },
  { id: 'histogram', label: 'Histogram' },
  { id: 'boxplot', label: 'Box Plot' },
  { id: 'waterfall', label: 'Waterfall' },
  { id: 'funnel', label: 'Funnel' },
  { id: 'radar', label: 'Radar' },
  { id: 'heatmap', label: 'Heatmap' },
  { id: 'geo', label: 'Geographic' },
  { id: 'financial', label: 'Financial OHLC' },
];

const PALETTE = ['#1677FF', '#16C8F4', '#773BFF', '#F5B942', '#10B981', '#F97316'];

export const SlideChartRenderer: React.FC<SlideChartRendererProps> = ({
  chart,
  tokens,
  compact = false,
}) => {
  const type: SlideChartType = chart.chartType || 'column';
  const labels = chart.labels?.length ? chart.labels : ['Q1', 'Q2', 'Q3', 'Q4'];
  const values = chart.values?.length ? chart.values : [25, 45, 62, 80];
  const sec = chart.secondaryValues || values.map((v) => Math.round(v * 0.78));
  const accent = tokens.accentHex || '#1677FF';
  const secAccent = tokens.accentSecondaryHex || '#F5B942';
  const textCol = tokens.subHex || '#94A3B8';
  const gridCol = tokens.borderHex || 'rgba(148,163,184,0.22)';

  const maxV = Math.max(1, ...values.map((v) => Math.abs(v)), ...sec.map((v) => Math.abs(v)));
  const minV = Math.min(0, ...values);
  const span = Math.max(1, maxV - minV);

  const w = 520;
  const h = compact ? 180 : 250;
  const padL = 42;
  const padR = 20;
  const padT = 18;
  const padB = 30;
  const plotW = w - padL - padR;
  const plotH = h - padT - padB;

  const yPos = (val: number) => padT + plotH - ((val - minV) / span) * plotH;

  if (type === 'pie' || type === 'doughnut') {
    const total = Math.max(1, values.reduce((a, b) => a + Math.max(0, b), 0));
    const cx = 140;
    const cy = h / 2;
    const r = Math.min(76, h * 0.38);
    let angle = -Math.PI / 2;
    const slices = values.map((v, i) => {
      const frac = Math.max(0, v) / total;
      const start = angle;
      const end = angle + frac * Math.PI * 2;
      angle = end;
      const large = frac > 0.5 ? 1 : 0;
      const x1 = cx + r * Math.cos(start);
      const y1 = cy + r * Math.sin(start);
      const x2 = cx + r * Math.cos(end);
      const y2 = cy + r * Math.sin(end);
      const path = `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
      return { path, color: PALETTE[i % PALETTE.length], label: labels[i] || `Item ${i + 1}`, val: v, pct: Math.round(frac * 100) };
    });

    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {slices.map((s, i) => (
          <path key={i} d={s.path} fill={s.color} stroke={tokens.surfaceHex} strokeWidth={2} />
        ))}
        {type === 'doughnut' && <circle cx={cx} cy={cy} r={r * 0.52} fill={tokens.surfaceHex} />}
        {type === 'doughnut' && (
          <text x={cx} y={cy + 4} textAnchor="middle" fill={tokens.fgHex} fontSize="13" fontWeight="700">
            {total.toLocaleString()}
          </text>
        )}
        {slices.slice(0, 6).map((s, i) => (
          <g key={i} transform={`translate(255, ${28 + i * 24})`}>
            <rect width="10" height="10" rx="2" fill={s.color} />
            <text x="16" y="9" fill={tokens.fgHex} fontSize="11" fontFamily={tokens.bodyFont}>
              {s.label}: {s.val} ({s.pct}%)
            </text>
          </g>
        ))}
      </svg>
    );
  }

  if (type === 'bar') {
    const rowH = plotH / labels.length;
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {labels.map((lbl, i) => {
          const val = values[i] ?? 0;
          const bw = Math.max(8, (Math.abs(val) / maxV) * (plotW - 55));
          const y = padT + i * rowH + rowH * 0.2;
          return (
            <g key={i}>
              <text x={padL + 46} y={y + rowH * 0.42} textAnchor="end" fill={textCol} fontSize="10">
                {lbl.slice(0, 12)}
              </text>
              <rect
                x={padL + 54}
                y={y}
                width={bw}
                height={Math.max(8, rowH * 0.58)}
                rx="3"
                fill={PALETTE[i % PALETTE.length]}
              />
              <text x={padL + 60 + bw} y={y + rowH * 0.42} fill={tokens.fgHex} fontSize="10" fontWeight="600">
                {val}
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (type === 'radar') {
    const cx = w / 2;
    const cy = h / 2 + 4;
    const r = Math.min(72, h * 0.36);
    const n = Math.max(3, labels.length);
    const pt = (idx: number, ratio: number) => {
      const a = -Math.PI / 2 + (idx / n) * Math.PI * 2;
      return `${(cx + r * ratio * Math.cos(a)).toFixed(1)},${(cy + r * ratio * Math.sin(a)).toFixed(1)}`;
    };
    const poly1 = labels.map((_, i) => pt(i, Math.max(0.12, (values[i] ?? 0) / maxV))).join(' ');
    const poly2 = labels.map((_, i) => pt(i, Math.max(0.12, (sec[i] ?? 0) / maxV))).join(' ');

    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {[0.33, 0.66, 1].map((ring) => (
          <polygon
            key={ring}
            points={labels.map((_, i) => pt(i, ring)).join(' ')}
            fill="none"
            stroke={gridCol}
            strokeWidth="1"
          />
        ))}
        {labels.map((lbl, i) => {
          const a = -Math.PI / 2 + (i / n) * Math.PI * 2;
          const lx = cx + (r + 18) * Math.cos(a);
          const ly = cy + (r + 14) * Math.sin(a);
          return (
            <text key={i} x={lx} y={ly} textAnchor="middle" fill={textCol} fontSize="10">
              {lbl.slice(0, 10)}
            </text>
          );
        })}
        <polygon points={poly2} fill={secAccent} fillOpacity="0.18" stroke={secAccent} strokeWidth="1.5" />
        <polygon points={poly1} fill={accent} fillOpacity="0.28" stroke={accent} strokeWidth="2.2" />
      </svg>
    );
  }

  if (type === 'funnel') {
    const sorted = [...values].map((v, i) => ({ v, l: labels[i] || `Stage ${i + 1}` }));
    const stageH = plotH / Math.max(1, sorted.length);
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {sorted.map((item, i) => {
          const ratio = Math.max(0.24, item.v / maxV);
          const topW = plotW * 0.72 * ratio;
          const y = padT + i * stageH + 3;
          const x = w / 2 - topW / 2;
          return (
            <g key={i}>
              <rect x={x} y={y} width={topW} height={Math.max(14, stageH - 6)} rx="5" fill={PALETTE[i % PALETTE.length]} />
              <text x={w / 2} y={y + stageH / 2 + 1} textAnchor="middle" fill="#FFFFFF" fontSize="10.5" fontWeight="600">
                {item.l}: {item.v}
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (type === 'heatmap') {
    const cols = Math.max(3, labels.length);
    const rows = 4;
    const cw = plotW / cols;
    const ch = plotH / rows;
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {Array.from({ length: rows }).map((_, r) =>
          labels.map((lbl, c) => {
            const base = values[c] ?? 40;
            const cellVal = Math.round(base * (0.55 + ((r + c) % 4) * 0.18));
            const alpha = Math.min(0.95, Math.max(0.18, cellVal / maxV));
            return (
              <g key={`${r}-${c}`}>
                <rect
                  x={padL + c * cw + 2}
                  y={padT + r * ch + 2}
                  width={Math.max(12, cw - 4)}
                  height={Math.max(12, ch - 4)}
                  rx="4"
                  fill={accent}
                  fillOpacity={alpha}
                />
                <text
                  x={padL + c * cw + cw / 2}
                  y={padT + r * ch + ch / 2 + 3}
                  textAnchor="middle"
                  fill={alpha > 0.52 ? '#FFFFFF' : tokens.fgHex}
                  fontSize="9.5"
                  fontWeight="600"
                >
                  {cellVal}
                </text>
                {r === rows - 1 && (
                  <text x={padL + c * cw + cw / 2} y={h - 8} textAnchor="middle" fill={textCol} fontSize="9.5">
                    {lbl.slice(0, 8)}
                  </text>
                )}
              </g>
            );
          })
        )}
      </svg>
    );
  }

  if (type === 'geo') {
    const coords = labels.map((lbl, i) => ({
      lbl,
      val: values[i] ?? 30,
      cx: padL + 44 + ((i * 97) % Math.max(120, plotW - 88)),
      cy: padT + 26 + ((i * 53) % Math.max(60, plotH - 52)),
    }));
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        <rect x={padL} y={padT} width={plotW} height={plotH} rx="10" fill={tokens.bgHex} stroke={gridCol} />
        <path
          d={`M ${padL + 20} ${padT + plotH * 0.4} Q ${padL + plotW * 0.45} ${padT + 14} ${padL + plotW - 22} ${padT + plotH * 0.48}`}
          fill="none"
          stroke={gridCol}
          strokeWidth="1.5"
          strokeDasharray="4 4"
        />
        {coords.map((pt, i) => {
          const rad = 8 + (pt.val / maxV) * 18;
          return (
            <g key={i}>
              <circle cx={pt.cx} cy={pt.cy} r={rad * 1.45} fill={PALETTE[i % PALETTE.length]} fillOpacity="0.18" />
              <circle cx={pt.cx} cy={pt.cy} r={rad * 0.7} fill={PALETTE[i % PALETTE.length]} />
              <text x={pt.cx} y={pt.cy + rad + 12} textAnchor="middle" fill={tokens.fgHex} fontSize="10" fontWeight="600">
                {pt.lbl} ({pt.val})
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (type === 'scatter' || type === 'bubble') {
    const stepX = plotW / Math.max(1, labels.length);
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {[0.25, 0.5, 0.75, 1].map((g) => (
          <line key={g} x1={padL} y1={padT + plotH * (1 - g)} x2={w - padR} y2={padT + plotH * (1 - g)} stroke={gridCol} strokeDasharray="3 3" />
        ))}
        {values.map((val, i) => {
          const x = padL + stepX * i + stepX / 2;
          const y = yPos(val);
          const rad = type === 'bubble' ? 8 + ((sec[i] ?? val) / maxV) * 14 : 6;
          return (
            <g key={i}>
              <circle cx={x} cy={y} r={rad} fill={PALETTE[i % PALETTE.length]} fillOpacity={type === 'bubble' ? 0.68 : 0.92} stroke="#FFFFFF" strokeWidth="1.2" />
              <text x={x} y={h - 8} textAnchor="middle" fill={textCol} fontSize="9.5">{labels[i]}</text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (type === 'boxplot' || type === 'financial') {
    const colW = plotW / labels.length;
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {[0.25, 0.5, 0.75].map((g) => (
          <line key={g} x1={padL} y1={padT + plotH * g} x2={w - padR} y2={padT + plotH * g} stroke={gridCol} />
        ))}
        {values.map((val, i) => {
          const cx = padL + colW * i + colW / 2;
          const high = Math.min(maxV, val * 1.18);
          const low = Math.max(minV, val * 0.72);
          const q3 = val * 1.06;
          const q1 = val * 0.84;
          const yH = yPos(high);
          const yL = yPos(low);
          const yTop = yPos(q3);
          const yBot = yPos(q1);
          const isUp = i === 0 || val >= values[i - 1];
          const color = type === 'financial' ? (isUp ? '#10B981' : '#EF4444') : PALETTE[i % PALETTE.length];
          return (
            <g key={i}>
              <line x1={cx} y1={yH} x2={cx} y2={yL} stroke={color} strokeWidth="2" />
              <rect x={cx - 12} y={yTop} width="24" height={Math.max(8, yBot - yTop)} rx="2" fill={color} fillOpacity="0.82" />
              <line x1={cx - 12} y1={yPos(val)} x2={cx + 12} y2={yPos(val)} stroke="#FFFFFF" strokeWidth="1.8" />
              <text x={cx} y={h - 8} textAnchor="middle" fill={textCol} fontSize="9.5">{labels[i]}</text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (type === 'waterfall') {
    let running = 0;
    const colW = plotW / labels.length;
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {values.map((val, i) => {
          const start = i === labels.length - 1 ? 0 : running;
          const end = i === labels.length - 1 ? running : running + val;
          if (i < labels.length - 1) running = end;
          const y1 = yPos(Math.max(start, end));
          const y2 = yPos(Math.min(start, end));
          const barH = Math.max(6, y2 - y1);
          const fill = i === labels.length - 1 ? accent : val >= 0 ? '#10B981' : '#EF4444';
          return (
            <g key={i}>
              <rect x={padL + i * colW + colW * 0.2} y={y1} width={colW * 0.6} height={barH} rx="3" fill={fill} />
              <text x={padL + i * colW + colW / 2} y={y1 - 4} textAnchor="middle" fill={tokens.fgHex} fontSize="9.5" fontWeight="600">
                {i === labels.length - 1 ? end : val >= 0 ? `+${val}` : val}
              </text>
              <text x={padL + i * colW + colW / 2} y={h - 8} textAnchor="middle" fill={textCol} fontSize="9.5">{labels[i]}</text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (type === 'line' || type === 'area') {
    const stepX = plotW / Math.max(1, labels.length - 1);
    const pts = values.map((v, i) => `${(padL + i * stepX).toFixed(1)},${yPos(v).toFixed(1)}`).join(' ');
    const areaPts = `${padL},${padT + plotH} ${pts} ${padL + (values.length - 1) * stepX},${padT + plotH}`;
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {[0, 0.33, 0.66, 1].map((g) => (
          <line key={g} x1={padL} y1={padT + plotH * g} x2={w - padR} y2={padT + plotH * g} stroke={gridCol} />
        ))}
        {type === 'area' && <polygon points={areaPts} fill={accent} fillOpacity="0.22" />}
        <polyline points={pts} fill="none" stroke={accent} strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" />
        {values.map((v, i) => {
          const x = padL + i * stepX;
          const y = yPos(v);
          return (
            <g key={i}>
              <circle cx={x} cy={y} r="4.5" fill={secAccent} stroke={tokens.bgHex} strokeWidth="1.5" />
              <text x={x} y={y - 9} textAnchor="middle" fill={tokens.fgHex} fontSize="9.5" fontWeight="600">{v}</text>
              <text x={x} y={h - 8} textAnchor="middle" fill={textCol} fontSize="9.5">{labels[i]}</text>
            </g>
          );
        })}
      </svg>
    );
  }

  // Default: column or histogram
  const colW = plotW / labels.length;
  const gapRatio = type === 'histogram' ? 0.04 : 0.28;
  return (
    <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
      {[0, 0.33, 0.66, 1].map((g) => (
        <line key={g} x1={padL} y1={padT + plotH * g} x2={w - padR} y2={padT + plotH * g} stroke={gridCol} />
      ))}
      {values.map((v, i) => {
        const bw = colW * (1 - gapRatio);
        const x = padL + i * colW + (colW - bw) / 2;
        const y = yPos(v);
        const bh = Math.max(4, padT + plotH - y);
        return (
          <g key={i}>
            <rect x={x} y={y} width={bw} height={bh} rx={type === 'histogram' ? 1 : 4} fill={PALETTE[i % PALETTE.length]} />
            <text x={x + bw / 2} y={y - 5} textAnchor="middle" fill={tokens.fgHex} fontSize="10" fontWeight="600">
              {v}
            </text>
            <text x={x + bw / 2} y={h - 8} textAnchor="middle" fill={textCol} fontSize="10">
              {labels[i]?.slice(0, 10)}
            </text>
          </g>
        );
      })}
    </svg>
  );
};
