import React, { useMemo, useRef, useState } from 'react';
import { Download, ZoomIn, ZoomOut, Presentation } from 'lucide-react';
import {
  computeAcfPacf,
  normalInv,
  runForecastComparison,
  runVar1AndIrf,
} from '../../engines/smartSheetsAiEngine';
import { computeCorrelationMatrix, computeDescriptiveStats, runMultipleOls } from '../../engines/econometricsEngine';

export type CurveKind =
  | 'histogram'
  | 'boxplot'
  | 'scatter'
  | 'residuals'
  | 'qq'
  | 'heatmap'
  | 'acf_pacf'
  | 'forecast'
  | 'irf'
  | 'supply_demand'
  | 'cost_curves'
  | 'phillips'
  | 'is_lm'
  | 'yield_curve';

interface SmartCurvesPanelProps {
  numericCols: Array<{ colIdx: number; name: string; values: number[] }>;
  onSendChartToSlides?: (title: string, svgMarkup: string) => void;
}

const CURVE_LIST: Array<{ id: CurveKind; label: string; group: 'Data' | 'Econometrics' | 'Economics Theory' }> = [
  { id: 'histogram', label: 'Histogram & Density', group: 'Data' },
  { id: 'boxplot', label: 'Boxplot & Outliers', group: 'Data' },
  { id: 'scatter', label: 'Scatter + Regression Fit', group: 'Data' },
  { id: 'residuals', label: 'Residual Plot', group: 'Econometrics' },
  { id: 'qq', label: 'Normal Q-Q Plot', group: 'Econometrics' },
  { id: 'heatmap', label: 'Correlation Heatmap', group: 'Econometrics' },
  { id: 'acf_pacf', label: 'ACF & PACF Correlogram', group: 'Econometrics' },
  { id: 'forecast', label: 'Forecasting Fan (95% CI)', group: 'Econometrics' },
  { id: 'irf', label: 'VAR Impulse Response (IRF)', group: 'Econometrics' },
  { id: 'supply_demand', label: 'Supply & Demand', group: 'Economics Theory' },
  { id: 'cost_curves', label: 'Cost Curves (ATC/AVC/MC)', group: 'Economics Theory' },
  { id: 'phillips', label: 'Phillips Curve', group: 'Economics Theory' },
  { id: 'is_lm', label: 'IS-LM Equilibrium', group: 'Economics Theory' },
  { id: 'yield_curve', label: 'Yield Curve', group: 'Economics Theory' },
];

export const SmartCurvesPanel: React.FC<SmartCurvesPanelProps> = ({ numericCols, onSendChartToSlides }) => {
  const svgRef = useRef<SVGSVGElement>(null);
  const [curve, setCurve] = useState<CurveKind>('histogram');
  const [xIdx, setXIdx] = useState(0);
  const [yIdx, setYIdx] = useState(Math.min(1, Math.max(0, numericCols.length - 1)));
  const [zoom, setZoom] = useState(1);
  const [customTitle, setCustomTitle] = useState('');

  // Interactive Economics Theory parameters
  const [demandA, setDemandA] = useState(100);
  const [supplyC, setSupplyC] = useState(10);
  const [fiscalG, setFiscalG] = useState(50);
  const [moneyM, setMoneyM] = useState(50);
  const [yieldSlope, setYieldSlope] = useState(1.8);
  const [inflationExp, setInflationExp] = useState(3.2);

  const primaryCol = numericCols[xIdx] || numericCols[0];
  const secondaryCol = numericCols[yIdx] || numericCols[1] || numericCols[0];

  const chartTitle = customTitle.trim() || CURVE_LIST.find((c) => c.id === curve)?.label || 'Smart Curve';

  const exportSvg = () => {
    if (!svgRef.current) return;
    const xml = new XMLSerializer().serializeToString(svgRef.current);
    const blob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${curve}_curve.svg`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportPng = () => {
    if (!svgRef.current) return;
    const xml = new XMLSerializer().serializeToString(svgRef.current);
    const svg64 = btoa(unescape(encodeURIComponent(xml)));
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = 1280;
      canvas.height = 720;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      const a = document.createElement('a');
      a.href = canvas.toDataURL('image/png');
      a.download = `${curve}_curve_hd.png`;
      a.click();
    };
    img.src = `data:image/svg+xml;base64,${svg64}`;
  };

  const W = 680;
  const H = 370;
  const PAD = { t: 44, r: 30, b: 48, l: 56 };
  const plotW = W - PAD.l - PAD.r;
  const plotH = H - PAD.t - PAD.b;

  const renderedSvgBody = useMemo(() => {
    const vals = primaryCol?.values || [10, 12, 14, 15, 18, 22, 24, 28, 30, 35];
    const vals2 = secondaryCol?.values || vals.map((v, i) => 5 + v * 1.4 + (i % 3) * 2);

    // 1. Histogram + Normal Density
    if (curve === 'histogram') {
      const min = Math.min(...vals);
      const max = Math.max(...vals);
      const bins = 7;
      const span = Math.max(1e-6, max - min);
      const bw = span / bins;
      const counts = Array(bins).fill(0);
      vals.forEach((v) => {
        const idx = Math.min(bins - 1, Math.floor((v - min) / bw));
        counts[idx]++;
      });
      const maxC = Math.max(1, ...counts);
      const desc = computeDescriptiveStats(vals, primaryCol?.name || 'X');
      const sd = Math.max(1e-6, desc.stdDev);
      const densityPts = Array.from({ length: 40 }, (_, i) => {
        const xv = min + (span * i) / 39;
        const pdf = (1 / (sd * Math.sqrt(2 * Math.PI))) * Math.exp(-0.5 * ((xv - desc.mean) / sd) ** 2);
        const scaled = pdf * vals.length * bw;
        const sx = PAD.l + (plotW * i) / 39;
        const sy = PAD.t + plotH - (Math.min(scaled, maxC * 1.15) / (maxC * 1.15)) * plotH;
        return `${sx.toFixed(1)},${sy.toFixed(1)}`;
      }).join(' ');
      return (
        <>
          {counts.map((c, i) => {
            const h = (c / (maxC * 1.15)) * plotH;
            const x = PAD.l + (plotW / bins) * i + 3;
            const w = plotW / bins - 6;
            return (
              <g key={i}>
                <rect x={x} y={PAD.t + plotH - h} width={w} height={h} rx={3} fill="#1677FF" fillOpacity={0.78} />
                <text x={x + w / 2} y={PAD.t + plotH - h - 5} textAnchor="middle" fontSize="10" fill="#475569">{c}</text>
              </g>
            );
          })}
          <polyline fill="none" stroke="#EF4444" strokeWidth={2.5} points={densityPts} />
          <text x={PAD.l} y={H - 12} fontSize="10" fill="#64748B">{min.toFixed(1)}</text>
          <text x={W - PAD.r} y={H - 12} textAnchor="end" fontSize="10" fill="#64748B">{max.toFixed(1)}</text>
          <text x={W / 2} y={H - 10} textAnchor="middle" fontSize="11" fill="#334155">
            {primaryCol?.name || 'Series'} (μ={desc.mean.toFixed(2)}, σ={desc.stdDev.toFixed(2)}, JB p={desc.jarqueBeraP.toFixed(3)})
          </text>
        </>
      );
    }

    // 2. Boxplot
    if (curve === 'boxplot') {
      const desc = computeDescriptiveStats(vals, primaryCol?.name || 'X');
      const lo = Math.min(desc.min, desc.q1 - 1.5 * desc.iqr);
      const hi = Math.max(desc.max, desc.q3 + 1.5 * desc.iqr);
      const span = Math.max(1e-6, hi - lo);
      const sx = (v: number) => PAD.l + ((v - lo) / span) * plotW;
      const cy = PAD.t + plotH / 2;
      const wLo = Math.max(desc.min, desc.q1 - 1.5 * desc.iqr);
      const wHi = Math.min(desc.max, desc.q3 + 1.5 * desc.iqr);
      return (
        <>
          <line x1={sx(wLo)} y1={cy} x2={sx(wHi)} y2={cy} stroke="#334155" strokeWidth={2} />
          <line x1={sx(wLo)} y1={cy - 22} x2={sx(wLo)} y2={cy + 22} stroke="#334155" strokeWidth={2} />
          <line x1={sx(wHi)} y1={cy - 22} x2={sx(wHi)} y2={cy + 22} stroke="#334155" strokeWidth={2} />
          <rect x={sx(desc.q1)} y={cy - 44} width={Math.max(4, sx(desc.q3) - sx(desc.q1))} height={88} rx={4} fill="#1677FF" fillOpacity={0.22} stroke="#1677FF" strokeWidth={2} />
          <line x1={sx(desc.median)} y1={cy - 44} x2={sx(desc.median)} y2={cy + 44} stroke="#0F172A" strokeWidth={3} />
          {desc.outlierValues.map((ov, i) => (
            <circle key={i} cx={sx(ov)} cy={cy} r={5} fill="#EF4444" />
          ))}
          <text x={sx(desc.q1)} y={cy + 62} textAnchor="middle" fontSize="10" fill="#475569">Q1: {desc.q1.toFixed(2)}</text>
          <text x={sx(desc.median)} y={cy - 54} textAnchor="middle" fontSize="10" fontWeight="bold" fill="#0F172A">Med: {desc.median.toFixed(2)}</text>
          <text x={sx(desc.q3)} y={cy + 62} textAnchor="middle" fontSize="10" fill="#475569">Q3: {desc.q3.toFixed(2)}</text>
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Outliers detected (1.5×IQR): {desc.outlierValues.length}
          </text>
        </>
      );
    }

    // 3. Scatter + OLS Regression Fit
    if (curve === 'scatter' || curve === 'residuals') {
      const n = Math.min(vals.length, vals2.length);
      if (n < 4) return <text x={W / 2} y={H / 2} textAnchor="middle" fontSize="12" fill="#64748B">Need ≥ 4 paired numeric rows.</text>;
      const ols = runMultipleOls(vals2.slice(0, n), [{ name: primaryCol?.name || 'X', values: vals.slice(0, n) }]);
      const xSeries = curve === 'scatter' ? vals.slice(0, n) : ols.fitted;
      const ySeries = curve === 'scatter' ? vals2.slice(0, n) : ols.residuals;
      const minX = Math.min(...xSeries);
      const maxX = Math.max(...xSeries);
      const minY = Math.min(...ySeries, curve === 'residuals' ? -1e-6 : Math.min(...ySeries));
      const maxY = Math.max(...ySeries, curve === 'residuals' ? 1e-6 : Math.max(...ySeries));
      const sx = (v: number) => PAD.l + ((v - minX) / Math.max(1e-6, maxX - minX)) * plotW;
      const sy = (v: number) => PAD.t + plotH - ((v - minY) / Math.max(1e-6, maxY - minY)) * plotH;
      const b0 = ols.coefficients[0].estimate;
      const b1 = ols.coefficients[1].estimate;
      return (
        <>
          {curve === 'residuals' && (
            <line x1={PAD.l} y1={sy(0)} x2={W - PAD.r} y2={sy(0)} stroke="#EF4444" strokeDasharray="4 4" strokeWidth={1.5} />
          )}
          {curve === 'scatter' && (
            <line x1={sx(minX)} y1={sy(b0 + b1 * minX)} x2={sx(maxX)} y2={sy(b0 + b1 * maxX)} stroke="#773BFF" strokeWidth={2.5} />
          )}
          {xSeries.map((xv, i) => (
            <circle key={i} cx={sx(xv)} cy={sy(ySeries[i])} r={4.5} fill={curve === 'scatter' ? '#1677FF' : '#0EA5E9'} fillOpacity={0.85} />
          ))}
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            {curve === 'scatter'
              ? `ŷ = ${b0.toFixed(2)} + ${b1.toFixed(2)}x   |   R² = ${ols.rSquared.toFixed(4)}`
              : `Residuals vs Fitted Values (DW = ${ols.durbinWatson.toFixed(2)}, BP p = ${ols.breuschPaganP.toFixed(3)})`}
          </text>
        </>
      );
    }

    // 4. Q-Q Plot
    if (curve === 'qq') {
      const sorted = [...vals].sort((a, b) => a - b);
      const n = sorted.length;
      const theo = sorted.map((_, i) => normalInv((i + 0.625) / (n + 0.25)));
      const minX = Math.min(...theo);
      const maxX = Math.max(...theo);
      const minY = sorted[0];
      const maxY = sorted[n - 1];
      const sx = (v: number) => PAD.l + ((v - minX) / Math.max(1e-6, maxX - minX)) * plotW;
      const sy = (v: number) => PAD.t + plotH - ((v - minY) / Math.max(1e-6, maxY - minY)) * plotH;
      return (
        <>
          <line x1={PAD.l} y1={PAD.t + plotH} x2={W - PAD.r} y2={PAD.t} stroke="#EF4444" strokeDasharray="5 4" strokeWidth={1.8} />
          {sorted.map((yv, i) => (
            <circle key={i} cx={sx(theo[i])} cy={sy(yv)} r={4.2} fill="#1677FF" />
          ))}
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Theoretical Normal Quantiles (z) vs Observed Quantiles
          </text>
        </>
      );
    }

    // 5. Correlation Heatmap
    if (curve === 'heatmap') {
      const cols = numericCols.slice(0, 6);
      if (cols.length < 2) return <text x={W / 2} y={H / 2} textAnchor="middle" fontSize="12" fill="#64748B">Need ≥ 2 numeric columns.</text>;
      const mat = computeCorrelationMatrix(cols);
      const k = mat.labels.length;
      const cellW = Math.min(82, (plotW - 50) / k);
      const cellH = Math.min(44, (plotH - 20) / k);
      const startX = PAD.l + 44;
      const startY = PAD.t + 10;
      return (
        <>
          {mat.labels.map((lbl, r) => (
            <g key={lbl}>
              <text x={startX - 8} y={startY + r * cellH + cellH / 2 + 4} textAnchor="end" fontSize="10" fill="#334155">
                {lbl.slice(0, 10)}
              </text>
              <text x={startX + r * cellW + cellW / 2} y={startY + k * cellH + 16} textAnchor="middle" fontSize="9.5" fill="#334155">
                {lbl.slice(0, 9)}
              </text>
              {mat.correlation[r].map((v, c) => {
                const hue = v >= 0 ? `rgba(22, 119, 255, ${0.15 + Math.abs(v) * 0.78})` : `rgba(239, 68, 68, ${0.15 + Math.abs(v) * 0.78})`;
                return (
                  <g key={c}>
                    <rect x={startX + c * cellW} y={startY + r * cellH} width={cellW - 2} height={cellH - 2} rx={3} fill={hue} />
                    <text
                      x={startX + c * cellW + cellW / 2}
                      y={startY + r * cellH + cellH / 2 + 4}
                      textAnchor="middle"
                      fontSize="10"
                      fontWeight="600"
                      fill={Math.abs(v) > 0.55 ? '#FFFFFF' : '#0F172A'}
                    >
                      {v.toFixed(2)}
                    </text>
                  </g>
                );
              })}
            </g>
          ))}
        </>
      );
    }

    // 6. ACF & PACF
    if (curve === 'acf_pacf') {
      const res = computeAcfPacf(vals, 8);
      const midY = PAD.t + plotH / 2;
      const barSpan = plotW / Math.max(1, res.lags.length);
      const scaleY = plotH * 0.42;
      return (
        <>
          <line x1={PAD.l} y1={midY} x2={W - PAD.r} y2={midY} stroke="#334155" strokeWidth={1.2} />
          <line x1={PAD.l} y1={midY - res.band95 * scaleY} x2={W - PAD.r} y2={midY - res.band95 * scaleY} stroke="#1677FF" strokeDasharray="4 4" />
          <line x1={PAD.l} y1={midY + res.band95 * scaleY} x2={W - PAD.r} y2={midY + res.band95 * scaleY} stroke="#1677FF" strokeDasharray="4 4" />
          {res.lags.map((lag, i) => {
            const cx = PAD.l + i * barSpan + barSpan / 2;
            const aH = res.acf[i] * scaleY;
            const pH = res.pacf[i] * scaleY;
            return (
              <g key={lag}>
                <rect x={cx - 10} y={aH >= 0 ? midY - aH : midY} width={9} height={Math.abs(aH)} fill="#1677FF" />
                <rect x={cx + 1} y={pH >= 0 ? midY - pH : midY} width={9} height={Math.abs(pH)} fill="#773BFF" />
                <text x={cx} y={H - 16} textAnchor="middle" fontSize="10" fill="#475569">L{lag}</text>
              </g>
            );
          })}
          <text x={W - PAD.r} y={PAD.t + 12} textAnchor="end" fontSize="10" fill="#334155">Blue: ACF · Purple: PACF · Dashed: ±95% Bartlett Band</text>
        </>
      );
    }

    // 7. Forecasting Fan Curve
    if (curve === 'forecast') {
      const fc = runForecastComparison(vals, 4);
      const all = [...vals, ...fc.ciLow, ...fc.ciHigh];
      const minY = Math.min(...all);
      const maxY = Math.max(...all);
      const totalN = vals.length + fc.horizon;
      const sx = (i: number) => PAD.l + (i / Math.max(1, totalN - 1)) * plotW;
      const sy = (v: number) => PAD.t + plotH - ((v - minY) / Math.max(1e-6, maxY - minY)) * plotH;
      const histPts = vals.map((v, i) => `${sx(i).toFixed(1)},${sy(v).toFixed(1)}`).join(' ');
      const fcPts = [
        `${sx(vals.length - 1).toFixed(1)},${sy(vals[vals.length - 1]).toFixed(1)}`,
        ...fc.arimaForecasts.map((v, h) => `${sx(vals.length + h).toFixed(1)},${sy(v).toFixed(1)}`),
      ].join(' ');
      const ciPoly = [
        `${sx(vals.length - 1).toFixed(1)},${sy(vals[vals.length - 1]).toFixed(1)}`,
        ...fc.ciHigh.map((v, h) => `${sx(vals.length + h).toFixed(1)},${sy(v).toFixed(1)}`),
        ...[...fc.ciLow].reverse().map((v, idx) => `${sx(vals.length + fc.horizon - 1 - idx).toFixed(1)},${sy(v).toFixed(1)}`),
      ].join(' ');
      return (
        <>
          <polygon points={ciPoly} fill="#1677FF" fillOpacity={0.14} />
          <polyline fill="none" stroke="#0F172A" strokeWidth={2.5} points={histPts} />
          <polyline fill="none" stroke="#1677FF" strokeWidth={2.5} strokeDasharray="5 3" points={fcPts} />
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Historical Series + ARIMA(1,1,0) Forecast Fan (95% Confidence Band)
          </text>
        </>
      );
    }

    // 8. VAR Impulse Response Function (IRF)
    if (curve === 'irf') {
      const n = Math.min(vals.length, vals2.length);
      if (n < 7) return <text x={W / 2} y={H / 2} textAnchor="middle" fontSize="12" fill="#64748B">VAR IRF requires ≥ 7 paired observations.</text>;
      const varRes = runVar1AndIrf(vals.slice(0, n), vals2.slice(0, n), 8);
      const irf = varRes.irfYFromX;
      const minY = Math.min(0, ...irf);
      const maxY = Math.max(0.1, ...irf);
      const sx = (i: number) => PAD.l + (i / (irf.length - 1)) * plotW;
      const sy = (v: number) => PAD.t + plotH - ((v - minY) / Math.max(1e-6, maxY - minY)) * plotH;
      const pts = irf.map((v, i) => `${sx(i).toFixed(1)},${sy(v).toFixed(1)}`).join(' ');
      return (
        <>
          <line x1={PAD.l} y1={sy(0)} x2={W - PAD.r} y2={sy(0)} stroke="#94A3B8" strokeDasharray="4 4" />
          <polyline fill="none" stroke="#773BFF" strokeWidth={2.8} points={pts} />
          {irf.map((v, i) => (
            <circle key={i} cx={sx(i)} cy={sy(v)} r={4} fill="#773BFF" />
          ))}
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Response of {primaryCol?.name || 'Y'} to 1-SD Orthogonal Shock in {secondaryCol?.name || 'X'}
          </text>
        </>
      );
    }

    // 9. Supply & Demand Equilibrium (Interactive)
    if (curve === 'supply_demand') {
      const b = 1.2;
      const d = 1.0;
      const pStar = (demandA - supplyC) / (b + d);
      const qStar = demandA - b * pStar;
      const sx = (q: number) => PAD.l + (Math.max(0, Math.min(120, q)) / 120) * plotW;
      const sy = (p: number) => PAD.t + plotH - (Math.max(0, Math.min(80, p)) / 80) * plotH;
      const dPts = Array.from({ length: 20 }, (_, i) => {
        const p = (i * 75) / 19;
        return `${sx(demandA - b * p).toFixed(1)},${sy(p).toFixed(1)}`;
      }).join(' ');
      const sPts = Array.from({ length: 20 }, (_, i) => {
        const p = (i * 75) / 19;
        return `${sx(supplyC + d * p).toFixed(1)},${sy(p).toFixed(1)}`;
      }).join(' ');
      return (
        <>
          <polyline fill="none" stroke="#1677FF" strokeWidth={2.8} points={dPts} />
          <polyline fill="none" stroke="#EF4444" strokeWidth={2.8} points={sPts} />
          <circle cx={sx(qStar)} cy={sy(pStar)} r={6} fill="#10B981" stroke="#FFFFFF" strokeWidth={2} />
          <line x1={sx(qStar)} y1={sy(pStar)} x2={sx(qStar)} y2={PAD.t + plotH} stroke="#10B981" strokeDasharray="3 3" />
          <line x1={PAD.l} y1={sy(pStar)} x2={sx(qStar)} y2={sy(pStar)} stroke="#10B981" strokeDasharray="3 3" />
          <text x={sx(qStar) + 10} y={sy(pStar) - 8} fontSize="11" fontWeight="bold" fill="#065F46">
            E* (Q={qStar.toFixed(1)}, P={pStar.toFixed(1)})
          </text>
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Blue: Demand (Qd = {demandA} − 1.2P) · Red: Supply (Qs = {supplyC} + P)
          </text>
        </>
      );
    }

    // 10. Cost Curves (ATC, AVC, MC)
    if (curve === 'cost_curves') {
      const fc = 120;
      const qs = Array.from({ length: 30 }, (_, i) => 1 + i * 0.6);
      const sx = (q: number) => PAD.l + ((q - 1) / 17.4) * plotW;
      const sy = (c: number) => PAD.t + plotH - (Math.min(140, c) / 140) * plotH;
      const atc = qs.map((q) => `${sx(q).toFixed(1)},${sy(fc / q + 24 - 2.2 * q + 0.25 * q * q).toFixed(1)}`).join(' ');
      const avc = qs.map((q) => `${sx(q).toFixed(1)},${sy(24 - 2.2 * q + 0.25 * q * q).toFixed(1)}`).join(' ');
      const mc = qs.map((q) => `${sx(q).toFixed(1)},${sy(24 - 4.4 * q + 0.75 * q * q).toFixed(1)}`).join(' ');
      return (
        <>
          <polyline fill="none" stroke="#1677FF" strokeWidth={2.5} points={atc} />
          <polyline fill="none" stroke="#0EA5E9" strokeWidth={2.2} strokeDasharray="5 3" points={avc} />
          <polyline fill="none" stroke="#EF4444" strokeWidth={2.6} points={mc} />
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Blue: ATC · Dashed Cyan: AVC · Red: Marginal Cost (MC intersects min ATC/AVC)
          </text>
        </>
      );
    }

    // 11. Phillips Curve
    if (curve === 'phillips') {
      const us = Array.from({ length: 24 }, (_, i) => 2 + i * 0.35);
      const uStar = 5;
      const beta = 0.7;
      const sx = (u: number) => PAD.l + ((u - 2) / 8.05) * plotW;
      const sy = (pi: number) => PAD.t + plotH - (Math.max(-1, Math.min(9, pi)) + 1) / 10 * plotH;
      const pts = us.map((u) => `${sx(u).toFixed(1)},${sy(inflationExp - beta * (u - uStar)).toFixed(1)}`).join(' ');
      return (
        <>
          <line x1={sx(uStar)} y1={PAD.t} x2={sx(uStar)} y2={PAD.t + plotH} stroke="#94A3B8" strokeDasharray="4 4" />
          <polyline fill="none" stroke="#773BFF" strokeWidth={2.8} points={pts} />
          <circle cx={sx(uStar)} cy={sy(inflationExp)} r={5.5} fill="#10B981" />
          <text x={sx(uStar) + 8} y={sy(inflationExp) - 8} fontSize="11" fill="#065F46">NAIRU (u*={uStar}%, πᵉ={inflationExp.toFixed(1)}%)</text>
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Short-Run Phillips Curve: π = {inflationExp.toFixed(1)} − 0.7(u − 5)
          </text>
        </>
      );
    }

    // 12. IS-LM Equilibrium
    if (curve === 'is_lm') {
      const isPts = Array.from({ length: 20 }, (_, i) => {
        const y = 20 + i * 4.5;
        const r = Math.max(0.5, (fiscalG + 40 - 0.75 * y) / 6);
        return `${(PAD.l + ((y - 20) / 85) * plotW).toFixed(1)},${(PAD.t + plotH - (Math.min(12, r) / 12) * plotH).toFixed(1)}`;
      }).join(' ');
      const lmPts = Array.from({ length: 20 }, (_, i) => {
        const y = 20 + i * 4.5;
        const r = Math.max(0.5, (0.65 * y - (moneyM - 25)) / 5);
        return `${(PAD.l + ((y - 20) / 85) * plotW).toFixed(1)},${(PAD.t + plotH - (Math.min(12, r) / 12) * plotH).toFixed(1)}`;
      }).join(' ');
      return (
        <>
          <polyline fill="none" stroke="#1677FF" strokeWidth={2.8} points={isPts} />
          <polyline fill="none" stroke="#F59E0B" strokeWidth={2.8} points={lmPts} />
          <text x={W / 2} y={H - 12} textAnchor="middle" fontSize="11" fill="#334155">
            Blue: IS Curve (Fiscal G={fiscalG}) · Gold: LM Curve (Real Money M/P={moneyM})
          </text>
        </>
      );
    }

    // 13. Yield Curve
    const mats = ['3M', '6M', '1Y', '2Y', '5Y', '10Y', '20Y', '30Y'];
    const baseR = 3.6;
    const yields = mats.map((_, i) => baseR + yieldSlope * (1 - Math.exp(-i * 0.45)));
    const minY = Math.min(0.5, ...yields) - 0.5;
    const maxY = Math.max(6, ...yields) + 0.5;
    const sx = (i: number) => PAD.l + (i / (mats.length - 1)) * plotW;
    const sy = (v: number) => PAD.t + plotH - ((v - minY) / (maxY - minY)) * plotH;
    const pts = yields.map((v, i) => `${sx(i).toFixed(1)},${sy(v).toFixed(1)}`).join(' ');
    return (
      <>
        <polyline fill="none" stroke="#10B981" strokeWidth={2.8} points={pts} />
        {yields.map((v, i) => (
          <g key={mats[i]}>
            <circle cx={sx(i)} cy={sy(v)} r={4.5} fill="#059669" />
            <text x={sx(i)} y={sy(v) - 9} textAnchor="middle" fontSize="9.5" fill="#0F172A">{v.toFixed(2)}%</text>
            <text x={sx(i)} y={H - 16} textAnchor="middle" fontSize="10" fill="#475569">{mats[i]}</text>
          </g>
        ))}
        <text x={W / 2} y={H - 3} textAnchor="middle" fontSize="10.5" fill="#334155">
          {yieldSlope > 0.4 ? 'Normal Upward-Sloping' : yieldSlope < -0.4 ? 'Inverted (Recession Signal)' : 'Flat Term Structure'}
        </text>
      </>
    );
  }, [curve, primaryCol, secondaryCol, numericCols, demandA, supplyC, fiscalG, moneyM, yieldSlope, inflationExp]);

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Select Curve"
            value={curve}
            onChange={(e) => setCurve(e.target.value as CurveKind)}
            className="h-8 px-2.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
          >
            {(['Data', 'Econometrics', 'Economics Theory'] as const).map((grp) => (
              <optgroup key={grp} label={grp}>
                {CURVE_LIST.filter((c) => c.group === grp).map((c) => (
                  <option key={c.id} value={c.id}>{c.label}</option>
                ))}
              </optgroup>
            ))}
          </select>
          <input
            type="text"
            value={customTitle}
            onChange={(e) => setCustomTitle(e.target.value)}
            placeholder="Custom chart title..."
            className="h-8 px-2.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 w-44"
          />
          {numericCols.length > 0 && !['supply_demand', 'cost_curves', 'phillips', 'is_lm', 'yield_curve'].includes(curve) && (
            <>
              <select value={xIdx} onChange={(e) => setXIdx(Number(e.target.value))} className="h-8 px-2 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
                {numericCols.map((c, i) => <option key={c.colIdx} value={i}>X/Series: {c.name}</option>)}
              </select>
              {['scatter', 'residuals', 'irf'].includes(curve) && (
                <select value={yIdx} onChange={(e) => setYIdx(Number(e.target.value))} className="h-8 px-2 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
                  {numericCols.map((c, i) => <option key={c.colIdx} value={i}>Y/Target: {c.name}</option>)}
                </select>
              )}
            </>
          )}
        </div>

        <div className="flex items-center gap-1.5">
          <button type="button" onClick={() => setZoom((z) => Math.max(0.75, Number((z - 0.15).toFixed(2))))} className="p-1.5 rounded border border-slate-200 dark:border-slate-700" title="Zoom out">
            <ZoomOut className="w-3.5 h-3.5" />
          </button>
          <span className="text-[11px] font-mono tabular-nums w-10 text-center">{Math.round(zoom * 100)}%</span>
          <button type="button" onClick={() => setZoom((z) => Math.min(1.5, Number((z + 0.15).toFixed(2))))} className="p-1.5 rounded border border-slate-200 dark:border-slate-700" title="Zoom in">
            <ZoomIn className="w-3.5 h-3.5" />
          </button>
          <button type="button" onClick={exportSvg} className="px-2.5 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1">
            <Download className="w-3.5 h-3.5" /> SVG
          </button>
          <button type="button" onClick={exportPng} className="px-2.5 py-1.5 text-xs rounded bg-slate-900 dark:bg-blue-600 text-white flex items-center gap-1">
            <Download className="w-3.5 h-3.5" /> HD PNG
          </button>
          {onSendChartToSlides && (
            <button
              type="button"
              onClick={() => {
                if (!svgRef.current) return;
                onSendChartToSlides(chartTitle, new XMLSerializer().serializeToString(svgRef.current));
              }}
              className="px-2.5 py-1.5 text-xs rounded bg-indigo-600 text-white flex items-center gap-1"
            >
              <Presentation className="w-3.5 h-3.5" /> To Slides
            </button>
          )}
        </div>
      </div>

      {/* Interactive Economic Parameter Controls */}
      {curve === 'supply_demand' && (
        <div className="flex flex-wrap gap-4 p-3 rounded-lg bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 text-xs">
          <label className="flex items-center gap-2">Demand Intercept (a): <input type="range" min={60} max={130} value={demandA} onChange={(e) => setDemandA(Number(e.target.value))} /><span className="font-mono tabular-nums">{demandA}</span></label>
          <label className="flex items-center gap-2">Supply Intercept (c): <input type="range" min={-20} max={50} value={supplyC} onChange={(e) => setSupplyC(Number(e.target.value))} /><span className="font-mono tabular-nums">{supplyC}</span></label>
        </div>
      )}
      {curve === 'is_lm' && (
        <div className="flex flex-wrap gap-4 p-3 rounded-lg bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 text-xs">
          <label className="flex items-center gap-2">Fiscal Spending (G): <input type="range" min={25} max={90} value={fiscalG} onChange={(e) => setFiscalG(Number(e.target.value))} /><span className="font-mono tabular-nums">{fiscalG}</span></label>
          <label className="flex items-center gap-2">Money Supply (M/P): <input type="range" min={25} max={90} value={moneyM} onChange={(e) => setMoneyM(Number(e.target.value))} /><span className="font-mono tabular-nums">{moneyM}</span></label>
        </div>
      )}
      {curve === 'yield_curve' && (
        <div className="flex flex-wrap gap-4 p-3 rounded-lg bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 text-xs">
          <label className="flex items-center gap-2">Term Spread Slope: <input type="range" min={-2.2} max={3.0} step={0.1} value={yieldSlope} onChange={(e) => setYieldSlope(Number(e.target.value))} /><span className="font-mono tabular-nums">{yieldSlope.toFixed(1)}%</span></label>
        </div>
      )}
      {curve === 'phillips' && (
        <div className="flex flex-wrap gap-4 p-3 rounded-lg bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 text-xs">
          <label className="flex items-center gap-2">Inflation Expectation (πᵉ): <input type="range" min={1.0} max={7.0} step={0.2} value={inflationExp} onChange={(e) => setInflationExp(Number(e.target.value))} /><span className="font-mono tabular-nums">{inflationExp.toFixed(1)}%</span></label>
        </div>
      )}

      {/* Zoomable SVG Canvas */}
      <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-white overflow-auto p-4 flex justify-center">
        <svg
          ref={svgRef}
          viewBox={`0 0 ${W} ${H}`}
          style={{ width: `${Math.round(W * zoom)}px`, maxWidth: 'none', height: 'auto' }}
          xmlns="http://www.w3.org/2000/svg"
        >
          <rect x="0" y="0" width={W} height={H} fill="#FFFFFF" />
          <text x={W / 2} y="24" textAnchor="middle" fontSize="14" fontWeight="700" fill="#07152F">{chartTitle}</text>
          {/* Plot axes */}
          {curve !== 'heatmap' && (
            <>
              <line x1={PAD.l} y1={PAD.t} x2={PAD.l} y2={PAD.t + plotH} stroke="#CBD5E1" strokeWidth={1.2} />
              <line x1={PAD.l} y1={PAD.t + plotH} x2={W - PAD.r} y2={PAD.t + plotH} stroke="#CBD5E1" strokeWidth={1.2} />
            </>
          )}
          {renderedSvgBody}
        </svg>
      </div>
    </div>
  );
};
