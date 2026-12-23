import React, { useMemo, useRef, useState } from 'react';
import { Download, Presentation } from 'lucide-react';
import type { EconometricModelResult } from '../../engines/proEconometricsEngine';

interface EconometricModelChartsProps {
  result: EconometricModelResult;
  onSendCurveToSlides?: (title: string, svgMarkup: string) => void;
}

type ChartKey =
  | 'actual_fitted'
  | 'scatter_reg'
  | 'resid_fitted'
  | 'resid_hist'
  | 'qq'
  | 'partial'
  | 'decomp'
  | 'acf'
  | 'pacf'
  | 'forecast'
  | 'cusum'
  | 'cusum_sq'
  | 'multipliers'
  | 'panel_effects'
  | 'panel_time'
  | 'irf'
  | 'fevd'
  | 'ar_roots'
  | 'cond_vol'
  | 'cond_var'
  | 'std_resid'
  | 'vol_fc'
  | 'survival';

const CHART_LABELS: Record<ChartKey, string> = {
  actual_fitted: 'Actual vs Fitted',
  scatter_reg: 'Regression Line',
  resid_fitted: 'Residuals vs Fitted',
  resid_hist: 'Residual Distribution',
  qq: 'Q-Q Normality Plot',
  partial: 'Partial Regression',
  decomp: 'Trend & Seasonal Decomp',
  acf: 'ACF Correlogram',
  pacf: 'PACF Correlogram',
  forecast: 'Forecast + 95% CI Fan',
  cusum: 'CUSUM Stability (5%)',
  cusum_sq: 'CUSUM of Squares',
  multipliers: 'Dynamic Multipliers',
  panel_effects: 'Individual Effects (α_i)',
  panel_time: 'Time Effects (γ_t)',
  irf: 'Impulse Response (IRF)',
  fevd: 'Variance Decomp (FEVD)',
  ar_roots: 'AR Stability Roots Circle',
  cond_vol: 'Conditional Volatility (σ_t)',
  cond_var: 'Conditional Variance (σ²_t)',
  std_resid: 'Standardized Residuals (z_t)',
  vol_fc: 'Volatility Forecast',
  survival: 'Kaplan-Meier Survival',
};

export const EconometricModelCharts: React.FC<EconometricModelChartsProps> = ({
  result,
  onSendCurveToSlides,
}) => {
  const c = result.curves;
  const available = useMemo<ChartKey[]>(() => {
    const list: ChartKey[] = [];
    if (c.actual?.length && c.fitted?.length) list.push('actual_fitted');
    if (c.scatterX?.length && c.scatterY?.length) list.push('scatter_reg');
    if (c.residuals?.length && c.fitted?.length) list.push('resid_fitted');
    if (c.residuals?.length) list.push('resid_hist');
    if (c.qqTheoretical?.length && c.qqSample?.length) list.push('qq');
    if (c.partialX?.length && c.partialY?.length) list.push('partial');
    if (c.decompTrend?.length) list.push('decomp');
    if (c.acf?.length) list.push('acf');
    if (c.pacf?.length) list.push('pacf');
    if (c.forecastValues?.length) list.push('forecast');
    if (c.cusum?.length) list.push('cusum');
    if (c.cusumSq?.length) list.push('cusum_sq');
    if (c.dynamicMultipliers?.length) list.push('multipliers');
    if (c.panelEffects?.length) list.push('panel_effects');
    if (c.panelTimeEffects?.length) list.push('panel_time');
    if (c.irfPrimary?.length) list.push('irf');
    if (c.fevdShareY?.length) list.push('fevd');
    if (c.arRoots?.length) list.push('ar_roots');
    if (c.condVolatility?.length) list.push('cond_vol');
    if (c.condVariance?.length) list.push('cond_var');
    if (c.stdResiduals?.length) list.push('std_resid');
    if (c.volForecast?.length) list.push('vol_fc');
    if (c.survivalCurve?.length) list.push('survival');
    return list;
  }, [c]);

  const [selected, setSelected] = useState<ChartKey>(available[0] || 'actual_fitted');
  const [colorA, setColorA] = useState('#1677FF');
  const [colorB, setColorB] = useState('#EF4444');
  const [strokeW, setStrokeW] = useState(2.3);
  const svgRef = useRef<SVGSVGElement>(null);

  const activeChart = available.includes(selected) ? selected : available[0];
  const W = 720;
  const H = 310;
  const pad = { l: 54, r: 22, t: 32, b: 36 };
  const iw = W - pad.l - pad.r;
  const ih = H - pad.t - pad.b;

  const scale = (arr: number[]) => {
    const min = Math.min(...arr);
    const max = Math.max(...arr);
    const span = Math.max(1e-6, max - min);
    return { min: min - span * 0.08, max: max + span * 0.08 };
  };

  const toX = (i: number, n: number) => pad.l + (n <= 1 ? iw / 2 : (i / (n - 1)) * iw);
  const toY = (v: number, lo: number, hi: number) => pad.t + ih - ((v - lo) / Math.max(1e-9, hi - lo)) * ih;

  const exportSvg = () => {
    if (!svgRef.current) return;
    const xml = new XMLSerializer().serializeToString(svgRef.current);
    const blob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `${result.modelId}_${activeChart}.svg`;
    a.click();
    URL.revokeObjectURL(a.href);
  };

  const exportPng = () => {
    if (!svgRef.current) return;
    const xml = new XMLSerializer().serializeToString(svgRef.current);
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = W * 2;
      canvas.height = H * 2;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      const a = document.createElement('a');
      a.href = canvas.toDataURL('image/png');
      a.download = `${result.modelId}_${activeChart}_HD.png`;
      a.click();
    };
    img.src = `data:image/svg+xml;base64,${btoa(unescape(encodeURIComponent(xml)))}`;
  };

  const renderGridAndAxes = (lo: number, hi: number, title: string, xLabels?: string[]) => (
    <>
      <rect x={0} y={0} width={W} height={H} fill="#FFFFFF" />
      <text x={W / 2} y={20} textAnchor="middle" fontSize={12.5} fontWeight={700} fill="#0F172A">
        {title}
      </text>
      {[0, 0.25, 0.5, 0.75, 1].map((t) => {
        const yy = pad.t + t * ih;
        const val = hi - t * (hi - lo);
        return (
          <g key={t}>
            <line x1={pad.l} y1={yy} x2={W - pad.r} y2={yy} stroke="#E2E8F0" strokeDasharray="3,3" />
            <text x={pad.l - 6} y={yy + 3} textAnchor="end" fontSize={9.5} fill="#64748B">
              {val.toFixed(Math.abs(val) >= 100 ? 0 : 2)}
            </text>
          </g>
        );
      })}
      <line x1={pad.l} y1={pad.t} x2={pad.l} y2={pad.t + ih} stroke="#94A3B8" />
      <line x1={pad.l} y1={pad.t + ih} x2={W - pad.r} y2={pad.t + ih} stroke="#94A3B8" />
      {xLabels &&
        xLabels
          .filter((_, idx) => idx === 0 || idx === xLabels.length - 1 || idx % Math.max(1, Math.floor(xLabels.length / 6)) === 0)
          .map((lbl, idx, arr) => {
            const origIdx = idx === arr.length - 1 ? xLabels.length - 1 : Math.round((idx / Math.max(1, arr.length - 1)) * (xLabels.length - 1));
            return (
              <text key={`${lbl}-${idx}`} x={toX(origIdx, xLabels.length)} y={H - 14} textAnchor="middle" fontSize={9.5} fill="#64748B">
                {String(lbl).slice(0, 8)}
              </text>
            );
          })}
    </>
  );

  const renderSvgBody = () => {
    const title = `${result.modelName} — ${CHART_LABELS[activeChart]}`;
    if (activeChart === 'actual_fitted' && c.actual && c.fitted) {
      const { min, max } = scale([...c.actual, ...c.fitted]);
      const pA = c.actual.map((v, i) => `${toX(i, c.actual!.length)},${toY(v, min, max)}`).join(' ');
      const pF = c.fitted.map((v, i) => `${toX(i, c.fitted!.length)},${toY(v, min, max)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(min, max, title, c.labels)}
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={pA} />
          <polyline fill="none" stroke={colorB} strokeWidth={strokeW} strokeDasharray="6,3" points={pF} />
          <text x={W - pad.r - 120} y={pad.t + 12} fontSize={10} fill={colorA}>━ Actual</text>
          <text x={W - pad.r - 62} y={pad.t + 12} fontSize={10} fill={colorB}>╌ Fitted</text>
        </>
      );
    }

    if ((activeChart === 'scatter_reg' && c.scatterX && c.scatterY) || (activeChart === 'partial' && c.partialX && c.partialY)) {
      const xs = activeChart === 'partial' ? c.partialX! : c.scatterX!;
      const ys = activeChart === 'partial' ? c.partialY! : c.scatterY!;
      const sx = scale(xs);
      const sy = scale(ys);
      const mx = xs.reduce((a, b) => a + b, 0) / xs.length;
      const my = ys.reduce((a, b) => a + b, 0) / ys.length;
      const cov = xs.reduce((s, x, i) => s + (x - mx) * (ys[i] - my), 0);
      const vx = Math.max(1e-9, xs.reduce((s, x) => s + (x - mx) ** 2, 0));
      const slope = cov / vx;
      const inter = my - slope * mx;
      return (
        <>
          {renderGridAndAxes(sy.min, sy.max, title)}
          <line
            x1={toY(0, 0, 1) && pad.l + ((sx.min - sx.min) / (sx.max - sx.min)) * iw}
            y1={toY(inter + slope * sx.min, sy.min, sy.max)}
            x2={pad.l + iw}
            y2={toY(inter + slope * sx.max, sy.min, sy.max)}
            stroke={colorB}
            strokeWidth={strokeW}
          />
          {xs.map((x, i) => (
            <circle key={i} cx={pad.l + ((x - sx.min) / Math.max(1e-9, sx.max - sx.min)) * iw} cy={toY(ys[i], sy.min, sy.max)} r={3.8} fill={colorA} opacity={0.85} />
          ))}
        </>
      );
    }

    if (activeChart === 'resid_fitted' && c.residuals && c.fitted) {
      const { min, max } = scale([...c.residuals, 0]);
      const y0 = toY(0, min, max);
      return (
        <>
          {renderGridAndAxes(min, max, title, c.labels)}
          <line x1={pad.l} y1={y0} x2={W - pad.r} y2={y0} stroke="#0F172A" strokeDasharray="4,3" />
          {c.residuals.map((r, i) => (
            <circle key={i} cx={toX(i, c.residuals!.length)} cy={toY(r, min, max)} r={3.5} fill={r >= 0 ? colorA : colorB} />
          ))}
        </>
      );
    }

    if (activeChart === 'resid_hist' && c.residuals) {
      const vals = c.residuals;
      const lo = Math.min(...vals);
      const hi = Math.max(...vals);
      const bins = Math.min(10, Math.max(5, Math.ceil(Math.sqrt(vals.length))));
      const counts = new Array(bins).fill(0);
      vals.forEach((v) => {
        const b = Math.min(bins - 1, Math.floor(((v - lo) / Math.max(1e-9, hi - lo)) * bins));
        counts[b]++;
      });
      const maxC = Math.max(...counts, 1);
      const bw = iw / bins;
      return (
        <>
          {renderGridAndAxes(0, maxC, title)}
          {counts.map((cnt, i) => (
            <rect key={i} x={pad.l + i * bw + 3} y={toY(cnt, 0, maxC)} width={Math.max(4, bw - 6)} height={pad.t + ih - toY(cnt, 0, maxC)} fill={colorA} opacity={0.82} rx={2} />
          ))}
        </>
      );
    }

    if (activeChart === 'qq' && c.qqTheoretical && c.qqSample) {
      const all = [...c.qqTheoretical, ...c.qqSample];
      const { min, max } = scale(all);
      return (
        <>
          {renderGridAndAxes(min, max, title)}
          <line x1={pad.l} y1={toY(min, min, max)} x2={W - pad.r} y2={toY(max, min, max)} stroke={colorB} strokeWidth={1.8} strokeDasharray="5,3" />
          {c.qqTheoretical.map((t, i) => (
            <circle key={i} cx={pad.l + ((t - min) / Math.max(1e-9, max - min)) * iw} cy={toY(c.qqSample![i], min, max)} r={3.5} fill={colorA} />
          ))}
        </>
      );
    }

    if (activeChart === 'decomp' && c.decompTrend) {
      const sArr = c.decompSeasonal || [];
      const { min, max } = scale([...(c.actual || []), ...c.decompTrend]);
      const pT = c.decompTrend.map((v, i) => `${toX(i, c.decompTrend!.length)},${toY(v, min, max)}`).join(' ');
      const pS = sArr.map((v, i) => `${toX(i, sArr.length)},${toY((c.decompTrend![i] || 0) + v, min, max)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(min, max, title, c.labels)}
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={pT} />
          {sArr.length > 0 && <polyline fill="none" stroke={colorB} strokeWidth={1.6} strokeDasharray="4,3" points={pS} />}
          <text x={W - pad.r - 140} y={pad.t + 12} fontSize={10} fill={colorA}>━ Trend</text>
          <text x={W - pad.r - 85} y={pad.t + 12} fontSize={10} fill={colorB}>╌ Trend+Seasonal</text>
        </>
      );
    }

    if ((activeChart === 'acf' && c.acf) || (activeChart === 'pacf' && c.pacf)) {
      const arr = activeChart === 'acf' ? c.acf! : c.pacf!;
      const band = c.acfBand ?? 0.3;
      const bw = iw / Math.max(1, arr.length);
      return (
        <>
          {renderGridAndAxes(-1, 1, title, arr.map((_, i) => `L${i + 1}`))}
          <line x1={pad.l} y1={toY(0, -1, 1)} x2={W - pad.r} y2={toY(0, -1, 1)} stroke="#0F172A" />
          <line x1={pad.l} y1={toY(band, -1, 1)} x2={W - pad.r} y2={toY(band, -1, 1)} stroke={colorB} strokeDasharray="4,3" />
          <line x1={pad.l} y1={toY(-band, -1, 1)} x2={W - pad.r} y2={toY(-band, -1, 1)} stroke={colorB} strokeDasharray="4,3" />
          {arr.map((v, i) => {
            const x = pad.l + i * bw + bw / 2;
            const yTop = toY(Math.max(0, v), -1, 1);
            const yBot = toY(Math.min(0, v), -1, 1);
            return <rect key={i} x={x - Math.min(10, bw * 0.25)} y={yTop} width={Math.min(20, bw * 0.5)} height={Math.max(2, yBot - yTop)} fill={colorA} rx={2} />;
          })}
        </>
      );
    }

    if (activeChart === 'forecast' && c.forecastValues) {
      const hist = c.actual || [];
      const fc = c.forecastValues;
      const low = c.forecastLow || fc;
      const high = c.forecastHigh || fc;
      const all = [...hist, ...low, ...high];
      const { min, max } = scale(all);
      const totN = hist.length + fc.length;
      const xLabels = [...(c.labels || []).slice(-hist.length), ...fc.map((_, i) => `F+${i + 1}`)];
      const histPts = hist.map((v, i) => `${toX(i, totN)},${toY(v, min, max)}`).join(' ');
      const fcPts = [...(hist.length ? [`${toX(hist.length - 1, totN)},${toY(hist[hist.length - 1], min, max)}`] : []), ...fc.map((v, i) => `${toX(hist.length + i, totN)},${toY(v, min, max)}`)].join(' ');
      const bandPts = [
        ...high.map((v, i) => `${toX(hist.length + i, totN)},${toY(v, min, max)}`),
        ...[...low].reverse().map((v, i) => `${toX(hist.length + (low.length - 1 - i), totN)},${toY(v, min, max)}`),
      ].join(' ');
      return (
        <>
          {renderGridAndAxes(min, max, title, xLabels)}
          <polygon points={bandPts} fill={colorB} opacity={0.18} />
          {hist.length > 0 && <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={histPts} />}
          <polyline fill="none" stroke={colorB} strokeWidth={strokeW} strokeDasharray="5,3" points={fcPts} />
          <text x={W - pad.r - 170} y={pad.t + 12} fontSize={10} fill={colorA}>━ Actual</text>
          <text x={W - pad.r - 110} y={pad.t + 12} fontSize={10} fill={colorB}>╌ Forecast (95% CI)</text>
        </>
      );
    }

    if (activeChart === 'cusum' && c.cusum && c.cusumBound) {
      const { min, max } = scale([...c.cusum, ...c.cusumBound, ...c.cusumBound.map((b) => -b)]);
      const pC = c.cusum.map((v, i) => `${toX(i, c.cusum!.length)},${toY(v, min, max)}`).join(' ');
      const pHi = c.cusumBound.map((v, i) => `${toX(i, c.cusumBound!.length)},${toY(v, min, max)}`).join(' ');
      const pLo = c.cusumBound.map((v, i) => `${toX(i, c.cusumBound!.length)},${toY(-v, min, max)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(min, max, title, c.labels)}
          <polyline fill="none" stroke={colorB} strokeWidth={1.5} strokeDasharray="4,3" points={pHi} />
          <polyline fill="none" stroke={colorB} strokeWidth={1.5} strokeDasharray="4,3" points={pLo} />
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={pC} />
        </>
      );
    }

    if (activeChart === 'cusum_sq' && c.cusumSq) {
      const n = c.cusumSq.length;
      const pC = c.cusumSq.map((v, i) => `${toX(i, n)},${toY(v, 0, 1)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(0, 1, title, c.labels)}
          <line x1={pad.l} y1={toY(0.15, 0, 1)} x2={W - pad.r} y2={toY(1, 0, 1)} stroke={colorB} strokeDasharray="4,3" />
          <line x1={pad.l} y1={toY(0, 0, 1)} x2={W - pad.r} y2={toY(0.85, 0, 1)} stroke={colorB} strokeDasharray="4,3" />
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={pC} />
        </>
      );
    }

    if (activeChart === 'multipliers' && c.dynamicMultipliers) {
      const { min, max } = scale(c.dynamicMultipliers);
      const pts = c.dynamicMultipliers.map((v, i) => `${toX(i, c.dynamicMultipliers!.length)},${toY(v, min, max)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(min, max, title, c.dynamicMultipliers.map((_, i) => `h=${i}`))}
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={pts} />
        </>
      );
    }

    if ((activeChart === 'panel_effects' && c.panelEffects) || (activeChart === 'panel_time' && c.panelTimeEffects)) {
      const effs = activeChart === 'panel_effects' ? c.panelEffects! : c.panelTimeEffects!;
      const { min, max } = scale([...effs.map((e) => e.effect), 0]);
      const bw = iw / Math.max(1, effs.length);
      return (
        <>
          {renderGridAndAxes(min, max, title, effs.map((e) => e.label))}
          <line x1={pad.l} y1={toY(0, min, max)} x2={W - pad.r} y2={toY(0, min, max)} stroke="#0F172A" />
          {effs.map((e, i) => {
            const top = toY(Math.max(0, e.effect), min, max);
            const bot = toY(Math.min(0, e.effect), min, max);
            return <rect key={e.label} x={pad.l + i * bw + 6} y={top} width={Math.max(8, bw - 12)} height={Math.max(2, bot - top)} fill={e.effect >= 0 ? colorA : colorB} rx={2} />;
          })}
        </>
      );
    }

    if (activeChart === 'irf' && c.irfPrimary) {
      const arr2 = c.irfSecondary || [];
      const { min, max } = scale([...c.irfPrimary, ...arr2, 0]);
      const p1 = c.irfPrimary.map((v, i) => `${toX(i, c.irfPrimary!.length)},${toY(v, min, max)}`).join(' ');
      const p2 = arr2.map((v, i) => `${toX(i, arr2.length)},${toY(v, min, max)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(min, max, title, c.irfPrimary.map((_, i) => `h=${i}`))}
          <line x1={pad.l} y1={toY(0, min, max)} x2={W - pad.r} y2={toY(0, min, max)} stroke="#64748B" strokeDasharray="3,3" />
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={p1} />
          {arr2.length > 0 && <polyline fill="none" stroke={colorB} strokeWidth={strokeW} points={p2} />}
        </>
      );
    }

    if (activeChart === 'fevd' && c.fevdShareY && c.fevdShareX) {
      const bw = iw / Math.max(1, c.fevdShareY.length);
      return (
        <>
          {renderGridAndAxes(0, 100, title, c.fevdShareY.map((_, i) => `h=${i}`))}
          {c.fevdShareY.map((vy, i) => {
            const h1 = (vy / 100) * ih;
            const x = pad.l + i * bw + 4;
            return (
              <g key={i}>
                <rect x={x} y={pad.t + ih - h1} width={Math.max(8, bw - 8)} height={h1} fill={colorA} />
                <rect x={x} y={pad.t} width={Math.max(8, bw - 8)} height={ih - h1} fill={colorB} opacity={0.85} />
              </g>
            );
          })}
        </>
      );
    }

    if (activeChart === 'ar_roots' && c.arRoots) {
      const cx = W / 2;
      const cy = pad.t + ih / 2;
      const rad = Math.min(iw, ih) * 0.42;
      return (
        <>
          <rect x={0} y={0} width={W} height={H} fill="#FFFFFF" />
          <text x={W / 2} y={20} textAnchor="middle" fontSize={12.5} fontWeight={700} fill="#0F172A">
            {title} — Inverse Roots of AR Characteristic Polynomial
          </text>
          <circle cx={cx} cy={cy} r={rad} fill="#F8FAFC" stroke="#0F172A" strokeWidth={1.6} />
          <line x1={cx - rad - 20} y1={cy} x2={cx + rad + 20} y2={cy} stroke="#CBD5E1" />
          <line x1={cx} y1={cy - rad - 14} x2={cx} y2={cy + rad + 14} stroke="#CBD5E1" />
          {c.arRoots.map((r, i) => (
            <circle key={i} cx={cx + r.re * rad} cy={cy - r.im * rad} r={5.5} fill={r.modulus < 1 ? '#10B981' : '#EF4444'} stroke="#FFFFFF" strokeWidth={1.5} />
          ))}
          <text x={cx} y={H - 10} textAnchor="middle" fontSize={10} fill="#475569">
            Green = Inside Unit Circle (Stable) · Red = Outside (Explosive)
          </text>
        </>
      );
    }

    if (activeChart === 'survival' && c.survivalCurve) {
      const sPts = c.survivalCurve;
      const maxT = Math.max(1, sPts[sPts.length - 1].t);
      const pts = sPts.map((pt) => `${pad.l + (pt.t / maxT) * iw},${toY(pt.s, 0, 1)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(0, 1, title)}
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={pts} />
        </>
      );
    }

    // GARCH / Volatility / Standardized Residuals generic series
    const series =
      activeChart === 'cond_vol' ? c.condVolatility :
      activeChart === 'cond_var' ? c.condVariance :
      activeChart === 'std_resid' ? c.stdResiduals :
      activeChart === 'vol_fc' ? c.volForecast : [];
    if (series?.length) {
      const { min, max } = scale(series);
      const pts = series.map((v, i) => `${toX(i, series.length)},${toY(v, min, max)}`).join(' ');
      return (
        <>
          {renderGridAndAxes(min, max, title, activeChart === 'vol_fc' ? series.map((_, i) => `h+${i + 1}`) : c.labels)}
          <polyline fill="none" stroke={colorA} strokeWidth={strokeW} points={pts} />
        </>
      );
    }

    return <text x={W / 2} y={H / 2} textAnchor="middle" fontSize={12} fill="#64748B">No chart series available for this estimator.</text>;
  };

  return (
    <div className="space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap gap-1.5">
          {available.map((key) => (
            <button
              key={key}
              type="button"
              onClick={() => setSelected(key)}
              className={`px-2.5 py-1 text-[11px] rounded border transition ${
                activeChart === key
                  ? 'bg-blue-600 border-blue-600 text-white font-medium'
                  : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              {CHART_LABELS[key]}
            </button>
          ))}
        </div>
        <div className="flex items-center gap-2 text-[11px]">
          <label className="flex items-center gap-1">
            <span>A</span>
            <input type="color" value={colorA} onChange={(e) => setColorA(e.target.value)} className="w-5 h-5 cursor-pointer border-0" />
          </label>
          <label className="flex items-center gap-1">
            <span>B</span>
            <input type="color" value={colorB} onChange={(e) => setColorB(e.target.value)} className="w-5 h-5 cursor-pointer border-0" />
          </label>
          <input type="range" min={1.2} max={4} step={0.2} value={strokeW} onChange={(e) => setStrokeW(Number(e.target.value))} className="w-16" title="Line Width" />
          <button type="button" onClick={exportSvg} className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1">
            <Download className="w-3 h-3" /> SVG
          </button>
          <button type="button" onClick={exportPng} className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1">
            <Download className="w-3 h-3" /> HD PNG
          </button>
          {onSendCurveToSlides && (
            <button
              type="button"
              onClick={() => {
                if (!svgRef.current) return;
                onSendCurveToSlides(`${result.modelName} — ${CHART_LABELS[activeChart]}`, new XMLSerializer().serializeToString(svgRef.current));
              }}
              className="px-2.5 py-1 rounded bg-indigo-600 text-white flex items-center gap-1"
            >
              <Presentation className="w-3 h-3" /> To Slides
            </button>
          )}
        </div>
      </div>

      <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-white overflow-x-auto p-2">
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="w-full max-w-[780px] mx-auto block">
          {renderSvgBody()}
        </svg>
      </div>
    </div>
  );
};
