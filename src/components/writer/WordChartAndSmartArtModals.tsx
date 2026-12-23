import React, { useMemo, useState } from 'react';
import {
  X,
  Clock,
  FolderOpen,
  BarChart3,
  TrendingUp,
  PieChart,
  BarChartHorizontal,
  AreaChart,
  ScatterChart,
  Globe,
  Activity,
  Layers,
  Hexagon,
  LayoutGrid,
  Target,
  BarChart2,
  GitCommitHorizontal,
  Filter,
  Sliders,
  List,
  ArrowRight,
  RefreshCw,
  GitBranch,
  ArrowLeftRight,
  Grid2x2,
  Triangle,
  Image as ImageIcon,
  CalendarRange,
  Users,
  FileText,
} from 'lucide-react';

// ============================================================================
// 1. INSERT CHART DIALOG (matching Word Insert Chart screenshot)
// ============================================================================

export type ChartCategoryId =
  | 'Recent'
  | 'Templates'
  | 'Column'
  | 'Line'
  | 'Pie'
  | 'Bar'
  | 'Area'
  | 'Scatter'
  | 'Map'
  | 'Stock'
  | 'Surface'
  | 'Radar'
  | 'Treemap'
  | 'Sunburst'
  | 'Histogram'
  | 'BoxWhisker'
  | 'Waterfall'
  | 'Funnel'
  | 'Combo';

interface ChartSubtypeDef {
  id: string;
  label: string;
  category: ChartCategoryId;
}

const CHART_CATEGORIES: Array<{
  id: ChartCategoryId;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
  subtypes: ChartSubtypeDef[];
}> = [
  {
    id: 'Recent',
    label: 'Recent',
    icon: Clock,
    subtypes: [
      { id: 'column-clustered', label: 'Clustered Column', category: 'Column' },
      { id: 'line-markers', label: 'Line with Markers', category: 'Line' },
      { id: 'pie-donut', label: 'Doughnut', category: 'Pie' },
      { id: 'combo-col-line', label: 'Clustered Column - Line', category: 'Combo' },
    ],
  },
  {
    id: 'Templates',
    label: 'Templates',
    icon: FolderOpen,
    subtypes: [
      { id: 'column-clustered', label: 'Academic Comparison (3-Series)', category: 'Column' },
      { id: 'waterfall-standard', label: 'Budget Variance Waterfall', category: 'Waterfall' },
      { id: 'radar-filled', label: 'Policy Competency Radar', category: 'Radar' },
    ],
  },
  {
    id: 'Column',
    label: 'Column',
    icon: BarChart3,
    subtypes: [
      { id: 'column-clustered', label: 'Clustered Column', category: 'Column' },
      { id: 'column-stacked', label: 'Stacked Column', category: 'Column' },
      { id: 'column-100', label: '100% Stacked Column', category: 'Column' },
      { id: 'column-3d-clustered', label: '3D Clustered Column', category: 'Column' },
      { id: 'column-3d-stacked', label: '3D Stacked Column', category: 'Column' },
      { id: 'column-3d-100', label: '3D 100% Stacked Column', category: 'Column' },
      { id: 'column-3d', label: '3D Column', category: 'Column' },
    ],
  },
  {
    id: 'Line',
    label: 'Line',
    icon: TrendingUp,
    subtypes: [
      { id: 'line-standard', label: 'Line', category: 'Line' },
      { id: 'line-stacked', label: 'Stacked Line', category: 'Line' },
      { id: 'line-markers', label: 'Line with Markers', category: 'Line' },
      { id: 'line-smooth', label: 'Smoothed Trend Line', category: 'Line' },
    ],
  },
  {
    id: 'Pie',
    label: 'Pie',
    icon: PieChart,
    subtypes: [
      { id: 'pie-standard', label: 'Pie', category: 'Pie' },
      { id: 'pie-3d', label: '3D Pie', category: 'Pie' },
      { id: 'pie-donut', label: 'Doughnut', category: 'Pie' },
    ],
  },
  {
    id: 'Bar',
    label: 'Bar',
    icon: BarChartHorizontal,
    subtypes: [
      { id: 'bar-clustered', label: 'Clustered Bar', category: 'Bar' },
      { id: 'bar-stacked', label: 'Stacked Bar', category: 'Bar' },
      { id: 'bar-100', label: '100% Stacked Bar', category: 'Bar' },
    ],
  },
  {
    id: 'Area',
    label: 'Area',
    icon: AreaChart,
    subtypes: [
      { id: 'area-standard', label: 'Area', category: 'Area' },
      { id: 'area-stacked', label: 'Stacked Area', category: 'Area' },
    ],
  },
  {
    id: 'Scatter',
    label: 'X Y (Scatter)',
    icon: ScatterChart,
    subtypes: [
      { id: 'scatter-dots', label: 'Scatter', category: 'Scatter' },
      { id: 'scatter-trend', label: 'Scatter with Regression Line', category: 'Scatter' },
      { id: 'scatter-bubble', label: 'Bubble Chart', category: 'Scatter' },
    ],
  },
  {
    id: 'Map',
    label: 'Map',
    icon: Globe,
    subtypes: [{ id: 'map-choropleth', label: 'Filled Regional Map', category: 'Map' }],
  },
  {
    id: 'Stock',
    label: 'Stock',
    icon: Activity,
    subtypes: [{ id: 'stock-hlc', label: 'High-Low-Close', category: 'Stock' }],
  },
  {
    id: 'Surface',
    label: 'Surface',
    icon: Layers,
    subtypes: [{ id: 'surface-wire', label: '3D Contour Surface', category: 'Surface' }],
  },
  {
    id: 'Radar',
    label: 'Radar',
    icon: Hexagon,
    subtypes: [
      { id: 'radar-line', label: 'Radar', category: 'Radar' },
      { id: 'radar-filled', label: 'Filled Radar', category: 'Radar' },
    ],
  },
  {
    id: 'Treemap',
    label: 'Treemap',
    icon: LayoutGrid,
    subtypes: [{ id: 'treemap-standard', label: 'Hierarchical Treemap', category: 'Treemap' }],
  },
  {
    id: 'Sunburst',
    label: 'Sunburst',
    icon: Target,
    subtypes: [{ id: 'sunburst-standard', label: 'Multi-Ring Sunburst', category: 'Sunburst' }],
  },
  {
    id: 'Histogram',
    label: 'Histogram',
    icon: BarChart2,
    subtypes: [
      { id: 'histogram-standard', label: 'Histogram', category: 'Histogram' },
      { id: 'histogram-pareto', label: 'Pareto (Sorted + Line)', category: 'Histogram' },
    ],
  },
  {
    id: 'BoxWhisker',
    label: 'Box & Whisker',
    icon: GitCommitHorizontal,
    subtypes: [{ id: 'box-standard', label: 'Box & Whisker Distribution', category: 'BoxWhisker' }],
  },
  {
    id: 'Waterfall',
    label: 'Waterfall',
    icon: Sliders,
    subtypes: [{ id: 'waterfall-standard', label: 'Waterfall Cashflow', category: 'Waterfall' }],
  },
  {
    id: 'Funnel',
    label: 'Funnel',
    icon: Filter,
    subtypes: [{ id: 'funnel-standard', label: 'Conversion Funnel', category: 'Funnel' }],
  },
  {
    id: 'Combo',
    label: 'Combo',
    icon: BarChart3,
    subtypes: [{ id: 'combo-col-line', label: 'Clustered Column - Line', category: 'Combo' }],
  },
];

function buildChartSvgMarkup(
  subtypeId: string,
  title: string,
  categoriesStr: string,
  s1Str: string,
  s2Str: string,
  s3Str: string
): string {
  const cats = categoriesStr.split(',').map((s) => s.trim()).filter(Boolean);
  const labels = cats.length ? cats : ['Category 1', 'Category 2', 'Category 3', 'Category 4'];
  const parseNums = (str: string, fallback: number[]) => {
    const arr = str.split(',').map((n) => Number(n.trim())).filter((n) => !Number.isNaN(n));
    return arr.length ? arr : fallback;
  };
  const s1 = parseNums(s1Str, [4.3, 2.5, 3.5, 4.5]);
  const s2 = parseNums(s2Str, [2.4, 4.4, 1.8, 2.8]);
  const s3 = parseNums(s3Str, [2.0, 2.0, 3.0, 5.0]);
  const n = labels.length;
  const palette = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];

  const W = 460;
  const H = 225;
  const plotL = 42;
  const plotR = 440;
  const plotT = 36;
  const plotB = 182;
  const plotW = plotR - plotL;
  const plotH = plotB - plotT;

  let body = '';
  let showGrid = true;

  const isPie = subtypeId.startsWith('pie-') || subtypeId === 'sunburst-standard';
  if (isPie) showGrid = false;

  if (subtypeId.startsWith('column-')) {
    const isStacked = subtypeId.includes('stacked') || subtypeId.includes('100');
    const is100 = subtypeId.includes('100');
    const is3d = subtypeId.includes('3d');
    const maxVal = is100
      ? 100
      : isStacked
      ? Math.max(...labels.map((_, i) => (s1[i] || 0) + (s2[i] || 0) + (s3[i] || 0)), 6)
      : Math.max(...s1, ...s2, ...s3, 6);
    const groupW = plotW / n;

    labels.forEach((lbl, i) => {
      const v1 = s1[i] ?? 2;
      const v2 = s2[i] ?? 2;
      const v3 = s3[i] ?? 2;
      if (isStacked) {
        const sum = v1 + v2 + v3 || 1;
        const vals = is100 ? [(v1 / sum) * 100, (v2 / sum) * 100, (v3 / sum) * 100] : [v1, v2, v3];
        let curY = plotB;
        const bw = Math.min(34, groupW * 0.45);
        const x = plotL + i * groupW + (groupW - bw) / 2;
        vals.forEach((v, si) => {
          const h = (v / maxVal) * plotH;
          curY -= h;
          body += `<rect x="${x.toFixed(1)}" y="${curY.toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" fill="${palette[si]}"/>`;
          if (is3d) {
            body += `<polygon points="${(x + bw).toFixed(1)},${curY.toFixed(1)} ${(x + bw + 5).toFixed(1)},${(curY - 4).toFixed(1)} ${(x + bw + 5).toFixed(1)},${(curY + h - 4).toFixed(1)} ${(x + bw).toFixed(1)},${(curY + h).toFixed(1)}" fill="#334155" opacity="0.25"/>`;
          }
        });
      } else {
        const bw = Math.min(18, (groupW * 0.72) / 3);
        const startX = plotL + i * groupW + (groupW - bw * 3 - 4) / 2;
        [v1, v2, v3].forEach((v, si) => {
          const h = (v / maxVal) * plotH;
          const x = startX + si * (bw + 2);
          const y = plotB - h;
          body += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" fill="${palette[si]}"/>`;
          if (is3d) {
            body += `<polygon points="${x.toFixed(1)},${y.toFixed(1)} ${(x + 4).toFixed(1)},${(y - 4).toFixed(1)} ${(x + bw + 4).toFixed(1)},${(y - 4).toFixed(1)} ${(x + bw).toFixed(1)},${y.toFixed(1)}" fill="${palette[si]}" opacity="0.72"/>`;
          }
        });
      }
      body += `<text x="${(plotL + i * groupW + groupW / 2).toFixed(1)}" y="${plotB + 14}" font-size="9" text-anchor="middle" fill="#475569">${lbl}</text>`;
    });
  } else if (subtypeId.startsWith('line-') || subtypeId.startsWith('area-') || subtypeId === 'combo-col-line') {
    const maxVal = Math.max(...s1, ...s2, ...s3, 6);
    const step = n > 1 ? plotW / (n - 1) : plotW / 2;
    if (subtypeId === 'combo-col-line') {
      const groupW = plotW / n;
      labels.forEach((_, i) => {
        const bw = Math.min(26, groupW * 0.48);
        const x = plotL + i * groupW + (groupW - bw) / 2;
        const h = ((s1[i] ?? 2) / maxVal) * plotH;
        body += `<rect x="${x.toFixed(1)}" y="${(plotB - h).toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" fill="${palette[0]}"/>`;
      });
    }
    const seriesList = subtypeId === 'combo-col-line' ? [s2] : [s1, s2, s3];
    seriesList.forEach((arr, si) => {
      const color = subtypeId === 'combo-col-line' ? palette[1] : palette[si];
      const pts = labels.map((_, i) => {
        const x = subtypeId === 'combo-col-line' ? plotL + i * (plotW / n) + plotW / (2 * n) : plotL + i * step;
        const y = plotB - ((arr[i] ?? 2) / maxVal) * plotH;
        return { x, y };
      });
      if (subtypeId.startsWith('area-')) {
        const polyPts = `${pts[0].x.toFixed(1)},${plotB} ${pts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ')} ${pts[pts.length - 1].x.toFixed(1)},${plotB}`;
        body += `<polygon points="${polyPts}" fill="${color}" opacity="0.28"/>`;
      }
      body += `<polyline fill="none" stroke="${color}" stroke-width="2.2" points="${pts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ')}"/>`;
      if (subtypeId === 'line-markers' || subtypeId === 'combo-col-line') {
        pts.forEach((p) => {
          body += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3.5" fill="${color}" stroke="#fff" stroke-width="1"/>`;
        });
      }
    });
    labels.forEach((lbl, i) => {
      const x = subtypeId === 'combo-col-line' ? plotL + i * (plotW / n) + plotW / (2 * n) : plotL + i * step;
      body += `<text x="${x.toFixed(1)}" y="${plotB + 14}" font-size="9" text-anchor="middle" fill="#475569">${lbl}</text>`;
    });
  } else if (isPie) {
    const vals = labels.map((_, i) => Math.max(0.5, s1[i] ?? 2));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const isDonut = subtypeId === 'pie-donut' || subtypeId === 'sunburst-standard';
    const r = isDonut ? 48 : 34;
    const circ = 2 * Math.PI * r;
    let off = 0;
    vals.forEach((v, i) => {
      const dash = (v / total) * circ;
      body += `<circle cx="155" cy="112" r="${r}" fill="none" stroke="${palette[i % palette.length]}" stroke-width="${isDonut ? 26 : 68}" stroke-dasharray="${dash.toFixed(2)} ${circ.toFixed(2)}" stroke-dashoffset="-${off.toFixed(2)}" transform="rotate(-90 155 112)"/>`;
      off += dash;
      body += `<rect x="265" y="${54 + i * 22}" width="10" height="10" fill="${palette[i % palette.length]}"/><text x="282" y="${63 + i * 22}" font-size="10" fill="#334155">${labels[i]} (${Math.round((v / total) * 100)}%)</text>`;
    });
    if (subtypeId === 'sunburst-standard') {
      body += `<circle cx="155" cy="112" r="24" fill="#eff6ff" stroke="#1e3a8a" stroke-width="2"/><text x="155" y="115" font-size="9" text-anchor="middle" fill="#1e3a8a">Core</text>`;
    }
  } else if (subtypeId.startsWith('bar-')) {
    const maxVal = Math.max(...s1, ...s2, 6);
    const rowH = plotH / n;
    labels.forEach((lbl, i) => {
      const bh = Math.min(12, rowH * 0.34);
      const y = plotT + i * rowH + 6;
      const w1 = ((s1[i] ?? 2) / maxVal) * (plotW - 40);
      const w2 = ((s2[i] ?? 2) / maxVal) * (plotW - 40);
      body += `<rect x="${plotL + 35}" y="${y.toFixed(1)}" width="${w1.toFixed(1)}" height="${bh}" fill="${palette[0]}"/>`;
      body += `<rect x="${plotL + 35}" y="${(y + bh + 2).toFixed(1)}" width="${w2.toFixed(1)}" height="${bh}" fill="${palette[1]}"/>`;
      body += `<text x="${plotL + 30}" y="${(y + bh + 2).toFixed(1)}" font-size="8.5" text-anchor="end" fill="#475569">${lbl}</text>`;
    });
  } else if (subtypeId.startsWith('scatter-')) {
    const maxX = 10;
    const maxY = Math.max(...s1, ...s2, 6);
    labels.forEach((_, i) => {
      const cx = plotL + ((i + 1) / (n + 0.5)) * plotW;
      const cy1 = plotB - ((s1[i] ?? 2) / maxY) * plotH;
      const cy2 = plotB - ((s2[i] ?? 3) / maxY) * plotH;
      const r = subtypeId === 'scatter-bubble' ? 5 + (s3[i] ?? 2) * 2.2 : 4.5;
      body += `<circle cx="${cx.toFixed(1)}" cy="${cy1.toFixed(1)}" r="${r}" fill="${palette[0]}" opacity="0.85"/>`;
      body += `<circle cx="${(cx + 12).toFixed(1)}" cy="${cy2.toFixed(1)}" r="${r * 0.85}" fill="${palette[1]}" opacity="0.85"/>`;
    });
    if (subtypeId === 'scatter-trend') {
      body += `<line x1="${plotL}" y1="${plotB - 20}" x2="${plotR}" y2="${plotT + 22}" stroke="#1e293b" stroke-dasharray="5 3" stroke-width="1.5"/>`;
    }
    void maxX;
  } else if (subtypeId === 'radar-line' || subtypeId === 'radar-filled') {
    showGrid = false;
    const cx = 230;
    const cy = 114;
    const rad = 64;
    [0.33, 0.66, 1].forEach((f) => {
      const ring = labels
        .map((_, i) => {
          const ang = (i / n) * Math.PI * 2 - Math.PI / 2;
          return `${(cx + Math.cos(ang) * rad * f).toFixed(1)},${(cy + Math.sin(ang) * rad * f).toFixed(1)}`;
        })
        .join(' ');
      body += `<polygon points="${ring}" fill="none" stroke="#cbd5e1" stroke-width="1"/>`;
    });
    const maxV = Math.max(...s1, ...s2, 5);
    [s1, s2].forEach((arr, si) => {
      const pts = labels
        .map((_, i) => {
          const ang = (i / n) * Math.PI * 2 - Math.PI / 2;
          const r = ((arr[i] ?? 2) / maxV) * rad;
          return `${(cx + Math.cos(ang) * r).toFixed(1)},${(cy + Math.sin(ang) * r).toFixed(1)}`;
        })
        .join(' ');
      body += `<polygon points="${pts}" fill="${palette[si]}" fill-opacity="${subtypeId === 'radar-filled' ? 0.25 : 0.05}" stroke="${palette[si]}" stroke-width="2"/>`;
    });
    labels.forEach((lbl, i) => {
      const ang = (i / n) * Math.PI * 2 - Math.PI / 2;
      body += `<text x="${(cx + Math.cos(ang) * (rad + 14)).toFixed(1)}" y="${(cy + Math.sin(ang) * (rad + 14)).toFixed(1)}" font-size="9" text-anchor="middle" fill="#475569">${lbl}</text>`;
    });
  } else if (subtypeId === 'treemap-standard') {
    showGrid = false;
    body = `
      <rect x="30" y="38" width="185" height="145" fill="${palette[0]}" rx="2"/><text x="40" y="58" font-size="11" fill="#fff" font-weight="bold">${labels[0] || 'Segment A'}</text>
      <rect x="219" y="38" width="210" height="75" fill="${palette[1]}" rx="2"/><text x="229" y="58" font-size="11" fill="#fff" font-weight="bold">${labels[1] || 'Segment B'}</text>
      <rect x="219" y="117" width="110" height="66" fill="${palette[5]}" rx="2"/><text x="228" y="136" font-size="10" fill="#fff">${labels[2] || 'Seg C'}</text>
      <rect x="333" y="117" width="96" height="66" fill="${palette[3]}" rx="2"/><text x="342" y="136" font-size="10" fill="#0f172a">${labels[3] || 'Seg D'}</text>
    `;
  } else if (subtypeId === 'funnel-standard') {
    showGrid = false;
    const maxV = Math.max(...s1, 5);
    labels.forEach((lbl, i) => {
      const w = 110 + ((s1[i] ?? 2) / maxV) * 230;
      const x = 230 - w / 2;
      const y = 42 + i * 34;
      body += `<rect x="${x.toFixed(1)}" y="${y}" width="${w.toFixed(1)}" height="28" rx="3" fill="${palette[i % palette.length]}"/><text x="230" y="${y + 18}" font-size="10" text-anchor="middle" fill="#fff" font-weight="bold">${lbl}: ${s1[i] ?? 2}</text>`;
    });
  } else if (subtypeId === 'waterfall-standard' || subtypeId.startsWith('histogram-') || subtypeId === 'box-standard' || subtypeId === 'stock-hlc') {
    const maxVal = Math.max(...s1, ...s2, 6);
    const groupW = plotW / n;
    let running = 0;
    labels.forEach((lbl, i) => {
      const v = s1[i] ?? 2;
      const bw = Math.min(34, groupW * 0.52);
      const x = plotL + i * groupW + (groupW - bw) / 2;
      if (subtypeId === 'waterfall-standard') {
        const h = (Math.abs(v) / (maxVal * 2)) * plotH;
        const y = plotB - ((running + v) / (maxVal * 2)) * plotH;
        running += v * 0.4;
        body += `<rect x="${x.toFixed(1)}" y="${Math.max(plotT, y).toFixed(1)}" width="${bw}" height="${h.toFixed(1)}" fill="${i === n - 1 ? palette[0] : palette[5]}"/>`;
      } else if (subtypeId === 'box-standard' || subtypeId === 'stock-hlc') {
        const top = plotT + 20 + i * 10;
        const bot = plotB - 18 - (i % 2) * 14;
        const mid = (top + bot) / 2;
        body += `<line x1="${x + bw / 2}" y1="${top}" x2="${x + bw / 2}" y2="${bot}" stroke="#334155" stroke-width="1.5"/>`;
        body += `<rect x="${x.toFixed(1)}" y="${mid - 18}" width="${bw}" height="36" fill="${palette[0]}" fill-opacity="0.7" stroke="#1e3a8a"/>`;
        body += `<line x1="${x.toFixed(1)}" y1="${mid}" x2="${(x + bw).toFixed(1)}" y2="${mid}" stroke="#ffffff" stroke-width="2"/>`;
      } else {
        const h = (v / maxVal) * plotH;
        body += `<rect x="${(plotL + i * groupW + 2).toFixed(1)}" y="${(plotB - h).toFixed(1)}" width="${(groupW - 4).toFixed(1)}" height="${h.toFixed(1)}" fill="${palette[0]}"/>`;
      }
      body += `<text x="${(plotL + i * groupW + groupW / 2).toFixed(1)}" y="${plotB + 14}" font-size="9" text-anchor="middle" fill="#475569">${lbl}</text>`;
    });
  } else {
    // Map / Surface clean schematic
    showGrid = false;
    body = `
      <polygon points="80,60 220,45 360,72 390,145 260,175 110,160" fill="#dbeafe" stroke="#2563eb" stroke-width="1.5"/>
      <polygon points="150,75 260,62 325,110 215,148" fill="#60a5fa" stroke="#1d4ed8" stroke-width="1.2"/>
      <circle cx="230" cy="105" r="14" fill="#ed7d31" opacity="0.88"/><text x="230" y="109" font-size="9" text-anchor="middle" fill="#fff" font-weight="bold">${s1[0] ?? 4.3}</text>
      <circle cx="145" cy="128" r="11" fill="#4472c4" opacity="0.88"/><text x="145" y="131" font-size="8" text-anchor="middle" fill="#fff">${s1[1] ?? 2.5}</text>
      <circle cx="315" cy="118" r="12" fill="#70ad47" opacity="0.88"/><text x="315" y="121" font-size="8" text-anchor="middle" fill="#fff">${s1[2] ?? 3.5}</text>
    `;
  }

  const gridLines = showGrid
    ? [0, 1, 2, 3, 4, 5].map((tick) => {
        const y = plotB - (tick / 5) * plotH;
        return `<line x1="${plotL}" y1="${y.toFixed(1)}" x2="${plotR}" y2="${y.toFixed(1)}" stroke="#e2e8f0" stroke-width="1"/>`;
      }).join('')
    : '';

  const legend = !isPie
    ? `<g font-size="8.5" fill="#475569"><rect x="155" y="206" width="8" height="8" fill="${palette[0]}"/><text x="166" y="213">Series 1</text><rect x="215" y="206" width="8" height="8" fill="${palette[1]}"/><text x="226" y="213">Series 2</text><rect x="275" y="206" width="8" height="8" fill="${palette[2]}"/><text x="286" y="213">Series 3</text></g>`
    : '';

  return `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" style="max-width:100%;height:auto;background:#ffffff;border:1px solid #cbd5e1;border-radius:4px;">
    <text x="${W / 2}" y="20" font-size="12" font-weight="700" text-anchor="middle" fill="#1e293b">${title || 'Chart Title'}</text>
    ${gridLines}
    ${body}
    ${legend}
  </svg>`;
}

function getChartSubtypeThumbSvg(subtypeId: string): string {
  const b1 = '#5b9bd5';
  const b2 = '#d9d9d9';
  const b3 = '#a5a5a5';
  const stroke = '#262626';
  if (subtypeId.startsWith('column-')) {
    if (subtypeId === 'column-stacked') {
      return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="4" y1="32" x2="40" y2="32" stroke="${stroke}" stroke-width="1.2"/><line x1="4" y1="4" x2="4" y2="32" stroke="${stroke}" stroke-width="1.2"/><rect x="10" y="20" width="8" height="12" fill="#fff" stroke="${stroke}" stroke-width="1"/><rect x="10" y="11" width="8" height="9" fill="${b1}" stroke="${stroke}" stroke-width="1"/><rect x="24" y="18" width="8" height="14" fill="#fff" stroke="${stroke}" stroke-width="1"/><rect x="24" y="6" width="8" height="12" fill="${b3}" stroke="${stroke}" stroke-width="1"/></svg>`;
    }
    if (subtypeId === 'column-100') {
      return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="4" y1="32" x2="40" y2="32" stroke="${stroke}" stroke-width="1.2"/><line x1="4" y1="4" x2="4" y2="32" stroke="${stroke}" stroke-width="1.2"/><rect x="10" y="18" width="8" height="14" fill="#fff" stroke="${stroke}" stroke-width="1"/><rect x="10" y="6" width="8" height="12" fill="${b1}" stroke="${stroke}" stroke-width="1"/><rect x="24" y="15" width="8" height="17" fill="#fff" stroke="${stroke}" stroke-width="1"/><rect x="24" y="6" width="8" height="9" fill="${b3}" stroke="${stroke}" stroke-width="1"/></svg>`;
    }
    if (subtypeId.includes('3d')) {
      return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="4" y1="32" x2="8" y2="27" stroke="${stroke}" stroke-width="1"/><line x1="8" y1="27" x2="40" y2="27" stroke="${stroke}" stroke-width="1"/><rect x="9" y="14" width="7" height="17" fill="#fff" stroke="${stroke}" stroke-width="1"/><rect x="18" y="9" width="7" height="22" fill="${b1}" stroke="${stroke}" stroke-width="1"/><rect x="27" y="12" width="7" height="19" fill="${b3}" stroke="${stroke}" stroke-width="1"/></svg>`;
    }
    return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="4" y1="32" x2="40" y2="32" stroke="${stroke}" stroke-width="1.2"/><line x1="4" y1="4" x2="4" y2="32" stroke="${stroke}" stroke-width="1.2"/><rect x="7" y="12" width="6" height="20" fill="${b1}" stroke="${stroke}" stroke-width="1"/><rect x="13" y="18" width="6" height="14" fill="${b2}" stroke="${stroke}" stroke-width="1"/><rect x="23" y="16" width="6" height="16" fill="${b3}" stroke="${stroke}" stroke-width="1"/><rect x="29" y="7" width="6" height="25" fill="${b2}" stroke="${stroke}" stroke-width="1"/></svg>`;
  }
  if (subtypeId.startsWith('line-') || subtypeId === 'combo-col-line') {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="4" y1="32" x2="40" y2="32" stroke="${stroke}" stroke-width="1.2"/>${subtypeId === 'combo-col-line' ? `<rect x="8" y="16" width="7" height="16" fill="${b1}" stroke="${stroke}" stroke-width="0.8"/><rect x="22" y="11" width="7" height="21" fill="${b1}" stroke="${stroke}" stroke-width="0.8"/>` : ''}<polyline fill="none" stroke="${b1}" stroke-width="2" points="6,24 16,13 27,19 38,8"/><circle cx="16" cy="13" r="2" fill="${stroke}"/><circle cx="38" cy="8" r="2" fill="${stroke}"/></svg>`;
  }
  if (subtypeId.startsWith('pie-') || subtypeId === 'sunburst-standard') {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><circle cx="22" cy="18" r="13" fill="${b2}" stroke="${stroke}" stroke-width="1"/><path d="M22,18 L22,5 A13,13 0 0,1 35,18 Z" fill="${b1}" stroke="${stroke}" stroke-width="1"/>${subtypeId === 'pie-donut' || subtypeId === 'sunburst-standard' ? `<circle cx="22" cy="18" r="5" fill="#fff" stroke="${stroke}" stroke-width="1"/>` : ''}</svg>`;
  }
  if (subtypeId.startsWith('bar-')) {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="6" y1="4" x2="6" y2="32" stroke="${stroke}" stroke-width="1.2"/><rect x="6" y="7" width="24" height="6" fill="${b1}" stroke="${stroke}" stroke-width="1"/><rect x="6" y="15" width="16" height="6" fill="${b3}" stroke="${stroke}" stroke-width="1"/><rect x="6" y="23" width="30" height="6" fill="${b2}" stroke="${stroke}" stroke-width="1"/></svg>`;
  }
  if (subtypeId.startsWith('area-')) {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><polygon points="5,31 5,18 16,11 28,17 39,8 39,31" fill="${b1}" fill-opacity="0.7" stroke="${stroke}" stroke-width="1"/></svg>`;
  }
  if (subtypeId.startsWith('scatter-')) {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="5" y1="31" x2="39" y2="31" stroke="${stroke}" stroke-width="1.2"/><line x1="5" y1="5" x2="5" y2="31" stroke="${stroke}" stroke-width="1.2"/><circle cx="12" cy="24" r="2.5" fill="${b1}"/><circle cx="19" cy="15" r="2.5" fill="${stroke}"/><circle cx="26" cy="20" r="3" fill="${b1}"/><circle cx="33" cy="10" r="2.5" fill="${stroke}"/></svg>`;
  }
  if (subtypeId.startsWith('radar-')) {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><polygon points="22,4 36,14 31,30 13,30 8,14" fill="none" stroke="${b3}" stroke-width="1"/><polygon points="22,9 32,16 27,26 16,25 13,15" fill="${b1}" fill-opacity="0.4" stroke="${stroke}" stroke-width="1.2"/></svg>`;
  }
  if (subtypeId === 'treemap-standard') {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><rect x="5" y="5" width="18" height="26" fill="${b1}" stroke="${stroke}" stroke-width="1"/><rect x="24" y="5" width="15" height="13" fill="${b2}" stroke="${stroke}" stroke-width="1"/><rect x="24" y="19" width="15" height="12" fill="${b3}" stroke="${stroke}" stroke-width="1"/></svg>`;
  }
  if (subtypeId === 'funnel-standard') {
    return `<svg viewBox="0 0 44 36" width="44" height="36"><rect x="6" y="6" width="32" height="6" fill="${b1}" stroke="${stroke}" stroke-width="0.9"/><rect x="11" y="15" width="22" height="6" fill="${b2}" stroke="${stroke}" stroke-width="0.9"/><rect x="16" y="24" width="12" height="6" fill="${b3}" stroke="${stroke}" stroke-width="0.9"/></svg>`;
  }
  return `<svg viewBox="0 0 44 36" width="44" height="36"><line x1="4" y1="32" x2="40" y2="32" stroke="${stroke}" stroke-width="1.2"/><rect x="8" y="16" width="7" height="16" fill="${b1}" stroke="${stroke}" stroke-width="0.9"/><rect x="18" y="10" width="7" height="12" fill="${b3}" stroke="${stroke}" stroke-width="0.9"/><rect x="28" y="14" width="7" height="18" fill="${b2}" stroke="${stroke}" stroke-width="0.9"/></svg>`;
}

interface InsertChartModalProps {
  open: boolean;
  onClose: () => void;
  onInsertHtml: (html: string) => void;
}

export const InsertChartModal: React.FC<InsertChartModalProps> = ({ open, onClose, onInsertHtml }) => {
  const [selectedCat, setSelectedCat] = useState<ChartCategoryId>('Column');
  const [selectedSubtypeId, setSelectedSubtypeId] = useState<string>('column-clustered');
  const [chartTitle, setChartTitle] = useState('Chart Title');
  const [categories, setCategories] = useState('Category 1, Category 2, Category 3, Category 4');
  const [series1, setSeries1] = useState('4.3, 2.5, 3.5, 4.5');
  const [series2, setSeries2] = useState('2.4, 4.4, 1.8, 2.8');
  const [series3, setSeries3] = useState('2.0, 2.0, 3.0, 5.0');

  const activeCategory = CHART_CATEGORIES.find((c) => c.id === selectedCat) || CHART_CATEGORIES[2];
  const activeSubtype = activeCategory.subtypes.find((s) => s.id === selectedSubtypeId) || activeCategory.subtypes[0];

  const previewSvg = useMemo(
    () => buildChartSvgMarkup(activeSubtype.id, chartTitle, categories, series1, series2, series3),
    [activeSubtype.id, chartTitle, categories, series1, series2, series3]
  );

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
      <div className="w-full max-w-4xl rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-950">
          <span className="font-semibold text-sm text-slate-800 dark:text-slate-100">Insert Chart</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* All Charts Tab Strip (matching Word) */}
        <div className="px-4 pt-2 border-b border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 flex items-center gap-2">
          <span className="px-3 py-1 bg-white dark:bg-slate-900 border border-b-0 border-slate-300 dark:border-slate-700 rounded-t text-[11.5px] font-semibold text-slate-800 dark:text-slate-100 -mb-px">
            All Charts
          </span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-[200px_1fr] h-[500px]">
          {/* Left Category Sidebar */}
          <div className="border-e border-slate-200 dark:border-slate-800 overflow-y-auto py-1.5 bg-slate-50/50 dark:bg-slate-950/40">
            {CHART_CATEGORIES.map((cat) => {
              const Icon = cat.icon;
              const active = selectedCat === cat.id;
              return (
                <button
                  key={cat.id}
                  type="button"
                  onClick={() => {
                    setSelectedCat(cat.id);
                    setSelectedSubtypeId(cat.subtypes[0].id);
                  }}
                  className={`w-full text-start px-3 py-1.5 flex items-center gap-2 ${
                    active
                      ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-800 dark:text-blue-200 font-semibold'
                      : 'hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300'
                  }`}
                >
                  <Icon className="w-3.5 h-3.5 shrink-0" />
                  <span className="truncate">{cat.label}</span>
                </button>
              );
            })}
          </div>

          {/* Right Preview + Series Data Editor */}
          <div className="p-4 flex flex-col justify-between overflow-y-auto space-y-3">
            <div className="space-y-3">
              {/* Subtype Thumbnails Strip */}
              <div className="flex flex-wrap items-center gap-1.5 pb-2 border-b border-slate-200 dark:border-slate-800">
                {activeCategory.subtypes.map((sub) => (
                  <button
                    key={sub.id}
                    type="button"
                    title={sub.label}
                    onClick={() => setSelectedSubtypeId(sub.id)}
                    className={`p-1.5 rounded border transition-colors ${
                      activeSubtype.id === sub.id
                        ? 'border-blue-600 bg-blue-50 dark:bg-blue-950/40 ring-1 ring-blue-400'
                        : 'border-slate-200 dark:border-slate-700 hover:border-blue-400 bg-white dark:bg-slate-900'
                    }`}
                  >
                    <div
                      className="w-11 h-9 flex items-center justify-center"
                      dangerouslySetInnerHTML={{ __html: getChartSubtypeThumbSvg(sub.id) }}
                    />
                  </button>
                ))}
              </div>

              <div className="text-base font-semibold text-slate-800 dark:text-slate-100">{activeSubtype.label}</div>

              {/* Live SVG Preview */}
              <div
                className="p-2 rounded border border-blue-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-950/30 flex justify-center"
                dangerouslySetInnerHTML={{ __html: previewSvg }}
              />

              {/* Editable Chart Data */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2 pt-1">
                <input
                  type="text"
                  value={chartTitle}
                  onChange={(e) => setChartTitle(e.target.value)}
                  placeholder="Chart Title"
                  className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
                <input
                  type="text"
                  value={categories}
                  onChange={(e) => setCategories(e.target.value)}
                  placeholder="Categories (comma-separated)"
                  className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
                <input
                  type="text"
                  value={series1}
                  onChange={(e) => setSeries1(e.target.value)}
                  placeholder="Series 1 values (e.g. 4.3, 2.5, 3.5, 4.5)"
                  className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
                <div className="grid grid-cols-2 gap-1.5">
                  <input
                    type="text"
                    value={series2}
                    onChange={(e) => setSeries2(e.target.value)}
                    placeholder="Series 2"
                    className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                  <input
                    type="text"
                    value={series3}
                    onChange={(e) => setSeries3(e.target.value)}
                    placeholder="Series 3"
                    className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                </div>
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
              <button
                type="button"
                onClick={() => {
                  onInsertHtml(`<div style="text-align:center;margin:14px 0;">${previewSvg}</div><p></p>`);
                  onClose();
                }}
                className="px-5 py-1.5 rounded bg-blue-600 text-white font-medium hover:bg-blue-700"
              >
                OK
              </button>
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-1.5 rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Cancel
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 2. CHOOSE A SMARTART GRAPHIC DIALOG (matching Word SmartArt screenshot)
// ============================================================================

export type SmartArtCategoryId =
  | 'All'
  | 'List'
  | 'Process'
  | 'Cycle'
  | 'Hierarchy'
  | 'Relationship'
  | 'Matrix'
  | 'Pyramid'
  | 'Picture'
  | 'Timeline'
  | 'Team'
  | 'TextCard'
  | 'OfficeCom';

interface SmartArtTemplate {
  id: string;
  name: string;
  category: Exclude<SmartArtCategoryId, 'All'>;
  description: string;
  renderPreview: (items: string[]) => string;
}

const SMARTART_CATEGORIES: Array<{
  id: SmartArtCategoryId;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  { id: 'All', label: 'All', icon: LayoutGrid },
  { id: 'List', label: 'List', icon: List },
  { id: 'Process', label: 'Process', icon: ArrowRight },
  { id: 'Cycle', label: 'Cycle', icon: RefreshCw },
  { id: 'Hierarchy', label: 'Hierarchy', icon: GitBranch },
  { id: 'Relationship', label: 'Relationship', icon: ArrowLeftRight },
  { id: 'Matrix', label: 'Matrix', icon: Grid2x2 },
  { id: 'Pyramid', label: 'Pyramid', icon: Triangle },
  { id: 'Picture', label: 'Picture', icon: ImageIcon },
  { id: 'Timeline', label: 'Timeline', icon: CalendarRange },
  { id: 'Team', label: 'Meet the Team', icon: Users },
  { id: 'TextCard', label: 'Text Card', icon: FileText },
  { id: 'OfficeCom', label: 'Office.com', icon: Globe },
];

function getSmartArtThumbSvg(id: string): string {
  const f = '#d4d4d8';
  const s = '#52525b';
  switch (id) {
    case 'basic-block-list':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="7" y="4" width="19" height="10" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="30" y="4" width="19" height="10" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="7" y="17" width="19" height="10" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="30" y="17" width="19" height="10" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="18" y="30" width="20" height="10" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'hexagon-cluster':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><polygon points="18,4 25,8 25,16 18,20 11,16 11,8" fill="${f}" stroke="${s}" stroke-width="1"/><polygon points="35,9 42,13 42,21 35,25 28,21 28,13" fill="${f}" stroke="${s}" stroke-width="1"/><polygon points="18,22 25,26 25,34 18,38 11,34 11,26" fill="${f}" stroke="${s}" stroke-width="1"/><polygon points="35,26 42,30 42,38 35,42 28,38 28,30" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'grouped-list':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="8" y="5" width="17" height="12" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><line x1="8" y1="20" x2="25" y2="20" stroke="${s}" stroke-width="1"/><rect x="31" y="5" width="17" height="12" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><line x1="31" y1="20" x2="48" y2="20" stroke="${s}" stroke-width="1"/><rect x="8" y="25" width="17" height="12" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="31" y="25" width="17" height="12" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'horizontal-bullet-list':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><line x1="6" y1="7" x2="50" y2="7" stroke="${s}" stroke-width="1.5"/><line x1="12" y1="15" x2="46" y2="15" stroke="${s}" stroke-width="1.2"/><line x1="16" y1="23" x2="46" y2="23" stroke="${s}" stroke-width="1.2"/><line x1="12" y1="31" x2="46" y2="31" stroke="${s}" stroke-width="1.2"/><line x1="16" y1="38" x2="46" y2="38" stroke="${s}" stroke-width="1.2"/></svg>`;
    case 'vertical-box-list':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="6" y="7" width="44" height="9" rx="1.5" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="6" y="23" width="44" height="9" rx="1.5" fill="${f}" stroke="${s}" stroke-width="1"/><line x1="10" y1="37" x2="40" y2="37" stroke="${s}" stroke-width="1"/></svg>`;
    case 'stacked-list':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="7" y="5" width="28" height="8" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="13" y="16" width="32" height="8" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="10" y="27" width="36" height="8" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'basic-process':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="4" y="15" width="12" height="14" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><polyline points="17,22 21,22" stroke="${s}" stroke-width="1.5"/><rect x="22" y="15" width="12" height="14" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><polyline points="35,22 39,22" stroke="${s}" stroke-width="1.5"/><rect x="40" y="15" width="12" height="14" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'chevron-process':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><polygon points="4,13 17,13 21,22 17,31 4,31 8,22" fill="${f}" stroke="${s}" stroke-width="1"/><polygon points="20,13 33,13 37,22 33,31 20,31 24,22" fill="${f}" stroke="${s}" stroke-width="1"/><polygon points="36,13 49,13 53,22 49,31 36,31 40,22" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'basic-cycle':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><circle cx="28" cy="22" r="13" fill="none" stroke="${s}" stroke-width="1.2" stroke-dasharray="4 2"/><circle cx="28" cy="8" r="4.5" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="42" cy="22" r="4.5" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="28" cy="36" r="4.5" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="14" cy="22" r="4.5" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'org-chart':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="20" y="5" width="16" height="9" fill="${f}" stroke="${s}" stroke-width="1"/><line x1="28" y1="14" x2="28" y2="21" stroke="${s}" stroke-width="1"/><line x1="11" y1="21" x2="45" y2="21" stroke="${s}" stroke-width="1"/><rect x="5" y="26" width="12" height="9" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="22" y="26" width="12" height="9" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="39" y="26" width="12" height="9" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'venn-diagram':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><circle cx="22" cy="18" r="10" fill="${f}" fill-opacity="0.65" stroke="${s}" stroke-width="1"/><circle cx="34" cy="18" r="10" fill="${f}" fill-opacity="0.65" stroke="${s}" stroke-width="1"/><circle cx="28" cy="28" r="10" fill="${f}" fill-opacity="0.65" stroke="${s}" stroke-width="1"/></svg>`;
    case 'swot-matrix':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="8" y="6" width="18" height="14" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="30" y="6" width="18" height="14" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="8" y="24" width="18" height="14" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="30" y="24" width="18" height="14" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'basic-pyramid':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><polygon points="28,5 36,15 20,15" fill="${f}" stroke="${s}" stroke-width="1"/><polygon points="18,17 38,17 44,27 12,27" fill="${f}" stroke="${s}" stroke-width="1"/><polygon points="10,29 46,29 51,39 5,39" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'picture-callout':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="6" y="7" width="12" height="22" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="22" y="7" width="12" height="22" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="38" y="7" width="12" height="22" fill="${f}" stroke="${s}" stroke-width="1"/><line x1="6" y1="34" x2="18" y2="34" stroke="${s}" stroke-width="1.2"/><line x1="22" y1="34" x2="34" y2="34" stroke="${s}" stroke-width="1.2"/><line x1="38" y1="34" x2="50" y2="34" stroke="${s}" stroke-width="1.2"/></svg>`;
    case 'basic-timeline':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><line x1="6" y1="22" x2="48" y2="22" stroke="${s}" stroke-width="2"/><circle cx="14" cy="22" r="4" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="28" cy="22" r="4" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="42" cy="22" r="4" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
    case 'team-cards':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="5" y="10" width="13" height="25" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="11.5" cy="16" r="2.5" fill="${s}"/><rect x="21" y="10" width="13" height="25" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="27.5" cy="16" r="2.5" fill="${s}"/><rect x="37" y="10" width="13" height="25" rx="1" fill="${f}" stroke="${s}" stroke-width="1"/><circle cx="43.5" cy="16" r="2.5" fill="${s}"/></svg>`;
    case 'text-cards':
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="6" y="9" width="13" height="26" fill="#fff" stroke="${s}" stroke-width="1"/><rect x="6" y="9" width="13" height="5" fill="${s}"/><rect x="22" y="9" width="13" height="26" fill="#fff" stroke="${s}" stroke-width="1"/><rect x="22" y="9" width="13" height="5" fill="${s}"/><rect x="38" y="9" width="13" height="26" fill="#fff" stroke="${s}" stroke-width="1"/><rect x="38" y="9" width="13" height="5" fill="${s}"/></svg>`;
    default:
      return `<svg viewBox="0 0 56 44" width="56" height="44"><rect x="7" y="8" width="19" height="11" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="30" y="8" width="19" height="11" fill="${f}" stroke="${s}" stroke-width="1"/><rect x="7" y="24" width="42" height="11" fill="${f}" stroke="${s}" stroke-width="1"/></svg>`;
  }
}

const SMARTART_TEMPLATES: SmartArtTemplate[] = [
  {
    id: 'basic-block-list',
    name: 'Basic Block List',
    category: 'List',
    description: 'Use to show non-sequential or grouped blocks of information. Maximizes both horizontal and vertical display space for shapes.',
    renderPreview: (items) => {
      const gradients = [
        'linear-gradient(180deg, #df6d26 0%, #bd520e 100%)',
        'linear-gradient(180deg, #949494 0%, #6e6e6e 100%)',
        'linear-gradient(180deg, #dfa910 0%, #b88900 100%)',
        'linear-gradient(180deg, #4370bd 0%, #2b5091 100%)',
        'linear-gradient(180deg, #689a43 0%, #4d782d 100%)',
      ];
      return `<div style="text-align:center;margin:12px 0;"><div style="display:inline-flex;flex-wrap:wrap;justify-content:center;gap:10px;max-width:340px;">${items
        .slice(0, 5)
        .map(
          (t, i) =>
            `<div style="width:142px;min-height:54px;display:flex;align-items:center;justify-content:center;padding:12px 10px;background:${gradients[i % gradients.length]};color:#ffffff;font-weight:700;border-radius:2px;box-shadow:0 3px 6px rgba(0,0,0,0.22);">${t}</div>`
        )
        .join('')}</div></div>`;
    },
  },
  {
    id: 'hexagon-cluster',
    name: 'Hexagon Cluster',
    category: 'List',
    description: 'Displays related topics or pillars in a compact honeycomb cluster.',
    renderPreview: (items) =>
      `<div style="text-align:center;margin:12px 0;"><div style="display:inline-flex;flex-wrap:wrap;justify-content:center;gap:8px;max-width:420px;">${items
        .slice(0, 5)
        .map(
          (t, i) =>
            `<span style="display:inline-block;padding:10px 16px;background:${i % 2 === 0 ? '#1e3a8a' : '#0284c7'};color:#fff;border-radius:16px;font-weight:600;">⬡ ${t}</span>`
        )
        .join('')}</div></div>`,
  },
  {
    id: 'grouped-list',
    name: 'Grouped Grid List',
    category: 'List',
    description: 'Show four equal blocks of concepts with clean visual separation.',
    renderPreview: (items) =>
      `<table style="width:100%;border-collapse:separate;border-spacing:8px;"><tbody><tr>${items
        .slice(0, 2)
        .map((t) => `<td style="background:#eff6ff;border:1.5px solid #2563eb;border-radius:4px;padding:12px;text-align:center;font-weight:700;color:#1e3a8a;">${t}</td>`)
        .join('')}</tr><tr>${items
        .slice(2, 4)
        .map((t) => `<td style="background:#ecfdf5;border:1.5px solid #059669;border-radius:4px;padding:12px;text-align:center;font-weight:700;color:#065f46;">${t}</td>`)
        .join('')}</tr></tbody></table>`,
  },
  {
    id: 'horizontal-bullet-list',
    name: 'Horizontal Bullet List',
    category: 'List',
    description: 'Organizes outline items cleanly across horizontal dividers.',
    renderPreview: (items) =>
      `<div style="margin:10px 0;border-top:2px solid #2563eb;padding-top:8px;">${items
        .slice(0, 4)
        .map((t, i) => `<div style="padding:4px 8px;border-bottom:1px solid #e2e8f0;font-weight:600;">${i + 1}. ${t}</div>`)
        .join('')}</div>`,
  },
  {
    id: 'vertical-box-list',
    name: 'Vertical Box List',
    category: 'List',
    description: 'Presents bulleted groups inside clean vertical rectangular panels.',
    renderPreview: (items) =>
      `<div style="margin:12px 0;">${items
        .slice(0, 4)
        .map(
          (t, i) =>
            `<div style="padding:10px 14px;margin-bottom:6px;background:#f8fafc;border-inline-start:5px solid ${['#2563eb', '#059669', '#d97706', '#7c3aed'][i % 4]};border-radius:4px;font-weight:600;">${t}</div>`
        )
        .join('')}</div>`,
  },
  {
    id: 'stacked-list',
    name: 'Stacked Accent List',
    category: 'List',
    description: 'Displays stepped topic ribbons for executive summaries and outlines.',
    renderPreview: (items) =>
      `<div style="margin:12px 0;">${items
        .slice(0, 4)
        .map(
          (t, i) =>
            `<div style="margin-inline-start:${i * 14}px;margin-bottom:6px;padding:8px 14px;background:#1e40af;color:#fff;border-radius:4px;font-weight:600;">${t}</div>`
        )
        .join('')}</div>`,
  },
  {
    id: 'basic-process',
    name: 'Basic Process',
    category: 'Process',
    description: 'Show a progression or sequential steps in a task, process, or workflow.',
    renderPreview: (items) =>
      `<table style="border-collapse:separate;border-spacing:6px;width:100%;"><tbody><tr>${items
        .slice(0, 4)
        .map(
          (t, i, arr) =>
            `<td style="background:#2563eb;color:#fff;padding:12px;border-radius:6px;text-align:center;font-weight:700;">${i + 1}. ${t}</td>${
              i < arr.length - 1 ? '<td style="border:none;text-align:center;font-weight:800;color:#2563eb;width:20px;">➔</td>' : ''
            }`
        )
        .join('')}</tr></tbody></table>`,
  },
  {
    id: 'chevron-process',
    name: 'Basic Chevron Process',
    category: 'Process',
    description: 'Use to show a progression of steps through directional chevron milestones.',
    renderPreview: (items) =>
      `<div style="display:flex;flex-wrap:wrap;gap:6px;margin:12px 0;">${items
        .slice(0, 4)
        .map(
          (t, i) =>
            `<div style="flex:1;min-width:110px;padding:12px;background:${['#1e3a8a', '#2563eb', '#0284c7', '#0d9488'][i % 4]};color:#fff;text-align:center;font-weight:700;border-radius:4px;">${t} ▸</div>`
        )
        .join('')}</div>`,
  },
  {
    id: 'basic-cycle',
    name: 'Continuous Cycle',
    category: 'Cycle',
    description: 'Represent a continuous sequence of stages, tasks, or empirical feedback loops.',
    renderPreview: (items) =>
      `<div style="padding:14px;border:2px dashed #2563eb;border-radius:12px;background:#eff6ff;text-align:center;margin:12px 0;"><strong>↻ Continuous Cycle</strong><div style="margin-top:8px;display:flex;flex-wrap:wrap;justify-content:center;gap:8px;">${items
        .slice(0, 4)
        .map((t) => `<span style="padding:6px 12px;background:#ffffff;border:1.5px solid #2563eb;border-radius:999px;font-weight:600;color:#1e3a8a;">${t}</span>`)
        .join(' ➔ ')}</div></div>`,
  },
  {
    id: 'org-chart',
    name: 'Organization Chart',
    category: 'Hierarchy',
    description: 'Show hierarchical information or reporting relationships in an organization.',
    renderPreview: (items) =>
      `<div style="text-align:center;margin:12px 0;"><div style="display:inline-block;padding:10px 22px;background:#1e3a8a;color:#fff;border-radius:6px;font-weight:700;">${items[0] || 'Directorate'}</div><div style="margin:6px 0;color:#64748b;">│</div><table style="margin:0 auto;"><tbody><tr>${items
        .slice(1, 4)
        .map((t) => `<td style="background:#f1f5f9;border:1.5px solid #475569;padding:8px 14px;font-weight:600;">${t}</td>`)
        .join('')}</tr></tbody></table></div>`,
  },
  {
    id: 'venn-diagram',
    name: 'Basic Venn Relationship',
    category: 'Relationship',
    description: 'Show overlapping areas or interconnected concepts across three domains.',
    renderPreview: (items) =>
      `<div style="text-align:center;margin:12px 0;"><svg viewBox="0 0 320 175" width="320" height="175" style="display:inline-block;">
        <circle cx="125" cy="75" r="52" fill="#3b82f6" fill-opacity="0.35" stroke="#1d4ed8" stroke-width="1.5"/>
        <circle cx="195" cy="75" r="52" fill="#10b981" fill-opacity="0.35" stroke="#047857" stroke-width="1.5"/>
        <circle cx="160" cy="122" r="52" fill="#f59e0b" fill-opacity="0.35" stroke="#b45309" stroke-width="1.5"/>
        <text x="108" y="65" font-size="10" text-anchor="middle" fill="#1e293b" font-weight="bold">${items[0] || 'Domain A'}</text>
        <text x="212" y="65" font-size="10" text-anchor="middle" fill="#1e293b" font-weight="bold">${items[1] || 'Domain B'}</text>
        <text x="160" y="148" font-size="10" text-anchor="middle" fill="#1e293b" font-weight="bold">${items[2] || 'Domain C'}</text>
      </svg></div>`,
  },
  {
    id: 'swot-matrix',
    name: '2×2 Titled Matrix',
    category: 'Matrix',
    description: 'Show the relationships of four quadrants to a whole (e.g. SWOT or Strategic Grid).',
    renderPreview: (items) =>
      `<table><thead><tr><th style="background:#ecfdf5;color:#065f46;">${items[0] || 'Quadrant 1'}</th><th style="background:#eff6ff;color:#1e40af;">${items[1] || 'Quadrant 2'}</th></tr></thead><tbody><tr><td style="background:#fffbeb;color:#92400e;font-weight:600;">${items[2] || 'Quadrant 3'}</td><td style="background:#fef2f2;color:#991b1b;font-weight:600;">${items[3] || 'Quadrant 4'}</td></tr></tbody></table>`,
  },
  {
    id: 'basic-pyramid',
    name: 'Basic Pyramid',
    category: 'Pyramid',
    description: 'Show proportional, foundation-based, or hierarchical relationships.',
    renderPreview: (items) =>
      `<div style="text-align:center;margin:12px 0;"><div style="display:inline-flex;flex-direction:column;align-items:center;gap:4px;">${items
        .slice(0, 4)
        .map(
          (t, i) =>
            `<div style="width:${110 + i * 65}px;padding:8px;background:${['#1e3a8a', '#2563eb', '#0284c7', '#0d9488'][i % 4]};color:#fff;font-weight:700;border-radius:3px;">${t}</div>`
        )
        .join('')}</div></div>`,
  },
  {
    id: 'picture-callout',
    name: 'Captioned Picture Blocks',
    category: 'Picture',
    description: 'Present visual blocks paired with concise explanatory titles.',
    renderPreview: (items) =>
      `<table style="width:100%;"><tbody><tr>${items
        .slice(0, 3)
        .map(
          (t) =>
            `<td style="text-align:center;background:#f8fafc;padding:10px;"><div style="height:44px;background:#dbeafe;border-radius:4px;margin-bottom:6px;line-height:44px;color:#1d4ed8;font-weight:700;">🖼 Visual</div><strong>${t}</strong></td>`
        )
        .join('')}</tr></tbody></table>`,
  },
  {
    id: 'basic-timeline',
    name: 'Basic Timeline',
    category: 'Timeline',
    description: 'Show chronological steps, project phases, or research milestones along a timeline.',
    renderPreview: (items) =>
      `<div style="padding:14px;border-top:3px solid #2563eb;margin:16px 0;display:flex;justify-content:space-between;gap:8px;">${items
        .slice(0, 4)
        .map(
          (t, i) =>
            `<div style="flex:1;text-align:center;"><div style="font-size:11px;color:#2563eb;font-weight:700;">Phase ${i + 1}</div><div style="font-weight:600;">${t}</div></div>`
        )
        .join('')}</div>`,
  },
  {
    id: 'team-cards',
    name: 'Meet the Team Cards',
    category: 'Team',
    description: 'Highlight authors, co-investigators, or project leadership profiles.',
    renderPreview: (items) =>
      `<table style="width:100%;"><tbody><tr>${items
        .slice(0, 3)
        .map(
          (t) =>
            `<td style="text-align:center;padding:12px;background:#f8fafc;"><div style="width:36px;height:36px;border-radius:999px;background:#1e3a8a;color:#fff;margin:0 auto 6px;line-height:36px;font-weight:700;">${t.charAt(0).toUpperCase()}</div><strong>${t}</strong><div style="font-size:11px;color:#64748b;">Research Role</div></td>`
        )
        .join('')}</tr></tbody></table>`,
  },
  {
    id: 'text-cards',
    name: 'Executive Text Cards',
    category: 'TextCard',
    description: 'Display high-impact summary metrics or key narrative takeaways.',
    renderPreview: (items) =>
      `<div style="display:flex;gap:10px;margin:12px 0;">${items
        .slice(0, 3)
        .map(
          (t) =>
            `<div style="flex:1;padding:12px;border:1px solid #cbd5e1;border-top:4px solid #2563eb;border-radius:6px;background:#ffffff;"><strong>${t}</strong><p style="font-size:11px;color:#475569;margin-top:4px;">Supporting detail &amp; outcome.</p></div>`
        )
        .join('')}</div>`,
  },
  {
    id: 'office-pillar',
    name: 'Strategic Pillars (Office.com)',
    category: 'OfficeCom',
    description: 'Modern Office.com gallery diagram showcasing strategic foundations under an overarching goal.',
    renderPreview: (items) =>
      `<div style="text-align:center;margin:12px 0;"><div style="padding:10px;background:#1e293b;color:#fff;font-weight:700;border-radius:4px;margin-bottom:6px;">${items[0] || 'Strategic Vision'}</div><div style="display:flex;gap:6px;">${items
        .slice(1, 5)
        .map((t, i) => `<div style="flex:1;padding:12px 6px;background:${['#2563eb', '#0284c7', '#059669', '#d97706'][i % 4]};color:#fff;border-radius:4px;font-weight:600;">${t}</div>`)
        .join('')}</div></div>`,
  },
];

interface InsertSmartArtModalProps {
  open: boolean;
  onClose: () => void;
  onInsertHtml: (html: string) => void;
}

export const InsertSmartArtModal: React.FC<InsertSmartArtModalProps> = ({ open, onClose, onInsertHtml }) => {
  const [selectedCat, setSelectedCat] = useState<SmartArtCategoryId>('All');
  const [selectedTplId, setSelectedTplId] = useState<string>('basic-block-list');
  const [itemsInput, setItemsInput] = useState('Literature Review, Methodology, Empirical Model, Validation, Policy Brief');

  const visibleTemplates =
    selectedCat === 'All'
      ? SMARTART_TEMPLATES
      : SMARTART_TEMPLATES.filter((t) => t.category === selectedCat);

  const groupedSections = useMemo(() => {
    if (selectedCat !== 'All') {
      const catLabel = SMARTART_CATEGORIES.find((c) => c.id === selectedCat)?.label || selectedCat;
      return [{ label: catLabel, list: visibleTemplates }];
    }
    return SMARTART_CATEGORIES.filter((c) => c.id !== 'All')
      .map((c) => ({
        label: c.label,
        list: visibleTemplates.filter((t) => t.category === c.id),
      }))
      .filter((g) => g.list.length > 0);
  }, [selectedCat, visibleTemplates]);

  const activeTemplate =
    visibleTemplates.find((t) => t.id === selectedTplId) || visibleTemplates[0] || SMARTART_TEMPLATES[0];

  const items = itemsInput
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
  const effectiveItems = items.length ? items : ['Block 1', 'Block 2', 'Block 3', 'Block 4', 'Block 5'];
  const previewMarkup = activeTemplate.renderPreview(effectiveItems);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
      <div className="w-full max-w-4xl rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-950">
          <span className="font-semibold text-sm text-slate-800 dark:text-slate-100">Choose a SmartArt Graphic</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-[160px_1fr_290px] h-[490px]">
          {/* Left Category List */}
          <div className="border-e border-slate-200 dark:border-slate-800 overflow-y-auto py-1.5 bg-slate-50/50 dark:bg-slate-950/40">
            {SMARTART_CATEGORIES.map((cat) => {
              const Icon = cat.icon;
              const active = selectedCat === cat.id;
              return (
                <button
                  key={cat.id}
                  type="button"
                  onClick={() => {
                    setSelectedCat(cat.id);
                    const first =
                      cat.id === 'All'
                        ? SMARTART_TEMPLATES[0]
                        : SMARTART_TEMPLATES.find((t) => t.category === cat.id);
                    if (first) setSelectedTplId(first.id);
                  }}
                  className={`w-full text-start px-3 py-1.5 flex items-center gap-2 ${
                    active
                      ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-800 dark:text-blue-200 font-semibold'
                      : 'hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-300'
                  }`}
                >
                  <Icon className="w-3.5 h-3.5 shrink-0" />
                  <span className="truncate">{cat.label}</span>
                </button>
              );
            })}
          </div>

          {/* Center Gallery Grid (grouped with Word-style category headers + SVG thumbnails) */}
          <div className="p-2.5 overflow-y-auto border-e border-slate-200 dark:border-slate-800 space-y-3">
            {groupedSections.map((sec) => (
              <div key={sec.label} className="space-y-2">
                <div className="px-2 py-1 rounded bg-slate-100 dark:bg-slate-800 text-[11px] font-semibold text-slate-600 dark:text-slate-300">
                  {sec.label}
                </div>
                <div className="grid grid-cols-3 gap-2">
                  {sec.list.map((tpl) => {
                    const active = activeTemplate.id === tpl.id;
                    return (
                      <button
                        key={tpl.id}
                        type="button"
                        title={tpl.name}
                        onClick={() => setSelectedTplId(tpl.id)}
                        className={`p-2 rounded border text-center flex flex-col items-center justify-center gap-1 transition-all ${
                          active
                            ? 'border-blue-500 bg-blue-50/70 dark:bg-blue-950/40 ring-1 ring-blue-500'
                            : 'border-transparent hover:border-blue-300 bg-white dark:bg-slate-900'
                        }`}
                      >
                        <div
                          className="w-14 h-11 flex items-center justify-center"
                          dangerouslySetInnerHTML={{ __html: getSmartArtThumbSvg(tpl.id) }}
                        />
                        <span className="text-[10px] font-medium leading-tight text-slate-700 dark:text-slate-300 line-clamp-1">
                          {tpl.name}
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>
            ))}
          </div>

          {/* Right Preview + Description */}
          <div className="p-3 flex flex-col justify-between overflow-y-auto bg-slate-50/40 dark:bg-slate-950/20 space-y-3">
            <div className="space-y-2.5">
              <div
                className="p-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 min-h-[160px] overflow-hidden"
                dangerouslySetInnerHTML={{ __html: previewMarkup }}
              />
              <div>
                <div className="font-bold text-sm text-slate-800 dark:text-slate-100">{activeTemplate.name}</div>
                <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-1 leading-relaxed">
                  {activeTemplate.description}
                </p>
              </div>
              <div className="space-y-1">
                <label className="text-[10.5px] font-semibold text-slate-500">Graphic Labels (comma-separated):</label>
                <textarea
                  rows={2}
                  value={itemsInput}
                  onChange={(e) => setItemsInput(e.target.value)}
                  className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px]"
                />
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
              <button
                type="button"
                onClick={() => {
                  onInsertHtml(`${previewMarkup}<p></p>`);
                  onClose();
                }}
                className="px-5 py-1.5 rounded bg-blue-600 text-white font-medium hover:bg-blue-700"
              >
                OK
              </button>
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-1.5 rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Cancel
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
