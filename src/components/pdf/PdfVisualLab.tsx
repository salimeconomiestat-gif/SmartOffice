import React, { useMemo, useRef, useState } from 'react';
import {
  BarChart3,
  GitBranch,
  Network,
  Palette,
  Download,
  PlusCircle,
  Loader2,
  Upload,
} from 'lucide-react';
import { svgDataUrlToPngDataUrl, triggerBlobDownload } from '../../engines/pdfEngine';

export interface VisualLabSeed {
  kind: 'chart' | 'diagram' | 'mindmap';
  data: unknown;
}

interface PdfVisualLabProps {
  seed?: VisualLabSeed | null;
  activePage: number;
  onEmbedDataUrlIntoPdf: (dataUrl: string, label: string, widthRatio?: number) => Promise<void>;
}

type LabMode = 'charts' | 'diagrams' | 'mindmap' | 'graphics';
type ChartKind = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'donut' | 'scatter' | 'radar' | 'waterfall' | 'funnel' | 'heatmap';
type DiagramKind = 'flowchart' | 'process' | 'orgchart' | 'timeline' | 'venn' | 'fishbone' | 'network';

const PALETTE = ['#2563EB', '#0EA5E9', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899', '#14B8A6'];

export const PdfVisualLab: React.FC<PdfVisualLabProps> = ({ seed, activePage, onEmbedDataUrlIntoPdf }) => {
  const [mode, setMode] = useState<LabMode>(seed?.kind === 'diagram' ? 'diagrams' : seed?.kind === 'mindmap' ? 'mindmap' : 'charts');
  const [embedding, setEmbedding] = useState(false);

  // Chart State
  const [chartType, setChartType] = useState<ChartKind>('column');
  const [chartTitle, setChartTitle] = useState('Quarterly Performance');
  const [chartDataCsv, setChartDataCsv] = useState('Q1, 42\nQ2, 58\nQ3, 74\nQ4, 91');

  // Diagram State
  const [diagramType, setDiagramType] = useState<DiagramKind>('process');
  const [diagramTitle, setDiagramTitle] = useState('Document Automation Workflow');
  const [diagramStepsText, setDiagramStepsText] = useState('Import PDF\nRun OCR\nAI Extract\nQC Review\nExport');

  // Mind Map State
  const [mmLayout, setMmLayout] = useState<'radial' | 'tree'>('radial');
  const [mmRoot, setMmRoot] = useState('Smart PDF AI');
  const [mmBranchesText, setMmBranchesText] = useState(
    'Analysis: Reader, OCR, Research\nCreation: AI Builder, Templates\nVisuals: Charts, Diagrams, Mind Maps\nSecurity: Redaction, Forms, QC'
  );

  // Graphics / Cover State
  const [coverStyle, setCoverStyle] = useState<'aurora' | 'geometric' | 'grid' | 'waves' | 'frame' | 'divider'>('aurora');
  const [coverTitle, setCoverTitle] = useState('Executive Report 2026');
  const [coverSubtitle, setCoverSubtitle] = useState('Prepared with Smart PDF AI Studio');
  const [coverAccent, setCoverAccent] = useState('#2563EB');

  const imgInputRef = useRef<HTMLInputElement>(null);

  // Apply seed from AI Agents when provided
  React.useEffect(() => {
    if (!seed) return;
    if (seed.kind === 'chart' && seed.data && typeof seed.data === 'object') {
      const d = seed.data as {
        title?: string;
        chartType?: string;
        labels?: string[];
        series?: Array<{ values?: number[] }>;
        values?: number[];
      };
      setMode('charts');
      if (d.title) setChartTitle(d.title);
      if (d.chartType && ['column', 'bar', 'line', 'area', 'pie', 'donut', 'scatter', 'radar', 'waterfall', 'funnel', 'heatmap'].includes(d.chartType)) {
        setChartType(d.chartType as ChartKind);
      }
      const vals = d.series?.[0]?.values || d.values || [];
      if (d.labels?.length && vals.length) {
        setChartDataCsv(d.labels.map((l, i) => `${l}, ${vals[i] ?? 0}`).join('\n'));
      }
    } else if (seed.kind === 'diagram' && seed.data && typeof seed.data === 'object') {
      const d = seed.data as { title?: string; diagramType?: string; nodes?: Array<{ label?: string }> };
      setMode('diagrams');
      if (d.title) setDiagramTitle(d.title);
      if (d.diagramType && ['flowchart', 'process', 'orgchart', 'timeline', 'venn', 'fishbone', 'network'].includes(d.diagramType)) {
        setDiagramType(d.diagramType as DiagramKind);
      }
      if (d.nodes?.length) {
        setDiagramStepsText(d.nodes.map((n) => n.label || 'Step').join('\n'));
      }
    } else if (seed.kind === 'mindmap' && seed.data && typeof seed.data === 'object') {
      const d = seed.data as { root?: { label?: string; children?: Array<{ label?: string; children?: Array<{ label?: string }> }> } };
      setMode('mindmap');
      if (d.root?.label) setMmRoot(d.root.label);
      if (d.root?.children?.length) {
        setMmBranchesText(
          d.root.children
            .map((b) => `${b.label || 'Branch'}: ${(b.children || []).map((c) => c.label || '').filter(Boolean).join(', ')}`)
            .join('\n')
        );
      }
    }
  }, [seed]);

  const parsedChart = useMemo(() => {
    return chartDataCsv
      .split(/\r?\n/)
      .map((line) => line.split(/[,\t;]/).map((s) => s.trim()))
      .filter((parts) => parts.length >= 2 && parts[0])
      .map((parts) => ({ label: parts[0], value: Number(parts[1]) || 0 }));
  }, [chartDataCsv]);

  const parsedSteps = useMemo(
    () => diagramStepsText.split(/\r?\n/).map((s) => s.trim()).filter(Boolean).slice(0, 8),
    [diagramStepsText]
  );

  const parsedBranches = useMemo(() => {
    return mmBranchesText
      .split(/\r?\n/)
      .map((line) => {
        const [lbl, rest] = line.split(':');
        return {
          label: (lbl || '').trim(),
          children: (rest || '').split(',').map((c) => c.trim()).filter(Boolean).slice(0, 4),
        };
      })
      .filter((b) => b.label)
      .slice(0, 8);
  }, [mmBranchesText]);

  const activeSvgMarkup = useMemo(() => {
    if (mode === 'charts') return buildChartSvg(chartType, chartTitle, parsedChart);
    if (mode === 'diagrams') return buildDiagramSvg(diagramType, diagramTitle, parsedSteps);
    if (mode === 'mindmap') return buildMindMapSvg(mmLayout, mmRoot, parsedBranches);
    return buildGraphicSvg(coverStyle, coverTitle, coverSubtitle, coverAccent);
  }, [mode, chartType, chartTitle, parsedChart, diagramType, diagramTitle, parsedSteps, mmLayout, mmRoot, parsedBranches, coverStyle, coverTitle, coverSubtitle, coverAccent]);

  const handleDownloadSvg = () => {
    triggerBlobDownload(new Blob([activeSvgMarkup], { type: 'image/svg+xml;charset=utf-8' }), `smartpdf-${mode}.svg`);
  };

  const handleDownloadPng = async () => {
    const png = await svgDataUrlToPngDataUrl(activeSvgMarkup, 1400);
    const bin = atob(png.split(',')[1]);
    const arr = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    triggerBlobDownload(new Blob([arr], { type: 'image/png' }), `smartpdf-${mode}.png`);
  };

  const handleEmbed = async () => {
    setEmbedding(true);
    try {
      const png = await svgDataUrlToPngDataUrl(activeSvgMarkup, 1300);
      await onEmbedDataUrlIntoPdf(png, `${mode}:${mode === 'charts' ? chartTitle : mode === 'diagrams' ? diagramTitle : mode === 'mindmap' ? mmRoot : coverTitle}`, mode === 'graphics' && coverStyle !== 'divider' ? 0.85 : 0.78);
    } finally {
      setEmbedding(false);
    }
  };

  const handleLocalImageInsert = (file: File | null) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async () => {
      setEmbedding(true);
      try {
        await onEmbedDataUrlIntoPdf(String(reader.result), `Image: ${file.name}`, 0.55);
      } finally {
        setEmbedding(false);
      }
    };
    reader.readAsDataURL(file);
  };

  return (
    <div className="flex flex-col lg:flex-row h-full bg-[#090F1D] text-slate-100 overflow-hidden">
      {/* Left Controls */}
      <aside className="w-full lg:w-[340px] shrink-0 border-b lg:border-b-0 lg:border-r border-slate-800 bg-[#0B1222] p-3.5 overflow-y-auto space-y-4">
        <div className="grid grid-cols-2 gap-1.5">
          {([
            ['charts', 'Charts', BarChart3],
            ['diagrams', 'Diagrams', GitBranch],
            ['mindmap', 'Mind Maps', Network],
            ['graphics', 'Covers & SVG', Palette],
          ] as const).map(([id, label, Icon]) => (
            <button
              key={id}
              onClick={() => setMode(id)}
              className={`px-2.5 py-2 rounded-xl border text-xs font-semibold flex items-center justify-center gap-1.5 transition ${
                mode === id
                  ? 'bg-blue-600 text-white border-blue-500'
                  : 'bg-slate-900 border-slate-800 text-slate-300 hover:border-slate-600'
              }`}
            >
              <Icon className="w-3.5 h-3.5" /> {label}
            </button>
          ))}
        </div>

        {mode === 'charts' && (
          <div className="space-y-3 text-xs">
            <label className="block">
              <span className="text-slate-400">Chart Type (11 real SVG types)</span>
              <select
                value={chartType}
                onChange={(e) => setChartType(e.target.value as ChartKind)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              >
                {(['column', 'bar', 'line', 'area', 'pie', 'donut', 'scatter', 'radar', 'waterfall', 'funnel', 'heatmap'] as ChartKind[]).map((t) => (
                  <option key={t} value={t}>{t.toUpperCase()}</option>
                ))}
              </select>
            </label>
            <label className="block">
              <span className="text-slate-400">Title</span>
              <input
                value={chartTitle}
                onChange={(e) => setChartTitle(e.target.value)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              />
            </label>
            <label className="block">
              <span className="text-slate-400">Data (Label, Value per line)</span>
              <textarea
                rows={7}
                value={chartDataCsv}
                onChange={(e) => setChartDataCsv(e.target.value)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg p-2.5 font-mono text-[11px]"
              />
            </label>
          </div>
        )}

        {mode === 'diagrams' && (
          <div className="space-y-3 text-xs">
            <label className="block">
              <span className="text-slate-400">Diagram Layout</span>
              <select
                value={diagramType}
                onChange={(e) => setDiagramType(e.target.value as DiagramKind)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              >
                {(['flowchart', 'process', 'orgchart', 'timeline', 'venn', 'fishbone', 'network'] as DiagramKind[]).map((t) => (
                  <option key={t} value={t}>{t.toUpperCase()}</option>
                ))}
              </select>
            </label>
            <label className="block">
              <span className="text-slate-400">Title</span>
              <input
                value={diagramTitle}
                onChange={(e) => setDiagramTitle(e.target.value)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              />
            </label>
            <label className="block">
              <span className="text-slate-400">Nodes / Steps (one per line)</span>
              <textarea
                rows={7}
                value={diagramStepsText}
                onChange={(e) => setDiagramStepsText(e.target.value)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg p-2.5 text-[11px]"
              />
            </label>
          </div>
        )}

        {mode === 'mindmap' && (
          <div className="space-y-3 text-xs">
            <div className="grid grid-cols-2 gap-1.5">
              {(['radial', 'tree'] as const).map((l) => (
                <button
                  key={l}
                  onClick={() => setMmLayout(l)}
                  className={`py-1.5 rounded-lg border text-xs ${mmLayout === l ? 'bg-blue-600/25 border-blue-500 text-blue-200' : 'bg-slate-950 border-slate-700 text-slate-400'}`}
                >
                  {l === 'radial' ? 'Radial Map' : 'Tree Hierarchy'}
                </button>
              ))}
            </div>
            <label className="block">
              <span className="text-slate-400">Central Topic</span>
              <input
                value={mmRoot}
                onChange={(e) => setMmRoot(e.target.value)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              />
            </label>
            <label className="block">
              <span className="text-slate-400">Branches (Branch: Sub1, Sub2)</span>
              <textarea
                rows={7}
                value={mmBranchesText}
                onChange={(e) => setMmBranchesText(e.target.value)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg p-2.5 text-[11px]"
              />
            </label>
          </div>
        )}

        {mode === 'graphics' && (
          <div className="space-y-3 text-xs">
            <label className="block">
              <span className="text-slate-400">Graphic / Cover Style</span>
              <select
                value={coverStyle}
                onChange={(e) => setCoverStyle(e.target.value as typeof coverStyle)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              >
                <option value="aurora">Aurora Cover Banner</option>
                <option value="geometric">Geometric Corporate Cover</option>
                <option value="grid">Blueprint Tech Grid</option>
                <option value="waves">Abstract Gradient Waves</option>
                <option value="frame">Decorative Page Frame</option>
                <option value="divider">Section Divider Ribbon</option>
              </select>
            </label>
            <label className="block">
              <span className="text-slate-400">Headline</span>
              <input value={coverTitle} onChange={(e) => setCoverTitle(e.target.value)} className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5" />
            </label>
            <label className="block">
              <span className="text-slate-400">Subtitle</span>
              <input value={coverSubtitle} onChange={(e) => setCoverSubtitle(e.target.value)} className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5" />
            </label>
            <label className="block">
              <span className="text-slate-400">Accent Color</span>
              <div className="flex items-center gap-2 mt-1">
                <input type="color" value={coverAccent} onChange={(e) => setCoverAccent(e.target.value)} className="w-9 h-7 rounded bg-transparent border border-slate-700" />
                <span className="text-[11px] font-mono text-slate-300">{coverAccent}</span>
              </div>
            </label>
            <div className="pt-2 border-t border-slate-800">
              <input ref={imgInputRef} type="file" accept="image/*" className="hidden" onChange={(e) => handleLocalImageInsert(e.target.files?.[0] || null)} />
              <button
                onClick={() => imgInputRef.current?.click()}
                className="w-full py-2 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs flex items-center justify-center gap-1.5"
              >
                <Upload className="w-3.5 h-3.5" /> Upload Image (PNG/JPG/WEBP/SVG)
              </button>
              <p className="text-[10px] text-slate-500 mt-1.5">
                Procedural SVG graphics are 100% free & instant. Raster AI image models require a paid billing key.
              </p>
            </div>
          </div>
        )}
      </aside>

      {/* Live Preview & Embed */}
      <main className="flex-1 flex flex-col p-4 gap-3 overflow-hidden">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="text-xs text-slate-300">
            Live editable vector preview — embed directly onto <strong className="text-white">Page {activePage}</strong>
          </div>
          <div className="flex items-center gap-2">
            <button onClick={handleDownloadSvg} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-xs flex items-center gap-1.5">
              <Download className="w-3.5 h-3.5" /> SVG
            </button>
            <button onClick={handleDownloadPng} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-xs flex items-center gap-1.5">
              <Download className="w-3.5 h-3.5" /> PNG
            </button>
            <button
              onClick={handleEmbed}
              disabled={embedding}
              className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-50 text-xs font-semibold text-white flex items-center gap-1.5"
            >
              {embedding ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <PlusCircle className="w-3.5 h-3.5" />}
              Embed on PDF Page {activePage}
            </button>
          </div>
        </div>

        <div className="flex-1 bg-slate-950/90 border border-slate-800 rounded-2xl flex items-center justify-center p-4 overflow-auto">
          <img
            alt="Visual Lab Preview"
            src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(activeSvgMarkup)}`}
            className="max-w-full max-h-full rounded-xl shadow-2xl bg-white"
          />
        </div>
      </main>
    </div>
  );
};

function esc(s: string): string {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function buildChartSvg(type: ChartKind, title: string, data: Array<{ label: string; value: number }>): string {
  const W = 760;
  const H = 420;
  const items = data.length ? data : [{ label: 'Sample', value: 10 }];
  const max = Math.max(1, ...items.map((d) => Math.abs(d.value)));
  const total = Math.max(1, items.reduce((a, b) => a + Math.max(0, b.value), 0));
  const pl = 68, pr = 36, pt = 64, pb = 62;
  const cw = W - pl - pr, ch = H - pt - pb;

  let body = '';
  if (type === 'pie' || type === 'donut') {
    const cx = W * 0.4, cy = H * 0.54, r = 128;
    let start = -Math.PI / 2;
    items.forEach((d, i) => {
      const slice = (Math.max(0, d.value) / total) * Math.PI * 2;
      const end = start + slice;
      const x1 = cx + r * Math.cos(start), y1 = cy + r * Math.sin(start);
      const x2 = cx + r * Math.cos(end), y2 = cy + r * Math.sin(end);
      const large = slice > Math.PI ? 1 : 0;
      body += `<path d="M${cx},${cy} L${x1},${y1} A${r},${r} 0 ${large},1 ${x2},${y2} Z" fill="${PALETTE[i % PALETTE.length]}" stroke="#fff" stroke-width="2"/>`;
      body += `<rect x="520" y="${88 + i * 26}" width="12" height="12" rx="3" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="538" y="${98 + i * 26}" font-size="13" fill="#1E293B">${esc(d.label)}: ${d.value} (${Math.round((d.value / total) * 100)}%)</text>`;
      start = end;
    });
    if (type === 'donut') {
      body += `<circle cx="${cx}" cy="${cy}" r="62" fill="#fff"/>`;
      body += `<text x="${cx}" y="${cy + 6}" text-anchor="middle" font-size="22" font-weight="bold" fill="#0F172A">${total}</text>`;
    }
  } else if (type === 'bar') {
    const rh = ch / items.length;
    items.forEach((d, i) => {
      const bw = (Math.max(0, d.value) / max) * (cw - 60);
      const y = pt + i * rh + rh * 0.18;
      body += `<text x="${pl - 8}" y="${y + rh * 0.38}" text-anchor="end" font-size="12" fill="#334155">${esc(d.label.slice(0, 12))}</text>`;
      body += `<rect x="${pl}" y="${y}" width="${bw}" height="${rh * 0.62}" rx="6" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="${pl + bw + 8}" y="${y + rh * 0.4}" font-size="12" font-weight="bold" fill="#0F172A">${d.value}</text>`;
    });
  } else if (type === 'line' || type === 'area') {
    const pts = items.map((d, i) => {
      const x = pl + (items.length === 1 ? cw / 2 : (i / (items.length - 1)) * cw);
      const y = pt + ch - (Math.max(0, d.value) / max) * ch;
      return { x, y, d };
    });
    const path = pts.map((p, i) => `${i === 0 ? 'M' : 'L'}${p.x},${p.y}`).join(' ');
    if (type === 'area') {
      body += `<path d="${path} L${pts[pts.length - 1].x},${pt + ch} L${pts[0].x},${pt + ch} Z" fill="#2563EB" opacity="0.18"/>`;
    }
    body += `<path d="${path}" fill="none" stroke="#2563EB" stroke-width="3.5" stroke-linejoin="round"/>`;
    pts.forEach((p) => {
      body += `<circle cx="${p.x}" cy="${p.y}" r="5.5" fill="#fff" stroke="#2563EB" stroke-width="3"/>`;
      body += `<text x="${p.x}" y="${p.y - 12}" text-anchor="middle" font-size="12" font-weight="bold" fill="#0F172A">${p.d.value}</text>`;
      body += `<text x="${p.x}" y="${pt + ch + 22}" text-anchor="middle" font-size="12" fill="#475569">${esc(p.d.label.slice(0, 10))}</text>`;
    });
  } else if (type === 'radar') {
    const cx = W / 2, cy = H / 2 + 12, r = 135;
    for (let ring = 1; ring <= 4; ring++) {
      const pts = items.map((_, i) => {
        const a = (Math.PI * 2 * i) / items.length - Math.PI / 2;
        return `${cx + Math.cos(a) * ((r * ring) / 4)},${cy + Math.sin(a) * ((r * ring) / 4)}`;
      }).join(' ');
      body += `<polygon points="${pts}" fill="none" stroke="#CBD5E1" stroke-width="1"/>`;
    }
    const poly = items.map((d, i) => {
      const a = (Math.PI * 2 * i) / items.length - Math.PI / 2;
      const dist = (Math.max(0, d.value) / max) * r;
      const lx = cx + Math.cos(a) * (r + 22), ly = cy + Math.sin(a) * (r + 22);
      body += `<text x="${lx}" y="${ly + 4}" text-anchor="middle" font-size="12" fill="#334155">${esc(d.label.slice(0, 12))}</text>`;
      return `${cx + Math.cos(a) * dist},${cy + Math.sin(a) * dist}`;
    }).join(' ');
    body += `<polygon points="${poly}" fill="#2563EB" fill-opacity="0.28" stroke="#2563EB" stroke-width="2.5"/>`;
  } else if (type === 'funnel') {
    const sorted = [...items].sort((a, b) => b.value - a.value);
    const fh = ch / sorted.length;
    sorted.forEach((d, i) => {
      const ratio = Math.max(0.18, d.value / max);
      const w = cw * 0.78 * ratio;
      const x = (W - w) / 2;
      const y = pt + i * fh;
      body += `<rect x="${x}" y="${y + 4}" width="${w}" height="${fh - 8}" rx="8" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="${W / 2}" y="${y + fh / 2 + 5}" text-anchor="middle" font-size="13" font-weight="bold" fill="#fff">${esc(d.label)} (${d.value})</text>`;
    });
  } else if (type === 'scatter') {
    items.forEach((d, i) => {
      const x = pl + ((i + 0.5) / items.length) * cw;
      const y = pt + ch - (Math.max(0, d.value) / max) * ch;
      body += `<circle cx="${x}" cy="${y}" r="11" fill="${PALETTE[i % PALETTE.length]}" opacity="0.88"/>`;
      body += `<text x="${x}" y="${y - 16}" text-anchor="middle" font-size="12" font-weight="bold" fill="#0F172A">${d.value}</text>`;
      body += `<text x="${x}" y="${pt + ch + 22}" text-anchor="middle" font-size="12" fill="#475569">${esc(d.label.slice(0, 10))}</text>`;
    });
  } else if (type === 'heatmap') {
    const cols = Math.min(4, items.length);
    const rows = Math.ceil(items.length / cols);
    const cellW = cw / cols, cellH = ch / Math.max(1, rows);
    items.forEach((d, i) => {
      const r = Math.floor(i / cols), c = i % cols;
      const intensity = Math.max(0.15, d.value / max);
      body += `<rect x="${pl + c * cellW + 4}" y="${pt + r * cellH + 4}" width="${cellW - 8}" height="${cellH - 8}" rx="8" fill="#2563EB" opacity="${intensity.toFixed(2)}"/>`;
      body += `<text x="${pl + c * cellW + cellW / 2}" y="${pt + r * cellH + cellH / 2 - 4}" text-anchor="middle" font-size="13" font-weight="bold" fill="${intensity > 0.55 ? '#fff' : '#0F172A'}">${esc(d.label)}</text>`;
      body += `<text x="${pl + c * cellW + cellW / 2}" y="${pt + r * cellH + cellH / 2 + 16}" text-anchor="middle" font-size="12" fill="${intensity > 0.55 ? '#E2E8F0' : '#334155'}">${d.value}</text>`;
    });
  } else {
    // column & waterfall
    const slot = cw / items.length;
    let running = 0;
    const wMax = type === 'waterfall' ? Math.max(1, items.reduce((a, b) => a + Math.abs(b.value), 0)) : max;
    items.forEach((d, i) => {
      const bh = (Math.abs(d.value) / wMax) * ch;
      const x = pl + i * slot + slot * 0.18;
      const bw = slot * 0.64;
      const base = type === 'waterfall' ? pt + ch - (running / wMax) * ch : pt + ch;
      const y = type === 'waterfall' ? base - bh : pt + ch - bh;
      if (type === 'waterfall') running += d.value;
      body += `<rect x="${x}" y="${y}" width="${bw}" height="${Math.max(4, bh)}" rx="6" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="${x + bw / 2}" y="${y - 8}" text-anchor="middle" font-size="12" font-weight="bold" fill="#0F172A">${d.value}</text>`;
      body += `<text x="${x + bw / 2}" y="${pt + ch + 22}" text-anchor="middle" font-size="12" fill="#475569">${esc(d.label.slice(0, 10))}</text>`;
    });
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
    <rect width="${W}" height="${H}" rx="16" fill="#FFFFFF"/>
    <text x="${W / 2}" y="38" text-anchor="middle" font-family="system-ui, Cairo, sans-serif" font-size="20" font-weight="bold" fill="#0F172A">${esc(title)}</text>
    ${body}
  </svg>`;
}

function buildDiagramSvg(type: DiagramKind, title: string, steps: string[]): string {
  const W = 780, H = 380;
  const items = steps.length ? steps : ['Step 1', 'Step 2', 'Step 3'];
  let body = '';

  if (type === 'venn') {
    const venn = items.slice(0, 3);
    const coords = [
      { cx: 320, cy: 195 },
      { cx: 460, cy: 195 },
      { cx: 390, cy: 265 },
    ];
    venn.forEach((lbl, i) => {
      body += `<circle cx="${coords[i].cx}" cy="${coords[i].cy}" r="105" fill="${PALETTE[i]}" opacity="0.45"/>`;
      body += `<text x="${coords[i].cx + (i === 0 ? -36 : i === 1 ? 36 : 0)}" y="${coords[i].cy + (i === 2 ? 32 : -10)}" text-anchor="middle" font-size="14" font-weight="bold" fill="#0F172A">${esc(lbl.slice(0, 18))}</text>`;
    });
  } else if (type === 'timeline') {
    body += `<line x1="60" y1="200" x2="720" y2="200" stroke="#2563EB" stroke-width="4" stroke-linecap="round"/>`;
    const slot = 640 / Math.max(1, items.length - 1 || 1);
    items.forEach((lbl, i) => {
      const x = items.length === 1 ? 390 : 70 + i * slot;
      const top = i % 2 === 0;
      body += `<circle cx="${x}" cy="200" r="10" fill="${PALETTE[i % PALETTE.length]}" stroke="#fff" stroke-width="3"/>`;
      body += `<line x1="${x}" y1="${top ? 140 : 210}" x2="${x}" y2="${top ? 190 : 260}" stroke="#94A3B8" stroke-width="2"/>`;
      body += `<rect x="${x - 62}" y="${top ? 92 : 262}" width="124" height="44" rx="8" fill="#F8FAFC" stroke="${PALETTE[i % PALETTE.length]}" stroke-width="2"/>`;
      body += `<text x="${x}" y="${top ? 119 : 289}" text-anchor="middle" font-size="12" font-weight="bold" fill="#0F172A">${esc(lbl.slice(0, 16))}</text>`;
    });
  } else if (type === 'orgchart') {
    body += `<rect x="290" y="76" width="200" height="54" rx="12" fill="#0F172A"/>`;
    body += `<text x="390" y="109" text-anchor="middle" font-size="14" font-weight="bold" fill="#FFFFFF">${esc(items[0].slice(0, 22))}</text>`;
    const children = items.slice(1);
    if (children.length) {
      body += `<line x1="390" y1="130" x2="390" y2="178" stroke="#64748B" stroke-width="2.5"/>`;
      const slot = 660 / children.length;
      body += `<line x1="${60 + slot / 2}" y1="178" x2="${60 + slot * (children.length - 0.5)}" y2="178" stroke="#64748B" stroke-width="2.5"/>`;
      children.forEach((lbl, i) => {
        const cx = 60 + i * slot + slot / 2;
        body += `<line x1="${cx}" y1="178" x2="${cx}" y2="215" stroke="#64748B" stroke-width="2.5"/>`;
        body += `<rect x="${cx - Math.min(72, slot * 0.43)}" y="215" width="${Math.min(144, slot * 0.86)}" height="56" rx="10" fill="${PALETTE[i % PALETTE.length]}"/>`;
        body += `<text x="${cx}" y="248" text-anchor="middle" font-size="12" font-weight="bold" fill="#fff">${esc(lbl.slice(0, 16))}</text>`;
      });
    }
  } else if (type === 'fishbone') {
    body += `<line x1="70" y1="200" x2="650" y2="200" stroke="#0F172A" stroke-width="5"/>`;
    body += `<polygon points="650,175 730,200 650,225" fill="#2563EB"/>`;
    body += `<text x="680" y="205" text-anchor="middle" font-size="12" font-weight="bold" fill="#fff">Goal</text>`;
    items.forEach((lbl, i) => {
      const x = 130 + i * (480 / Math.max(1, items.length));
      const up = i % 2 === 0;
      body += `<line x1="${x - 36}" y1="${up ? 105 : 295}" x2="${x + 12}" y2="200" stroke="${PALETTE[i % PALETTE.length]}" stroke-width="3"/>`;
      body += `<text x="${x - 38}" y="${up ? 94 : 316}" text-anchor="middle" font-size="12" font-weight="bold" fill="#0F172A">${esc(lbl.slice(0, 16))}</text>`;
    });
  } else if (type === 'network') {
    const cx = W / 2, cy = H / 2 + 12, rx = 240, ry = 110;
    const pts = items.map((lbl, i) => {
      const a = (Math.PI * 2 * i) / items.length - Math.PI / 2;
      return { x: cx + Math.cos(a) * rx, y: cy + Math.sin(a) * ry, lbl };
    });
    pts.forEach((p, i) => {
      const next = pts[(i + 1) % pts.length];
      body += `<line x1="${p.x}" y1="${p.y}" x2="${next.x}" y2="${next.y}" stroke="#94A3B8" stroke-width="2"/>`;
      body += `<line x1="${p.x}" y1="${p.y}" x2="${cx}" y2="${cy}" stroke="#CBD5E1" stroke-dasharray="5,5" stroke-width="1.5"/>`;
    });
    body += `<circle cx="${cx}" cy="${cy}" r="36" fill="#0F172A"/><text x="${cx}" y="${cy + 5}" text-anchor="middle" font-size="12" font-weight="bold" fill="#fff">Hub</text>`;
    pts.forEach((p, i) => {
      body += `<rect x="${p.x - 62}" y="${p.y - 22}" width="124" height="44" rx="12" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="${p.x}" y="${p.y + 5}" text-anchor="middle" font-size="12" font-weight="bold" fill="#fff">${esc(p.lbl.slice(0, 16))}</text>`;
    });
  } else {
    // flowchart / process
    const gap = 22;
    const totalW = W - 80;
    const bw = (totalW - gap * (items.length - 1)) / items.length;
    items.forEach((lbl, i) => {
      const x = 40 + i * (bw + gap);
      const y = 152;
      body += `<rect x="${x}" y="${y}" width="${bw}" height="96" rx="14" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="${x + bw / 2}" y="${y + 34}" text-anchor="middle" font-size="11" fill="rgba(255,255,255,0.8)">STEP ${i + 1}</text>`;
      body += `<text x="${x + bw / 2}" y="${y + 58}" text-anchor="middle" font-size="13" font-weight="bold" fill="#fff">${esc(lbl.slice(0, 15))}</text>`;
      if (i < items.length - 1) {
        const ax = x + bw + 3;
        body += `<line x1="${ax}" y1="${y + 48}" x2="${ax + gap - 10}" y2="${y + 48}" stroke="#334155" stroke-width="3"/>`;
        body += `<polygon points="${ax + gap - 11},${y + 41} ${ax + gap - 2},${y + 48} ${ax + gap - 11},${y + 55}" fill="#334155"/>`;
      }
    });
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
    <rect width="${W}" height="${H}" rx="16" fill="#FFFFFF"/>
    <text x="${W / 2}" y="42" text-anchor="middle" font-family="system-ui, Cairo, sans-serif" font-size="20" font-weight="bold" fill="#0F172A">${esc(title)}</text>
    ${body}
  </svg>`;
}

function buildMindMapSvg(layout: 'radial' | 'tree', root: string, branches: Array<{ label: string; children: string[] }>): string {
  const W = 820, H = 480;
  let body = '';

  if (layout === 'tree') {
    body += `<rect x="34" y="210" width="150" height="60" rx="14" fill="#0F172A"/>`;
    body += `<text x="109" y="245" text-anchor="middle" font-size="14" font-weight="bold" fill="#fff">${esc(root.slice(0, 18))}</text>`;
    const slot = (H - 60) / Math.max(1, branches.length);
    branches.forEach((b, i) => {
      const by = 30 + i * slot + slot / 2;
      body += `<path d="M184,240 C240,240 240,${by} 290,${by}" fill="none" stroke="${PALETTE[i % PALETTE.length]}" stroke-width="3"/>`;
      body += `<rect x="290" y="${by - 20}" width="156" height="40" rx="10" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="368" y="${by + 5}" text-anchor="middle" font-size="13" font-weight="bold" fill="#fff">${esc(b.label.slice(0, 18))}</text>`;
      if (b.children.length) {
        const cSlot = Math.min(28, (slot - 10) / b.children.length);
        b.children.forEach((c, ci) => {
          const cy = by + (ci - (b.children.length - 1) / 2) * cSlot;
          body += `<line x1="446" y1="${by}" x2="500" y2="${cy}" stroke="#94A3B8" stroke-width="1.5"/>`;
          body += `<rect x="500" y="${cy - 11}" width="260" height="22" rx="6" fill="#F1F5F9" stroke="#CBD5E1"/>`;
          body += `<text x="514" y="${cy + 4}" font-size="11.5" fill="#1E293B">${esc(c.slice(0, 32))}</text>`;
        });
      }
    });
  } else {
    const cx = W / 2, cy = H / 2;
    const rx = 220, ry = 135;
    branches.forEach((b, i) => {
      const a = (Math.PI * 2 * i) / Math.max(1, branches.length) - Math.PI / 2;
      const bx = cx + Math.cos(a) * rx, by = cy + Math.sin(a) * ry;
      body += `<line x1="${cx}" y1="${cy}" x2="${bx}" y2="${by}" stroke="${PALETTE[i % PALETTE.length]}" stroke-width="3.5"/>`;
      b.children.slice(0, 3).forEach((c, ci) => {
        const ca = a + (ci - 1) * 0.28;
        const sx = bx + Math.cos(ca) * 112, sy = by + Math.sin(ca) * 58;
        body += `<line x1="${bx}" y1="${by}" x2="${sx}" y2="${sy}" stroke="#94A3B8" stroke-width="1.5"/>`;
        body += `<rect x="${sx - 48}" y="${sy - 12}" width="96" height="24" rx="8" fill="#1E293B"/>`;
        body += `<text x="${sx}" y="${sy + 4}" text-anchor="middle" font-size="10.5" fill="#F8FAFC">${esc(c.slice(0, 14))}</text>`;
      });
      body += `<rect x="${bx - 70}" y="${by - 20}" width="140" height="40" rx="12" fill="${PALETTE[i % PALETTE.length]}"/>`;
      body += `<text x="${bx}" y="${by + 5}" text-anchor="middle" font-size="13" font-weight="bold" fill="#fff">${esc(b.label.slice(0, 18))}</text>`;
    });
    body += `<rect x="${cx - 88}" y="${cy - 30}" width="176" height="60" rx="18" fill="#0F172A" stroke="#60A5FA" stroke-width="3"/>`;
    body += `<text x="${cx}" y="${cy + 5}" text-anchor="middle" font-size="15" font-weight="bold" fill="#fff">${esc(root.slice(0, 20))}</text>`;
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
    <rect width="${W}" height="${H}" rx="18" fill="#0B1222"/>
    ${body}
  </svg>`;
}

function buildGraphicSvg(
  style: 'aurora' | 'geometric' | 'grid' | 'waves' | 'frame' | 'divider',
  title: string,
  subtitle: string,
  accent: string
): string {
  if (style === 'divider') {
    return `<svg xmlns="http://www.w3.org/2000/svg" width="760" height="84" viewBox="0 0 760 84">
      <line x1="20" y1="42" x2="220" y2="42" stroke="${accent}" stroke-width="3"/>
      <rect x="235" y="18" width="290" height="48" rx="24" fill="${accent}"/>
      <text x="380" y="48" text-anchor="middle" font-family="system-ui, Cairo, sans-serif" font-size="16" font-weight="bold" fill="#FFFFFF">${esc(title.slice(0, 28))}</text>
      <line x1="540" y1="42" x2="740" y2="42" stroke="${accent}" stroke-width="3"/>
    </svg>`;
  }
  const W = 720, H = 480;
  let bg = '';
  if (style === 'frame') {
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
      <rect width="${W}" height="${H}" fill="#FFFFFF"/>
      <rect x="20" y="20" width="${W - 40}" height="${H - 40}" rx="12" fill="none" stroke="${accent}" stroke-width="5"/>
      <rect x="34" y="34" width="${W - 68}" height="${H - 68}" rx="6" fill="none" stroke="${accent}" stroke-width="1.5" stroke-dasharray="8,6"/>
      <text x="${W / 2}" y="${H / 2 - 8}" text-anchor="middle" font-family="system-ui, Cairo, sans-serif" font-size="30" font-weight="bold" fill="#0F172A">${esc(title)}</text>
      <text x="${W / 2}" y="${H / 2 + 28}" text-anchor="middle" font-family="system-ui, Cairo, sans-serif" font-size="15" fill="#475569">${esc(subtitle)}</text>
    </svg>`;
  }
  if (style === 'waves') {
    bg = `<rect width="${W}" height="${H}" fill="#0F172A"/>
      <path d="M0,320 Q180,240 360,310 T720,280 L720,480 L0,480 Z" fill="${accent}" opacity="0.45"/>
      <path d="M0,370 Q200,310 420,380 T720,340 L720,480 L0,480 Z" fill="#38BDF8" opacity="0.35"/>`;
  } else if (style === 'grid') {
    let lines = '';
    for (let x = 0; x <= W; x += 36) lines += `<line x1="${x}" y1="0" x2="${x}" y2="${H}" stroke="${accent}" stroke-opacity="0.2"/>`;
    for (let y = 0; y <= H; y += 36) lines += `<line x1="0" y1="${y}" x2="${W}" y2="${y}" stroke="${accent}" stroke-opacity="0.2"/>`;
    bg = `<rect width="${W}" height="${H}" fill="#090F1D"/>${lines}`;
  } else if (style === 'geometric') {
    bg = `<rect width="${W}" height="${H}" fill="#0F172A"/>
      <polygon points="0,0 440,0 260,480 0,480" fill="${accent}" opacity="0.88"/>
      <circle cx="580" cy="140" r="120" fill="#38BDF8" opacity="0.18"/>`;
  } else {
    bg = `<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#0F172A"/><stop offset="60%" stop-color="#1E293B"/><stop offset="100%" stop-color="${accent}"/></linearGradient></defs>
      <rect width="${W}" height="${H}" fill="url(#g)"/>
      <circle cx="610" cy="90" r="160" fill="#FFFFFF" opacity="0.09"/>
      <circle cx="110" cy="420" r="190" fill="#FFFFFF" opacity="0.07"/>`;
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
    ${bg}
    <rect x="64" y="168" width="76" height="6" rx="3" fill="#FFFFFF"/>
    <text x="64" y="232" font-family="system-ui, Cairo, sans-serif" font-size="36" font-weight="bold" fill="#FFFFFF">${esc(title.slice(0, 32))}</text>
    <text x="64" y="274" font-family="system-ui, Cairo, sans-serif" font-size="17" fill="#E2E8F0">${esc(subtitle.slice(0, 56))}</text>
  </svg>`;
}
