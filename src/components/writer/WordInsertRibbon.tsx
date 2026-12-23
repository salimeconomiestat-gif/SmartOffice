import React, { useMemo, useState } from 'react';
import {
  FileText,
  FilePlus,
  SplitSquareVertical,
  Table as TableIcon,
  Image as ImageIcon,
  Shapes,
  Sparkles,
  Box,
  GitBranch,
  BarChart3,
  Camera,
  Film,
  Link2,
  Bookmark,
  Link,
  MessageSquarePlus,
  PanelTop,
  PanelBottom,
  Hash,
  Type,
  FileCode2,
  PenTool,
  CalendarClock,
  Layers,
  Sigma,
  Omega,
  PenLine,
  ChevronDown,
  AlignLeft,
} from 'lucide-react';
import type { DocxContent, DocumentSummary } from '../../types/office';
import { WordShapesGallery } from './WordShapesAndEquation';

interface WordInsertRibbonProps {
  content: DocxContent;
  xlsxDocs: DocumentSummary[];
  onChange: (next: DocxContent) => void;
  onExec: (command: string, value?: string) => void;
  onInsertHtml: (html: string) => void;
  onOpenCoverBlocks: () => void;
  onOpenSmartArtDialog: () => void;
  onOpenChartDialog: () => void;
  onOpenEquationBar: () => void;
  onOpenInkEquation: () => void;
  onTriggerImageUpload: () => void;
  onInsertExcelTable: (sheetDocId: string) => void;
  onOpenComments: () => void;
  onToggleMathMenu: () => void;
  onApplyDropCap: (mode: 'dropped' | 'margin' | 'none') => void;
  onScrollToBookmark: (id: string) => void;
  onStatusNote: (msg: string) => void;
}

type InsertMenuKey =
  | null
  | 'cover'
  | 'table'
  | 'pictures'
  | 'shapes'
  | 'icons'
  | 'models3d'
  | 'screenshot'
  | 'video'
  | 'link'
  | 'bookmark'
  | 'crossref'
  | 'header'
  | 'footer'
  | 'pagenum'
  | 'textbox'
  | 'quickparts'
  | 'wordart'
  | 'dropcap'
  | 'signatureline'
  | 'datetime'
  | 'object'
  | 'equation'
  | 'symbol'
  | 'esignature';

const QUICK_SYMBOLS = [
  '±', '≠', '≤', '≥', '≈', '×', '÷', '∞',
  '∑', '∫', '√', 'π', 'α', 'β', 'γ', 'θ',
  'λ', 'μ', 'σ', 'Δ', 'Ω', '©', '®', '™',
];

const QUICK_ICONS = [
  { label: 'Verified', glyph: '✓', bg: '#ecfdf5', fg: '#047857' },
  { label: 'Highlight', glyph: '★', bg: '#fffbeb', fg: '#b45309' },
  { label: 'Alert', glyph: '⚡', bg: '#fef2f2', fg: '#b91c1c' },
  { label: 'Research', glyph: '🔬', bg: '#eff6ff', fg: '#1d4ed8' },
  { label: 'Data', glyph: '📊', bg: '#eef2ff', fg: '#4338ca' },
  { label: 'Library', glyph: '📚', bg: '#f8fafc', fg: '#334155' },
  { label: 'Law/Policy', glyph: '⚖', bg: '#faf5ff', fg: '#7e22ce' },
  { label: 'Target', glyph: '🎯', bg: '#fff1f2', fg: '#be123c' },
  { label: 'Security', glyph: '🔒', bg: '#f0fdf4', fg: '#15803d' },
  { label: 'Global', glyph: '🌐', bg: '#ecfeff', fg: '#0e7490' },
  { label: 'Insight', glyph: '💡', bg: '#fefce8', fg: '#a16207' },
  { label: 'Bookmark', glyph: '📌', bg: '#fdf2f8', fg: '#be185d' },
];

export const WordInsertRibbon: React.FC<WordInsertRibbonProps> = ({
  content,
  xlsxDocs,
  onChange,
  onExec,
  onInsertHtml,
  onOpenCoverBlocks,
  onOpenSmartArtDialog,
  onOpenChartDialog,
  onOpenEquationBar,
  onOpenInkEquation,
  onTriggerImageUpload,
  onInsertExcelTable,
  onOpenComments,
  onToggleMathMenu,
  onApplyDropCap,
  onScrollToBookmark,
  onStatusNote,
}) => {
  const [openMenu, setOpenMenu] = useState<InsertMenuKey>(null);

  // Interactive inline form states
  const [tableHover, setTableHover] = useState<{ r: number; c: number }>({ r: 3, c: 3 });
  const [customRows, setCustomRows] = useState(4);
  const [customCols, setCustomCols] = useState(4);
  const [imageUrl, setImageUrl] = useState('');
  const [videoUrl, setVideoUrl] = useState('');
  const [videoTitle, setVideoTitle] = useState('');
  const [linkUrl, setLinkUrl] = useState('');
  const [linkLabel, setLinkLabel] = useState('');
  const [bookmarkName, setBookmarkName] = useState('');
  const [customEq, setCustomEq] = useState('Y = β₀ + β₁X₁ + β₂X₂ + ε');
  const [sigName, setSigName] = useState('Dr. Salim Researcher');
  const [sigRole, setSigRole] = useState('Principal Investigator');

  const toggleMenu = (key: InsertMenuKey) => setOpenMenu((prev) => (prev === key ? null : key));
  const closeMenus = () => setOpenMenu(null);

  // Scan document for cross-references & bookmarks
  const docOutlineTargets = useMemo(() => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
    const headings = Array.from(doc.querySelectorAll('h1, h2, h3, h4')).map((el, i) => ({
      kind: 'Heading',
      label: el.textContent?.trim() || `Heading ${i + 1}`,
      ref: `#section-${i + 1}`,
    }));
    const tables = Array.from(doc.querySelectorAll('table')).map((_, i) => ({
      kind: 'Table',
      label: `Table ${i + 1}`,
      ref: `#table-${i + 1}`,
    }));
    const figures = Array.from(doc.querySelectorAll('img')).map((img, i) => ({
      kind: 'Figure',
      label: `Figure ${i + 1}${img.getAttribute('alt') ? ` (${img.getAttribute('alt')})` : ''}`,
      ref: `#figure-${i + 1}`,
    }));
    const bookmarks = Array.from(doc.querySelectorAll('a[data-bookmark], a[name="bookmark"]')).map((a, i) => ({
      kind: 'Bookmark',
      id: a.getAttribute('id') || `bm-${i}`,
      label: a.getAttribute('data-bookmark') || a.textContent?.replace(/[🔖\[\]]/g, '').trim() || `Bookmark ${i + 1}`,
      ref: `#${a.getAttribute('id') || `bm-${i}`}`,
    }));
    return { headings, tables, figures, bookmarks };
  }, [content.html]);

  const insertTable = (rows: number, cols: number) => {
    const r = Math.max(1, Math.min(16, rows));
    const c = Math.max(1, Math.min(12, cols));
    const ths = Array.from({ length: c }, (_, i) => `<th>Header ${i + 1}</th>`).join('');
    const trs = Array.from(
      { length: Math.max(1, r - 1) },
      () => `<tr>${Array.from({ length: c }, () => '<td>Cell</td>').join('')}</tr>`
    ).join('');
    onInsertHtml(`<table><thead><tr>${ths}</tr></thead><tbody>${trs}</tbody></table><p><br/></p>`);
    closeMenus();
  };

  const handleCaptureScreenshot = async () => {
    closeMenus();
    if (!navigator.mediaDevices?.getDisplayMedia) {
      onStatusNote('Screen capture is unavailable in this browser frame — use Upload Screenshot instead.');
      onTriggerImageUpload();
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getDisplayMedia({ video: true });
      const video = document.createElement('video');
      video.srcObject = stream;
      await video.play();
      const canvas = document.createElement('canvas');
      canvas.width = video.videoWidth || 1280;
      canvas.height = video.videoHeight || 720;
      const ctx = canvas.getContext('2d');
      ctx?.drawImage(video, 0, 0, canvas.width, canvas.height);
      stream.getTracks().forEach((t) => t.stop());
      const dataUrl = canvas.toDataURL('image/png');
      onInsertHtml(`<img src="${dataUrl}" alt="Screen Capture" style="max-width:100%;height:auto;border:1px solid #cbd5e1;border-radius:6px;margin:12px 0;" /><p></p>`);
      onStatusNote('Inserted captured screenshot into document.');
    } catch {
      onStatusNote('Screen capture canceled or blocked by iframe permissions; opening image uploader instead.');
      onTriggerImageUpload();
    }
  };

  const insert3dModel = (model: 'cube' | 'layers' | 'pyramid' | 'atom') => {
    const svgs: Record<string, string> = {
      cube: `<div style="text-align:center;margin:12px 0;"><svg viewBox="0 0 180 150" width="180" height="150" style="display:inline-block;"><polygon points="90,15 155,48 90,82 25,48" fill="#60a5fa" stroke="#1e40af" stroke-width="1.5"/><polygon points="25,48 90,82 90,140 25,106" fill="#3b82f6" stroke="#1e40af" stroke-width="1.5"/><polygon points="155,48 90,82 90,140 155,106" fill="#1d4ed8" stroke="#1e3a8a" stroke-width="1.5"/><text x="90" y="148" font-size="11" text-anchor="middle" fill="#334155">3D Multidimensional Cube Model</text></svg></div><p></p>`,
      layers: `<div style="text-align:center;margin:12px 0;"><svg viewBox="0 0 220 140" width="220" height="140" style="display:inline-block;"><polygon points="110,12 195,38 110,64 25,38" fill="#a5f3fc" stroke="#0891b2" stroke-width="1.5"/><polygon points="110,42 195,68 110,94 25,68" fill="#60a5fa" stroke="#1d4ed8" stroke-width="1.5"/><polygon points="110,72 195,98 110,124 25,98" fill="#6366f1" stroke="#3730a3" stroke-width="1.5"/><text x="110" y="136" font-size="11" text-anchor="middle" fill="#334155">3D Layered Architecture Stack</text></svg></div><p></p>`,
      pyramid: `<div style="text-align:center;margin:12px 0;"><svg viewBox="0 0 180 145" width="180" height="145" style="display:inline-block;"><polygon points="90,15 30,115 95,125" fill="#fbbf24" stroke="#b45309" stroke-width="1.5"/><polygon points="90,15 150,115 95,125" fill="#d97706" stroke="#92400e" stroke-width="1.5"/><text x="90" y="140" font-size="11" text-anchor="middle" fill="#334155">3D Hierarchy Pyramid</text></svg></div><p></p>`,
      atom: `<div style="text-align:center;margin:12px 0;"><svg viewBox="0 0 180 145" width="180" height="145" style="display:inline-block;"><ellipse cx="90" cy="70" rx="60" ry="22" fill="none" stroke="#2563eb" stroke-width="2" transform="rotate(30 90 70)"/><ellipse cx="90" cy="70" rx="60" ry="22" fill="none" stroke="#059669" stroke-width="2" transform="rotate(-30 90 70)"/><ellipse cx="90" cy="70" rx="60" ry="22" fill="none" stroke="#7c3aed" stroke-width="2" transform="rotate(90 90 70)"/><circle cx="90" cy="70" r="10" fill="#1e3a8a"/><text x="90" y="140" font-size="11" text-anchor="middle" fill="#334155">3D System Orbit Model</text></svg></div><p></p>`,
    };
    onInsertHtml(svgs[model]);
    closeMenus();
  };

  return (
    <div className="w-full space-y-1">
      <div className="flex flex-wrap items-stretch gap-0.5 text-[11px]">
        {/* 1. PAGES GROUP */}
        <div className="flex flex-col justify-between pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="space-y-0.5">
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('cover')}
                className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                title="Insert Cover Page"
              >
                <span className="flex items-center gap-1">
                  <FileText className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                  <span>Cover Page</span>
                </span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'cover' && (
                <div className="absolute top-6 start-0 z-40 w-64 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button
                    type="button"
                    onClick={() => {
                      onInsertHtml(
                        `<div class="callout-box" style="padding:28px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;margin-bottom:20px;"><p style="letter-spacing:1.5px;color:#1e3a8a;font-size:11px;font-weight:700;">ORIGINAL SCIENTIFIC MANUSCRIPT</p><h1>Full Research Paper Title</h1><p><strong>First Author¹*, Second Author²</strong></p><p style="font-size:12px;color:#475569;">University / Research Lab · ORCID: 0000-0000-0000-0000</p></div><hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" /><p></p>`
                      );
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Peer-Reviewed Research Cover
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onInsertHtml(
                        `<div class="callout-box" style="padding:26px;border-top:6px solid #1e3a8a;background:#ffffff;border:1px solid #cbd5e1;margin-bottom:20px;"><p style="font-size:11px;color:#1e3a8a;font-weight:700;">EXECUTIVE REPORT &amp; TECHNICAL BRIEF</p><h1>Annual Strategic &amp; Quantitative Review</h1><p>Prepared by: ${content.author || 'Research Team'} · ${new Date().getFullYear()}</p></div><hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" /><p></p>`
                      );
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Executive Report Cover
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onOpenCoverBlocks();
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 border-t border-slate-100 dark:border-slate-800 text-blue-600 dark:text-blue-400 font-medium hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Open Full Cover &amp; Scholarly Gallery...
                  </button>
                </div>
              )}
            </div>

            <button
              type="button"
              onClick={() =>
                onInsertHtml(
                  '<hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:20px 0;" /><p><br/></p><hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:20px 0;" /><p></p>'
                )
              }
              className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              title="Insert Blank Page"
            >
              <FilePlus className="w-3 h-3 text-slate-600 dark:text-slate-300" />
              <span>Blank Page</span>
            </button>

            <button
              type="button"
              onClick={() =>
                onInsertHtml(
                  '<hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" /><p></p>'
                )
              }
              className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              title="Insert Page Break"
            >
              <SplitSquareVertical className="w-3 h-3 text-blue-600" />
              <span>Page Break</span>
            </button>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Pages</div>
        </div>

        {/* 2. TABLES GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <button
            type="button"
            onClick={() => toggleMenu('table')}
            className="flex-1 flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            title="Insert Table"
          >
            <TableIcon className="w-4 h-4 text-slate-700 dark:text-slate-200" />
            <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
              Table <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
            </span>
          </button>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Tables</div>

          {openMenu === 'table' && (
            <div className="absolute top-12 start-0 z-40 w-60 p-3 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2.5">
              <div className="text-[11px] font-semibold text-slate-700 dark:text-slate-200">
                Insert {tableHover.r} × {tableHover.c} Table
              </div>
              <div className="grid grid-cols-8 gap-1">
                {Array.from({ length: 64 }, (_, idx) => {
                  const r = Math.floor(idx / 8) + 1;
                  const c = (idx % 8) + 1;
                  const active = r <= tableHover.r && c <= tableHover.c;
                  return (
                    <button
                      key={idx}
                      type="button"
                      onMouseEnter={() => setTableHover({ r, c })}
                      onClick={() => insertTable(r, c)}
                      className={`w-4 h-4 rounded-xs border ${
                        active ? 'bg-blue-500 border-blue-600' : 'bg-slate-50 dark:bg-slate-800 border-slate-300 dark:border-slate-700'
                      }`}
                    />
                  );
                })}
              </div>
              <div className="pt-2 border-t border-slate-100 dark:border-slate-800 flex items-center gap-1.5">
                <input
                  type="number"
                  min={1}
                  max={16}
                  value={customRows}
                  onChange={(e) => setCustomRows(Number(e.target.value))}
                  className="w-12 h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  title="Rows"
                />
                <span>×</span>
                <input
                  type="number"
                  min={1}
                  max={12}
                  value={customCols}
                  onChange={(e) => setCustomCols(Number(e.target.value))}
                  className="w-12 h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  title="Columns"
                />
                <button
                  type="button"
                  onClick={() => insertTable(customRows, customCols)}
                  className="ms-auto px-2 py-1 rounded bg-blue-600 text-white text-[11px]"
                >
                  Insert
                </button>
              </div>
              {xlsxDocs.length > 0 && (
                <div className="pt-2 border-t border-slate-100 dark:border-slate-800 space-y-1">
                  <div className="text-[10.5px] font-semibold text-slate-400">From Workspace Excel</div>
                  {xlsxDocs.slice(0, 4).map((d) => (
                    <button
                      key={d.id}
                      type="button"
                      onClick={() => {
                        onInsertExcelTable(d.id);
                        closeMenus();
                      }}
                      className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 truncate text-emerald-700 dark:text-emerald-400"
                    >
                      + {d.title}
                    </button>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>

        {/* 3. ILLUSTRATIONS GROUP */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            {/* Pictures */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('pictures')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Insert Pictures"
              >
                <ImageIcon className="w-4 h-4 text-blue-600" />
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Pictures <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'pictures' && (
                <div className="absolute top-12 start-0 z-40 w-64 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <button
                    type="button"
                    onClick={() => {
                      onTriggerImageUpload();
                      closeMenus();
                    }}
                    className="w-full text-start px-2.5 py-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 font-medium"
                  >
                    This Device (Upload Image)...
                  </button>
                  <div className="pt-1.5 border-t border-slate-100 dark:border-slate-800 space-y-1.5">
                    <input
                      type="url"
                      value={imageUrl}
                      onChange={(e) => setImageUrl(e.target.value)}
                      placeholder="Image URL (https://...)"
                      className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                    />
                    <button
                      type="button"
                      onClick={() => {
                        if (!imageUrl.trim()) return;
                        onInsertHtml(
                          `<figure style="text-align:center;margin:12px 0;"><img src="${imageUrl.trim()}" alt="Inserted Figure" style="max-width:100%;height:auto;border-radius:4px;" /><figcaption style="font-size:12px;color:#475569;margin-top:4px;">Figure: [Add description]</figcaption></figure><p></p>`
                        );
                        setImageUrl('');
                        closeMenus();
                      }}
                      className="w-full py-1 rounded bg-blue-600 text-white font-medium"
                    >
                      Insert Image URL
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Shapes / Icons / 3D Models column */}
            <div className="space-y-0.5">
              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('shapes')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <Shapes className="w-3 h-3 text-blue-600" />
                    <span>Shapes</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'shapes' && (
                  <WordShapesGallery onInsertHtml={onInsertHtml} onClose={closeMenus} />
                )}
              </div>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('icons')}
                  className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <Sparkles className="w-3 h-3 text-sky-600" />
                  <span>Icons</span>
                </button>
                {openMenu === 'icons' && (
                  <div className="absolute top-6 start-0 z-40 w-60 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl grid grid-cols-3 gap-1">
                    {QUICK_ICONS.map((ic) => (
                      <button
                        key={ic.label}
                        type="button"
                        onClick={() => {
                          onInsertHtml(
                            `<span style="display:inline-flex;align-items:center;gap:4px;padding:1px 6px;border-radius:4px;background:${ic.bg};color:${ic.fg};font-weight:600;">${ic.glyph} ${ic.label}</span> `
                          );
                          closeMenus();
                        }}
                        className="px-1.5 py-1 rounded border border-slate-100 dark:border-slate-800 hover:border-blue-400 text-[11px] flex items-center gap-1"
                      >
                        <span>{ic.glyph}</span>
                        <span className="truncate">{ic.label}</span>
                      </button>
                    ))}
                  </div>
                )}
              </div>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('models3d')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <Box className="w-3 h-3 text-blue-600" />
                    <span>3D Models</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'models3d' && (
                  <div className="absolute top-6 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => insert3dModel('cube')} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">3D Data Cube</button>
                    <button type="button" onClick={() => insert3dModel('layers')} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">3D Layered Architecture</button>
                    <button type="button" onClick={() => insert3dModel('pyramid')} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">3D Pyramid Hierarchy</button>
                    <button type="button" onClick={() => insert3dModel('atom')} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">3D Orbit System Model</button>
                  </div>
                )}
              </div>
            </div>

            {/* SmartArt / Chart / Screenshot column */}
            <div className="space-y-0.5">
              <button
                type="button"
                onClick={() => {
                  closeMenus();
                  onOpenSmartArtDialog();
                }}
                className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <GitBranch className="w-3 h-3 text-emerald-600" />
                <span>SmartArt</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  closeMenus();
                  onOpenChartDialog();
                }}
                className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <BarChart3 className="w-3 h-3 text-indigo-600" />
                <span>Chart</span>
              </button>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('screenshot')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <Camera className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                    <span>Screenshot</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'screenshot' && (
                  <div className="absolute top-6 start-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={handleCaptureScreenshot} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">
                      Capture Screen / Tab Clipping
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml(
                          `<div style="border:1px solid #cbd5e1;border-radius:8px;overflow:hidden;margin:12px 0;"><div style="background:#f1f5f9;padding:6px 12px;border-bottom:1px solid #cbd5e1;font-size:11px;color:#475569;">● ● ● &nbsp; Screen Clipping Frame</div><div style="padding:14px;background:#ffffff;">[Paste or describe captured interface evidence here]</div></div><p></p>`
                        );
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Insert Screen Clipping Frame
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Illustrations</div>
        </div>

        {/* 4. MEDIA GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <button
            type="button"
            onClick={() => toggleMenu('video')}
            className="flex-1 flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            title="Insert Online Video Link Card"
          >
            <Film className="w-4 h-4 text-sky-600" />
            <span className="text-[9.5px] leading-tight text-center mt-0.5">Online<br />Videos</span>
          </button>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Media</div>

          {openMenu === 'video' && (
            <div className="absolute top-12 start-0 z-40 w-64 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
              <div className="text-[11px] font-semibold">Embed Online Video Card</div>
              <input
                type="text"
                value={videoTitle}
                onChange={(e) => setVideoTitle(e.target.value)}
                placeholder="Video / Lecture Title"
                className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              />
              <input
                type="url"
                value={videoUrl}
                onChange={(e) => setVideoUrl(e.target.value)}
                placeholder="https://youtube.com/watch?v=..."
                className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              />
              <button
                type="button"
                onClick={() => {
                  const url = videoUrl.trim();
                  if (!url) return;
                  const label = videoTitle.trim() || 'Referenced Video Presentation';
                  onInsertHtml(
                    `<div style="border:1px solid #cbd5e1;border-radius:8px;padding:12px 16px;background:#f8fafc;margin:12px 0;display:flex;align-items:center;justify-content:space-between;gap:12px;"><div><div style="font-size:11px;color:#0284c7;font-weight:700;">▶ ONLINE VIDEO MEDIA</div><div style="font-weight:600;color:#0f172a;">${label}</div><div style="font-size:11px;color:#64748b;">${url}</div></div><a href="${url}" target="_blank" rel="noopener noreferrer" style="padding:6px 12px;background:#2563eb;color:#ffffff;border-radius:4px;text-decoration:none;font-weight:600;">Watch Video</a></div><p></p>`
                  );
                  setVideoUrl('');
                  setVideoTitle('');
                  closeMenus();
                }}
                className="w-full py-1.5 rounded bg-blue-600 text-white font-medium"
              >
                Insert Video Embed
              </button>
            </div>
          )}
        </div>

        {/* 5. LINKS GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="space-y-0.5">
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('link')}
                className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <Link2 className="w-3 h-3 text-blue-600" />
                <span>Link</span>
              </button>
              {openMenu === 'link' && (
                <div className="absolute top-6 start-0 z-40 w-64 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <div className="text-[11px] font-semibold">Insert Hyperlink</div>
                  <input
                    type="url"
                    value={linkUrl}
                    onChange={(e) => setLinkUrl(e.target.value)}
                    placeholder="https://doi.org/..."
                    className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                  <input
                    type="text"
                    value={linkLabel}
                    onChange={(e) => setLinkLabel(e.target.value)}
                    placeholder="Display text (optional)"
                    className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      const url = linkUrl.trim();
                      if (!url) return;
                      const sel = window.getSelection()?.toString();
                      if (sel && !linkLabel.trim()) {
                        onExec('createLink', url);
                      } else {
                        onInsertHtml(
                          `<a href="${url}" target="_blank" rel="noopener noreferrer" style="color:#2563eb;text-decoration:underline;">${linkLabel.trim() || sel || url}</a> `
                        );
                      }
                      setLinkUrl('');
                      setLinkLabel('');
                      closeMenus();
                    }}
                    className="w-full py-1 rounded bg-blue-600 text-white font-medium"
                  >
                    Insert Link
                  </button>
                </div>
              )}
            </div>

            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('bookmark')}
                className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <Bookmark className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                <span>Bookmark</span>
              </button>
              {openMenu === 'bookmark' && (
                <div className="absolute top-6 start-0 z-40 w-60 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <div className="text-[11px] font-semibold">Add or Jump to Bookmark</div>
                  <div className="flex gap-1">
                    <input
                      type="text"
                      value={bookmarkName}
                      onChange={(e) => setBookmarkName(e.target.value)}
                      placeholder="Bookmark name..."
                      className="flex-1 h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                    />
                    <button
                      type="button"
                      onClick={() => {
                        const name = bookmarkName.trim() || `Anchor-${docOutlineTargets.bookmarks.length + 1}`;
                        const id = `bm-${Date.now()}`;
                        onInsertHtml(`<a id="${id}" data-bookmark="${name}" style="color:#0284c7;font-weight:600;">🔖 [${name}]</a> `);
                        setBookmarkName('');
                        closeMenus();
                      }}
                      className="px-2 rounded bg-blue-600 text-white text-[11px]"
                    >
                      Add
                    </button>
                  </div>
                  {docOutlineTargets.bookmarks.length > 0 && (
                    <div className="pt-1 border-t border-slate-100 dark:border-slate-800 max-h-28 overflow-y-auto space-y-0.5">
                      {docOutlineTargets.bookmarks.map((b) => (
                        <button
                          key={b.id}
                          type="button"
                          onClick={() => {
                            onScrollToBookmark(b.id);
                            closeMenus();
                          }}
                          className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 truncate text-blue-600"
                        >
                          ↳ {b.label}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>

            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('crossref')}
                className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <Link className="w-3 h-3 text-red-600" />
                <span>Cross-reference</span>
              </button>
              {openMenu === 'crossref' && (
                <div className="absolute top-6 start-0 z-40 w-64 py-1.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl max-h-60 overflow-y-auto">
                  <div className="px-3 py-1 text-[10.5px] font-semibold uppercase text-slate-400">
                    Insert Reference to Element
                  </div>
                  {[...docOutlineTargets.headings, ...docOutlineTargets.tables, ...docOutlineTargets.figures, ...docOutlineTargets.bookmarks].length === 0 ? (
                    <div className="px-3 py-2 text-slate-400">Add headings, tables, figures, or bookmarks first.</div>
                  ) : (
                    [...docOutlineTargets.headings, ...docOutlineTargets.tables, ...docOutlineTargets.figures, ...docOutlineTargets.bookmarks].map((t, idx) => (
                      <button
                        key={`${t.kind}-${idx}`}
                        type="button"
                        onClick={() => {
                          onInsertHtml(`<a href="${t.ref}" style="color:#1d4ed8;text-decoration:underline;">(see ${t.label})</a> `);
                          closeMenus();
                        }}
                        className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between gap-2"
                      >
                        <span className="truncate">{t.label}</span>
                        <span className="text-[10px] text-slate-400 shrink-0">{t.kind}</span>
                      </button>
                    ))
                  )}
                </div>
              )}
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Links</div>
        </div>

        {/* 6. COMMENTS GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <button
            type="button"
            onClick={() => {
              closeMenus();
              onOpenComments();
            }}
            className="flex-1 flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            title="Insert / View Comments"
          >
            <MessageSquarePlus className="w-4 h-4 text-emerald-600" />
            <span className="text-[9.5px] mt-0.5">Comment</span>
          </button>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Comments</div>
        </div>

        {/* 7. HEADER & FOOTER GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="space-y-0.5">
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('header')}
                className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <span className="flex items-center gap-1">
                  <PanelTop className="w-3 h-3 text-amber-600" />
                  <span>Header</span>
                </span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'header' && (
                <div className="absolute top-6 start-0 z-40 w-60 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-1.5">
                  <input
                    type="text"
                    value={content.headerText}
                    onChange={(e) => onChange({ ...content, headerText: e.target.value })}
                    placeholder="Running header text..."
                    className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                  <button type="button" onClick={() => { onChange({ ...content, headerText: 'Peer-Reviewed Manuscript — Running Head' }); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800">Manuscript Running Head</button>
                  <button type="button" onClick={() => { onChange({ ...content, headerText: 'CONFIDENTIAL — INTERNAL REVIEW' }); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800">Confidential Draft</button>
                  <button type="button" onClick={() => { onChange({ ...content, headerText: '' }); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600">Remove Header</button>
                </div>
              )}
            </div>

            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('footer')}
                className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <span className="flex items-center gap-1">
                  <PanelBottom className="w-3 h-3 text-amber-600" />
                  <span>Footer</span>
                </span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'footer' && (
                <div className="absolute top-6 start-0 z-40 w-60 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-1.5">
                  <input
                    type="text"
                    value={content.footerText}
                    onChange={(e) => onChange({ ...content, footerText: e.target.value })}
                    placeholder="Footer text..."
                    className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                  <button type="button" onClick={() => { onChange({ ...content, footerText: `© ${new Date().getFullYear()} Academic & Research Office` }); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800">Copyright Footer</button>
                  <button type="button" onClick={() => { onChange({ ...content, footerText: 'Prepared for Editorial Evaluation' }); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800">Editorial Footer</button>
                  <button type="button" onClick={() => { onChange({ ...content, footerText: '' }); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600">Remove Footer</button>
                </div>
              )}
            </div>

            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('pagenum')}
                className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <span className="flex items-center gap-1">
                  <Hash className="w-3 h-3 text-blue-600" />
                  <span>Page Number</span>
                </span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'pagenum' && (
                <div className="absolute top-6 start-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onChange({ ...content, showPageNumbers: true }); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Bottom of Page (Show Page #)</button>
                  <button type="button" onClick={() => { onChange({ ...content, showPageNumbers: true, headerText: content.headerText || 'Page 1' }); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Top &amp; Bottom Page #</button>
                  <button type="button" onClick={() => { onChange({ ...content, showPageNumbers: false }); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600">Remove Page Numbers</button>
                </div>
              )}
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Header &amp; Footer</div>
        </div>

        {/* 8. TEXT GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            {/* Text Box */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('textbox')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Insert Text Box"
              >
                <div className="w-5 h-5 border border-blue-500 rounded-xs flex items-center justify-center text-blue-600 font-bold text-[11px]">
                  A
                </div>
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Text Box <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'textbox' && (
                <div className="absolute top-12 start-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button
                    type="button"
                    onClick={() => {
                      onInsertHtml(`<div class="callout-box" style="padding:12px 16px;border:1px solid #94a3b8;background:#ffffff;margin:12px 0;"><strong>Text Box</strong><p>Type highlighted sidebar or note text here...</p></div><p></p>`);
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Simple Text Box
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onInsertHtml(`<div class="callout-box" style="padding:14px 18px;border-inline-start:4px solid #1e3a8a;background:#eff6ff;margin:12px 0;"><strong>Academic Sidebar Box</strong><p>Key definition, policy takeaway, or empirical insight.</p></div><p></p>`);
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Academic Sidebar Box
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onInsertHtml(`<blockquote style="padding:12px 18px;border-top:2px solid #0f172a;border-bottom:2px solid #0f172a;text-align:center;font-style:italic;margin:14px 0;">"Key scholarly excerpt or executive pull quote..."</blockquote><p></p>`);
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Austin Pull Quote
                  </button>
                </div>
              )}
            </div>

            {/* 2x3 compact icon grid matching Word Text group */}
            <div className="grid grid-cols-2 gap-0.5 items-center">
              {/* Quick Parts */}
              <div className="relative">
                <button type="button" onClick={() => toggleMenu('quickparts')} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5" title="Quick Parts">
                  <FileCode2 className="w-3.5 h-3.5 text-blue-600" />
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'quickparts' && (
                  <div className="absolute top-7 end-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onInsertHtml(`<span>${content.author || 'Author Name'}</span> `); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Document Author</button>
                    <button type="button" onClick={() => { onInsertHtml(`<span>${content.subject || 'Keywords / Subject'}</span> `); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Subject / Keywords</button>
                    <button type="button" onClick={() => { onOpenCoverBlocks(); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Building Blocks Gallery...</button>
                  </div>
                )}
              </div>

              {/* Signature Line */}
              <div className="relative">
                <button type="button" onClick={() => toggleMenu('signatureline')} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5" title="Signature Line">
                  <PenTool className="w-3.5 h-3.5 text-sky-600" />
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'signatureline' && (
                  <div className="absolute top-7 end-0 z-40 w-56 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-1.5">
                    <div className="text-[11px] font-semibold">Signature Line Setup</div>
                    <input type="text" value={sigName} onChange={(e) => setSigName(e.target.value)} placeholder="Signer Name" className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                    <input type="text" value={sigRole} onChange={(e) => setSigRole(e.target.value)} placeholder="Role / Title" className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml(
                          `<div style="display:inline-block;min-width:260px;margin:16px 0;padding-top:16px;border-top:1.5px solid #0f172a;"><div style="font-weight:700;">X __________________________</div><div style="font-weight:600;margin-top:4px;">${sigName}</div><div style="font-size:12px;color:#475569;">${sigRole}</div></div><p></p>`
                        );
                        closeMenus();
                      }}
                      className="w-full py-1 rounded bg-blue-600 text-white font-medium"
                    >
                      Insert Signature Line
                    </button>
                  </div>
                )}
              </div>

              {/* WordArt */}
              <div className="relative">
                <button type="button" onClick={() => toggleMenu('wordart')} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5" title="WordArt">
                  <Type className="w-3.5 h-3.5 text-sky-500 italic" />
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'wordart' && (
                  <div className="absolute top-7 end-0 z-40 w-52 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-1">
                    <button type="button" onClick={() => { onInsertHtml(`<h1 style="color:#1d4ed8;text-shadow:2px 2px 4px rgba(37,99,235,0.28);letter-spacing:0.03em;">WordArt Headline</h1>`); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 font-bold text-blue-600">Blue Shadow Display</button>
                    <button type="button" onClick={() => { onInsertHtml(`<h1 style="color:#b45309;text-shadow:0 0 8px rgba(245,158,11,0.45);">Amber Glow Banner</h1>`); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 font-bold text-amber-600">Amber Glow Banner</button>
                    <button type="button" onClick={() => { onInsertHtml(`<h1 style="font-variant:small-caps;letter-spacing:0.08em;color:#0f172a;border-bottom:2px solid #0f172a;">Classic Small Caps</h1>`); closeMenus(); }} className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 font-semibold">Classic Small Caps</button>
                  </div>
                )}
              </div>

              {/* Date & Time */}
              <div className="relative">
                <button type="button" onClick={() => toggleMenu('datetime')} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Date & Time">
                  <CalendarClock className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                </button>
                {openMenu === 'datetime' && (
                  <div className="absolute top-7 end-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    {[
                      new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' }),
                      new Date().toISOString().slice(0, 10),
                      new Date().toLocaleDateString('ar-DZ', { year: 'numeric', month: 'long', day: 'numeric' }),
                      new Date().toLocaleString(),
                    ].map((fmt) => (
                      <button
                        key={fmt}
                        type="button"
                        onClick={() => {
                          onExec('insertText', ` ${fmt} `);
                          closeMenus();
                        }}
                        className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800"
                      >
                        {fmt}
                      </button>
                    ))}
                  </div>
                )}
              </div>

              {/* Drop Cap */}
              <div className="relative">
                <button type="button" onClick={() => toggleMenu('dropcap')} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5" title="Drop Cap">
                  <AlignLeft className="w-3.5 h-3.5 text-blue-600" />
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'dropcap' && (
                  <div className="absolute top-7 end-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onApplyDropCap('dropped'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Dropped Cap</button>
                    <button type="button" onClick={() => { onApplyDropCap('margin'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">In Margin</button>
                    <button type="button" onClick={() => { onApplyDropCap('none'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500">None (Remove)</button>
                  </div>
                )}
              </div>

              {/* Object */}
              <div className="relative">
                <button type="button" onClick={() => toggleMenu('object')} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5" title="Insert Object">
                  <Layers className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'object' && (
                  <div className="absolute top-7 end-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml(`<pre style="padding:12px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:4px;font-family:monospace;">// Econometric / Code Specification\nmodel &lt;- lm(y ~ x1 + x2, data = df)</pre><p></p>`);
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Embedded Code / Model Object
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml(`<hr style="border:none;border-top:1px solid #cbd5e1;margin:16px 0;" /><p></p>`);
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Horizontal Divider Line
                    </button>
                    {xlsxDocs.map((d) => (
                      <button
                        key={d.id}
                        type="button"
                        onClick={() => {
                          onInsertExcelTable(d.id);
                          closeMenus();
                        }}
                        className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-emerald-700 dark:text-emerald-400 truncate"
                      >
                        Excel Object: {d.title}
                      </button>
                    ))}
                  </div>
                )}
              </div>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Text</div>
        </div>

        {/* 9. SYMBOLS GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="space-y-0.5">
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('equation')}
                className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <span className="flex items-center gap-1">
                  <Sigma className="w-3 h-3 text-slate-700 dark:text-slate-200" />
                  <span>Equation</span>
                </span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'equation' && (
                <div className="absolute top-6 end-0 z-50 w-72 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-1.5">
                  <div className="grid grid-cols-2 gap-1 pb-1.5 border-b border-slate-100 dark:border-slate-800">
                    <button
                      type="button"
                      onClick={() => {
                        onOpenEquationBar();
                        closeMenus();
                      }}
                      className="px-2 py-1.5 rounded bg-blue-600 text-white font-semibold text-[11px] hover:bg-blue-700"
                    >
                      π Equation Ribbon
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onOpenInkEquation();
                        closeMenus();
                      }}
                      className="px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium text-[11px]"
                    >
                      ✍ Ink Equation
                    </button>
                  </div>
                  <div className="text-[11px] font-semibold">Built-in Equations</div>
                  {[
                    ['OLS Regression', 'Yᵢ = β₀ + β₁Xᵢ + εᵢ'],
                    ['Quadratic Formula', 'x = (−b ± √(b² − 4ac)) / 2a'],
                    ['Gaussian Normal PDF', 'f(x) = (1 / σ√(2π)) · exp(−(x − μ)² / 2σ²)'],
                    ['Bayes’ Theorem', 'P(A|B) = [P(B|A) · P(A)] / P(B)'],
                    ['Pythagorean', 'a² + b² = c²'],
                  ].map(([lbl, eq]) => (
                    <button
                      key={lbl}
                      type="button"
                      onClick={() => {
                        onInsertHtml(`<p style="text-align:center;font-family:Georgia,serif;font-size:15px;padding:6px 12px;background:#f8fafc;border-radius:4px;"><em>${eq}</em></p>`);
                        closeMenus();
                      }}
                      className="w-full text-start px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      <div className="font-medium text-[11px]">{lbl}</div>
                      <div className="text-[10.5px] text-slate-500 truncate">{eq}</div>
                    </button>
                  ))}
                  <div className="pt-1 border-t border-slate-100 dark:border-slate-800 flex gap-1">
                    <input type="text" value={customEq} onChange={(e) => setCustomEq(e.target.value)} className="flex-1 h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-[11px]" />
                    <button
                      type="button"
                      onClick={() => {
                        if (customEq.trim()) {
                          onInsertHtml(`<p style="text-align:center;font-family:Georgia,serif;font-size:15px;padding:6px 12px;background:#f8fafc;border-radius:4px;"><em>${customEq.trim()}</em></p>`);
                        }
                        closeMenus();
                      }}
                      className="px-2 rounded bg-blue-600 text-white text-[11px]"
                    >
                      Add
                    </button>
                  </div>
                </div>
              )}
            </div>

            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('symbol')}
                className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <span className="flex items-center gap-1">
                  <Omega className="w-3 h-3 text-slate-700 dark:text-slate-200" />
                  <span>Symbol</span>
                </span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'symbol' && (
                <div className="absolute top-6 end-0 z-40 w-56 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <div className="grid grid-cols-6 gap-1">
                    {QUICK_SYMBOLS.map((sym) => (
                      <button
                        key={sym}
                        type="button"
                        onClick={() => {
                          onExec('insertText', sym);
                          closeMenus();
                        }}
                        className="h-7 rounded border border-slate-200 dark:border-slate-700 hover:bg-blue-50 dark:hover:bg-slate-800 font-medium"
                      >
                        {sym}
                      </button>
                    ))}
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onToggleMathMenu();
                      closeMenus();
                    }}
                    className="w-full py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-[11px]"
                  >
                    More Math &amp; Greek Symbols...
                  </button>
                </div>
              )}
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Symbols</div>
        </div>

        {/* 10. eSIGNATURE GROUP */}
        <div className="relative flex flex-col justify-between ps-1">
          <button
            type="button"
            onClick={() => toggleMenu('esignature')}
            className="flex-1 flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            title="Insert eSignature Fields"
          >
            <PenLine className="w-4 h-4 text-slate-700 dark:text-slate-200" />
            <span className="text-[9.5px] leading-tight text-center mt-0.5">eSignature<br />fields</span>
          </button>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">eSignature</div>

          {openMenu === 'esignature' && (
            <div className="absolute top-12 end-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <button
                type="button"
                onClick={() => {
                  onInsertHtml(
                    `<div style="display:inline-flex;align-items:center;gap:10px;padding:10px 16px;border:1.5px dashed #2563eb;border-radius:6px;background:#eff6ff;color:#1e3a8a;margin:8px 0;"><strong>✍ Sign Here:</strong> <span>[Electronic Signature Field — ${sigName}]</span></div><p></p>`
                  );
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Signature Field (Sign Here)
              </button>
              <button
                type="button"
                onClick={() => {
                  onInsertHtml(
                    `<span style="display:inline-block;padding:4px 10px;border:1.5px dashed #4f46e5;border-radius:4px;background:#eef2ff;color:#312e81;font-weight:600;">[Initials]</span> `
                  );
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Initials Field
              </button>
              <button
                type="button"
                onClick={() => {
                  onInsertHtml(
                    `<span style="display:inline-block;padding:4px 10px;border:1px solid #cbd5e1;border-radius:4px;background:#f8fafc;color:#334155;">Date Signed: ${new Date().toISOString().slice(0, 10)}</span> `
                  );
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Date Signed Field
              </button>
              <button
                type="button"
                onClick={() => {
                  onInsertHtml(
                    `<div style="padding:10px 14px;border:1px solid #10b981;border-radius:6px;background:#ecfdf5;color:#065f46;margin:8px 0;"><strong>✓ Verified Signer Block:</strong> ${sigName} (${sigRole}) · Timestamp: ${new Date().toISOString().slice(0, 16).replace('T', ' ')} UTC</div><p></p>`
                  );
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Verified Signer Stamp
              </button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
