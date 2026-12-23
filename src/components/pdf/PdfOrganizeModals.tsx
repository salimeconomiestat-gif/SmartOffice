import React, { useEffect, useState } from 'react';
import { X, Eye, EyeOff, Trash2, Plus, Upload } from 'lucide-react';
import { PAGE_SIZE_PRESETS, parseRtfToPlainText, type CompressionPreset } from '../../engines/pdfEngine';
import type { PdfWatermarkItem } from '../../types/office';
import type { OrganizeModalType } from './PdfOrganizeRibbon';

interface PdfOrganizeModalsProps {
  modal: OrganizeModalType;
  pageCount: number;
  activePage: number;
  selectedPages: number[];
  watermarks: PdfWatermarkItem[];
  onClose: () => void;
  // Actions
  onInsertBlank: (opts: { position: 'before' | 'after' | 'start' | 'end'; count: number; presetKey: string }) => void;
  onInsertText: (opts: { title: string; text: string; fontSize: number; position: 'before' | 'after' | 'start' | 'end' }) => void;
  onInsertRtf: (opts: { title: string; text: string; fontSize: number; position: 'before' | 'after' | 'start' | 'end' }) => void;
  onExtract: (range: string, mode: 'download' | 'replace') => void;
  onMove: (range: string, target: 'start' | 'end' | 'before' | 'after', destPage: number) => void;
  onSplit: (pagesPerChunk: number) => void;
  onSwap: (pageA: number, pageB: number) => void;
  onRotate: (deg: 90 | -90 | 180, scope: 'all' | 'selected' | 'current' | 'odd' | 'even') => void;
  onCrop: (margins: { top: number; right: number; bottom: number; left: number }, scope: 'all' | 'selected') => void;
  onResize: (presetKey: string) => void;
  onWatermark: (opts: { text: string; color: string; opacity: number; angle: number; fontSize: number }) => void;
  onToggleWatermark: (id: string) => void;
  onDeleteWatermark: (id: string) => void;
  onRemoveAllWatermarks: () => void;
  onOpenAddWatermark: () => void;
  onBackground: (opts: { tintColor: string; tintOpacity: number; borderColor: string; borderWidth: number }) => void;
  onHeaderFooter: (opts: { header: string; footer: string; color: string; fontSize: number; showDivider: boolean }) => void;
  onBates: (opts: {
    prefix: string;
    suffix: string;
    startNumber: number;
    digits: number;
    position: 'top-left' | 'top-center' | 'top-right' | 'bottom-left' | 'bottom-center' | 'bottom-right';
    color: string;
    fontSize: number;
  }) => void;
  onPageNumbers: (opts: {
    format: 'plain' | 'short' | 'full' | 'ar';
    position: 'bottom-center' | 'bottom-right' | 'top-right';
    startNumber: number;
  }) => void;
  onCompress: (preset: CompressionPreset) => void;
}

export const PdfOrganizeModals: React.FC<PdfOrganizeModalsProps> = ({
  modal,
  pageCount,
  activePage,
  selectedPages,
  watermarks,
  onClose,
  onInsertBlank,
  onInsertText,
  onInsertRtf,
  onExtract,
  onMove,
  onSplit,
  onSwap,
  onRotate,
  onCrop,
  onResize,
  onWatermark,
  onToggleWatermark,
  onDeleteWatermark,
  onRemoveAllWatermarks,
  onOpenAddWatermark,
  onBackground,
  onHeaderFooter,
  onBates,
  onPageNumbers,
  onCompress,
}) => {
  const defaultRange = selectedPages.length ? selectedPages.join(', ') : String(activePage);

  // Insert blank / text / RTF
  const [insPos, setInsPos] = useState<'before' | 'after' | 'start' | 'end'>('after');
  const [insCount, setInsCount] = useState(1);
  const [insPreset, setInsPreset] = useState('match');
  const [insTextTitle, setInsTextTitle] = useState('');
  const [insTextBody, setInsTextBody] = useState('');
  const [insTextSize, setInsTextSize] = useState(12);
  const [rtfFileName, setRtfFileName] = useState('');
  const [rtfExtracted, setRtfExtracted] = useState('');

  // Extract / Move / Split / Swap
  const [range, setRange] = useState(defaultRange);
  const [extractMode, setExtractMode] = useState<'download' | 'replace'>('download');
  const [moveTarget, setMoveTarget] = useState<'start' | 'end' | 'before' | 'after'>('end');
  const [moveDestPage, setMoveDestPage] = useState(1);
  const [splitChunk, setSplitChunk] = useState(1);
  const [swapA, setSwapA] = useState(1);
  const [swapB, setSwapB] = useState(Math.min(2, pageCount));

  // Transform
  const [rotDeg, setRotDeg] = useState<90 | -90 | 180>(90);
  const [rotScope, setRotScope] = useState<'all' | 'selected' | 'current' | 'odd' | 'even'>('selected');
  const [cropT, setCropT] = useState(24);
  const [cropR, setCropR] = useState(24);
  const [cropB, setCropB] = useState(24);
  const [cropL, setCropL] = useState(24);
  const [cropScope, setCropScope] = useState<'all' | 'selected'>('all');
  const [resizePreset, setResizePreset] = useState('a4-portrait');
  const [compressPreset, setCompressPreset] = useState<CompressionPreset>('balanced');

  // Page marks
  const [wmText, setWmText] = useState('CONFIDENTIAL');
  const [wmColor, setWmColor] = useState('#64748B');
  const [wmOpacity, setWmOpacity] = useState(24);
  const [wmAngle, setWmAngle] = useState(28);
  const [wmSize, setWmSize] = useState(42);

  const [bgTint, setBgTint] = useState('#F8FAFC');
  const [bgOpacity, setBgOpacity] = useState(10);
  const [bgBorderColor, setBgBorderColor] = useState('#2563EB');
  const [bgBorderWidth, setBgBorderWidth] = useState(1.5);

  const [hfHeader, setHfHeader] = useState('');
  const [hfFooter, setHfFooter] = useState('');
  const [hfColor, setHfColor] = useState('#475569');
  const [hfSize, setHfSize] = useState(9);
  const [hfDivider, setHfDivider] = useState(true);

  const [batesPrefix, setBatesPrefix] = useState('DOC-');
  const [batesSuffix, setBatesSuffix] = useState('');
  const [batesStart, setBatesStart] = useState(1);
  const [batesDigits, setBatesDigits] = useState(6);
  const [batesPos, setBatesPos] = useState<'top-left' | 'top-center' | 'top-right' | 'bottom-left' | 'bottom-center' | 'bottom-right'>('bottom-right');
  const [batesColor, setBatesColor] = useState('#0F172A');
  const [batesSize, setBatesSize] = useState(10);

  const [pnFormat, setPnFormat] = useState<'plain' | 'short' | 'full' | 'ar'>('full');
  const [pnPos, setPnPos] = useState<'bottom-center' | 'bottom-right' | 'top-right'>('bottom-center');
  const [pnStart, setPnStart] = useState(1);

  useEffect(() => {
    if (modal) {
      setRange(selectedPages.length ? selectedPages.join(', ') : String(activePage));
      setSwapA(activePage);
      setSwapB(activePage < pageCount ? activePage + 1 : Math.max(1, activePage - 1));
      setMoveDestPage(Math.min(pageCount, activePage));
    }
  }, [modal, activePage, pageCount, selectedPages]);

  if (!modal) return null;

  const titles: Record<Exclude<OrganizeModalType, null>, string> = {
    'insert-blank': 'Insert Empty Page(s)',
    'insert-text': 'Insert Text Pages',
    'insert-rtf': 'Insert RTF Document Pages',
    extract: 'Extract Pages',
    move: 'Move Pages',
    split: 'Split PDF into Chunks',
    swap: 'Swap Two Pages',
    rotate: 'Rotate Pages',
    crop: 'Crop Pages',
    resize: 'Resize Pages',
    watermark: 'Add Watermark',
    'manage-watermarks': 'Manage Watermarks',
    background: 'Page Background & Border',
    'header-footer': 'Header & Footer',
    bates: 'Bates Numbering',
    'page-numbers': 'Number Pages',
    compress: 'Compress PDF',
  };

  const batesPreview = `${batesPrefix}${String(batesStart).padStart(batesDigits, '0')}${batesSuffix}`;

  const submit = () => {
    if (modal === 'insert-blank') onInsertBlank({ position: insPos, count: insCount, presetKey: insPreset });
    else if (modal === 'insert-text') {
      if (!insTextBody.trim()) return;
      onInsertText({ title: insTextTitle, text: insTextBody, fontSize: insTextSize, position: insPos });
      setInsTextBody('');
      setInsTextTitle('');
    } else if (modal === 'insert-rtf') {
      if (!rtfExtracted.trim()) return;
      onInsertRtf({ title: rtfFileName.replace(/\.rtf$/i, ''), text: rtfExtracted, fontSize: insTextSize, position: insPos });
      setRtfExtracted('');
      setRtfFileName('');
    } else if (modal === 'extract') onExtract(range, extractMode);
    else if (modal === 'move') onMove(range, moveTarget, moveDestPage);
    else if (modal === 'split') onSplit(splitChunk);
    else if (modal === 'swap') onSwap(swapA, swapB);
    else if (modal === 'rotate') onRotate(rotDeg, rotScope);
    else if (modal === 'crop') onCrop({ top: cropT, right: cropR, bottom: cropB, left: cropL }, cropScope);
    else if (modal === 'resize') onResize(resizePreset);
    else if (modal === 'watermark') onWatermark({ text: wmText, color: wmColor, opacity: wmOpacity / 100, angle: wmAngle, fontSize: wmSize });
    else if (modal === 'background') onBackground({ tintColor: bgTint, tintOpacity: bgOpacity / 100, borderColor: bgBorderColor, borderWidth: bgBorderWidth });
    else if (modal === 'header-footer') onHeaderFooter({ header: hfHeader, footer: hfFooter, color: hfColor, fontSize: hfSize, showDivider: hfDivider });
    else if (modal === 'bates') onBates({ prefix: batesPrefix, suffix: batesSuffix, startNumber: batesStart, digits: batesDigits, position: batesPos, color: batesColor, fontSize: batesSize });
    else if (modal === 'page-numbers') onPageNumbers({ format: pnFormat, position: pnPos, startNumber: pnStart });
    else if (modal === 'compress') onCompress(compressPreset);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white">{titles[modal]}</h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>

        <div className="p-4 space-y-3">
          {modal === 'insert-blank' && (
            <>
              <label className="block space-y-1 text-slate-300">
                <span>Position</span>
                <select value={insPos} onChange={(e) => setInsPos(e.target.value as typeof insPos)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5">
                  <option value="after">After Page {activePage}</option>
                  <option value="before">Before Page {activePage}</option>
                  <option value="start">At Beginning (Before Page 1)</option>
                  <option value="end">At End (After Page {pageCount})</option>
                </select>
              </label>
              <div className="grid grid-cols-2 gap-2">
                <label className="space-y-1 text-slate-300">
                  <span>Count</span>
                  <input type="number" min={1} max={20} value={insCount} onChange={(e) => setInsCount(Math.max(1, Number(e.target.value) || 1))} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" />
                </label>
                <label className="space-y-1 text-slate-300">
                  <span>Page Size</span>
                  <select value={insPreset} onChange={(e) => setInsPreset(e.target.value)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5">
                    <option value="match">Match Current</option>
                    {Object.entries(PAGE_SIZE_PRESETS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                  </select>
                </label>
              </div>
            </>
          )}

          {modal === 'insert-text' && (
            <>
              <div className="flex items-center justify-between gap-2">
                <span className="text-slate-300">Upload .txt / .md or type below</span>
                <label className="px-2.5 py-1 rounded bg-slate-800 hover:bg-slate-700 text-sky-300 cursor-pointer flex items-center gap-1.5">
                  <Upload className="w-3 h-3" /> Load File
                  <input
                    type="file"
                    accept=".txt,.md,.csv,.log"
                    className="hidden"
                    onChange={async (e) => {
                      const f = e.target.files?.[0];
                      e.target.value = '';
                      if (!f) return;
                      const txt = await f.text();
                      setInsTextTitle((prev) => prev || f.name.replace(/\.[^.]+$/, ''));
                      setInsTextBody(txt);
                    }}
                  />
                </label>
              </div>
              <input
                value={insTextTitle}
                onChange={(e) => setInsTextTitle(e.target.value)}
                placeholder="Optional heading..."
                dir="auto"
                className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
              />
              <textarea
                value={insTextBody}
                onChange={(e) => setInsTextBody(e.target.value)}
                placeholder="Paste Arabic RTL, French, or English text..."
                rows={7}
                dir="auto"
                className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-2 text-white resize-y"
              />
              <div className="grid grid-cols-2 gap-2">
                <label className="space-y-1 text-slate-300">
                  <span>Position</span>
                  <select value={insPos} onChange={(e) => setInsPos(e.target.value as typeof insPos)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5">
                    <option value="after">After Page {activePage}</option>
                    <option value="before">Before Page {activePage}</option>
                    <option value="start">At Beginning</option>
                    <option value="end">At End</option>
                  </select>
                </label>
                <label className="space-y-1 text-slate-300">
                  <span>Font Size (pt)</span>
                  <input type="number" min={9} max={22} value={insTextSize} onChange={(e) => setInsTextSize(Math.max(9, Math.min(22, Number(e.target.value) || 12)))} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-white" />
                </label>
              </div>
            </>
          )}

          {modal === 'insert-rtf' && (
            <>
              <label className="flex flex-col items-center justify-center border border-dashed border-slate-600 rounded-xl p-4 cursor-pointer hover:border-blue-400 hover:bg-slate-900/50 transition">
                <Upload className="w-5 h-5 text-blue-400 mb-1" />
                <span className="text-slate-200 font-semibold">{rtfFileName || 'Choose an .rtf file'}</span>
                <span className="text-[10px] text-slate-400 mt-0.5">Extracts Unicode/Arabic text &amp; paginates into PDF pages</span>
                <input
                  type="file"
                  accept=".rtf,text/rtf,application/rtf"
                  className="hidden"
                  onChange={async (e) => {
                    const f = e.target.files?.[0];
                    e.target.value = '';
                    if (!f) return;
                    const raw = await f.text();
                    setRtfFileName(f.name);
                    setRtfExtracted(parseRtfToPlainText(raw));
                  }}
                />
              </label>
              {rtfExtracted && (
                <textarea
                  value={rtfExtracted}
                  onChange={(e) => setRtfExtracted(e.target.value)}
                  rows={5}
                  dir="auto"
                  className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-2 text-white resize-y"
                />
              )}
              <div className="grid grid-cols-2 gap-2">
                <label className="space-y-1 text-slate-300">
                  <span>Position</span>
                  <select value={insPos} onChange={(e) => setInsPos(e.target.value as typeof insPos)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5">
                    <option value="after">After Page {activePage}</option>
                    <option value="before">Before Page {activePage}</option>
                    <option value="start">At Beginning</option>
                    <option value="end">At End</option>
                  </select>
                </label>
                <label className="space-y-1 text-slate-300">
                  <span>Font Size (pt)</span>
                  <input type="number" min={9} max={22} value={insTextSize} onChange={(e) => setInsTextSize(Math.max(9, Math.min(22, Number(e.target.value) || 12)))} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-white" />
                </label>
              </div>
            </>
          )}

          {modal === 'manage-watermarks' && (
            <div className="space-y-2.5">
              <div className="flex items-center justify-between">
                <span className="text-slate-400 text-[11px]">{watermarks.length} managed watermark(s)</span>
                <button
                  type="button"
                  onClick={onOpenAddWatermark}
                  className="px-2.5 py-1 rounded bg-blue-600 hover:bg-blue-500 text-white font-semibold flex items-center gap-1"
                >
                  <Plus className="w-3 h-3" /> Add New
                </button>
              </div>
              {watermarks.length === 0 ? (
                <div className="rounded-lg bg-slate-950 border border-slate-800 p-4 text-center text-slate-400">
                  No managed watermarks yet. Add one to toggle, delete, or remove cleanly anytime.
                </div>
              ) : (
                <div className="max-h-60 overflow-y-auto space-y-1.5">
                  {watermarks.map((wm) => (
                    <div key={wm.id} className="flex items-center justify-between gap-2 p-2 rounded-lg bg-slate-950 border border-slate-800">
                      <div className="min-w-0 flex-1">
                        <div className={`font-semibold truncate ${wm.enabled ? 'text-white' : 'text-slate-500 line-through'}`} dir="auto">
                          {wm.text}
                        </div>
                        <div className="text-[10px] text-slate-400 flex items-center gap-2 mt-0.5">
                          <span className="inline-block w-2.5 h-2.5 rounded-full border border-slate-600" style={{ backgroundColor: wm.color }} />
                          <span>{wm.fontSize}pt</span>
                          <span>{wm.angle}°</span>
                          <span>{Math.round(wm.opacity * 100)}%</span>
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => onToggleWatermark(wm.id)}
                        title={wm.enabled ? 'Hide watermark' : 'Show watermark'}
                        className="p-1.5 rounded hover:bg-slate-800 text-slate-300"
                      >
                        {wm.enabled ? <Eye className="w-3.5 h-3.5 text-emerald-400" /> : <EyeOff className="w-3.5 h-3.5 text-slate-500" />}
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteWatermark(wm.id)}
                        title="Delete watermark"
                        className="p-1.5 rounded hover:bg-red-900/40 text-rose-400"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
              {watermarks.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    onRemoveAllWatermarks();
                    onClose();
                  }}
                  className="w-full py-1.5 rounded-lg bg-red-600/20 border border-red-500/40 hover:bg-red-600/30 text-red-200 font-semibold"
                >
                  Remove All Watermarks
                </button>
              )}
            </div>
          )}

          {modal === 'extract' && (
            <>
              <label className="block space-y-1 text-slate-300">
                <span>Pages / Range (1–{pageCount}, e.g. 1-3, 5)</span>
                <input value={range} onChange={(e) => setRange(e.target.value)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" />
              </label>
              <div className="grid grid-cols-2 gap-2">
                <button onClick={() => setExtractMode('download')} className={`py-1.5 rounded-lg border ${extractMode === 'download' ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700'}`}>Download New PDF</button>
                <button onClick={() => setExtractMode('replace')} className={`py-1.5 rounded-lg border ${extractMode === 'replace' ? 'bg-amber-600 border-amber-400 text-white' : 'bg-slate-900 border-slate-700'}`}>Keep Only in Active</button>
              </div>
            </>
          )}

          {modal === 'move' && (
            <>
              <label className="block space-y-1 text-slate-300">
                <span>Pages to Move (1–{pageCount})</span>
                <input value={range} onChange={(e) => setRange(e.target.value)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" />
              </label>
              <label className="block space-y-1 text-slate-300">
                <span>Destination</span>
                <select value={moveTarget} onChange={(e) => setMoveTarget(e.target.value as typeof moveTarget)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5">
                  <option value="start">Beginning of Document</option>
                  <option value="end">End of Document</option>
                  <option value="before">Before Page...</option>
                  <option value="after">After Page...</option>
                </select>
              </label>
              {(moveTarget === 'before' || moveTarget === 'after') && (
                <input type="number" min={1} max={pageCount} value={moveDestPage} onChange={(e) => setMoveDestPage(Math.max(1, Math.min(pageCount, Number(e.target.value) || 1)))} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" />
              )}
            </>
          )}

          {modal === 'split' && (
            <label className="block space-y-1 text-slate-300">
              <span>Split Every N Pages ({pageCount} total → {Math.ceil(pageCount / Math.max(1, splitChunk))} file(s))</span>
              <input type="number" min={1} max={Math.max(1, pageCount)} value={splitChunk} onChange={(e) => setSplitChunk(Math.max(1, Number(e.target.value) || 1))} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" />
            </label>
          )}

          {modal === 'swap' && (
            <div className="grid grid-cols-2 gap-3">
              <label className="space-y-1 text-slate-300">
                <span>Page A</span>
                <input type="number" min={1} max={pageCount} value={swapA} onChange={(e) => setSwapA(Math.max(1, Math.min(pageCount, Number(e.target.value) || 1)))} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" />
              </label>
              <label className="space-y-1 text-slate-300">
                <span>Page B</span>
                <input type="number" min={1} max={pageCount} value={swapB} onChange={(e) => setSwapB(Math.max(1, Math.min(pageCount, Number(e.target.value) || 1)))} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" />
              </label>
            </div>
          )}

          {modal === 'rotate' && (
            <>
              <div className="grid grid-cols-3 gap-2">
                {([
                  [90, 'Right 90°'],
                  [-90, 'Left 90°'],
                  [180, 'Flip 180°'],
                ] as const).map(([deg, lbl]) => (
                  <button key={deg} onClick={() => setRotDeg(deg)} className={`py-2 rounded-lg border font-semibold ${rotDeg === deg ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700'}`}>{lbl}</button>
                ))}
              </div>
              <label className="block space-y-1 text-slate-300">
                <span>Apply To</span>
                <select value={rotScope} onChange={(e) => setRotScope(e.target.value as typeof rotScope)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5">
                  <option value="selected">Selected Pages ({selectedPages.length})</option>
                  <option value="current">Current Page ({activePage})</option>
                  <option value="all">All Pages ({pageCount})</option>
                  <option value="odd">Odd Pages Only</option>
                  <option value="even">Even Pages Only</option>
                </select>
              </label>
            </>
          )}

          {modal === 'crop' && (
            <>
              <div className="grid grid-cols-2 gap-2">
                <label className="text-slate-300">Top (pt)<input type="number" min={0} max={200} value={cropT} onChange={(e) => setCropT(Number(e.target.value) || 0)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Bottom (pt)<input type="number" min={0} max={200} value={cropB} onChange={(e) => setCropB(Number(e.target.value) || 0)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Left (pt)<input type="number" min={0} max={200} value={cropL} onChange={(e) => setCropL(Number(e.target.value) || 0)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Right (pt)<input type="number" min={0} max={200} value={cropR} onChange={(e) => setCropR(Number(e.target.value) || 0)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
              </div>
              <select value={cropScope} onChange={(e) => setCropScope(e.target.value as typeof cropScope)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5">
                <option value="all">All Pages ({pageCount})</option>
                <option value="selected">Selected Pages ({selectedPages.length})</option>
              </select>
            </>
          )}

          {modal === 'resize' && (
            <select value={resizePreset} onChange={(e) => setResizePreset(e.target.value)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-2">
              {Object.entries(PAGE_SIZE_PRESETS).map(([k, v]) => <option key={k} value={k}>{v.label} ({Math.round(v.w)}×{Math.round(v.h)}pt)</option>)}
            </select>
          )}

          {modal === 'watermark' && (
            <>
              <input value={wmText} onChange={(e) => setWmText(e.target.value)} placeholder="Watermark text (AR/EN/FR)..." className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" dir="auto" />
              <div className="grid grid-cols-3 gap-2">
                <label className="text-slate-300">Size<input type="number" min={14} max={96} value={wmSize} onChange={(e) => setWmSize(Number(e.target.value) || 42)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Angle°<input type="number" min={-90} max={90} value={wmAngle} onChange={(e) => setWmAngle(Number(e.target.value) || 0)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Opacity%<input type="number" min={5} max={90} value={wmOpacity} onChange={(e) => setWmOpacity(Number(e.target.value) || 24)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
              </div>
              <label className="flex items-center gap-2 text-slate-300">Color <input type="color" value={wmColor} onChange={(e) => setWmColor(e.target.value)} className="w-8 h-6 rounded bg-transparent border border-slate-700" /></label>
            </>
          )}

          {modal === 'background' && (
            <>
              <div className="grid grid-cols-2 gap-3">
                <label className="text-slate-300">Tint Color<input type="color" value={bgTint} onChange={(e) => setBgTint(e.target.value)} className="w-full h-8 mt-0.5 rounded bg-transparent border border-slate-700" /></label>
                <label className="text-slate-300">Tint Opacity %<input type="number" min={0} max={50} value={bgOpacity} onChange={(e) => setBgOpacity(Number(e.target.value) || 0)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1.5 text-white" /></label>
                <label className="text-slate-300">Border Color<input type="color" value={bgBorderColor} onChange={(e) => setBgBorderColor(e.target.value)} className="w-full h-8 mt-0.5 rounded bg-transparent border border-slate-700" /></label>
                <label className="text-slate-300">Border Width<input type="number" min={0} max={12} step={0.5} value={bgBorderWidth} onChange={(e) => setBgBorderWidth(Number(e.target.value) || 0)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1.5 text-white" /></label>
              </div>
            </>
          )}

          {modal === 'header-footer' && (
            <>
              <input value={hfHeader} onChange={(e) => setHfHeader(e.target.value)} placeholder="Header text (RTL / EN / FR)..." className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" dir="auto" />
              <input value={hfFooter} onChange={(e) => setHfFooter(e.target.value)} placeholder="Footer text (RTL / EN / FR)..." className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white" dir="auto" />
              <div className="flex items-center gap-3">
                <label className="text-slate-300 flex items-center gap-1">Color <input type="color" value={hfColor} onChange={(e) => setHfColor(e.target.value)} className="w-7 h-6 rounded bg-transparent border border-slate-700" /></label>
                <label className="text-slate-300 flex items-center gap-1">Size <input type="number" min={7} max={20} value={hfSize} onChange={(e) => setHfSize(Number(e.target.value) || 9)} className="w-14 bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5 text-white" /></label>
                <label className="text-slate-300 flex items-center gap-1.5"><input type="checkbox" checked={hfDivider} onChange={(e) => setHfDivider(e.target.checked)} /> Divider line</label>
              </div>
            </>
          )}

          {modal === 'bates' && (
            <>
              <div className="bg-slate-950 border border-slate-800 rounded-lg p-2 text-center">
                <div className="text-[10px] text-slate-400">Preview Stamp (Page 1)</div>
                <div className="text-base font-mono font-bold mt-0.5" style={{ color: batesColor === '#0F172A' ? '#93C5FD' : batesColor }}>{batesPreview}</div>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <label className="text-slate-300">Prefix<input value={batesPrefix} onChange={(e) => setBatesPrefix(e.target.value)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Suffix<input value={batesSuffix} onChange={(e) => setBatesSuffix(e.target.value)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Start #<input type="number" min={0} value={batesStart} onChange={(e) => setBatesStart(Number(e.target.value) || 1)} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
                <label className="text-slate-300">Digits<input type="number" min={1} max={10} value={batesDigits} onChange={(e) => setBatesDigits(Math.max(1, Number(e.target.value) || 6))} className="w-full mt-0.5 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-white" /></label>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <select value={batesPos} onChange={(e) => setBatesPos(e.target.value as typeof batesPos)} className="bg-slate-950 border border-slate-700 rounded px-2 py-1.5">
                  <option value="bottom-right">Bottom Right</option>
                  <option value="bottom-center">Bottom Center</option>
                  <option value="bottom-left">Bottom Left</option>
                  <option value="top-right">Top Right</option>
                  <option value="top-center">Top Center</option>
                  <option value="top-left">Top Left</option>
                </select>
                <div className="flex items-center gap-2">
                  <input type="color" value={batesColor} onChange={(e) => setBatesColor(e.target.value)} className="w-8 h-7 rounded bg-transparent border border-slate-700" />
                  <input type="number" min={7} max={20} value={batesSize} onChange={(e) => setBatesSize(Number(e.target.value) || 10)} className="w-14 bg-slate-950 border border-slate-700 rounded px-1.5 py-1 text-white" />
                </div>
              </div>
            </>
          )}

          {modal === 'page-numbers' && (
            <>
              <select value={pnFormat} onChange={(e) => setPnFormat(e.target.value as typeof pnFormat)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5">
                <option value="full">Page X of Y</option>
                <option value="short">X / Y</option>
                <option value="plain">X (Number Only)</option>
                <option value="ar">صفحة X من Y (Arabic)</option>
              </select>
              <div className="grid grid-cols-2 gap-2">
                <select value={pnPos} onChange={(e) => setPnPos(e.target.value as typeof pnPos)} className="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5">
                  <option value="bottom-center">Bottom Center</option>
                  <option value="bottom-right">Bottom Right</option>
                  <option value="top-right">Top Right</option>
                </select>
                <input type="number" min={1} value={pnStart} onChange={(e) => setPnStart(Math.max(1, Number(e.target.value) || 1))} placeholder="Start #" className="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-white" />
              </div>
            </>
          )}

          {modal === 'compress' && (
            <select value={compressPreset} onChange={(e) => setCompressPreset(e.target.value as CompressionPreset)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-2">
              <option value="streams-only">Lossless Object Streams</option>
              <option value="balanced">Balanced JPEG (1.35x)</option>
              <option value="compact">Compact JPEG (1.0x)</option>
              <option value="print">Print Quality (1.85x)</option>
            </select>
          )}
        </div>

        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2">
          <button onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700">{modal === 'manage-watermarks' ? 'Close' : 'Cancel'}</button>
          {modal !== 'manage-watermarks' && (
            <button
              onClick={submit}
              disabled={(modal === 'insert-text' && !insTextBody.trim()) || (modal === 'insert-rtf' && !rtfExtracted.trim())}
              className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-40 text-white font-semibold"
            >
              Apply
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
