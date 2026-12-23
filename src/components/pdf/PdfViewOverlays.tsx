import React, { useEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import { X, Play, Pause, Minus, Plus, ChevronLeft, ChevronRight, ZoomIn, ZoomOut } from 'lucide-react';
import { base64ToUint8Array } from '../../engines/pdfEngine';

export interface ViewGuide {
  id: string;
  axis: 'h' | 'v';
  ratio: number; // 0..1 across page
}

/* ---------- RULERS (top & left synchronized to PDF canvas size) ---------- */
export const PdfRulers: React.FC<{
  widthPx: number;
  heightPx: number;
  zoom: number;
  cursorPt: { xPt: number; yPt: number } | null;
  onAddGuide: (axis: 'h' | 'v', ratio: number) => void;
}> = ({ widthPx, heightPx, zoom, cursorPt, onAddGuide }) => {
  const ptPerPx = 1 / Math.max(0.1, zoom);
  const totalWPt = widthPx * ptPerPx;
  const totalHPt = heightPx * ptPerPx;
  const stepPt = zoom >= 1.5 ? 25 : zoom >= 0.7 ? 50 : 100;

  const hTicks: number[] = [];
  for (let p = 0; p <= totalWPt; p += stepPt) hTicks.push(p);
  const vTicks: number[] = [];
  for (let p = 0; p <= totalHPt; p += stepPt) vTicks.push(p);

  return (
    <>
      {/* Top Horizontal Ruler */}
      <div
        title="Click ruler to add a vertical alignment guide"
        onClick={(e) => {
          const r = e.currentTarget.getBoundingClientRect();
          if (r.width > 0) onAddGuide('v', Math.max(0.01, Math.min(0.99, (e.clientX - r.left) / r.width)));
        }}
        className="absolute -top-5 left-0 h-5 bg-[#0F172A]/95 border border-slate-600/80 select-none cursor-crosshair overflow-hidden z-30"
        style={{ width: widthPx }}
      >
        {hTicks.map((pt) => (
          <div
            key={pt}
            className="absolute bottom-0 border-l border-slate-400/70 text-[8px] font-mono text-slate-300 pl-0.5 leading-none"
            style={{ left: pt * zoom, height: pt % (stepPt * 2) === 0 ? '100%' : '50%' }}
          >
            {pt}
          </div>
        ))}
        {cursorPt && (
          <div
            className="absolute top-0 bottom-0 w-px bg-amber-400 pointer-events-none"
            style={{ left: cursorPt.xPt * zoom }}
          />
        )}
      </div>

      {/* Left Vertical Ruler */}
      <div
        title="Click ruler to add a horizontal alignment guide"
        onClick={(e) => {
          const r = e.currentTarget.getBoundingClientRect();
          if (r.height > 0) onAddGuide('h', Math.max(0.01, Math.min(0.99, (e.clientY - r.top) / r.height)));
        }}
        className="absolute top-0 -left-5 w-5 bg-[#0F172A]/95 border border-slate-600/80 select-none cursor-crosshair overflow-hidden z-30"
        style={{ height: heightPx }}
      >
        {vTicks.map((pt) => (
          <div
            key={pt}
            className="absolute right-0 border-t border-slate-400/70 text-[7px] font-mono text-slate-300 leading-none"
            style={{ top: pt * zoom, width: pt % (stepPt * 2) === 0 ? '100%' : '50%' }}
          >
            <span className="block -rotate-90 origin-top-left translate-y-4 translate-x-0.5">{pt}</span>
          </div>
        ))}
        {cursorPt && (
          <div
            className="absolute left-0 right-0 h-px bg-amber-400 pointer-events-none"
            style={{ top: cursorPt.yPt * zoom }}
          />
        )}
      </div>
    </>
  );
};

/* ---------- GRID + DRAGGABLE ALIGNMENT GUIDES ---------- */
export const PdfGridAndGuides: React.FC<{
  showGrid: boolean;
  showGuides: boolean;
  guides: ViewGuide[];
  zoom: number;
  onMoveGuide: (id: string, ratio: number) => void;
  onRemoveGuide: (id: string) => void;
}> = ({ showGrid, showGuides, guides, zoom, onMoveGuide, onRemoveGuide }) => {
  const wrapRef = useRef<HTMLDivElement>(null);
  const [draggingId, setDraggingId] = useState<string | null>(null);

  useEffect(() => {
    if (!draggingId) return;
    const onMove = (e: MouseEvent) => {
      const r = wrapRef.current?.getBoundingClientRect();
      if (!r) return;
      const g = guides.find((x) => x.id === draggingId);
      if (!g) return;
      const ratio =
        g.axis === 'v'
          ? Math.max(0, Math.min(1, (e.clientX - r.left) / Math.max(1, r.width)))
          : Math.max(0, Math.min(1, (e.clientY - r.top) / Math.max(1, r.height)));
      onMoveGuide(draggingId, ratio);
    };
    const onUp = () => setDraggingId(null);
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [draggingId, guides, onMoveGuide]);

  const cellPx = Math.max(14, Math.round(36 * zoom));

  return (
    <div ref={wrapRef} className="absolute inset-0 pointer-events-none z-20">
      {showGrid && (
        <div
          className="absolute inset-0 opacity-45"
          style={{
            backgroundImage:
              'linear-gradient(to right, rgba(37,99,235,0.45) 1px, transparent 1px), linear-gradient(to bottom, rgba(37,99,235,0.45) 1px, transparent 1px)',
            backgroundSize: `${cellPx}px ${cellPx}px`,
          }}
        />
      )}

      {showGuides &&
        guides.map((g) =>
          g.axis === 'v' ? (
            <div
              key={g.id}
              onMouseDown={(e) => {
                e.stopPropagation();
                setDraggingId(g.id);
              }}
              onDoubleClick={(e) => {
                e.stopPropagation();
                onRemoveGuide(g.id);
              }}
              title="Drag to reposition guide • Double-click to remove"
              className="absolute top-0 bottom-0 w-1.5 -translate-x-1/2 cursor-col-resize pointer-events-auto group"
              style={{ left: `${g.ratio * 100}%` }}
            >
              <div className="mx-auto w-px h-full bg-fuchsia-500/90 group-hover:bg-fuchsia-300 shadow-[0_0_2px_rgba(217,70,239,0.9)]" />
            </div>
          ) : (
            <div
              key={g.id}
              onMouseDown={(e) => {
                e.stopPropagation();
                setDraggingId(g.id);
              }}
              onDoubleClick={(e) => {
                e.stopPropagation();
                onRemoveGuide(g.id);
              }}
              title="Drag to reposition guide • Double-click to remove"
              className="absolute left-0 right-0 h-1.5 -translate-y-1/2 cursor-row-resize pointer-events-auto group"
              style={{ top: `${g.ratio * 100}%` }}
            >
              <div className="my-auto h-px w-full bg-fuchsia-500/90 group-hover:bg-fuchsia-300 shadow-[0_0_2px_rgba(217,70,239,0.9)]" />
            </div>
          )
        )}
    </div>
  );
};

/* ---------- FLOATING LOUPE MAGNIFIER ---------- */
export const PdfLoupeLens: React.FC<{
  sourceCanvas: HTMLCanvasElement | null;
  pos: { x: number; y: number; clientX: number; clientY: number } | null;
  magnification?: number;
}> = ({ sourceCanvas, pos, magnification = 2.5 }) => {
  const lensRef = useRef<HTMLCanvasElement>(null);
  const size = 160;

  useEffect(() => {
    if (!lensRef.current || !sourceCanvas || !pos) return;
    const ctx = lensRef.current.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, size, size);
    const srcSpan = size / magnification;
    ctx.imageSmoothingEnabled = true;
    ctx.drawImage(
      sourceCanvas,
      pos.x - srcSpan / 2,
      pos.y - srcSpan / 2,
      srcSpan,
      srcSpan,
      0,
      0,
      size,
      size
    );
    // Subtle crosshair
    ctx.strokeStyle = 'rgba(239,68,68,0.6)';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(size / 2, size / 2 - 8);
    ctx.lineTo(size / 2, size / 2 + 8);
    ctx.moveTo(size / 2 - 8, size / 2);
    ctx.lineTo(size / 2 + 8, size / 2);
    ctx.stroke();
  }, [sourceCanvas, pos, magnification]);

  if (!pos || !sourceCanvas) return null;

  return (
    <div
      className="fixed z-50 pointer-events-none rounded-full border-2 border-amber-400 shadow-2xl overflow-hidden bg-white"
      style={{
        width: size,
        height: size,
        left: Math.min(window.innerWidth - size - 16, pos.clientX + 24),
        top: Math.max(16, Math.min(window.innerHeight - size - 16, pos.clientY - size / 2)),
      }}
    >
      <canvas ref={lensRef} width={size} height={size} className="block" />
      <div className="absolute bottom-1 left-1/2 -translate-x-1/2 px-1.5 py-0.5 rounded bg-slate-950/80 text-[9px] text-amber-200 font-mono">
        {magnification.toFixed(1)}×
      </div>
    </div>
  );
};

/* ---------- FLOATING PAN & ZOOM NAVIGATOR ---------- */
export const PdfPanAndZoomWindow: React.FC<{
  thumbDataUrl: string | null;
  pageNumber: number;
  pageCount: number;
  zoom: number;
  viewportRatio: { x: number; y: number; w: number; h: number };
  onZoomChange: (z: number) => void;
  onJumpPage: (p: number) => void;
  onScrollToRatio: (rx: number, ry: number) => void;
  onClose: () => void;
}> = ({
  thumbDataUrl,
  pageNumber,
  pageCount,
  zoom,
  viewportRatio,
  onZoomChange,
  onJumpPage,
  onScrollToRatio,
  onClose,
}) => {
  const handleJump = (e: React.MouseEvent<HTMLDivElement>) => {
    const r = e.currentTarget.getBoundingClientRect();
    if (!r.width || !r.height) return;
    onScrollToRatio(
      Math.max(0, Math.min(1, (e.clientX - r.left) / r.width)),
      Math.max(0, Math.min(1, (e.clientY - r.top) / r.height))
    );
  };

  return (
    <div className="fixed bottom-5 right-5 z-40 w-52 rounded-xl bg-[#0B1222]/95 border border-slate-600 shadow-2xl overflow-hidden text-xs backdrop-blur">
      <div className="px-2.5 py-1.5 bg-slate-900 border-b border-slate-800 flex items-center justify-between">
        <span className="font-bold text-slate-200 text-[11px]">Pan &amp; Zoom</span>
        <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-3.5 h-3.5" /></button>
      </div>
      <div className="p-2.5 space-y-2">
        <div
          onClick={handleJump}
          onMouseMove={(e) => {
            if (e.buttons === 1) handleJump(e);
          }}
          className="relative bg-slate-950 border border-slate-700 rounded overflow-hidden cursor-crosshair flex items-center justify-center min-h-[120px]"
        >
          {thumbDataUrl ? (
            <img src={thumbDataUrl} alt={`Page ${pageNumber}`} draggable={false} className="w-full block select-none" />
          ) : (
            <span className="text-[10px] text-slate-500">Page {pageNumber}</span>
          )}
          <div
            className="absolute border-2 border-rose-500 bg-rose-500/15 pointer-events-none"
            style={{
              left: `${viewportRatio.x * 100}%`,
              top: `${viewportRatio.y * 100}%`,
              width: `${Math.min(100, viewportRatio.w * 100)}%`,
              height: `${Math.min(100, viewportRatio.h * 100)}%`,
            }}
          />
        </div>
        <div className="flex items-center gap-1">
          <button onClick={() => onZoomChange(Math.max(0.25, Number((zoom - 0.15).toFixed(2))))} className="p-1 rounded bg-slate-800 hover:bg-slate-700">
            <Minus className="w-3 h-3" />
          </button>
          <input
            type="range"
            min={25}
            max={400}
            value={Math.round(zoom * 100)}
            onChange={(e) => onZoomChange(Number(e.target.value) / 100)}
            className="flex-1 accent-blue-500"
          />
          <button onClick={() => onZoomChange(Math.min(4, Number((zoom + 0.15).toFixed(2))))} className="p-1 rounded bg-slate-800 hover:bg-slate-700">
            <Plus className="w-3 h-3" />
          </button>
        </div>
        <div className="flex items-center justify-between text-[10px] text-slate-300">
          <button onClick={() => onJumpPage(Math.max(1, pageNumber - 1))} disabled={pageNumber <= 1} className="p-1 rounded bg-slate-800 disabled:opacity-35">
            <ChevronLeft className="w-3 h-3" />
          </button>
          <span className="font-mono">{pageNumber}/{pageCount} • {Math.round(zoom * 100)}%</span>
          <button onClick={() => onJumpPage(Math.min(pageCount, pageNumber + 1))} disabled={pageNumber >= pageCount} className="p-1 rounded bg-slate-800 disabled:opacity-35">
            <ChevronRight className="w-3 h-3" />
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------- PAGE SIZE / POSITION HUD ---------- */
export const PdfPageSizeBadge: React.FC<{
  widthPt: number;
  heightPt: number;
  zoom: number;
  viewRotation: number;
  cursorPt: { xPt: number; yPt: number } | null;
}> = ({ widthPt, heightPt, zoom, viewRotation, cursorPt }) => {
  const wMm = (widthPt * 25.4) / 72;
  const hMm = (heightPt * 25.4) / 72;
  return (
    <div className="fixed bottom-4 left-4 z-40 px-3 py-1.5 rounded-lg bg-[#0B1222]/92 border border-slate-600/80 shadow-xl text-[10px] font-mono text-slate-200 flex items-center gap-3 backdrop-blur pointer-events-none">
      <span>Size: {Math.round(wMm)} × {Math.round(hMm)} mm ({Math.round(widthPt)} × {Math.round(heightPt)} pt)</span>
      <span>Zoom: {Math.round(zoom * 100)}%</span>
      {viewRotation !== 0 && <span>Rot: {viewRotation}°</span>}
      {cursorPt && (
        <span className="text-amber-300">
          X: {cursorPt.xPt.toFixed(0)}pt Y: {cursorPt.yPt.toFixed(0)}pt
        </span>
      )}
    </div>
  );
};

/* ---------- AUTOSCROLL FLOATING BAR ---------- */
export const PdfAutoscrollBar: React.FC<{
  speed: number;
  paused: boolean;
  onTogglePause: () => void;
  onSpeedChange: (speed: number) => void;
  onStop: () => void;
}> = ({ speed, paused, onTogglePause, onSpeedChange, onStop }) => (
  <div className="fixed bottom-4 left-1/2 -translate-x-1/2 z-40 px-3 py-1.5 rounded-full bg-[#0B1222]/95 border border-sky-500/60 shadow-2xl flex items-center gap-2 text-xs text-slate-100 backdrop-blur">
    <button onClick={onTogglePause} className="p-1 rounded-full bg-sky-600 hover:bg-sky-500 text-white">
      {paused ? <Play className="w-3 h-3" /> : <Pause className="w-3 h-3" />}
    </button>
    <span className="text-[11px] font-semibold">Autoscroll</span>
    <input
      type="range"
      min={1}
      max={10}
      value={speed}
      onChange={(e) => onSpeedChange(Number(e.target.value))}
      className="w-24 accent-sky-400"
    />
    <span className="text-[10px] font-mono text-sky-300 w-5">{speed}×</span>
    <button onClick={onStop} className="text-slate-400 hover:text-white ml-1"><X className="w-3.5 h-3.5" /></button>
  </div>
);

/* ---------- INDEPENDENT SPLIT PDF PANE ---------- */
export const PdfSplitPane: React.FC<{
  pdfBase64: string;
  pageCount: number;
  initialPage: number;
  viewRotation: number;
  transparencyGrid: boolean;
  thinLines: boolean;
  onClose: () => void;
}> = ({ pdfBase64, pageCount, initialPage, viewRotation, transparencyGrid, thinLines, onClose }) => {
  const [splitPage, setSplitPage] = useState(initialPage);
  const [splitZoom, setSplitZoom] = useState(0.95);
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    setSplitPage((p) => Math.max(1, Math.min(pageCount, p)));
  }, [pageCount]);

  useEffect(() => {
    if (!pdfBase64 || !canvasRef.current) return;
    let cancelled = false;
    (async () => {
      try {
        const pdf = await pdfjsLib.getDocument({ data: base64ToUint8Array(pdfBase64) }).promise;
        if (cancelled) return;
        const page = await pdf.getPage(Math.max(1, Math.min(pdf.numPages, splitPage)));
        const vp = page.getViewport({ scale: splitZoom, rotation: (page.rotate + viewRotation) % 360 });
        const canvas = canvasRef.current;
        if (!canvas || cancelled) return;
        canvas.width = Math.max(1, Math.floor(vp.width));
        canvas.height = Math.max(1, Math.floor(vp.height));
        const ctx = canvas.getContext('2d')!;
        if (transparencyGrid) {
          ctx.clearRect(0, 0, canvas.width, canvas.height);
        } else {
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
        }
        await page.render({ canvasContext: ctx, canvas, viewport: vp }).promise;
      } catch {
        // Ignore transient cancel/render errors
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [pdfBase64, splitPage, splitZoom, viewRotation, transparencyGrid]);

  return (
    <div className="flex-1 flex flex-col min-w-0 min-h-0 border-slate-700 bg-[#060A12] overflow-hidden">
      <div className="px-2.5 py-1 bg-[#0D1526] border-b border-slate-800 flex items-center justify-between text-[11px] shrink-0">
        <div className="flex items-center gap-1.5">
          <span className="font-semibold text-sky-300">Split View</span>
          <button onClick={() => setSplitPage((p) => Math.max(1, p - 1))} disabled={splitPage <= 1} className="p-0.5 rounded bg-slate-800 disabled:opacity-35">
            <ChevronLeft className="w-3 h-3" />
          </button>
          <span className="font-mono text-slate-200">{splitPage}/{pageCount}</span>
          <button onClick={() => setSplitPage((p) => Math.min(pageCount, p + 1))} disabled={splitPage >= pageCount} className="p-0.5 rounded bg-slate-800 disabled:opacity-35">
            <ChevronRight className="w-3 h-3" />
          </button>
        </div>
        <div className="flex items-center gap-1">
          <button onClick={() => setSplitZoom((z) => Math.max(0.4, Number((z - 0.15).toFixed(2))))} className="p-0.5 rounded bg-slate-800">
            <ZoomOut className="w-3 h-3" />
          </button>
          <span className="font-mono text-[10px] w-9 text-center">{Math.round(splitZoom * 100)}%</span>
          <button onClick={() => setSplitZoom((z) => Math.min(3, Number((z + 0.15).toFixed(2))))} className="p-0.5 rounded bg-slate-800">
            <ZoomIn className="w-3 h-3" />
          </button>
          <button onClick={onClose} className="p-0.5 rounded hover:bg-slate-800 text-slate-400 hover:text-white ml-1">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>
      <div className="flex-1 overflow-auto flex items-start justify-center p-4">
        <div
          className="shadow-xl rounded-sm overflow-hidden shrink-0"
          style={
            transparencyGrid
              ? {
                  backgroundImage:
                    'linear-gradient(45deg, #cbd5e1 25%, transparent 25%), linear-gradient(-45deg, #cbd5e1 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #cbd5e1 75%), linear-gradient(-45deg, transparent 75%, #cbd5e1 75%)',
                  backgroundSize: '16px 16px',
                  backgroundPosition: '0 0, 0 8px, 8px -8px, -8px 0px',
                  backgroundColor: '#f8fafc',
                }
              : { backgroundColor: '#FFFFFF' }
          }
        >
          <canvas
            ref={canvasRef}
            className="block"
            style={thinLines ? { filter: 'contrast(1.12) saturate(0.95)' } : undefined}
          />
        </div>
      </div>
    </div>
  );
};

/* ---------- MULTI-PAGE DISPLAY GALLERY (Continuous / Two-Page / Two-Page Continuous) ---------- */
export const PdfMultiPageCanvas: React.FC<{
  pdfBase64: string;
  pageCount: number;
  activePage: number;
  layout: 'continuous' | 'two-page' | 'two-page-continuous';
  showCoverPage: boolean;
  showPageGaps: boolean;
  zoom: number;
  viewRotation: number;
  transparencyGrid: boolean;
  thinLines: boolean;
  onSelectPage: (page: number) => void;
}> = ({
  pdfBase64,
  pageCount,
  activePage,
  layout,
  showCoverPage,
  showPageGaps,
  zoom,
  viewRotation,
  transparencyGrid,
  thinLines,
  onSelectPage,
}) => {
  const [rendered, setRendered] = useState<Record<number, string>>({});

  const visiblePages = React.useMemo(() => {
    if (layout === 'two-page') {
      if (showCoverPage) {
        if (activePage === 1) return [1];
        const evenStart = activePage % 2 === 0 ? activePage : activePage - 1;
        return [evenStart, ...(evenStart + 1 <= pageCount ? [evenStart + 1] : [])];
      }
      const pairStart = activePage % 2 === 1 ? activePage : activePage - 1;
      return [pairStart, ...(pairStart + 1 <= pageCount ? [pairStart + 1] : [])];
    }
    return Array.from({ length: pageCount }, (_, i) => i + 1);
  }, [layout, activePage, pageCount, showCoverPage]);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const pdf = await pdfjsLib.getDocument({ data: base64ToUint8Array(pdfBase64) }).promise;
        const map: Record<number, string> = {};
        const renderScale = Math.min(1.8, Math.max(0.55, zoom));
        for (const p of visiblePages) {
          if (cancelled || p > pdf.numPages) break;
          const page = await pdf.getPage(p);
          const vp = page.getViewport({ scale: renderScale, rotation: (page.rotate + viewRotation) % 360 });
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.floor(vp.width));
          canvas.height = Math.max(1, Math.floor(vp.height));
          const ctx = canvas.getContext('2d')!;
          if (!transparencyGrid) {
            ctx.fillStyle = '#FFFFFF';
            ctx.fillRect(0, 0, canvas.width, canvas.height);
          }
          await page.render({ canvasContext: ctx, canvas, viewport: vp }).promise;
          map[p] = canvas.toDataURL('image/png');
        }
        if (!cancelled) setRendered(map);
      } catch {
        // Ignore transient errors
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [pdfBase64, visiblePages, zoom, viewRotation, transparencyGrid]);

  const checkerStyle: React.CSSProperties = transparencyGrid
    ? {
        backgroundImage:
          'linear-gradient(45deg, #cbd5e1 25%, transparent 25%), linear-gradient(-45deg, #cbd5e1 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #cbd5e1 75%), linear-gradient(-45deg, transparent 75%, #cbd5e1 75%)',
        backgroundSize: '16px 16px',
        backgroundPosition: '0 0, 0 8px, 8px -8px, -8px 0px',
        backgroundColor: '#f8fafc',
      }
    : { backgroundColor: '#FFFFFF' };

  if (layout === 'continuous') {
    return (
      <div className={`flex flex-col items-center ${showPageGaps ? 'gap-5' : 'gap-0'}`}>
        {visiblePages.map((p) => (
          <div
            key={p}
            onClick={() => onSelectPage(p)}
            style={checkerStyle}
            className={`relative shadow-2xl rounded-sm overflow-hidden cursor-pointer border-2 transition ${
              activePage === p ? 'border-blue-500' : 'border-transparent hover:border-slate-500'
            }`}
          >
            {rendered[p] ? (
              <img src={rendered[p]} alt={`Page ${p}`} className="block" style={thinLines ? { filter: 'contrast(1.12)' } : undefined} />
            ) : (
              <div className="w-[460px] h-[640px] flex items-center justify-center text-slate-500 text-xs">Loading page {p}...</div>
            )}
            <span className="absolute bottom-1.5 right-2 px-1.5 py-0.5 rounded bg-slate-950/75 text-[9px] text-slate-200 font-mono">{p}</span>
          </div>
        ))}
      </div>
    );
  }

  // Two-page & Two-page continuous: build spread rows respecting showCoverPage
  const rows: number[][] = [];
  if (showCoverPage && visiblePages[0] === 1 && visiblePages.length > 1) {
    rows.push([1]);
    for (let i = 1; i < visiblePages.length; i += 2) {
      rows.push(visiblePages.slice(i, i + 2));
    }
  } else {
    for (let i = 0; i < visiblePages.length; i += 2) {
      rows.push(visiblePages.slice(i, i + 2));
    }
  }

  return (
    <div className={`flex flex-col items-center ${showPageGaps ? 'gap-6' : 'gap-0'}`}>
      {rows.map((pair, rIdx) => (
        <div key={rIdx} className={`flex items-start justify-center ${showPageGaps ? 'gap-4' : 'gap-0'}`}>
          {pair.map((p) => (
            <div
              key={p}
              onClick={() => onSelectPage(p)}
              style={checkerStyle}
              className={`relative shadow-2xl rounded-sm overflow-hidden cursor-pointer border-2 transition ${
                activePage === p ? 'border-blue-500' : 'border-transparent hover:border-slate-500'
              }`}
            >
              {rendered[p] ? (
                <img src={rendered[p]} alt={`Page ${p}`} className="block" style={thinLines ? { filter: 'contrast(1.12)' } : undefined} />
              ) : (
                <div className="w-[380px] h-[540px] flex items-center justify-center text-slate-500 text-xs">Page {p}...</div>
              )}
              <span className="absolute bottom-1.5 right-2 px-1.5 py-0.5 rounded bg-slate-950/75 text-[9px] text-slate-200 font-mono">{p}</span>
            </div>
          ))}
        </div>
      ))}
    </div>
  );
};
