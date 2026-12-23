import React, { useEffect, useRef, useState } from 'react';
import {
  Hand,
  TextCursorInput,
  Wrench,
  ChevronDown,
  SkipBack,
  ChevronLeft,
  ChevronRight,
  SkipForward,
  ArrowLeftCircle,
  ArrowRightCircle,
  Maximize2,
  MoveHorizontal,
  Scan,
  ZoomIn,
  ZoomOut,
  Search,
  MoveVertical,
  PanelBottom,
  RotateCw,
  RotateCcw,
  File,
  Rows2,
  Columns2,
  LayoutGrid,
  BookOpen,
  Ruler,
  Grid3x3,
  Crosshair,
  Spline,
  SquareSplitVertical,
  Sparkles,
  ChevronsUpDown,
  PanelsTopLeft,
  PanelLeft,
  FolderArchive,
  Camera,
  SquarePen,
  Minimize2,
  GitCompare,
  ArrowDownUp,
  Info,
  Eye,
  EyeOff,
} from 'lucide-react';

export type PageDisplayLayout = 'single' | 'continuous' | 'two-page' | 'two-page-continuous';
export type SplitViewMode = 'none' | 'horizontal' | 'vertical';
export type ViewZoomTool = 'none' | 'zoom-marquee' | 'continuous-zoom';

export interface PdfViewSettings {
  viewRotation: number; // 0, 90, 180, 270 (view-only, non-destructive)
  layout: PageDisplayLayout;
  showCoverPage: boolean;
  showPageGaps: boolean;
  rulers: boolean;
  grid: boolean;
  guides: boolean;
  thinLines: boolean;
  transparencyGrid: boolean;
  pageSizePos: boolean;
  split: SplitViewMode;
  pageTransitions: boolean;
  autoscroll: boolean;
  autoscrollSpeed: number; // 1..10
  loupe: boolean;
  panAndZoom: boolean;
  zoomTool: ViewZoomTool;
  showTabStrip: boolean;
}

export const DEFAULT_VIEW_SETTINGS: PdfViewSettings = {
  viewRotation: 0,
  layout: 'single',
  showCoverPage: false,
  showPageGaps: true,
  rulers: false,
  grid: false,
  guides: false,
  thinLines: false,
  transparencyGrid: false,
  pageSizePos: false,
  split: 'none',
  pageTransitions: true,
  autoscroll: false,
  autoscrollSpeed: 3,
  loupe: false,
  panAndZoom: false,
  zoomTool: 'none',
  showTabStrip: true,
};

interface PdfViewRibbonProps {
  pageNumber: number;
  pageCount: number;
  zoom: number;
  activeTool: 'hand' | 'select-text' | 'snapshot' | 'edit-all';
  canGoBack: boolean;
  canGoForward: boolean;
  settings: PdfViewSettings;
  activeSidebar: string | null;
  onUpdateSettings: (patch: Partial<PdfViewSettings>) => void;
  onJumpPage: (page: number) => void;
  onPrevView: () => void;
  onNextView: () => void;
  onZoomChange: (zoom: number) => void;
  onFitPage: () => void;
  onFitWidth: () => void;
  onFitVisible: () => void;
  onSelectTool: (tool: 'hand' | 'select-text' | 'snapshot' | 'edit-all') => void;
  onToggleSidebar: (panel: 'pages' | 'bookmarks' | 'comments' | 'objects' | 'links' | 'properties') => void;
  onSwitchStudioTab: (tab: 'home' | 'view' | 'comment' | 'protect' | 'forms' | 'organize' | 'convert' | 'share' | 'review' | 'bookmarks' | 'help' | 'edit' | 'agents' | 'visuals' | 'ocr') => void;
  onOpenCompress: () => void;
  onRepairPdf: () => void;
  onReversePages: () => void;
  onComparePdf: () => void;
  onOpenQc: () => void;
}

const ZOOM_PRESETS = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3, 4];

export const PdfViewRibbon: React.FC<PdfViewRibbonProps> = ({
  pageNumber,
  pageCount,
  zoom,
  activeTool,
  canGoBack,
  canGoForward,
  settings,
  activeSidebar,
  onUpdateSettings,
  onJumpPage,
  onPrevView,
  onNextView,
  onZoomChange,
  onFitPage,
  onFitWidth,
  onFitVisible,
  onSelectTool,
  onToggleSidebar,
  onSwitchStudioTab,
  onOpenCompress,
  onRepairPdf,
  onReversePages,
  onComparePdf,
  onOpenQc,
}) => {
  const [openMenu, setOpenMenu] = useState<string | null>(null);
  const [pageDraft, setPageDraft] = useState(String(pageNumber));
  const rootRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    setPageDraft(String(pageNumber));
  }, [pageNumber]);

  useEffect(() => {
    const onDown = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, []);

  const toggleMenu = (id: string) => setOpenMenu((cur) => (cur === id ? null : id));
  const closeThen = (fn: () => void) => {
    setOpenMenu(null);
    fn();
  };

  const idleCls = 'bg-transparent border-transparent text-slate-200 hover:bg-slate-800/80 hover:border-slate-700';
  const activeCls = 'bg-amber-500/20 border-amber-400/70 text-amber-100';

  const bigBtn = (active = false) =>
    `relative flex flex-col items-center justify-center px-2 py-1.5 rounded-lg border text-[10px] leading-tight min-w-[54px] h-[58px] transition ${
      active ? activeCls : idleCls
    }`;

  const smallBtn = (active = false) =>
    `flex items-center gap-1.5 px-1.5 py-1 rounded border text-[11px] whitespace-nowrap transition ${
      active ? activeCls : idleCls
    }`;

  const miniIconBtn = (active = false) =>
    `p-1 rounded border transition flex items-center justify-center ${
      active ? activeCls : idleCls
    }`;

  const groupWrap = (label: string, children: React.ReactNode) => (
    <div className="flex flex-col justify-between px-2 border-r border-slate-800/90 last:border-r-0 shrink-0">
      <div className="flex items-center gap-1 min-h-[58px]">{children}</div>
      <div className="text-[9px] uppercase tracking-wider text-slate-500 text-center pt-0.5 font-semibold select-none">
        {label}
      </div>
    </div>
  );

  const commitPageDraft = () => {
    const parsed = parseInt(pageDraft, 10);
    if (!Number.isNaN(parsed)) {
      onJumpPage(Math.max(1, Math.min(pageCount, parsed)));
    } else {
      setPageDraft(String(pageNumber));
    }
  };

  const rotateViewBy = (delta: number) => {
    const next = (((settings.viewRotation + delta) % 360) + 360) % 360;
    onUpdateSettings({ viewRotation: next });
  };

  return (
    <div
      ref={rootRef}
      className="shrink-0 bg-[#0A1120] border-b border-slate-800 flex items-stretch overflow-x-auto px-1.5 py-1.5 gap-0.5"
    >
      {/* 1. TOOLS */}
      {groupWrap(
        'Tools',
        <div className="flex flex-col gap-0.5">
          <button
            onClick={() => {
              onUpdateSettings({ zoomTool: 'none' });
              onSelectTool('hand');
            }}
            className={smallBtn(activeTool === 'hand' && settings.zoomTool === 'none')}
          >
            <Hand className="w-3.5 h-3.5 text-amber-200" /> Hand
          </button>
          <button
            onClick={() => {
              onUpdateSettings({ zoomTool: 'none' });
              onSelectTool('select-text');
            }}
            className={smallBtn(activeTool === 'select-text' && settings.zoomTool === 'none')}
          >
            <TextCursorInput className="w-3.5 h-3.5 text-sky-300" /> Select Text
          </button>
          <div className="relative">
            <button onClick={() => toggleMenu('other')} className={smallBtn(openMenu === 'other')}>
              <Wrench className="w-3.5 h-3.5 text-slate-300" /> Other Tools <ChevronDown className="w-2.5 h-2.5 opacity-70" />
            </button>
            {openMenu === 'other' && (
              <div className="absolute left-0 top-full mt-1 w-56 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => onSelectTool('snapshot'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Camera className="w-3.5 h-3.5 text-sky-400" /> Snapshot Area
                </button>
                <button onClick={() => closeThen(() => onSelectTool('edit-all'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <SquarePen className="w-3.5 h-3.5 text-amber-300" /> Edit Content Tool
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button onClick={() => closeThen(onOpenCompress)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Minimize2 className="w-3.5 h-3.5 text-emerald-400" /> Compress PDF...
                </button>
                <button onClick={() => closeThen(onComparePdf)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <GitCompare className="w-3.5 h-3.5 text-purple-400" /> Compare With PDF...
                </button>
                <button onClick={() => closeThen(onReversePages)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <ArrowDownUp className="w-3.5 h-3.5 text-cyan-400" /> Reverse Page Order
                </button>
                <button onClick={() => closeThen(onRepairPdf)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Wrench className="w-3.5 h-3.5 text-amber-400" /> Repair PDF
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* 2. GO TO */}
      {groupWrap(
        'Go To',
        <div className="flex flex-col gap-0.5">
          <div className="flex items-center gap-0.5">
            <button onClick={() => onJumpPage(1)} disabled={pageNumber <= 1} title="First Page" className={`${miniIconBtn(false)} disabled:opacity-35`}>
              <SkipBack className="w-3.5 h-3.5 text-sky-400" />
            </button>
            <button onClick={() => onJumpPage(Math.max(1, pageNumber - 1))} disabled={pageNumber <= 1} title="Previous Page" className={`${miniIconBtn(false)} disabled:opacity-35`}>
              <ChevronLeft className="w-3.5 h-3.5 text-sky-400" />
            </button>
            <div className="flex items-center bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5 gap-1">
              <input
                value={pageDraft}
                onChange={(e) => setPageDraft(e.target.value.replace(/[^\d]/g, ''))}
                onBlur={commitPageDraft}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') commitPageDraft();
                }}
                aria-label="Current page"
                className="w-8 bg-transparent text-right text-[11px] font-semibold text-white outline-none"
              />
              <span className="text-[10px] text-slate-400">/ {pageCount}</span>
            </div>
            <button onClick={() => onJumpPage(Math.min(pageCount, pageNumber + 1))} disabled={pageNumber >= pageCount} title="Next Page" className={`${miniIconBtn(false)} disabled:opacity-35`}>
              <ChevronRight className="w-3.5 h-3.5 text-sky-400" />
            </button>
            <button onClick={() => onJumpPage(pageCount)} disabled={pageNumber >= pageCount} title="Last Page" className={`${miniIconBtn(false)} disabled:opacity-35`}>
              <SkipForward className="w-3.5 h-3.5 text-sky-400" />
            </button>
          </div>
          <button
            onClick={onPrevView}
            disabled={!canGoBack}
            className={`${smallBtn(false)} disabled:opacity-35`}
            title="Go back to previous view (Alt+Left)"
          >
            <ArrowLeftCircle className="w-3.5 h-3.5 text-emerald-400" /> Previous View
          </button>
          <button
            onClick={onNextView}
            disabled={!canGoForward}
            className={`${smallBtn(false)} disabled:opacity-35`}
            title="Go forward to next view (Alt+Right)"
          >
            <ArrowRightCircle className="w-3.5 h-3.5 text-emerald-400" /> Next View
          </button>
        </div>
      )}

      {/* 3. ZOOM */}
      {groupWrap(
        'Zoom',
        <>
          <button onClick={() => onZoomChange(1)} className={bigBtn(Math.abs(zoom - 1) < 0.01)} title="Actual Size (100%)">
            <div className="px-1.5 py-0.5 rounded border border-sky-400/60 bg-sky-500/10 text-[10px] font-bold text-sky-300 mb-0.5">
              1:1
            </div>
            <span>Actual<br />Size</span>
          </button>

          <div className="flex flex-col gap-0.5">
            <button onClick={onFitPage} className={smallBtn(false)}>
              <Maximize2 className="w-3.5 h-3.5 text-sky-300" /> Fit Page
            </button>
            <button onClick={onFitWidth} className={smallBtn(false)}>
              <MoveHorizontal className="w-3.5 h-3.5 text-sky-300" /> Fit Width
            </button>
            <button onClick={onFitVisible} className={smallBtn(false)}>
              <Scan className="w-3.5 h-3.5 text-amber-300" /> Fit Visible
            </button>
          </div>

          <div className="flex flex-col gap-0.5">
            <div className="relative">
              <button
                onClick={() => toggleMenu('zoom')}
                className="flex items-center justify-between gap-2 px-2 py-0.5 rounded bg-slate-950 border border-slate-700 text-[11px] font-semibold text-white min-w-[74px]"
              >
                <span>{Math.round(zoom * 100)}%</span>
                <ChevronDown className="w-3 h-3 text-slate-400" />
              </button>
              {openMenu === 'zoom' && (
                <div className="absolute left-0 top-full mt-1 w-28 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  {ZOOM_PRESETS.map((z) => (
                    <button
                      key={z}
                      onClick={() => closeThen(() => onZoomChange(z))}
                      className={`w-full px-2 py-1 rounded text-left hover:bg-slate-800 ${Math.abs(zoom - z) < 0.01 ? 'bg-blue-600/30 text-blue-200 font-bold' : ''}`}
                    >
                      {Math.round(z * 100)}%
                    </button>
                  ))}
                </div>
              )}
            </div>
            <button onClick={() => onZoomChange(Math.min(4, Number((zoom + 0.2).toFixed(2))))} className={smallBtn(false)}>
              <ZoomIn className="w-3.5 h-3.5 text-sky-400" /> Zoom In
            </button>
            <button onClick={() => onZoomChange(Math.max(0.25, Number((zoom - 0.2).toFixed(2))))} className={smallBtn(false)}>
              <ZoomOut className="w-3.5 h-3.5 text-sky-400" /> Zoom Out
            </button>
          </div>

          <button
            onClick={() =>
              onUpdateSettings({
                zoomTool: settings.zoomTool === 'zoom-marquee' ? 'none' : 'zoom-marquee',
              })
            }
            className={bigBtn(settings.zoomTool === 'zoom-marquee')}
            title="Click to zoom in, Shift+click to zoom out, or drag a rectangle to zoom"
          >
            <Search className="w-5 h-5 mb-0.5 text-sky-400" />
            <span>Zoom<br />In/Out</span>
          </button>

          <div className="flex flex-col gap-0.5">
            <button
              onClick={() =>
                onUpdateSettings({
                  zoomTool: settings.zoomTool === 'continuous-zoom' ? 'none' : 'continuous-zoom',
                })
              }
              className={smallBtn(settings.zoomTool === 'continuous-zoom')}
              title="Drag vertically on the canvas to smoothly zoom in/out"
            >
              <MoveVertical className="w-3.5 h-3.5 text-sky-300" /> Continuous Zoom
            </button>
            <button
              onClick={() => onUpdateSettings({ loupe: !settings.loupe })}
              className={smallBtn(settings.loupe)}
              title="Floating magnifying lens following your cursor"
            >
              <Search className="w-3.5 h-3.5 text-amber-300" /> Loupe
            </button>
            <button
              onClick={() => onUpdateSettings({ panAndZoom: !settings.panAndZoom })}
              className={smallBtn(settings.panAndZoom)}
              title="Open floating Pan & Zoom navigator window"
            >
              <PanelBottom className="w-3.5 h-3.5 text-emerald-300" /> Pan and Zoom
            </button>
          </div>
        </>
      )}

      {/* 4. PAGE DISPLAY */}
      {groupWrap(
        'Page Display',
        <>
          <div className="relative">
            <button onClick={() => toggleMenu('rotate-view')} className={bigBtn(openMenu === 'rotate-view' || settings.viewRotation !== 0)} title="Rotate View (Non-destructive)">
              <RotateCw className="w-5 h-5 mb-0.5 text-emerald-400" />
              <span className="flex items-center gap-0.5">Rotate<br />View <ChevronDown className="w-2.5 h-2.5" /></span>
              {settings.viewRotation !== 0 && (
                <span className="absolute -top-0.5 -right-0.5 text-[8px] bg-emerald-600 text-white px-1 rounded">{settings.viewRotation}°</span>
              )}
            </button>
            {openMenu === 'rotate-view' && (
              <div className="absolute left-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => rotateViewBy(90))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <RotateCw className="w-3.5 h-3.5 text-emerald-400" /> Rotate Clockwise 90°
                </button>
                <button onClick={() => closeThen(() => rotateViewBy(-90))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <RotateCcw className="w-3.5 h-3.5 text-sky-400" /> Rotate Counterclockwise 90°
                </button>
                <button onClick={() => closeThen(() => rotateViewBy(180))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <RotateCw className="w-3.5 h-3.5 text-amber-400" /> Rotate 180°
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button onClick={() => closeThen(() => onUpdateSettings({ viewRotation: 0 }))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left text-slate-300">
                  Reset View Rotation (0°)
                </button>
              </div>
            )}
          </div>

          {/* Page layout mini-grid */}
          <div className="grid grid-cols-4 gap-0.5 px-1 border-r border-slate-800/80 pr-1.5">
            <button
              onClick={() => onUpdateSettings({ layout: 'single' })}
              title="Single Page View"
              className={miniIconBtn(settings.layout === 'single')}
            >
              <File className="w-4 h-4 text-slate-200" />
            </button>
            <button
              onClick={() => onUpdateSettings({ layout: 'continuous' })}
              title="Continuous View"
              className={miniIconBtn(settings.layout === 'continuous')}
            >
              <Rows2 className="w-4 h-4 text-amber-200" />
            </button>
            <button
              onClick={() => onUpdateSettings({ layout: 'two-page' })}
              title="Two Page View"
              className={miniIconBtn(settings.layout === 'two-page')}
            >
              <Columns2 className="w-4 h-4 text-sky-300" />
            </button>
            <button
              onClick={() => onUpdateSettings({ layout: 'two-page-continuous' })}
              title="Two Page Continuous"
              className={miniIconBtn(settings.layout === 'two-page-continuous')}
            >
              <LayoutGrid className="w-4 h-4 text-emerald-300" />
            </button>
            <button
              onClick={() => onUpdateSettings({ showCoverPage: !settings.showCoverPage })}
              title="Show Cover Page During Two-Page View"
              className={miniIconBtn(settings.showCoverPage)}
            >
              <BookOpen className="w-4 h-4 text-purple-300" />
            </button>
            <button
              onClick={() => onUpdateSettings({ showPageGaps: !settings.showPageGaps })}
              title="Toggle Gaps Between Pages"
              className={miniIconBtn(settings.showPageGaps)}
            >
              <SquareSplitVertical className="w-4 h-4 text-slate-300" />
            </button>
            <button
              onClick={() => onUpdateSettings({ layout: 'two-page', showCoverPage: true })}
              title="Two-Up with Cover Page (1 | 2-3)"
              className={miniIconBtn(settings.layout === 'two-page' && settings.showCoverPage)}
            >
              <span className="text-[9px] font-bold leading-none text-sky-300">2|1</span>
            </button>
            <div className="relative">
              <button
                onClick={() => toggleMenu('layout-opts')}
                title="Page Layout Options"
                className={miniIconBtn(openMenu === 'layout-opts')}
              >
                <ChevronDown className="w-3.5 h-3.5 text-slate-300" />
              </button>
              {openMenu === 'layout-opts' && (
                <div className="absolute left-0 top-full mt-1 w-48 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  <button onClick={() => closeThen(() => onUpdateSettings({ showCoverPage: !settings.showCoverPage }))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left flex justify-between">
                    <span>Show Cover Page</span><span>{settings.showCoverPage ? '✓' : ''}</span>
                  </button>
                  <button onClick={() => closeThen(() => onUpdateSettings({ showPageGaps: !settings.showPageGaps }))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left flex justify-between">
                    <span>Show Gaps</span><span>{settings.showPageGaps ? '✓' : ''}</span>
                  </button>
                </div>
              )}
            </div>
          </div>

          <div className="flex flex-col gap-0.5">
            <button onClick={() => onUpdateSettings({ rulers: !settings.rulers })} className={smallBtn(settings.rulers)}>
              <Ruler className="w-3.5 h-3.5 text-amber-400" /> Rulers
            </button>
            <button onClick={() => onUpdateSettings({ grid: !settings.grid })} className={smallBtn(settings.grid)}>
              <Grid3x3 className="w-3.5 h-3.5 text-slate-300" /> Grid
            </button>
            <button onClick={() => onUpdateSettings({ guides: !settings.guides })} className={smallBtn(settings.guides)}>
              <Crosshair className="w-3.5 h-3.5 text-purple-300" /> Guides
            </button>
          </div>

          <div className="flex flex-col gap-0.5">
            <button onClick={() => onUpdateSettings({ thinLines: !settings.thinLines })} className={smallBtn(settings.thinLines)}>
              <Spline className="w-3.5 h-3.5 text-rose-400" /> Thin Lines
            </button>
            <button onClick={() => onUpdateSettings({ transparencyGrid: !settings.transparencyGrid })} className={smallBtn(settings.transparencyGrid)}>
              <LayoutGrid className="w-3.5 h-3.5 text-slate-400" /> Transparency Grid
            </button>
            <button onClick={() => onUpdateSettings({ pageSizePos: !settings.pageSizePos })} className={smallBtn(settings.pageSizePos)}>
              <Info className="w-3.5 h-3.5 text-sky-300" /> Page Size/Position
            </button>
          </div>

          <div className="flex flex-col gap-0.5">
            <div className="relative">
              <button onClick={() => toggleMenu('split')} className={smallBtn(openMenu === 'split' || settings.split !== 'none')}>
                <SquareSplitVertical className="w-3.5 h-3.5 text-sky-400" /> Split <ChevronDown className="w-2.5 h-2.5 opacity-70" />
              </button>
              {openMenu === 'split' && (
                <div className="absolute right-0 top-full mt-1 w-44 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  {([
                    ['none', 'No Split'],
                    ['horizontal', 'Horizontal Split'],
                    ['vertical', 'Vertical Split'],
                  ] as const).map(([val, lbl]) => (
                    <button
                      key={val}
                      onClick={() => closeThen(() => onUpdateSettings({ split: val }))}
                      className={`w-full px-2 py-1.5 rounded text-left hover:bg-slate-800 ${settings.split === val ? 'bg-blue-600/30 text-blue-200 font-semibold' : ''}`}
                    >
                      {lbl}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <button onClick={() => onUpdateSettings({ pageTransitions: !settings.pageTransitions })} className={smallBtn(settings.pageTransitions)}>
              <Sparkles className="w-3.5 h-3.5 text-emerald-300" /> Page Transitions
            </button>
            <button onClick={() => onUpdateSettings({ autoscroll: !settings.autoscroll })} className={smallBtn(settings.autoscroll)}>
              <ChevronsUpDown className="w-3.5 h-3.5 text-sky-300" /> Autoscroll
            </button>
          </div>
        </>
      )}

      {/* 5. WINDOW */}
      {groupWrap(
        'Window',
        <div className="flex flex-col gap-0.5">
          <div className="relative">
            <button onClick={() => toggleMenu('doc-tabs')} className={smallBtn(openMenu === 'doc-tabs')}>
              <PanelsTopLeft className="w-3.5 h-3.5 text-sky-400" /> Document Tabs <ChevronDown className="w-2.5 h-2.5 opacity-70" />
            </button>
            {openMenu === 'doc-tabs' && (
              <div className="absolute right-0 top-full mt-1 w-48 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button
                  onClick={() => closeThen(() => onUpdateSettings({ showTabStrip: !settings.showTabStrip }))}
                  className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  {settings.showTabStrip ? <EyeOff className="w-3.5 h-3.5 text-slate-400" /> : <Eye className="w-3.5 h-3.5 text-emerald-400" />}
                  {settings.showTabStrip ? 'Hide Tab Strip' : 'Show Tab Strip'}
                </button>
                <div className="h-px bg-slate-800 my-1" />
                {([
                  ['home', 'Home'],
                  ['comment', 'Comment'],
                  ['edit', 'Edit & Design'],
                  ['organize', 'Organize'],
                  ['forms', 'Forms & Security'],
                  ['convert', 'Convert & Export'],
                ] as const).map(([t, l]) => (
                  <button key={t} onClick={() => closeThen(() => onSwitchStudioTab(t))} className="w-full px-2 py-1 rounded hover:bg-slate-800 text-left text-slate-300">
                    Switch to {l}
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="relative">
            <button onClick={() => toggleMenu('panes')} className={smallBtn(openMenu === 'panes')}>
              <PanelLeft className="w-3.5 h-3.5 text-indigo-300" /> Panes <ChevronDown className="w-2.5 h-2.5 opacity-70" />
            </button>
            {openMenu === 'panes' && (
              <div className="absolute right-0 top-full mt-1 w-44 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                {([
                  ['pages', 'Thumbnails (Pages)'],
                  ['bookmarks', 'Bookmarks'],
                  ['comments', 'Comments'],
                  ['objects', 'Objects / Layers'],
                  ['links', 'Links'],
                  ['properties', 'Properties'],
                ] as const).map(([id, lbl]) => (
                  <button
                    key={id}
                    onClick={() => closeThen(() => onToggleSidebar(id))}
                    className={`w-full px-2 py-1.5 rounded text-left hover:bg-slate-800 flex justify-between ${activeSidebar === id ? 'text-amber-200 font-semibold' : ''}`}
                  >
                    <span>{lbl}</span>
                    <span>{activeSidebar === id ? '✓' : ''}</span>
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="relative">
            <button onClick={() => toggleMenu('portfolio')} className={smallBtn(openMenu === 'portfolio')}>
              <FolderArchive className="w-3.5 h-3.5 text-amber-300" /> Portfolio <ChevronDown className="w-2.5 h-2.5 opacity-70" />
            </button>
            {openMenu === 'portfolio' && (
              <div className="absolute right-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => onToggleSidebar('properties'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Document Details &amp; History
                </button>
                <button onClick={() => closeThen(onOpenQc)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Quality &amp; Structure Audit
                </button>
                <button onClick={() => closeThen(() => onSwitchStudioTab('organize'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Open Page Portfolio Grid
                </button>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
