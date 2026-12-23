import React, { useEffect, useRef, useState } from 'react';
import {
  Hand,
  TextCursorInput,
  MessageSquareText,
  Camera,
  ClipboardList,
  Search,
  Minus,
  Plus,
  Maximize2,
  MoveHorizontal,
  Scan,
  RotateCcw,
  RotateCw,
  Bookmark,
  Files,
  MessageSquare,
  Paperclip,
  Layers,
  Settings2,
  SquarePen,
  ImagePlus,
  MousePointerClick,
  Type,
  Highlighter,
  Underline,
  StickyNote,
  ArrowUpRight,
  Square,
  Stamp,
  Globe,
  Link2,
  BookmarkPlus,
  FileSignature,
  ChevronDown,
  Bold,
  Italic,
  AlignLeft,
  AlignCenter,
  AlignRight,
  FlipHorizontal2,
  FlipVertical2,
  ArrowUp,
  ArrowDown,
  Copy,
  Trash2,
  Download,
  Lock,
  Unlock,
  Check,
  Replace,
  Scissors,
  ClipboardPaste,
  FileImage,
} from 'lucide-react';
import type { PdfPageObject } from '../../types/office';

export type HomeTool =
  | 'hand'
  | 'select-text'
  | 'select-comments'
  | 'snapshot'
  | 'edit-all'
  | 'edit-text'
  | 'edit-image'
  | 'add-text'
  | 'typewriter'
  | 'highlight'
  | 'underline'
  | 'strikeout'
  | 'insert-text'
  | 'replace-text'
  | 'callout'
  | 'note'
  | 'line'
  | 'oval'
  | 'cloud'
  | 'arrow'
  | 'rect'
  | 'polyline'
  | 'polygon'
  | 'pencil'
  | 'eraser'
  | 'distance'
  | 'perimeter'
  | 'area'
  | 'create-link'
  | 'crop-page';

export type HomeSidebarPanel = 'pages' | 'bookmarks' | 'comments' | 'objects' | 'links' | 'properties' | null;

export const QUICK_STAMPS: Array<{ label: string; color: string; bg: string }> = [
  { label: 'APPROVED', color: '#059669', bg: '#ECFDF5' },
  { label: 'DRAFT', color: '#D97706', bg: '#FFFBEB' },
  { label: 'CONFIDENTIAL', color: '#DC2626', bg: '#FEF2F2' },
  { label: 'URGENT', color: '#B91C1C', bg: '#FEF2F2' },
  { label: 'REVIEWED', color: '#2563EB', bg: '#EFF6FF' },
  { label: 'FINAL', color: '#0F172A', bg: '#F1F5F9' },
  { label: 'معتمد', color: '#059669', bg: '#ECFDF5' },
  { label: 'سري', color: '#DC2626', bg: '#FEF2F2' },
  { label: 'مسودة', color: '#D97706', bg: '#FFFBEB' },
  { label: 'عاجل', color: '#B91C1C', bg: '#FEF2F2' },
];

interface PdfHomeRibbonProps {
  activeTool: HomeTool;
  onSelectTool: (tool: HomeTool) => void;
  zoom: number;
  onZoomChange: (z: number) => void;
  onFitPage: () => void;
  onFitWidth: () => void;
  onToggleFullscreen: () => void;
  isFullscreen: boolean;
  onRotateLeft: () => void;
  onRotateRight: () => void;
  activeSidebar: HomeSidebarPanel;
  onToggleSidebar: (panel: Exclude<HomeSidebarPanel, null>) => void;
  // Clipboard / Find
  onCopySelected: () => void;
  onCutSelected: () => void;
  onPaste: () => void;
  onCopyPageAsPng: () => void;
  onOpenFind: () => void;
  onOpenFindReplace: () => void;
  // Objects Add / Selection
  onAddImageClick: () => void;
  onPasteImageClipboard: () => void;
  onSelectAllObjects: (filter?: 'all' | 'text' | 'image' | 'comment') => void;
  onDeselect: () => void;
  // Comment Stamp
  onPlaceStamp: (stamp: { label: string; color: string; bg: string }) => void;
  // Links / Protect
  onAutoDetectWebLinks: () => void;
  onClearPageLinks: () => void;
  onOpenAddBookmark: () => void;
  onOpenSignModal: () => void;
  // Flatten live objects
  pageObjectsCount: number;
  onFlattenObjects: () => void;
  // Contextual selected object
  selectedObject: PdfPageObject | null;
  onUpdateObject: (id: string, patch: Partial<PdfPageObject>) => void;
  onDeleteObject: (id: string) => void;
  onDuplicateObject: (id: string) => void;
  onShiftZ: (id: string, dir: 'up' | 'down') => void;
  onReplaceImage: (id: string) => void;
  onDownloadImage: (obj: PdfPageObject) => void;
  onEditLink: (obj: PdfPageObject) => void;
}

const ZOOM_PRESETS = [0.5, 0.75, 1.0, 1.25, 1.5, 2.0, 2.5];
const FONT_FAMILIES = ['Cairo', 'Arial', 'Georgia', 'Times New Roman', 'Courier New', 'Tahoma'];

export const PdfHomeRibbon: React.FC<PdfHomeRibbonProps> = ({
  activeTool,
  onSelectTool,
  zoom,
  onZoomChange,
  onFitPage,
  onFitWidth,
  onToggleFullscreen,
  isFullscreen,
  onRotateLeft,
  onRotateRight,
  activeSidebar,
  onToggleSidebar,
  onCopySelected,
  onCutSelected,
  onPaste,
  onCopyPageAsPng,
  onOpenFind,
  onOpenFindReplace,
  onAddImageClick,
  onPasteImageClipboard,
  onSelectAllObjects,
  onDeselect,
  onPlaceStamp,
  onAutoDetectWebLinks,
  onClearPageLinks,
  onOpenAddBookmark,
  onOpenSignModal,
  pageObjectsCount,
  onFlattenObjects,
  selectedObject,
  onUpdateObject,
  onDeleteObject,
  onDuplicateObject,
  onShiftZ,
  onReplaceImage,
  onDownloadImage,
  onEditLink,
}) => {
  const [openMenu, setOpenMenu] = useState<string | null>(null);
  const rootRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const onDown = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, []);

  const toggleMenu = (name: string) => setOpenMenu((m) => (m === name ? null : name));
  const closeThen = (fn: () => void) => {
    setOpenMenu(null);
    fn();
  };

  const activeCls =
    'bg-amber-500/20 border-amber-400/70 text-amber-100 shadow-inner ring-1 ring-amber-400/30';
  const idleCls =
    'bg-transparent border-transparent text-slate-200 hover:bg-slate-800/80 hover:border-slate-700';

  const bigBtn = (active: boolean) =>
    `relative flex flex-col items-center justify-center px-2 py-1.5 rounded-lg border text-[10px] leading-tight min-w-[54px] h-[58px] transition ${
      active ? activeCls : idleCls
    }`;

  const smallBtn = (active = false) =>
    `flex items-center gap-1.5 px-1.5 py-1 rounded border text-[11px] whitespace-nowrap transition ${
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

  const isTextObj =
    selectedObject &&
    (selectedObject.kind === 'text' ||
      selectedObject.kind === 'typewriter' ||
      selectedObject.kind === 'stamp' ||
      selectedObject.kind === 'note');
  const isImageObj =
    selectedObject && (selectedObject.kind === 'image' || selectedObject.kind === 'signature');
  const isShapeObj =
    selectedObject &&
    (selectedObject.kind === 'rect' ||
      selectedObject.kind === 'arrow' ||
      selectedObject.kind === 'highlight' ||
      selectedObject.kind === 'underline');

  return (
    <div ref={rootRef} className="shrink-0 bg-[#0A1120] border-b border-slate-800 flex flex-col">
      {/* Main 6-Group PDF-XChange-Style Home Ribbon */}
      <div className="flex items-stretch overflow-x-auto px-1.5 py-1.5 gap-0.5">
        {/* 1. TOOLS */}
        {groupWrap(
          'Tools',
          <>
            <button onClick={() => onSelectTool('hand')} className={bigBtn(activeTool === 'hand')} title="Hand tool (drag to pan page)">
              <Hand className="w-5 h-5 mb-0.5 text-slate-100" />
              <span>Hand</span>
            </button>
            <button onClick={() => onSelectTool('select-text')} className={bigBtn(activeTool === 'select-text')} title="Select & copy PDF text">
              <TextCursorInput className="w-5 h-5 mb-0.5 text-sky-300" />
              <span>Select<br />Text</span>
            </button>
            <button onClick={() => onSelectTool('select-comments')} className={bigBtn(activeTool === 'select-comments')} title="Select & move comments or objects">
              <MessageSquareText className="w-5 h-5 mb-0.5 text-amber-300" />
              <span>Select<br />Comments</span>
            </button>
            <div className="flex flex-col gap-0.5 ml-0.5">
              <button onClick={() => onSelectTool('snapshot')} className={smallBtn(activeTool === 'snapshot')} title="Capture rectangle region as PNG">
                <Camera className="w-3.5 h-3.5 text-slate-300" /> Snapshot
              </button>
              <div className="relative">
                <button onClick={() => toggleMenu('clipboard')} className={smallBtn(openMenu === 'clipboard')}>
                  <ClipboardList className="w-3.5 h-3.5 text-amber-300" /> Clipboard <ChevronDown className="w-2.5 h-2.5 opacity-70" />
                </button>
                {openMenu === 'clipboard' && (
                  <div className="absolute left-0 top-full mt-1 w-48 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                    <button onClick={() => closeThen(onCopySelected)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                      <Copy className="w-3.5 h-3.5 text-sky-400" /> Copy Selected
                    </button>
                    <button onClick={() => closeThen(onCutSelected)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                      <Scissors className="w-3.5 h-3.5 text-amber-400" /> Cut Selected
                    </button>
                    <button onClick={() => closeThen(onPaste)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                      <ClipboardPaste className="w-3.5 h-3.5 text-emerald-400" /> Paste Object
                    </button>
                    <div className="h-px bg-slate-800 my-1" />
                    <button onClick={() => closeThen(onPasteImageClipboard)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                      <ImagePlus className="w-3.5 h-3.5 text-purple-400" /> Paste Image from OS
                    </button>
                    <button onClick={() => closeThen(onCopyPageAsPng)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                      <FileImage className="w-3.5 h-3.5 text-cyan-400" /> Copy Page as PNG
                    </button>
                  </div>
                )}
              </div>
              <div className="relative">
                <button onClick={() => toggleMenu('find')} className={smallBtn(openMenu === 'find')}>
                  <Search className="w-3.5 h-3.5 text-sky-300" /> Find <ChevronDown className="w-2.5 h-2.5 opacity-70" />
                </button>
                {openMenu === 'find' && (
                  <div className="absolute left-0 top-full mt-1 w-44 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                    <button onClick={() => closeThen(onOpenFind)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                      <Search className="w-3.5 h-3.5 text-sky-400" /> Find in PDF (Ctrl+F)
                    </button>
                    <button onClick={() => closeThen(onOpenFindReplace)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                      <Replace className="w-3.5 h-3.5 text-amber-400" /> Find &amp; Replace
                    </button>
                  </div>
                )}
              </div>
            </div>
          </>
        )}

        {/* 2. VIEW */}
        {groupWrap(
          'View',
          <div className="flex flex-col gap-1 justify-center">
            <div className="flex items-center gap-1">
              <button onClick={() => onZoomChange(Math.max(0.4, Number((zoom - 0.15).toFixed(2))))} className="p-1 rounded bg-slate-900 hover:bg-slate-800 border border-slate-700" title="Zoom Out">
                <Minus className="w-3 h-3" />
              </button>
              <div className="relative">
                <button onClick={() => toggleMenu('zoom')} className="px-2 py-0.5 rounded bg-slate-950 border border-slate-700 text-[11px] font-semibold min-w-[58px] flex items-center justify-between gap-1">
                  <span>{Math.round(zoom * 100)}%</span>
                  <ChevronDown className="w-2.5 h-2.5 opacity-70" />
                </button>
                {openMenu === 'zoom' && (
                  <div className="absolute left-0 top-full mt-1 w-32 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                    {ZOOM_PRESETS.map((z) => (
                      <button key={z} onClick={() => closeThen(() => onZoomChange(z))} className="w-full px-2 py-1 rounded hover:bg-slate-800 text-left flex justify-between">
                        <span>{Math.round(z * 100)}%</span>
                        {Math.abs(zoom - z) < 0.03 && <Check className="w-3 h-3 text-emerald-400" />}
                      </button>
                    ))}
                    <div className="h-px bg-slate-800 my-1" />
                    <button onClick={() => closeThen(onFitPage)} className="w-full px-2 py-1 rounded hover:bg-slate-800 text-left">Fit Page</button>
                    <button onClick={() => closeThen(onFitWidth)} className="w-full px-2 py-1 rounded hover:bg-slate-800 text-left">Fit Width</button>
                  </div>
                )}
              </div>
              <button onClick={() => onZoomChange(Math.min(3.0, Number((zoom + 0.15).toFixed(2))))} className="p-1 rounded bg-slate-900 hover:bg-slate-800 border border-slate-700" title="Zoom In">
                <Plus className="w-3 h-3" />
              </button>
              <button onClick={onRotateLeft} className="p-1 rounded bg-slate-900 hover:bg-slate-800 border border-slate-700 ml-0.5" title="Rotate Page Left (-90°)">
                <RotateCcw className="w-3.5 h-3.5 text-emerald-400" />
              </button>
              <button onClick={onRotateRight} className="p-1 rounded bg-slate-900 hover:bg-slate-800 border border-slate-700" title="Rotate Page Right (+90°)">
                <RotateCw className="w-3.5 h-3.5 text-emerald-400" />
              </button>
            </div>
            <div className="flex items-center gap-0.5">
              <button onClick={() => onZoomChange(1.0)} className={`px-1.5 py-0.5 rounded border text-[10px] font-bold ${Math.abs(zoom - 1.0) < 0.03 ? activeCls : 'bg-slate-900/70 border-slate-700 text-slate-300 hover:bg-slate-800'}`} title="Actual Size (1:1)">1:1</button>
              <button onClick={onFitPage} className="p-1 rounded border border-slate-700 bg-slate-900/70 hover:bg-slate-800 text-sky-300" title="Fit Page"><Maximize2 className="w-3 h-3" /></button>
              <button onClick={onFitWidth} className="p-1 rounded border border-slate-700 bg-slate-900/70 hover:bg-slate-800 text-sky-300" title="Fit Width"><MoveHorizontal className="w-3 h-3" /></button>
              <button onClick={onToggleFullscreen} className={`p-1 rounded border ${isFullscreen ? activeCls : 'border-slate-700 bg-slate-900/70 hover:bg-slate-800 text-amber-300'}`} title="Focus / Expand Canvas"><Scan className="w-3 h-3" /></button>
              <div className="h-3.5 w-px bg-slate-700 mx-0.5" />
              <button onClick={() => onToggleSidebar('bookmarks')} className={`p-1 rounded border ${activeSidebar === 'bookmarks' ? activeCls : 'border-transparent hover:bg-slate-800 text-sky-400'}`} title="Bookmarks Pane"><Bookmark className="w-3 h-3" /></button>
              <button onClick={() => onToggleSidebar('pages')} className={`p-1 rounded border ${activeSidebar === 'pages' ? activeCls : 'border-transparent hover:bg-slate-800 text-amber-300'}`} title="Pages Thumbnails Pane"><Files className="w-3 h-3" /></button>
              <button onClick={() => onToggleSidebar('comments')} className={`p-1 rounded border ${activeSidebar === 'comments' ? activeCls : 'border-transparent hover:bg-slate-800 text-yellow-300'}`} title="Comments Pane"><MessageSquare className="w-3 h-3" /></button>
              <button onClick={() => onToggleSidebar('links')} className={`p-1 rounded border ${activeSidebar === 'links' ? activeCls : 'border-transparent hover:bg-slate-800 text-slate-300'}`} title="Links Pane"><Paperclip className="w-3 h-3" /></button>
              <button onClick={() => onToggleSidebar('objects')} className={`p-1 rounded border ${activeSidebar === 'objects' ? activeCls : 'border-transparent hover:bg-slate-800 text-emerald-300'}`} title="Content / Objects Pane"><Layers className="w-3 h-3" /></button>
              <button onClick={() => onToggleSidebar('properties')} className={`p-1 rounded border ${activeSidebar === 'properties' ? activeCls : 'border-transparent hover:bg-slate-800 text-indigo-300'}`} title="Document Properties Pane"><Settings2 className="w-3 h-3" /></button>
            </div>
          </div>
        )}

        {/* 3. OBJECTS (Text & Image Control) */}
        {groupWrap(
          'Objects',
          <>
            <div className="relative">
              <button
                onClick={() => toggleMenu('edit-obj')}
                className={bigBtn(activeTool === 'edit-all' || activeTool === 'edit-text' || activeTool === 'edit-image')}
                title="Edit Text, Images & All Objects"
              >
                <SquarePen className="w-5 h-5 mb-0.5 text-amber-300" />
                <span className="flex items-center gap-0.5">Edit <ChevronDown className="w-2.5 h-2.5" /></span>
              </button>
              {openMenu === 'edit-obj' && (
                <div className="absolute left-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  <button onClick={() => closeThen(() => onSelectTool('edit-all'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center justify-between">
                    <span className="flex items-center gap-2"><MousePointerClick className="w-3.5 h-3.5 text-amber-300" /> All Content</span>
                    {activeTool === 'edit-all' && <Check className="w-3 h-3 text-emerald-400" />}
                  </button>
                  <button onClick={() => closeThen(() => onSelectTool('edit-text'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center justify-between">
                    <span className="flex items-center gap-2"><Type className="w-3.5 h-3.5 text-sky-400" /> Edit Text (Click PDF text)</span>
                    {activeTool === 'edit-text' && <Check className="w-3 h-3 text-emerald-400" />}
                  </button>
                  <button onClick={() => closeThen(() => onSelectTool('edit-image'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center justify-between">
                    <span className="flex items-center gap-2"><ImagePlus className="w-3.5 h-3.5 text-emerald-400" /> Edit Images (Move / Resize)</span>
                    {activeTool === 'edit-image' && <Check className="w-3 h-3 text-emerald-400" />}
                  </button>
                </div>
              )}
            </div>

            <div className="relative">
              <button onClick={() => toggleMenu('add-obj')} className={bigBtn(activeTool === 'add-text')} title="Add Text or Image">
                <ImagePlus className="w-5 h-5 mb-0.5 text-emerald-400" />
                <span className="flex items-center gap-0.5">Add <ChevronDown className="w-2.5 h-2.5" /></span>
              </button>
              {openMenu === 'add-obj' && (
                <div className="absolute left-0 top-full mt-1 w-48 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  <button onClick={() => closeThen(() => onSelectTool('add-text'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2">
                    <Type className="w-3.5 h-3.5 text-sky-400" /> Add Text Box
                  </button>
                  <button onClick={() => closeThen(onAddImageClick)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2">
                    <ImagePlus className="w-3.5 h-3.5 text-emerald-400" /> Add Image from File...
                  </button>
                  <button onClick={() => closeThen(onPasteImageClipboard)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2">
                    <ClipboardPaste className="w-3.5 h-3.5 text-purple-400" /> Paste Image from Clipboard
                  </button>
                </div>
              )}
            </div>

            <div className="relative">
              <button onClick={() => toggleMenu('selection-obj')} className={bigBtn(false)} title="Selection & Apply Controls">
                <MousePointerClick className="w-5 h-5 mb-0.5 text-sky-400" />
                <span className="flex items-center gap-0.5">Selection <ChevronDown className="w-2.5 h-2.5" /></span>
              </button>
              {openMenu === 'selection-obj' && (
                <div className="absolute left-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  <button onClick={() => closeThen(() => onSelectAllObjects('all'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">Select All Objects</button>
                  <button onClick={() => closeThen(() => onSelectAllObjects('text'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">Filter: Text Objects</button>
                  <button onClick={() => closeThen(() => onSelectAllObjects('image'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">Filter: Image Objects</button>
                  <button onClick={() => closeThen(() => onSelectAllObjects('comment'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">Filter: Comments &amp; Shapes</button>
                  <button onClick={() => closeThen(onDeselect)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left text-slate-400">Deselect</button>
                  {pageObjectsCount > 0 && (
                    <>
                      <div className="h-px bg-slate-800 my-1" />
                      <button onClick={() => closeThen(onFlattenObjects)} className="w-full px-2 py-1.5 rounded bg-emerald-600/20 hover:bg-emerald-600/35 text-emerald-200 font-semibold text-left">
                        Save &amp; Embed All ({pageObjectsCount}) into PDF
                      </button>
                    </>
                  )}
                </div>
              )}
            </div>

            {pageObjectsCount > 0 && (
              <button
                onClick={onFlattenObjects}
                className="ml-0.5 flex flex-col items-center justify-center px-2 py-1.5 rounded-lg bg-emerald-600/20 hover:bg-emerald-600/35 border border-emerald-500/40 text-emerald-200 text-[10px] leading-tight h-[58px] min-w-[54px] transition"
                title="Permanently embed all interactive text, images, shapes, comments & links into the PDF file"
              >
                <Check className="w-4 h-4 mb-0.5" />
                <span>Apply<br />({pageObjectsCount})</span>
              </button>
            )}
          </>
        )}

        {/* 4. COMMENT */}
        {groupWrap(
          'Comment',
          <>
            <div className="flex flex-col gap-0.5">
              <button onClick={() => onSelectTool('typewriter')} className={smallBtn(activeTool === 'typewriter')}>
                <Type className="w-3.5 h-3.5 text-slate-200" /> Typewriter
              </button>
              <button onClick={() => onSelectTool('highlight')} className={smallBtn(activeTool === 'highlight')}>
                <Highlighter className="w-3.5 h-3.5 text-yellow-300" /> Highlight
              </button>
              <button onClick={() => onSelectTool('underline')} className={smallBtn(activeTool === 'underline')}>
                <Underline className="w-3.5 h-3.5 text-emerald-400" /> Underline
              </button>
            </div>
            <div className="flex flex-col gap-0.5">
              <button onClick={() => onSelectTool('note')} className={smallBtn(activeTool === 'note')}>
                <StickyNote className="w-3.5 h-3.5 text-yellow-300" /> Sticky Note
              </button>
              <button onClick={() => onSelectTool('arrow')} className={smallBtn(activeTool === 'arrow')}>
                <ArrowUpRight className="w-3.5 h-3.5 text-rose-400" /> Arrow
              </button>
              <button onClick={() => onSelectTool('rect')} className={smallBtn(activeTool === 'rect')}>
                <Square className="w-3.5 h-3.5 text-sky-300" /> Rectangle
              </button>
            </div>
            <div className="relative">
              <button onClick={() => toggleMenu('stamp')} className={bigBtn(openMenu === 'stamp')} title="Insert Stamp">
                <Stamp className="w-5 h-5 mb-0.5 text-emerald-300" />
                <span className="flex items-center gap-0.5">Stamp <ChevronDown className="w-2.5 h-2.5" /></span>
              </button>
              {openMenu === 'stamp' && (
                <div className="absolute right-0 top-full mt-1 w-56 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1.5 z-50 grid grid-cols-2 gap-1">
                  {QUICK_STAMPS.map((st) => (
                    <button
                      key={st.label}
                      onClick={() => closeThen(() => onPlaceStamp(st))}
                      className="px-2 py-1 rounded border text-[10px] font-bold hover:brightness-110 transition"
                      style={{ color: st.color, borderColor: st.color, backgroundColor: st.bg }}
                    >
                      {st.label}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </>
        )}

        {/* 5. LINKS */}
        {groupWrap(
          'Links',
          <div className="flex flex-col gap-0.5">
            <div className="relative">
              <button onClick={() => toggleMenu('weblinks')} className={smallBtn(openMenu === 'weblinks')}>
                <Globe className="w-3.5 h-3.5 text-sky-400" /> Web Links <ChevronDown className="w-2.5 h-2.5 opacity-70" />
              </button>
              {openMenu === 'weblinks' && (
                <div className="absolute right-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  <button onClick={() => closeThen(onAutoDetectWebLinks)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left flex items-center gap-2">
                    <Globe className="w-3.5 h-3.5 text-sky-400" /> Auto-Detect URLs &amp; Emails
                  </button>
                  <button onClick={() => closeThen(() => onToggleSidebar('links'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left flex items-center gap-2">
                    <Link2 className="w-3.5 h-3.5 text-emerald-400" /> View All Links
                  </button>
                  <button onClick={() => closeThen(onClearPageLinks)} className="w-full px-2 py-1.5 rounded hover:bg-red-900/40 text-red-300 text-left flex items-center gap-2">
                    <Trash2 className="w-3.5 h-3.5" /> Remove Page Links
                  </button>
                </div>
              )}
            </div>
            <button onClick={() => onSelectTool('create-link')} className={smallBtn(activeTool === 'create-link')}>
              <Link2 className="w-3.5 h-3.5 text-amber-300" /> Create Link
            </button>
            <button onClick={onOpenAddBookmark} className={smallBtn(false)}>
              <BookmarkPlus className="w-3.5 h-3.5 text-sky-300" /> Add Bookmark
            </button>
          </div>
        )}

        {/* 6. PROTECT */}
        {groupWrap(
          'Protect',
          <button onClick={onOpenSignModal} className={bigBtn(false)} title="Draw, Type, or Upload Signature onto Document">
            <FileSignature className="w-5 h-5 mb-0.5 text-rose-400" />
            <span>Sign<br />Document</span>
          </button>
        )}
      </div>

      {/* Contextual Text / Image / Object Formatting Bar */}
      {selectedObject && (
        <div className="px-3 py-1.5 bg-[#0F182B] border-t border-blue-500/30 flex flex-wrap items-center gap-1.5 text-[11px]">
          <span className="px-1.5 py-0.5 rounded bg-blue-600/25 border border-blue-500/40 text-blue-200 text-[10px] font-bold uppercase tracking-wide">
            {selectedObject.kind}
          </span>

          {isTextObj && (
            <>
              <select
                value={selectedObject.fontFamily || 'Cairo'}
                onChange={(e) => onUpdateObject(selectedObject.id, { fontFamily: e.target.value })}
                className="bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5 text-[11px]"
                title="Font Family"
              >
                {FONT_FAMILIES.map((f) => (
                  <option key={f} value={f}>{f}</option>
                ))}
              </select>
              <div className="flex items-center border border-slate-700 rounded overflow-hidden">
                <button
                  onClick={() => onUpdateObject(selectedObject.id, { fontSize: Math.max(7, (selectedObject.fontSize || 13) - 1) })}
                  className="px-1.5 py-0.5 bg-slate-900 hover:bg-slate-800"
                >-</button>
                <span className="px-1.5 bg-slate-950 text-[11px]">{selectedObject.fontSize || 13}</span>
                <button
                  onClick={() => onUpdateObject(selectedObject.id, { fontSize: Math.min(72, (selectedObject.fontSize || 13) + 1) })}
                  className="px-1.5 py-0.5 bg-slate-900 hover:bg-slate-800"
                >+</button>
              </div>
              <button
                onClick={() => onUpdateObject(selectedObject.id, { bold: !selectedObject.bold })}
                className={`p-1 rounded border ${selectedObject.bold ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700'}`}
                title="Bold"
              ><Bold className="w-3 h-3" /></button>
              <button
                onClick={() => onUpdateObject(selectedObject.id, { italic: !selectedObject.italic })}
                className={`p-1 rounded border ${selectedObject.italic ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700'}`}
                title="Italic"
              ><Italic className="w-3 h-3" /></button>
              <button
                onClick={() => onUpdateObject(selectedObject.id, { underline: !selectedObject.underline })}
                className={`p-1 rounded border ${selectedObject.underline ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700'}`}
                title="Underline"
              ><Underline className="w-3 h-3" /></button>
              <div className="flex items-center border border-slate-700 rounded overflow-hidden">
                {(['left', 'center', 'right'] as const).map((al) => {
                  const Icon = al === 'left' ? AlignLeft : al === 'center' ? AlignCenter : AlignRight;
                  return (
                    <button
                      key={al}
                      onClick={() => onUpdateObject(selectedObject.id, { align: al })}
                      className={`p-1 ${selectedObject.align === al ? 'bg-blue-600 text-white' : 'bg-slate-900 hover:bg-slate-800'}`}
                    ><Icon className="w-3 h-3" /></button>
                  );
                })}
              </div>
              <button
                onClick={() => onUpdateObject(selectedObject.id, { dir: selectedObject.dir === 'rtl' ? 'ltr' : 'rtl' })}
                className="px-1.5 py-0.5 rounded bg-slate-900 border border-slate-700 text-[10px] font-bold"
                title="Toggle LTR / RTL"
              >
                {(selectedObject.dir || 'ltr').toUpperCase()}
              </button>
              <label className="flex items-center gap-1 text-[10px] text-slate-400" title="Text Color">
                A
                <input type="color" value={selectedObject.color || '#0F172A'} onChange={(e) => onUpdateObject(selectedObject.id, { color: e.target.value })} className="w-5 h-5 bg-transparent border border-slate-700 rounded cursor-pointer" />
              </label>
              <label className="flex items-center gap-1 text-[10px] text-slate-400" title="Background Fill">
                BG
                <input type="color" value={selectedObject.bgColor || '#FFFFFF'} onChange={(e) => onUpdateObject(selectedObject.id, { bgColor: e.target.value })} className="w-5 h-5 bg-transparent border border-slate-700 rounded cursor-pointer" />
              </label>
              <button
                onClick={() => onUpdateObject(selectedObject.id, { bgColor: selectedObject.bgColor ? '' : '#FFFFFF' })}
                className="px-1.5 py-0.5 rounded bg-slate-900 border border-slate-700 text-[10px]"
                title="Toggle Transparent Background"
              >
                {selectedObject.bgColor ? 'Clear BG' : 'Fill BG'}
              </button>
              <button
                onClick={() => onUpdateObject(selectedObject.id, { maskOriginal: !selectedObject.maskOriginal, bgColor: !selectedObject.maskOriginal ? '#FFFFFF' : selectedObject.bgColor })}
                className={`px-1.5 py-0.5 rounded border text-[10px] ${selectedObject.maskOriginal ? 'bg-amber-600/30 border-amber-500 text-amber-200' : 'bg-slate-900 border-slate-700 text-slate-300'}`}
                title="Cover original PDF text underneath with white mask"
              >
                Mask PDF
              </button>
            </>
          )}

          {isImageObj && (
            <>
              <button onClick={() => onReplaceImage(selectedObject.id)} className="px-2 py-0.5 rounded bg-blue-600/25 border border-blue-500/40 text-blue-200 hover:bg-blue-600/40 flex items-center gap-1">
                <ImagePlus className="w-3 h-3" /> Replace
              </button>
              <button onClick={() => onUpdateObject(selectedObject.id, { rotation: ((selectedObject.rotation || 0) - 90) % 360 })} className="p-1 rounded bg-slate-900 border border-slate-700" title="Rotate -90°">
                <RotateCcw className="w-3 h-3" />
              </button>
              <button onClick={() => onUpdateObject(selectedObject.id, { rotation: ((selectedObject.rotation || 0) + 90) % 360 })} className="p-1 rounded bg-slate-900 border border-slate-700" title="Rotate +90°">
                <RotateCw className="w-3 h-3" />
              </button>
              <button onClick={() => onUpdateObject(selectedObject.id, { flipH: !selectedObject.flipH })} className={`p-1 rounded border ${selectedObject.flipH ? 'bg-blue-600 border-blue-400' : 'bg-slate-900 border-slate-700'}`} title="Flip Horizontal">
                <FlipHorizontal2 className="w-3 h-3" />
              </button>
              <button onClick={() => onUpdateObject(selectedObject.id, { flipV: !selectedObject.flipV })} className={`p-1 rounded border ${selectedObject.flipV ? 'bg-blue-600 border-blue-400' : 'bg-slate-900 border-slate-700'}`} title="Flip Vertical">
                <FlipVertical2 className="w-3 h-3" />
              </button>
              <label className="flex items-center gap-1 text-[10px] text-slate-400" title="Border Color">
                Frame
                <input type="color" value={selectedObject.borderColor || '#2563EB'} onChange={(e) => onUpdateObject(selectedObject.id, { borderColor: e.target.value, borderWidth: selectedObject.borderWidth || 2 })} className="w-5 h-5 bg-transparent border border-slate-700 rounded" />
              </label>
              <button onClick={() => onUpdateObject(selectedObject.id, { aspectLock: selectedObject.aspectLock === false ? true : false })} className={`p-1 rounded border ${selectedObject.aspectLock !== false ? 'bg-emerald-600/25 border-emerald-500/40 text-emerald-200' : 'bg-slate-900 border-slate-700'}`} title="Lock Aspect Ratio">
                {selectedObject.aspectLock !== false ? <Lock className="w-3 h-3" /> : <Unlock className="w-3 h-3" />}
              </button>
              <button onClick={() => onDownloadImage(selectedObject)} className="px-1.5 py-0.5 rounded bg-slate-900 border border-slate-700 flex items-center gap-1" title="Download Image">
                <Download className="w-3 h-3" /> Save
              </button>
            </>
          )}

          {isShapeObj && (
            <>
              <label className="flex items-center gap-1 text-[10px] text-slate-400">
                Color
                <input type="color" value={selectedObject.color || '#FACC15'} onChange={(e) => onUpdateObject(selectedObject.id, { color: e.target.value, borderColor: e.target.value })} className="w-5 h-5 bg-transparent border border-slate-700 rounded" />
              </label>
              {selectedObject.kind === 'rect' && (
                <>
                  <label className="flex items-center gap-1 text-[10px] text-slate-400">
                    Fill
                    <input type="color" value={selectedObject.bgColor || '#FFFFFF'} onChange={(e) => onUpdateObject(selectedObject.id, { bgColor: e.target.value })} className="w-5 h-5 bg-transparent border border-slate-700 rounded" />
                  </label>
                  <button onClick={() => onUpdateObject(selectedObject.id, { bgColor: '' })} className="px-1.5 py-0.5 rounded bg-slate-900 border border-slate-700 text-[10px]">No Fill</button>
                </>
              )}
              <label className="flex items-center gap-1 text-[10px] text-slate-400">
                Stroke
                <input type="number" min={1} max={12} value={selectedObject.borderWidth || 2} onChange={(e) => onUpdateObject(selectedObject.id, { borderWidth: Math.max(1, Number(e.target.value) || 2) })} className="w-11 bg-slate-950 border border-slate-700 rounded px-1 py-0.5 text-white" />
              </label>
            </>
          )}

          {selectedObject.kind === 'link' && (
            <button onClick={() => onEditLink(selectedObject)} className="px-2 py-0.5 rounded bg-sky-600/25 border border-sky-500/40 text-sky-200 flex items-center gap-1">
              <Link2 className="w-3 h-3" /> Edit Target: {selectedObject.linkTarget || '(unset)'}
            </button>
          )}

          {/* Shared Opacity, Rotation, Z-order, Duplicate, Delete */}
          <label className="flex items-center gap-1 text-[10px] text-slate-400 ml-1">
            Opacity
            <input
              type="range"
              min={10}
              max={100}
              value={Math.round((selectedObject.opacity ?? 1) * 100)}
              onChange={(e) => onUpdateObject(selectedObject.id, { opacity: Number(e.target.value) / 100 })}
              className="w-14 accent-blue-500"
            />
          </label>
          <div className="ml-auto flex items-center gap-1">
            <button onClick={() => onShiftZ(selectedObject.id, 'up')} className="p-1 rounded bg-slate-900 border border-slate-700 hover:bg-slate-800" title="Bring Forward"><ArrowUp className="w-3 h-3" /></button>
            <button onClick={() => onShiftZ(selectedObject.id, 'down')} className="p-1 rounded bg-slate-900 border border-slate-700 hover:bg-slate-800" title="Send Backward"><ArrowDown className="w-3 h-3" /></button>
            <button onClick={() => onDuplicateObject(selectedObject.id)} className="p-1 rounded bg-slate-900 border border-slate-700 hover:bg-slate-800" title="Duplicate (Ctrl+D)"><Copy className="w-3 h-3" /></button>
            <button onClick={() => onDeleteObject(selectedObject.id)} className="p-1 rounded bg-red-900/40 border border-red-500/40 text-red-300 hover:bg-red-900/70" title="Delete (Del)"><Trash2 className="w-3 h-3" /></button>
          </div>
        </div>
      )}
    </div>
  );
};
