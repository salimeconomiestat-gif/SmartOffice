import React, { useEffect, useState } from 'react';
import {
  BookOpen,
  FileText,
  Globe,
  ListTree,
  AlignJustify,
  Maximize2,
  Volume2,
  MoveVertical,
  Columns2,
  Search,
  File,
  Files,
  MoveHorizontal,
  AppWindow,
  LayoutGrid,
  SplitSquareVertical,
  ChevronDown,
  ScrollText,
  FileBadge,
  Play,
  Square,
  Circle,
  Pause,
  X,
} from 'lucide-react';
import type { DocxContent, DocumentSummary } from '../../types/office';

export type WordViewMode = 'print' | 'web' | 'outline' | 'draft';
export type PageMovementMode = 'vertical' | 'side-to-side';

export interface SavedMacro {
  id: string;
  name: string;
  description: string;
  kind: 'builtin' | 'custom';
  snippetHtml?: string;
}

interface WordViewRibbonProps {
  content: DocxContent;
  viewMode: WordViewMode;
  readMode: boolean;
  focusMode: boolean;
  pageMovement: PageMovementMode;
  showGridlines: boolean;
  showNavPane: boolean;
  zoom: number;
  isSplitView: boolean;
  sideBySideDocId: string | null;
  syncScroll: boolean;
  isRecordingMacro: boolean;
  otherDocs: DocumentSummary[];
  onChange: (next: DocxContent) => void;
  onSetViewMode: (mode: WordViewMode) => void;
  onToggleReadMode: () => void;
  onToggleFocusMode: () => void;
  onOpenImmersiveReader: () => void;
  onSetPageMovement: (mode: PageMovementMode) => void;
  onToggleGridlines: () => void;
  onToggleNavPane: () => void;
  onSetZoom: (z: number) => void;
  onOpenZoomDialog: () => void;
  onOpenNewWindow: () => void;
  onArrangeAll: () => void;
  onToggleSplit: () => void;
  onToggleSideBySide: (docId?: string) => void;
  onToggleSyncScroll: () => void;
  onResetWindowPosition: () => void;
  onOpenMacrosDialog: () => void;
  onToggleRecordMacro: () => void;
  onOpenPropertiesDialog: () => void;
  onStatusNote: (msg: string) => void;
}

export const WordViewRibbon: React.FC<WordViewRibbonProps> = ({
  content,
  viewMode,
  readMode,
  focusMode,
  pageMovement,
  showGridlines,
  showNavPane,
  zoom,
  isSplitView,
  sideBySideDocId,
  syncScroll,
  isRecordingMacro,
  otherDocs,
  onChange,
  onSetViewMode,
  onToggleReadMode,
  onToggleFocusMode,
  onOpenImmersiveReader,
  onSetPageMovement,
  onToggleGridlines,
  onToggleNavPane,
  onSetZoom,
  onOpenZoomDialog,
  onOpenNewWindow,
  onArrangeAll,
  onToggleSplit,
  onToggleSideBySide,
  onToggleSyncScroll,
  onResetWindowPosition,
  onOpenMacrosDialog,
  onToggleRecordMacro,
  onOpenPropertiesDialog,
  onStatusNote,
}) => {
  const [openMenu, setOpenMenu] = useState<'switch' | 'macros' | null>(null);
  const toggleMenu = (k: 'switch' | 'macros') => setOpenMenu((prev) => (prev === k ? null : k));

  return (
    <div className="w-full">
      <div className="flex flex-wrap items-stretch gap-0.5 text-[11px]">
        {/* 1. VIEWS GROUP */}
        <div className="flex flex-col justify-between pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onToggleReadMode}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                readMode ? 'bg-slate-200 dark:bg-slate-700 font-semibold' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Read Mode"
            >
              <BookOpen className="w-4 h-4 text-slate-700 dark:text-slate-200" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Read<br />Mode</span>
            </button>

            <button
              type="button"
              onClick={() => onSetViewMode('print')}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                !readMode && viewMode === 'print'
                  ? 'bg-slate-200 dark:bg-slate-700 font-semibold border border-slate-300 dark:border-slate-600'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Print Layout"
            >
              <FileText className="w-4 h-4 text-slate-700 dark:text-slate-200" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Print<br />Layout</span>
            </button>

            <button
              type="button"
              onClick={() => onSetViewMode('web')}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                !readMode && viewMode === 'web'
                  ? 'bg-slate-200 dark:bg-slate-700 font-semibold border border-slate-300 dark:border-slate-600'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Web Layout"
            >
              <Globe className="w-4 h-4 text-sky-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Web<br />Layout</span>
            </button>

            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={() => onSetViewMode('outline')}
                className={`flex items-center gap-1 px-1 py-0.5 rounded whitespace-nowrap ${
                  !readMode && viewMode === 'outline'
                    ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-800 dark:text-blue-200 font-semibold'
                    : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <ListTree className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                <span>Outline</span>
              </button>
              <button
                type="button"
                onClick={() => onSetViewMode('draft')}
                className={`flex items-center gap-1 px-1 py-0.5 rounded whitespace-nowrap ${
                  !readMode && viewMode === 'draft'
                    ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-800 dark:text-blue-200 font-semibold'
                    : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <AlignJustify className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                <span>Draft</span>
              </button>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Views</div>
        </div>

        {/* 2. IMMERSIVE GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onToggleFocusMode}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                focusMode ? 'bg-slate-200 dark:bg-slate-700 font-semibold' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Distraction-Free Focus Mode"
            >
              <Maximize2 className="w-4 h-4 text-slate-800 dark:text-slate-100" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Focus</span>
            </button>

            <button
              type="button"
              onClick={onOpenImmersiveReader}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Open Immersive Reader & Read Aloud"
            >
              <Volume2 className="w-4 h-4 text-sky-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Immersive<br />Reader</span>
            </button>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Immersive</div>
        </div>

        {/* 3. PAGE MOVEMENT GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={() => onSetPageMovement('vertical')}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                pageMovement === 'vertical'
                  ? 'bg-slate-200 dark:bg-slate-700 font-semibold border border-slate-300 dark:border-slate-600'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <MoveVertical className="w-4 h-4 text-sky-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Vertical</span>
            </button>

            <button
              type="button"
              onClick={() => onSetPageMovement('side-to-side')}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                pageMovement === 'side-to-side'
                  ? 'bg-slate-200 dark:bg-slate-700 font-semibold border border-slate-300 dark:border-slate-600'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <Columns2 className="w-4 h-4 text-sky-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Side<br />to Side</span>
            </button>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Page Movement</div>
        </div>

        {/* 4. SHOW GROUP (Ruler / Gridlines / Navigation Pane) */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="space-y-0.5 py-0.5 text-[11px]">
            <label className="flex items-center gap-1 cursor-pointer select-none whitespace-nowrap">
              <input
                type="checkbox"
                checked={content.showRuler !== false}
                onChange={() => onChange({ ...content, showRuler: !(content.showRuler !== false) })}
                className="rounded border-slate-300 text-blue-600"
              />
              <span>Ruler</span>
            </label>
            <label className="flex items-center gap-1 cursor-pointer select-none whitespace-nowrap">
              <input
                type="checkbox"
                checked={showGridlines}
                onChange={onToggleGridlines}
                className="rounded border-slate-300 text-blue-600"
              />
              <span>Gridlines</span>
            </label>
            <label className="flex items-center gap-1 cursor-pointer select-none whitespace-nowrap">
              <input
                type="checkbox"
                checked={showNavPane}
                onChange={onToggleNavPane}
                className="rounded border-slate-300 text-blue-600"
              />
              <span>Navigation</span>
            </label>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Show</div>
        </div>

        {/* 5. ZOOM GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onOpenZoomDialog}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Open Zoom Dialog"
            >
              <Search className="w-4 h-4 text-slate-700 dark:text-slate-200" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Zoom</span>
            </button>

            <button
              type="button"
              onClick={() => onSetZoom(100)}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                zoom === 100 ? 'bg-blue-50 dark:bg-blue-950/40 text-blue-700 dark:text-blue-300 font-semibold' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Reset Zoom to 100%"
            >
              <span className="inline-flex items-center justify-center px-1 py-0.5 rounded bg-sky-600 text-white text-[8.5px] font-bold leading-none">
                100
              </span>
              <span className="text-[9.5px] leading-tight text-center mt-0.5">100%</span>
            </button>

            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={() => {
                  onSetPageMovement('vertical');
                  onSetZoom(85);
                }}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <File className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                <span>One Page</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  onSetPageMovement('side-to-side');
                  onSetZoom(75);
                }}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <Files className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                <span>Multi Page</span>
              </button>
              <button
                type="button"
                onClick={() => onSetZoom(115)}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <MoveHorizontal className="w-3 h-3 text-sky-600" />
                <span>Page Width</span>
              </button>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Zoom ({zoom}%)</div>
        </div>

        {/* 6. WINDOW GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={onOpenNewWindow}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <AppWindow className="w-3 h-3 text-emerald-600" />
                <span>New Window</span>
              </button>
              <button
                type="button"
                onClick={onArrangeAll}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <LayoutGrid className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                <span>Arrange All</span>
              </button>
              <button
                type="button"
                onClick={onToggleSplit}
                className={`flex items-center gap-1 px-1 py-0.5 rounded whitespace-nowrap ${
                  isSplitView ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-800 font-semibold' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <SplitSquareVertical className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                <span>{isSplitView ? 'Un-split' : 'Split'}</span>
              </button>
            </div>

            {/* Compact side-by-side / sync scroll / reset window icons */}
            <div className="flex flex-col justify-center gap-0.5 px-0.5 border-s border-slate-100 dark:border-slate-800">
              <button
                type="button"
                onClick={() => onToggleSideBySide()}
                title="View Side by Side"
                className={`p-0.5 rounded ${sideBySideDocId ? 'bg-blue-100 text-blue-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500'}`}
              >
                <Columns2 className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={onToggleSyncScroll}
                title="Synchronous Scrolling"
                className={`p-0.5 rounded ${syncScroll ? 'bg-blue-100 text-blue-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500'}`}
              >
                <MoveVertical className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={onResetWindowPosition}
                title="Reset Window Position"
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
              >
                <LayoutGrid className="w-3.5 h-3.5" />
              </button>
            </div>

            {/* Switch Windows */}
            <button
              type="button"
              onClick={() => toggleMenu('switch')}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            >
              <AppWindow className="w-4 h-4 text-sky-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                Switch<br />Win <ChevronDown className="w-2.5 h-2.5" />
              </span>
            </button>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Window</div>

          {openMenu === 'switch' && (
            <div className="absolute top-14 end-0 z-50 w-60 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl text-xs">
              <div className="px-3 py-1 text-[10.5px] font-bold text-slate-400 border-b border-slate-100 dark:border-slate-800">
                Open Reference in Side-by-Side
              </div>
              {otherDocs.length === 0 ? (
                <div className="px-3 py-2 text-slate-400">No other documents in workspace.</div>
              ) : (
                otherDocs.map((d) => (
                  <button
                    key={d.id}
                    type="button"
                    onClick={() => {
                      onToggleSideBySide(d.id);
                      setOpenMenu(null);
                    }}
                    className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 truncate ${
                      sideBySideDocId === d.id ? 'bg-blue-50 text-blue-700 font-semibold' : ''
                    }`}
                  >
                    {d.title} ({d.type.toUpperCase()})
                  </button>
                ))
              )}
              {sideBySideDocId && (
                <button
                  type="button"
                  onClick={() => {
                    onToggleSideBySide(undefined);
                    setOpenMenu(null);
                  }}
                  className="w-full text-start px-3 py-1.5 border-t border-slate-100 dark:border-slate-800 text-red-600 hover:bg-slate-100"
                >
                  Close Side-by-Side Pane
                </button>
              )}
            </div>
          )}
        </div>

        {/* 7. MACROS GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <button
            type="button"
            onClick={() => toggleMenu('macros')}
            className={`flex-1 flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
              isRecordingMacro ? 'bg-red-50 text-red-700 border border-red-300' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
            }`}
          >
            <ScrollText className={`w-4 h-4 ${isRecordingMacro ? 'text-red-600 animate-pulse' : 'text-rose-600'}`} />
            <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
              Macros <ChevronDown className="w-2.5 h-2.5" />
            </span>
          </button>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Macros</div>

          {openMenu === 'macros' && (
            <div className="absolute top-14 end-0 z-50 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl text-xs">
              <button
                type="button"
                onClick={() => {
                  onOpenMacrosDialog();
                  setOpenMenu(null);
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium"
              >
                View Macros...
              </button>
              <button
                type="button"
                onClick={() => {
                  onToggleRecordMacro();
                  setOpenMenu(null);
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
              >
                {isRecordingMacro ? (
                  <>
                    <Square className="w-3 h-3 text-red-600 fill-red-600" />
                    <span className="text-red-600 font-semibold">Stop Recording</span>
                  </>
                ) : (
                  <>
                    <Circle className="w-3 h-3 text-red-600 fill-red-600" />
                    <span>Record Macro...</span>
                  </>
                )}
              </button>
              <button
                type="button"
                onClick={() => {
                  onStatusNote('Normalized extra blank lines and whitespace across manuscript.');
                  setOpenMenu(null);
                  onOpenMacrosDialog();
                }}
                className="w-full text-start px-3 py-1.5 border-t border-slate-100 dark:border-slate-800 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Run Cleanup Macro...
              </button>
            </div>
          )}
        </div>

        {/* 8. SHAREPOINT PROPERTIES GROUP */}
        <div className="flex flex-col justify-between ps-1">
          <button
            type="button"
            onClick={onOpenPropertiesDialog}
            className="flex-1 flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <FileBadge className="w-4 h-4 text-teal-600" />
            <span className="text-[9.5px] leading-tight text-center mt-0.5">Properties</span>
          </button>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">SharePoint</div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 1. IMMERSIVE READER MODAL (Read Aloud + Line Focus + Themes + Text Spacing)
// ============================================================================

export const ImmersiveReaderModal: React.FC<{
  open: boolean;
  title: string;
  plainText: string;
  direction: 'ltr' | 'rtl';
  onClose: () => void;
}> = ({ open, title, plainText, direction, onClose }) => {
  const [theme, setTheme] = useState<'paper' | 'sepia' | 'night'>('sepia');
  const [fontSize, setFontSize] = useState(19);
  const [wideSpacing, setWideSpacing] = useState(false);
  const [lineFocus, setLineFocus] = useState<'off' | '1' | '3'>('off');
  const [speechRate, setSpeechRate] = useState(1);
  const [speaking, setSpeaking] = useState(false);

  useEffect(() => {
    if (!open && typeof window !== 'undefined' && 'speechSynthesis' in window) {
      window.speechSynthesis.cancel();
      setSpeaking(false);
    }
  }, [open]);

  if (!open) return null;

  const toggleSpeak = () => {
    if (typeof window === 'undefined' || !('speechSynthesis' in window)) return;
    if (speaking) {
      window.speechSynthesis.cancel();
      setSpeaking(false);
      return;
    }
    const utter = new SpeechSynthesisUtterance(plainText || title);
    utter.rate = speechRate;
    utter.lang = direction === 'rtl' ? 'ar-SA' : 'en-US';
    utter.onend = () => setSpeaking(false);
    window.speechSynthesis.cancel();
    window.speechSynthesis.speak(utter);
    setSpeaking(true);
  };

  const themeStyle =
    theme === 'night'
      ? 'bg-slate-950 text-slate-100'
      : theme === 'sepia'
      ? 'bg-amber-50/90 text-stone-900'
      : 'bg-white text-slate-900';

  const paragraphs = plainText
    .split(/\n+/)
    .map((p) => p.trim())
    .filter(Boolean);

  return (
    <div className={`fixed inset-0 z-50 flex flex-col ${themeStyle}`}>
      {/* Reader Control Bar */}
      <div className="px-6 py-3 border-b border-slate-300/40 flex flex-wrap items-center justify-between gap-3 text-xs">
        <div className="flex items-center gap-2 font-semibold text-sm">
          <BookOpen className="w-4 h-4 text-sky-600" />
          <span>Immersive Reader — {title}</span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={toggleSpeak}
            className="px-3 py-1.5 rounded bg-sky-600 text-white font-medium flex items-center gap-1.5"
          >
            {speaking ? <Pause className="w-3.5 h-3.5" /> : <Play className="w-3.5 h-3.5" />}
            {speaking ? 'Stop Read Aloud' : 'Read Aloud'}
          </button>

          <select
            aria-label="Reading speed"
            value={speechRate}
            onChange={(e) => setSpeechRate(Number(e.target.value))}
            className="h-7 px-2 rounded border border-slate-300/60 bg-transparent"
          >
            <option value={0.85}>0.85×</option>
            <option value={1}>1.0×</option>
            <option value={1.25}>1.25×</option>
            <option value={1.5}>1.5×</option>
          </select>

          <button
            type="button"
            onClick={() => setWideSpacing((v) => !v)}
            className={`px-2.5 py-1 rounded border ${wideSpacing ? 'border-sky-500 bg-sky-500/15 font-semibold' : 'border-slate-300/60'}`}
          >
            Text Spacing
          </button>

          <select
            aria-label="Line Focus"
            value={lineFocus}
            onChange={(e) => setLineFocus(e.target.value as 'off' | '1' | '3')}
            className="h-7 px-2 rounded border border-slate-300/60 bg-transparent"
          >
            <option value="off">Line Focus: Off</option>
            <option value="1">Line Focus: Highlight Paragraph</option>
            <option value="3">Line Focus: Soft Dim</option>
          </select>

          <div className="flex items-center gap-1">
            {(['paper', 'sepia', 'night'] as const).map((t) => (
              <button
                key={t}
                type="button"
                onClick={() => setTheme(t)}
                className={`px-2 py-1 rounded border capitalize ${theme === t ? 'border-sky-500 font-semibold' : 'border-slate-300/50'}`}
              >
                {t}
              </button>
            ))}
          </div>

          <div className="flex items-center gap-1">
            <button type="button" onClick={() => setFontSize((s) => Math.max(14, s - 2))} className="px-2 py-1 rounded border border-slate-300/60">
              A-
            </button>
            <span>{fontSize}px</span>
            <button type="button" onClick={() => setFontSize((s) => Math.min(28, s + 2))} className="px-2 py-1 rounded border border-slate-300/60">
              A+
            </button>
          </div>

          <button
            type="button"
            onClick={() => {
              if (typeof window !== 'undefined' && 'speechSynthesis' in window) {
                window.speechSynthesis.cancel();
              }
              setSpeaking(false);
              onClose();
            }}
            className="px-3 py-1.5 rounded bg-slate-800 text-white"
          >
            Exit Reader
          </button>
        </div>
      </div>

      {/* Reader Content */}
      <div className="flex-1 overflow-y-auto px-6 py-10">
        <div
          dir={direction}
          style={{
            fontSize: `${fontSize}px`,
            letterSpacing: wideSpacing ? '0.06em' : undefined,
            wordSpacing: wideSpacing ? '0.2em' : undefined,
            lineHeight: wideSpacing ? '2.0' : '1.75',
          }}
          className="max-w-3xl mx-auto space-y-5 font-serif"
        >
          <h1 className="text-2xl font-bold mb-6">{title}</h1>
          {paragraphs.length === 0 ? (
            <p className="opacity-60">Document has no readable text yet.</p>
          ) : (
            paragraphs.map((p, idx) => (
              <p
                key={idx}
                className={`p-2 rounded transition-opacity ${
                  lineFocus === '1' && idx > 0
                    ? 'opacity-30 hover:opacity-100'
                    : lineFocus === '3' && idx > 2
                    ? 'opacity-45 hover:opacity-100'
                    : ''
                }`}
              >
                {p}
              </p>
            ))
          )}
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 2. ZOOM DIALOG MODAL
// ============================================================================

export const ZoomDialogModal: React.FC<{
  open: boolean;
  zoom: number;
  onApplyZoom: (z: number) => void;
  onClose: () => void;
}> = ({ open, zoom, onApplyZoom, onClose }) => {
  const [percent, setPercent] = useState(zoom);

  useEffect(() => {
    if (open) setPercent(zoom);
  }, [open, zoom]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-3">
      <div className="w-full max-w-sm max-h-[calc(100vh-1.5rem)] overflow-y-auto rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shadow-2xl text-xs">
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-950">
          <span className="font-semibold text-sm">Zoom</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="grid grid-cols-2 gap-1.5">
            {[
              ['200%', 200],
              ['100%', 100],
              ['75%', 75],
              ['Page width', 115],
              ['Whole page', 85],
              ['Many pages', 70],
            ].map(([label, val]) => (
              <label key={String(label)} className="flex items-center gap-2 p-1.5 rounded border border-slate-200 dark:border-slate-700 cursor-pointer hover:bg-slate-50 dark:hover:bg-slate-800">
                <input
                  type="radio"
                  name="zoom-preset"
                  checked={percent === Number(val)}
                  onChange={() => setPercent(Number(val))}
                />
                <span>{label}</span>
              </label>
            ))}
          </div>

          <div className="flex items-center gap-2 pt-1">
            <span className="text-slate-500">Percent:</span>
            <input
              type="range"
              min={40}
              max={250}
              value={percent}
              onChange={(e) => setPercent(Number(e.target.value))}
              className="flex-1"
            />
            <input
              type="number"
              min={40}
              max={250}
              value={percent}
              onChange={(e) => setPercent(Math.max(40, Math.min(250, Number(e.target.value) || 100)))}
              className="w-16 h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
          </div>

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button
              type="button"
              onClick={() => {
                onApplyZoom(percent);
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium hover:bg-blue-700"
            >
              OK
            </button>
            <button type="button" onClick={onClose} className="px-4 py-1.5 rounded border border-slate-300 dark:border-slate-700">
              Cancel
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 3. MACROS MANAGER MODAL
// ============================================================================

export const MacrosModal: React.FC<{
  open: boolean;
  macros: SavedMacro[];
  onRunMacro: (macro: SavedMacro) => void;
  onAddCustomMacro: (name: string, snippetHtml: string) => void;
  onClose: () => void;
}> = ({ open, macros, onRunMacro, onAddCustomMacro, onClose }) => {
  const [newName, setNewName] = useState('');
  const [newSnippet, setNewSnippet] = useState('<p><strong>[Peer-Review Note]:</strong> Verify empirical robustness check.</p>');

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
      <div className="w-full max-w-lg rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-950">
          <span className="font-semibold text-sm flex items-center gap-1.5">
            <ScrollText className="w-4 h-4 text-rose-600" />
            Macros Automation
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="space-y-1.5 max-h-56 overflow-y-auto">
            {macros.map((m) => (
              <div key={m.id} className="p-2.5 rounded border border-slate-200 dark:border-slate-700 flex items-center justify-between gap-3">
                <div>
                  <div className="font-semibold">{m.name}</div>
                  <div className="text-[11px] text-slate-500">{m.description}</div>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    onRunMacro(m);
                    onClose();
                  }}
                  className="px-3 py-1 rounded bg-blue-600 text-white font-medium hover:bg-blue-700 shrink-0"
                >
                  Run
                </button>
              </div>
            ))}
          </div>

          <div className="pt-2 border-t border-slate-200 dark:border-slate-800 space-y-1.5">
            <div className="font-semibold">Create Custom Insertion Macro</div>
            <input
              type="text"
              value={newName}
              onChange={(e) => setNewName(e.target.value)}
              placeholder="Macro name (e.g. Insert Methodology Stamp)"
              className="w-full h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
            <textarea
              rows={2}
              value={newSnippet}
              onChange={(e) => setNewSnippet(e.target.value)}
              className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono text-[11px]"
            />
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => {
                  if (newName.trim() && newSnippet.trim()) {
                    onAddCustomMacro(newName.trim(), newSnippet.trim());
                    setNewName('');
                  }
                }}
                className="px-3 py-1.5 rounded bg-emerald-600 text-white font-medium hover:bg-emerald-700"
              >
                Save Macro
              </button>
              <button type="button" onClick={onClose} className="px-4 py-1.5 rounded border border-slate-300 dark:border-slate-700">
                Close
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 4. SHAREPOINT / DOCUMENT PROPERTIES MODAL
// ============================================================================

export const DocumentPropertiesModal: React.FC<{
  open: boolean;
  title: string;
  content: DocxContent;
  wordCount: number;
  charCount: number;
  onChange: (next: DocxContent) => void;
  onClose: () => void;
}> = ({ open, title, content, wordCount, charCount, onChange, onClose }) => {
  const [author, setAuthor] = useState(content.author || '');
  const [subject, setSubject] = useState(content.subject || '');

  useEffect(() => {
    if (open) {
      setAuthor(content.author || '');
      setSubject(content.subject || '');
    }
  }, [open, content.author, content.subject]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
      <div className="w-full max-w-md rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-950">
          <span className="font-semibold text-sm flex items-center gap-1.5">
            <FileBadge className="w-4 h-4 text-teal-600" />
            Document &amp; SharePoint Properties
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="grid grid-cols-2 gap-2 p-2.5 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
            <div><span className="text-slate-400">Title:</span> <strong>{title}</strong></div>
            <div><span className="text-slate-400">Words / Chars:</span> <strong>{wordCount} / {charCount}</strong></div>
            <div><span className="text-slate-400">Page Setup:</span> <strong>{content.pageSize || 'A4'} · {content.orientation || 'portrait'}</strong></div>
            <div><span className="text-slate-400">Target DB:</span> <strong>{(content.targetDatabase || 'scopus').toUpperCase()}</strong></div>
          </div>

          <div className="space-y-1">
            <label className="font-semibold text-slate-600 dark:text-slate-300">Author</label>
            <input
              type="text"
              value={author}
              onChange={(e) => setAuthor(e.target.value)}
              className="w-full h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
          </div>

          <div className="space-y-1">
            <label className="font-semibold text-slate-600 dark:text-slate-300">Subject / Keywords</label>
            <input
              type="text"
              value={subject}
              onChange={(e) => setSubject(e.target.value)}
              className="w-full h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
          </div>

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button
              type="button"
              onClick={() => {
                onChange({ ...content, author, subject });
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-teal-600 text-white font-medium hover:bg-teal-700"
            >
              Save Properties
            </button>
            <button type="button" onClick={onClose} className="px-4 py-1.5 rounded border border-slate-300 dark:border-slate-700">
              Cancel
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
