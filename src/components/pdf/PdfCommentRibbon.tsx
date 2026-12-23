import React, { useEffect, useRef, useState } from 'react';
import {
  Hand,
  TextCursorInput,
  Wrench,
  MessageSquareText,
  Type,
  Square,
  MessageSquareQuote,
  StickyNote,
  Paperclip,
  Volume2,
  Highlighter,
  Underline,
  Strikethrough,
  FilePlus,
  Replace,
  CheckCheck,
  Minus,
  Circle,
  Cloud,
  ArrowUpRight,
  Waypoints,
  Pentagon,
  Stamp,
  Pencil,
  Eraser,
  Ruler,
  Shapes,
  Hexagon,
  Box,
  MessageSquareMore,
  FileDown,
  FileUp,
  Eye,
  Layers,
  List,
  Palette,
  ChevronDown,
  Camera,
  SquarePen,
} from 'lucide-react';
import { QUICK_STAMPS, type HomeTool } from './PdfHomeRibbon';

export type CommentVisibilityFilter = 'all' | 'none' | 'notes' | 'markup' | 'drawings' | 'measure';
export type MeasureUnit = 'mm' | 'cm' | 'in' | 'pt';

export interface CommentStyleConfig {
  strokeColor: string;
  fillColor: string;
  borderWidth: number;
  opacity: number;
  measureUnit: MeasureUnit;
  author: string;
}

export const DEFAULT_COMMENT_STYLE: CommentStyleConfig = {
  strokeColor: '#EF4444',
  fillColor: '',
  borderWidth: 2,
  opacity: 1,
  measureUnit: 'mm',
  author: 'Reviewer',
};

interface PdfCommentRibbonProps {
  activeTool: HomeTool;
  onSelectTool: (tool: HomeTool) => void;
  visibilityFilter: CommentVisibilityFilter;
  onChangeVisibilityFilter: (filter: CommentVisibilityFilter) => void;
  commentsCount: number;
  onAttachFile: () => void;
  onOpenSoundModal: () => void;
  onOpen3dModal: () => void;
  onPlaceStamp: (stamp: { label: string; color: string; bg: string }) => void;
  onOpenSummaryModal: () => void;
  onImportComments: () => void;
  onExportComments: () => void;
  onFlattenComments: () => void;
  onOpenCommentsList: () => void;
  onOpenStylesModal: () => void;
}

export const PdfCommentRibbon: React.FC<PdfCommentRibbonProps> = ({
  activeTool,
  onSelectTool,
  visibilityFilter,
  onChangeVisibilityFilter,
  commentsCount,
  onAttachFile,
  onOpenSoundModal,
  onOpen3dModal,
  onPlaceStamp,
  onOpenSummaryModal,
  onImportComments,
  onExportComments,
  onFlattenComments,
  onOpenCommentsList,
  onOpenStylesModal,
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

  const iconBtn = (active = false) =>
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

  return (
    <div
      ref={rootRef}
      className="shrink-0 bg-[#0A1120] border-b border-slate-800 flex items-stretch overflow-x-auto px-1.5 py-1.5 gap-0.5"
    >
      {/* 1. TOOLS */}
      {groupWrap(
        'Tools',
        <>
          <div className="flex flex-col gap-0.5">
            <button onClick={() => onSelectTool('hand')} className={smallBtn(activeTool === 'hand')}>
              <Hand className="w-3.5 h-3.5 text-amber-200" /> Hand
            </button>
            <button onClick={() => onSelectTool('select-text')} className={smallBtn(activeTool === 'select-text')}>
              <TextCursorInput className="w-3.5 h-3.5 text-sky-300" /> Select Text
            </button>
            <div className="relative">
              <button onClick={() => toggleMenu('other')} className={smallBtn(openMenu === 'other')}>
                <Wrench className="w-3.5 h-3.5 text-slate-300" /> Other Tools <ChevronDown className="w-2.5 h-2.5 opacity-70" />
              </button>
              {openMenu === 'other' && (
                <div className="absolute left-0 top-full mt-1 w-48 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  <button onClick={() => closeThen(() => onSelectTool('snapshot'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                    <Camera className="w-3.5 h-3.5 text-sky-400" /> Snapshot Area
                  </button>
                  <button onClick={() => closeThen(() => onSelectTool('edit-all'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                    <SquarePen className="w-3.5 h-3.5 text-amber-300" /> Edit Objects
                  </button>
                </div>
              )}
            </div>
          </div>

          <button onClick={() => onSelectTool('select-comments')} className={bigBtn(activeTool === 'select-comments')} title="Select, move, and edit comments">
            <MessageSquareText className="w-5 h-5 mb-0.5 text-amber-300" />
            <span>Select<br />Comments</span>
          </button>
        </>
      )}

      {/* 2. TEXT */}
      {groupWrap(
        'Text',
        <div className="flex flex-col gap-0.5">
          <button onClick={() => onSelectTool('typewriter')} className={smallBtn(activeTool === 'typewriter')}>
            <Type className="w-3.5 h-3.5 text-slate-200" /> Typewriter
          </button>
          <button onClick={() => onSelectTool('add-text')} className={smallBtn(activeTool === 'add-text')}>
            <Square className="w-3.5 h-3.5 text-rose-400" /> Text Box
          </button>
          <button onClick={() => onSelectTool('callout')} className={smallBtn(activeTool === 'callout')} title="Text box with leader arrow">
            <MessageSquareQuote className="w-3.5 h-3.5 text-sky-400" /> Callout
          </button>
        </div>
      )}

      {/* 3. NOTE */}
      {groupWrap(
        'Note',
        <div className="flex flex-col gap-0.5">
          <button onClick={() => onSelectTool('note')} className={smallBtn(activeTool === 'note')}>
            <StickyNote className="w-3.5 h-3.5 text-yellow-300" /> Sticky Note
          </button>
          <button onClick={onAttachFile} className={smallBtn(false)} title="Attach any file pin onto the PDF page">
            <Paperclip className="w-3.5 h-3.5 text-sky-300" /> Attach File
          </button>
          <button onClick={onOpenSoundModal} className={smallBtn(false)} title="Record or upload a voice/audio note">
            <Volume2 className="w-3.5 h-3.5 text-blue-400" /> Sound
          </button>
        </div>
      )}

      {/* 4. TEXT MARKUP */}
      {groupWrap(
        'Text Markup',
        <>
          <div className="flex flex-col gap-0.5">
            <button onClick={() => onSelectTool('highlight')} className={smallBtn(activeTool === 'highlight')}>
              <Highlighter className="w-3.5 h-3.5 text-yellow-300" /> Highlight
            </button>
            <button onClick={() => onSelectTool('underline')} className={smallBtn(activeTool === 'underline')}>
              <Underline className="w-3.5 h-3.5 text-emerald-400" /> Underline
            </button>
            <button onClick={() => onSelectTool('strikeout')} className={smallBtn(activeTool === 'strikeout')}>
              <Strikethrough className="w-3.5 h-3.5 text-rose-400" /> Strikeout
            </button>
          </div>
          <div className="flex flex-col gap-0.5">
            <button onClick={() => onSelectTool('insert-text')} className={smallBtn(activeTool === 'insert-text')} title="Place caret marker suggesting inserted text">
              <FilePlus className="w-3.5 h-3.5 text-sky-400" /> Insert Text
            </button>
            <button onClick={() => onSelectTool('replace-text')} className={smallBtn(activeTool === 'replace-text')} title="Mark text to replace with a comment note">
              <Replace className="w-3.5 h-3.5 text-blue-400" /> Replace Text
            </button>
          </div>
          <div className="relative">
            <button onClick={() => toggleMenu('text-corr')} className={bigBtn(openMenu === 'text-corr')} title="Quick proofreading markup">
              <CheckCheck className="w-5 h-5 mb-0.5 text-emerald-400" />
              <span>Text<br />Correction</span>
            </button>
            {openMenu === 'text-corr' && (
              <div className="absolute left-0 top-full mt-1 w-48 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => onSelectTool('insert-text'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Insert Text Caret (^)
                </button>
                <button onClick={() => closeThen(() => onSelectTool('replace-text'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Replace Text Mark
                </button>
                <button onClick={() => closeThen(() => onSelectTool('strikeout'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Strikeout Text
                </button>
                <button onClick={() => closeThen(() => onSelectTool('highlight'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Highlight Issue
                </button>
              </div>
            )}
          </div>
        </>
      )}

      {/* 5. DRAWING */}
      {groupWrap(
        'Drawing',
        <>
          <div className="grid grid-cols-3 gap-0.5 pr-1 border-r border-slate-800/80">
            <button onClick={() => onSelectTool('line')} title="Line" className={iconBtn(activeTool === 'line')}>
              <Minus className="w-3.5 h-3.5 text-rose-400 -rotate-45" />
            </button>
            <button onClick={() => onSelectTool('oval')} title="Oval / Ellipse" className={iconBtn(activeTool === 'oval')}>
              <Circle className="w-3.5 h-3.5 text-rose-400" />
            </button>
            <button onClick={() => onSelectTool('cloud')} title="Cloud" className={iconBtn(activeTool === 'cloud')}>
              <Cloud className="w-3.5 h-3.5 text-rose-400" />
            </button>
            <button onClick={() => onSelectTool('arrow')} title="Arrow" className={iconBtn(activeTool === 'arrow')}>
              <ArrowUpRight className="w-3.5 h-3.5 text-rose-400" />
            </button>
            <button onClick={() => onSelectTool('polyline')} title="Polygon Line (Click points, double-click to finish)" className={iconBtn(activeTool === 'polyline')}>
              <Waypoints className="w-3.5 h-3.5 text-rose-400" />
            </button>
            <button onClick={() => onSelectTool('polygon')} title="Polygon (Click points, double-click to close)" className={iconBtn(activeTool === 'polygon')}>
              <Pentagon className="w-3.5 h-3.5 text-rose-400" />
            </button>
            <button onClick={() => onSelectTool('rect')} title="Rectangle" className={`${iconBtn(activeTool === 'rect')} col-span-3`}>
              <Square className="w-3.5 h-3.5 text-sky-400" />
            </button>
          </div>

          <div className="relative">
            <button onClick={() => toggleMenu('stamp')} className={bigBtn(openMenu === 'stamp')}>
              <Stamp className="w-5 h-5 mb-0.5 text-emerald-400" />
              <span className="flex items-center gap-0.5">Stamp <ChevronDown className="w-2.5 h-2.5" /></span>
            </button>
            {openMenu === 'stamp' && (
              <div className="absolute left-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1.5 z-50 grid grid-cols-2 gap-1 text-[10px]">
                {QUICK_STAMPS.map((st) => (
                  <button
                    key={st.label}
                    onClick={() => closeThen(() => onPlaceStamp(st))}
                    className="px-2 py-1 rounded border font-bold text-center hover:scale-[1.02] transition"
                    style={{ color: st.color, backgroundColor: st.bg, borderColor: st.color }}
                  >
                    {st.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="flex flex-col gap-0.5">
            <button onClick={() => onSelectTool('pencil')} className={smallBtn(activeTool === 'pencil')} title="Freehand pencil drawing">
              <Pencil className="w-3.5 h-3.5 text-amber-300" /> Pencil
            </button>
            <button onClick={() => onSelectTool('eraser')} className={smallBtn(activeTool === 'eraser')} title="Click any comment or drawing to erase it">
              <Eraser className="w-3.5 h-3.5 text-rose-300" /> Eraser
            </button>
          </div>
        </>
      )}

      {/* 6. MEASURE */}
      {groupWrap(
        'Measure',
        <div className="flex flex-col gap-0.5">
          <button onClick={() => onSelectTool('distance')} className={smallBtn(activeTool === 'distance')} title="Measure distance between 2 points">
            <Ruler className="w-3.5 h-3.5 text-rose-400" /> Distance
          </button>
          <button onClick={() => onSelectTool('perimeter')} className={smallBtn(activeTool === 'perimeter')} title="Measure perimeter (click points, double-click to finish)">
            <Shapes className="w-3.5 h-3.5 text-rose-400" /> Perimeter
          </button>
          <button onClick={() => onSelectTool('area')} className={smallBtn(activeTool === 'area')} title="Measure polygon area (click points, double-click to close)">
            <Hexagon className="w-3.5 h-3.5 text-rose-400" /> Area
          </button>
        </div>
      )}

      {/* 7. MEDIA */}
      {groupWrap(
        'Media',
        <button onClick={onOpen3dModal} className={bigBtn(false)} title="Add interactive 3D object annotation badge">
          <Box className="w-5 h-5 mb-0.5 text-sky-400" />
          <span>Add<br />3D</span>
        </button>
      )}

      {/* 8. MANAGE COMMENTS */}
      {groupWrap(
        'Manage Comments',
        <>
          <button onClick={onOpenSummaryModal} className={bigBtn(false)} title="Summarize all comments across pages">
            <MessageSquareMore className="w-5 h-5 mb-0.5 text-amber-300" />
            <span>Summarize<br />Comments</span>
          </button>

          <div className="flex flex-col gap-0.5">
            <button onClick={onImportComments} className={smallBtn(false)}>
              <FileDown className="w-3.5 h-3.5 text-emerald-400" /> Import
            </button>
            <button onClick={onExportComments} className={smallBtn(false)}>
              <FileUp className="w-3.5 h-3.5 text-purple-400" /> Export
            </button>
            <div className="relative">
              <button onClick={() => toggleMenu('show-comments')} className={smallBtn(openMenu === 'show-comments' || visibilityFilter !== 'all')}>
                <Eye className="w-3.5 h-3.5 text-sky-400" /> Show <ChevronDown className="w-2.5 h-2.5 opacity-70" />
              </button>
              {openMenu === 'show-comments' && (
                <div className="absolute right-0 top-full mt-1 w-48 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  {([
                    ['all', 'Show All Comments'],
                    ['none', 'Hide All Comments'],
                    ['notes', 'Notes / Attachments Only'],
                    ['markup', 'Text Markup Only'],
                    ['drawings', 'Drawings / Shapes Only'],
                    ['measure', 'Measurements Only'],
                  ] as const).map(([val, lbl]) => (
                    <button
                      key={val}
                      onClick={() => closeThen(() => onChangeVisibilityFilter(val))}
                      className={`w-full px-2 py-1.5 rounded text-left hover:bg-slate-800 flex justify-between ${visibilityFilter === val ? 'bg-blue-600/30 text-blue-200 font-semibold' : ''}`}
                    >
                      <span>{lbl}</span>
                      <span>{visibilityFilter === val ? '✓' : ''}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>

          <div className="flex flex-col gap-0.5">
            <button onClick={onFlattenComments} disabled={commentsCount === 0} className={`${smallBtn(false)} disabled:opacity-40`} title="Burn all comments permanently into PDF pages">
              <Layers className="w-3.5 h-3.5 text-amber-300" /> Flatten
            </button>
            <button onClick={onOpenCommentsList} className={smallBtn(false)}>
              <List className="w-3.5 h-3.5 text-sky-300" /> Comments List
            </button>
            <button onClick={onOpenStylesModal} className={smallBtn(false)}>
              <Palette className="w-3.5 h-3.5 text-pink-400" /> Comment Styles
            </button>
          </div>
        </>
      )}
    </div>
  );
};
