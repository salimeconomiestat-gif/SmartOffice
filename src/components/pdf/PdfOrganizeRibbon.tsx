import React, { useEffect, useRef, useState } from 'react';
import {
  Hand,
  TextCursorInput,
  Wrench,
  FilePlus2,
  FileX2,
  FileOutput,
  Move,
  Combine,
  Scissors,
  CopyPlus,
  Replace,
  ArrowLeftRight,
  RotateCw,
  Crop,
  Maximize,
  Droplets,
  PaintBucket,
  PanelTopBottomDashed,
  Hash,
  ListOrdered,
  ChevronDown,
  Minimize2,
  GitCompare,
  Sparkles,
  Trash2,
  ArrowDownUp,
  ImagePlus,
  Upload,
  ScanLine,
  FileText,
  FileCode2,
  ScissorsLineDashed,
  Settings2,
} from 'lucide-react';

export type OrganizeModalType =
  | null
  | 'insert-blank'
  | 'insert-text'
  | 'insert-rtf'
  | 'extract'
  | 'move'
  | 'split'
  | 'swap'
  | 'rotate'
  | 'crop'
  | 'resize'
  | 'watermark'
  | 'manage-watermarks'
  | 'background'
  | 'header-footer'
  | 'bates'
  | 'page-numbers'
  | 'compress';

interface PdfOrganizeRibbonProps {
  selectedCount: number;
  pageCount: number;
  onJumpHomeTool: (tool: 'hand' | 'select-text') => void;
  onOpenModal: (modal: Exclude<OrganizeModalType, null>) => void;
  // Immediate file/action triggers
  onInsertPdfFile: () => void;
  onInsertImagesAsPages: () => void;
  onInsertScannedPages: () => void;
  onDeleteSelected: () => void;
  onDeleteOddEven: (parity: 'odd' | 'even') => void;
  onDeleteBlanksDuplicates: () => void;
  onMergePdfFiles: () => void;
  onSplitSinglePages: () => void;
  onDuplicateSelected: () => void;
  onReplacePageFile: () => void;
  onActivateCropTool: () => void;
  onRemoveCroppedContent: () => void;
  onResetCrop: () => void;
  onRemoveAllWatermarks: () => void;
  onQuickWatermark: (text: string) => void;
  onAddBackgroundImage: () => void;
  // Other tools
  onRepairPdf: () => void;
  onComparePdf: () => void;
  onEnhanceScan: () => void;
  onReversePages: () => void;
}

export const PdfOrganizeRibbon: React.FC<PdfOrganizeRibbonProps> = ({
  selectedCount,
  pageCount,
  onJumpHomeTool,
  onOpenModal,
  onInsertPdfFile,
  onInsertImagesAsPages,
  onInsertScannedPages,
  onDeleteSelected,
  onDeleteOddEven,
  onDeleteBlanksDuplicates,
  onMergePdfFiles,
  onSplitSinglePages,
  onDuplicateSelected,
  onReplacePageFile,
  onActivateCropTool,
  onRemoveCroppedContent,
  onResetCrop,
  onRemoveAllWatermarks,
  onQuickWatermark,
  onAddBackgroundImage,
  onRepairPdf,
  onComparePdf,
  onEnhanceScan,
  onReversePages,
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

  const idleCls =
    'bg-transparent border-transparent text-slate-200 hover:bg-slate-800/80 hover:border-slate-700';
  const activeMenuCls =
    'bg-amber-500/20 border-amber-400/70 text-amber-100';

  const bigBtn = (active = false) =>
    `relative flex flex-col items-center justify-center px-2 py-1.5 rounded-lg border text-[10px] leading-tight min-w-[56px] h-[58px] transition ${
      active ? activeMenuCls : idleCls
    }`;

  const smallBtn = (active = false) =>
    `flex items-center gap-1.5 px-1.5 py-1 rounded border text-[11px] whitespace-nowrap transition ${
      active ? activeMenuCls : idleCls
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
    <div ref={rootRef} className="shrink-0 bg-[#0A1120] border-b border-slate-800 flex items-stretch overflow-x-auto px-1.5 py-1.5 gap-0.5">
      {/* 1. TOOLS */}
      {groupWrap(
        'Tools',
        <div className="flex flex-col gap-0.5">
          <button onClick={() => onJumpHomeTool('hand')} className={smallBtn(false)}>
            <Hand className="w-3.5 h-3.5 text-amber-200" /> Hand
          </button>
          <button onClick={() => onJumpHomeTool('select-text')} className={smallBtn(false)}>
            <TextCursorInput className="w-3.5 h-3.5 text-sky-300" /> Select Text
          </button>
          <div className="relative">
            <button onClick={() => toggleMenu('other')} className={smallBtn(openMenu === 'other')}>
              <Wrench className="w-3.5 h-3.5 text-slate-300" /> Other Tools <ChevronDown className="w-2.5 h-2.5 opacity-70" />
            </button>
            {openMenu === 'other' && (
              <div className="absolute left-0 top-full mt-1 w-56 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => onOpenModal('compress'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Minimize2 className="w-3.5 h-3.5 text-emerald-400" /> Compress PDF
                </button>
                <button onClick={() => closeThen(onComparePdf)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <GitCompare className="w-3.5 h-3.5 text-purple-400" /> Compare With Another PDF
                </button>
                <button onClick={() => closeThen(onEnhanceScan)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Sparkles className="w-3.5 h-3.5 text-cyan-400" /> Enhance Scanned Page
                </button>
                <button onClick={() => closeThen(onReversePages)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <ArrowDownUp className="w-3.5 h-3.5 text-sky-400" /> Reverse Page Order
                </button>
                <button onClick={() => closeThen(onDeleteBlanksDuplicates)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Trash2 className="w-3.5 h-3.5 text-rose-400" /> Remove Blank / Duplicate
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button onClick={() => closeThen(onRepairPdf)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left text-amber-200">
                  <Wrench className="w-3.5 h-3.5 text-amber-400" /> Repair PDF (Experimental)
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* 2. PAGES */}
      {groupWrap(
        'Pages',
        <>
          <div className="relative">
            <button onClick={() => toggleMenu('insert')} className={bigBtn(openMenu === 'insert')}>
              <FilePlus2 className="w-5 h-5 mb-0.5 text-emerald-400" />
              <span className="flex items-center gap-0.5">Insert <ChevronDown className="w-2.5 h-2.5" /></span>
            </button>
            {openMenu === 'insert' && (
              <div className="absolute left-0 top-full mt-1 w-64 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(onInsertPdfFile)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center justify-between gap-2 text-left">
                  <span className="flex items-center gap-2"><Upload className="w-3.5 h-3.5 text-sky-400" /> Insert Pages...</span>
                  <span className="text-[10px] text-slate-400 font-mono">Ctrl+Shift+I</span>
                </button>
                <button onClick={() => closeThen(() => onOpenModal('insert-blank'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <FilePlus2 className="w-3.5 h-3.5 text-emerald-400" /> Insert Empty Pages...
                </button>
                <button onClick={() => closeThen(onInsertImagesAsPages)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <ImagePlus className="w-3.5 h-3.5 text-purple-400" /> Insert Images...
                </button>
                <button
                  onClick={() => closeThen(onInsertScannedPages)}
                  title="Accepts camera or scanner image files and enhances them as grayscale scanned PDF pages"
                  className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <ScanLine className="w-3.5 h-3.5 text-cyan-400" /> Insert Scanned Pages...
                </button>
                <button onClick={() => closeThen(() => onOpenModal('insert-text'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <FileText className="w-3.5 h-3.5 text-amber-300" /> Insert Text...
                </button>
                <button onClick={() => closeThen(() => onOpenModal('insert-rtf'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <FileCode2 className="w-3.5 h-3.5 text-blue-300" /> Insert RTF...
                </button>
              </div>
            )}
          </div>

          <div className="relative">
            <button onClick={() => toggleMenu('delete')} className={bigBtn(openMenu === 'delete')}>
              <FileX2 className="w-5 h-5 mb-0.5 text-rose-400" />
              <span className="flex items-center gap-0.5">Delete <ChevronDown className="w-2.5 h-2.5" /></span>
            </button>
            {openMenu === 'delete' && (
              <div className="absolute left-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(onDeleteSelected)} disabled={pageCount <= 1} className="w-full px-2 py-1.5 rounded hover:bg-red-900/40 text-red-200 disabled:opacity-40 text-left">
                  Delete Selected ({selectedCount})
                </button>
                <button onClick={() => closeThen(() => onDeleteOddEven('odd'))} disabled={pageCount <= 1} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 disabled:opacity-40 text-left">
                  Delete Odd Pages
                </button>
                <button onClick={() => closeThen(() => onDeleteOddEven('even'))} disabled={pageCount <= 1} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 disabled:opacity-40 text-left">
                  Delete Even Pages
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button onClick={() => closeThen(onDeleteBlanksDuplicates)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Remove Blank / Duplicates
                </button>
              </div>
            )}
          </div>

          <button onClick={() => onOpenModal('extract')} className={bigBtn(false)} title="Extract Pages">
            <FileOutput className="w-5 h-5 mb-0.5 text-sky-400" />
            <span>Extract<br />Pages</span>
          </button>

          <div className="flex flex-col gap-0.5">
            <button onClick={() => onOpenModal('move')} className={smallBtn(false)}>
              <Move className="w-3.5 h-3.5 text-sky-300" /> Move Pages
            </button>
            <button onClick={onMergePdfFiles} className={smallBtn(false)}>
              <Combine className="w-3.5 h-3.5 text-blue-400" /> Merge Pages
            </button>
            <div className="relative">
              <button onClick={() => toggleMenu('split')} className={smallBtn(openMenu === 'split')}>
                <Scissors className="w-3.5 h-3.5 text-amber-400" /> Split <ChevronDown className="w-2.5 h-2.5 opacity-70" />
              </button>
              {openMenu === 'split' && (
                <div className="absolute left-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                  <button onClick={() => closeThen(() => onOpenModal('split'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                    Split Every N Pages...
                  </button>
                  <button onClick={() => closeThen(() => onOpenModal('extract'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                    Split by Page Range...
                  </button>
                  <button onClick={() => closeThen(onSplitSinglePages)} disabled={pageCount <= 1} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 disabled:opacity-40 text-left">
                    Split All into Single PDFs
                  </button>
                </div>
              )}
            </div>
          </div>

          <div className="flex flex-col gap-0.5">
            <button onClick={onDuplicateSelected} className={smallBtn(false)}>
              <CopyPlus className="w-3.5 h-3.5 text-indigo-300" /> Duplicate Pages
            </button>
            <button onClick={onReplacePageFile} className={smallBtn(false)}>
              <Replace className="w-3.5 h-3.5 text-amber-300" /> Replace Pages
            </button>
            <button onClick={() => onOpenModal('swap')} disabled={pageCount < 2} className={`${smallBtn(false)} disabled:opacity-40`}>
              <ArrowLeftRight className="w-3.5 h-3.5 text-cyan-400" /> Swap Pages
            </button>
          </div>
        </>
      )}

      {/* 3. TRANSFORM PAGES */}
      {groupWrap(
        'Transform Pages',
        <>
          <button onClick={() => onOpenModal('rotate')} className={bigBtn(false)} title="Rotate Pages">
            <RotateCw className="w-5 h-5 mb-0.5 text-sky-400" />
            <span>Rotate</span>
          </button>

          <div className="relative">
            <button onClick={() => toggleMenu('crop')} className={bigBtn(openMenu === 'crop')} title="Crop Pages">
              <Crop className="w-5 h-5 mb-0.5 text-cyan-300" />
              <span className="flex items-center gap-0.5">Crop <ChevronDown className="w-2.5 h-2.5" /></span>
            </button>
            {openMenu === 'crop' && (
              <div className="absolute left-0 top-full mt-1 w-64 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => onOpenModal('crop'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center justify-between gap-2 text-left">
                  <span className="flex items-center gap-2"><Crop className="w-3.5 h-3.5 text-cyan-300" /> Crop Pages...</span>
                  <span className="text-[10px] text-slate-400 font-mono">Ctrl+Shift+T</span>
                </button>
                <button onClick={() => closeThen(onActivateCropTool)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Crop className="w-3.5 h-3.5 text-sky-400" /> Crop Page Tool
                </button>
                <button
                  onClick={() => closeThen(onRemoveCroppedContent)}
                  title="Permanently discards cropped-out content by rasterizing cropped pages to their visible crop area"
                  className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <ScissorsLineDashed className="w-3.5 h-3.5 text-amber-400" /> Remove Cropped Content
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button onClick={() => closeThen(onResetCrop)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left text-slate-400">
                  Reset Crop Box
                </button>
              </div>
            )}
          </div>

          <button onClick={() => onOpenModal('resize')} className={bigBtn(false)} title="Resize Pages">
            <Maximize className="w-5 h-5 mb-0.5 text-blue-400" />
            <span>Resize</span>
          </button>
        </>
      )}

      {/* 4. PAGE MARKS */}
      {groupWrap(
        'Page Marks',
        <>
          <div className="relative">
            <button onClick={() => toggleMenu('watermark')} className={bigBtn(openMenu === 'watermark')}>
              <Droplets className="w-5 h-5 mb-0.5 text-rose-400" />
              <span className="flex items-center gap-0.5">Watermarks <ChevronDown className="w-2.5 h-2.5" /></span>
            </button>
            {openMenu === 'watermark' && (
              <div className="absolute right-0 top-full mt-1 w-56 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => onOpenModal('watermark'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 font-semibold text-left">
                  <Droplets className="w-3.5 h-3.5 text-emerald-400" /> Add...
                </button>
                <button onClick={() => closeThen(onRemoveAllWatermarks)} className="w-full px-2 py-1.5 rounded hover:bg-red-900/40 flex items-center gap-2 text-red-200 text-left">
                  <Trash2 className="w-3.5 h-3.5 text-rose-400" /> Remove All...
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button onClick={() => closeThen(() => onOpenModal('manage-watermarks'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left">
                  <Settings2 className="w-3.5 h-3.5 text-sky-400" /> Manage...
                </button>
                <div className="h-px bg-slate-800 my-1" />
                {['CONFIDENTIAL', 'DRAFT', 'APPROVED', 'سري', 'مسودة', 'معتمد'].map((txt) => (
                  <button key={txt} onClick={() => closeThen(() => onQuickWatermark(txt))} className="w-full px-2 py-1 rounded hover:bg-slate-800 text-left text-slate-300">
                    Stamp: {txt}
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="relative">
            <button onClick={() => toggleMenu('background')} className={bigBtn(openMenu === 'background')}>
              <PaintBucket className="w-5 h-5 mb-0.5 text-sky-400" />
              <span className="flex items-center gap-0.5">Background <ChevronDown className="w-2.5 h-2.5" /></span>
            </button>
            {openMenu === 'background' && (
              <div className="absolute right-0 top-full mt-1 w-52 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button onClick={() => closeThen(() => onOpenModal('background'))} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left">
                  Color &amp; Border...
                </button>
                <button onClick={() => closeThen(onAddBackgroundImage)} className="w-full px-2 py-1.5 rounded hover:bg-slate-800 text-left flex items-center gap-2">
                  <ImagePlus className="w-3.5 h-3.5 text-emerald-400" /> Background Image...
                </button>
              </div>
            )}
          </div>

          <button onClick={() => onOpenModal('header-footer')} className={bigBtn(false)}>
            <PanelTopBottomDashed className="w-5 h-5 mb-0.5 text-amber-400" />
            <span>Header &amp;<br />Footer</span>
          </button>

          <button onClick={() => onOpenModal('bates')} className={bigBtn(false)}>
            <Hash className="w-5 h-5 mb-0.5 text-indigo-300" />
            <span>Bates<br />Numbering</span>
          </button>

          <button onClick={() => onOpenModal('page-numbers')} className={bigBtn(false)}>
            <ListOrdered className="w-5 h-5 mb-0.5 text-emerald-300" />
            <span>Number<br />Pages</span>
          </button>
        </>
      )}
    </div>
  );
};
