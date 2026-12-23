import React from 'react';
import {
  Hand,
  TextCursorInput,
  FileSignature,
  ShieldAlert,
  Stamp,
  Layers,
  ShieldCheck,
  Minimize2,
  Download,
  FileText,
  FileSpreadsheet,
  Presentation,
  Images,
  FileUp,
  MessageSquareMore,
  Copy,
  StickyNote,
  Highlighter,
  Strikethrough,
  List,
  GitCompare,
  Binoculars,
  Replace,
  Bookmark,
  BookmarkPlus,
  Sparkles,
  Trash2,
  Keyboard,
  SlidersHorizontal,
  Info,
  Printer,
} from 'lucide-react';
import type { HomeTool } from './PdfHomeRibbon';

interface SharedRibbonProps {
  activeTool: HomeTool;
  onSelectTool: (t: HomeTool) => void;
}

const groupWrap = (label: string, children: React.ReactNode) => (
  <div className="flex flex-col items-stretch border-r border-slate-800/90 pr-2.5 mr-2.5 last:border-r-0 last:pr-0 last:mr-0 shrink-0">
    <div className="flex items-center gap-1 h-[68px]">{children}</div>
    <div className="text-[9px] text-slate-500 text-center uppercase tracking-wider mt-0.5 select-none">{label}</div>
  </div>
);

const bigBtn = (active = false) =>
  `flex flex-col items-center justify-center px-2.5 py-1.5 rounded-lg border text-[10px] leading-tight min-w-[60px] h-[64px] transition shrink-0 text-center ${
    active
      ? 'bg-amber-400/20 border-amber-400/70 text-amber-100 shadow-inner'
      : 'bg-transparent border-transparent text-slate-200 hover:bg-slate-800/80 hover:border-slate-700'
  }`;

const smallBtn = (active = false) =>
  `flex items-center gap-1.5 px-2 py-1 rounded border text-[11px] leading-none transition whitespace-nowrap ${
    active
      ? 'bg-amber-400/20 border-amber-400/70 text-amber-100 shadow-inner'
      : 'bg-transparent border-transparent text-slate-200 hover:bg-slate-800/80 hover:border-slate-700'
  }`;

/* ---------- 1. PROTECT RIBBON ---------- */
export const PdfProtectRibbon: React.FC<
  SharedRibbonProps & {
    objectsCount: number;
    onOpenSign: () => void;
    onOpenSecurityForm: () => void;
    onOpenWatermark: () => void;
    onFlattenAll: () => void;
    onRunQcAudit: () => void;
    onOpenCompress: () => void;
  }
> = ({
  activeTool,
  onSelectTool,
  objectsCount,
  onOpenSign,
  onOpenSecurityForm,
  onOpenWatermark,
  onFlattenAll,
  onRunQcAudit,
  onOpenCompress,
}) => (
  <div className="bg-[#0B1222] border-b border-slate-800 px-3 py-1.5 flex items-stretch overflow-x-auto shrink-0 select-none">
    {groupWrap(
      'Tools',
      <div className="flex flex-col gap-0.5">
        <button onClick={() => onSelectTool('hand')} className={smallBtn(activeTool === 'hand')}>
          <Hand className="w-3.5 h-3.5 text-amber-300" /> Hand
        </button>
        <button onClick={() => onSelectTool('select-text')} className={smallBtn(activeTool === 'select-text')}>
          <TextCursorInput className="w-3.5 h-3.5 text-sky-300" /> Select Text
        </button>
      </div>
    )}
    {groupWrap(
      'Sign & Mark',
      <>
        <button onClick={onOpenSign} className={bigBtn(false)}>
          <FileSignature className="w-5 h-5 mb-0.5 text-rose-400" />
          <span>Sign<br />Document</span>
        </button>
        <button onClick={onOpenSecurityForm} className={bigBtn(false)}>
          <ShieldAlert className="w-5 h-5 mb-0.5 text-red-400" />
          <span>Redact &amp;<br />Metadata</span>
        </button>
        <button onClick={onOpenWatermark} className={bigBtn(false)}>
          <Stamp className="w-5 h-5 mb-0.5 text-amber-300" />
          <span>Security<br />Watermark</span>
        </button>
      </>
    )}
    {groupWrap(
      'Document Security',
      <>
        <button onClick={onFlattenAll} disabled={objectsCount === 0} className={`${bigBtn(false)} disabled:opacity-40`}>
          <Layers className="w-5 h-5 mb-0.5 text-emerald-400" />
          <span>Flatten<br />({objectsCount})</span>
        </button>
        <button onClick={onRunQcAudit} className={bigBtn(false)}>
          <ShieldCheck className="w-5 h-5 mb-0.5 text-sky-400" />
          <span>Security &amp;<br />QC Audit</span>
        </button>
        <button onClick={onOpenCompress} className={bigBtn(false)}>
          <Minimize2 className="w-5 h-5 mb-0.5 text-violet-300" />
          <span>Optimize /<br />Clean</span>
        </button>
      </>
    )}
  </div>
);

/* ---------- 2. SHARE RIBBON ---------- */
export const PdfShareRibbon: React.FC<{
  onDownloadPdf: () => void;
  onPrintPdf: () => void;
  onExportWord: () => void;
  onExportExcel: () => void;
  onExportPowerPoint: () => void;
  onExportImages: () => void;
  onExportCommentsJson: () => void;
  onOpenCommentsSummary: () => void;
  onCopyPagePng: () => void;
}> = ({
  onDownloadPdf,
  onPrintPdf,
  onExportWord,
  onExportExcel,
  onExportPowerPoint,
  onExportImages,
  onExportCommentsJson,
  onOpenCommentsSummary,
  onCopyPagePng,
}) => (
  <div className="bg-[#0B1222] border-b border-slate-800 px-3 py-1.5 flex items-stretch overflow-x-auto shrink-0 select-none">
    {groupWrap(
      'File Share',
      <>
        <button onClick={onDownloadPdf} className={bigBtn(false)}>
          <Download className="w-5 h-5 mb-0.5 text-blue-400" />
          <span>Download<br />PDF</span>
        </button>
        <button onClick={onPrintPdf} className={bigBtn(false)}>
          <Printer className="w-5 h-5 mb-0.5 text-slate-200" />
          <span>Print /<br />Save PDF</span>
        </button>
        <button onClick={onCopyPagePng} className={bigBtn(false)}>
          <Copy className="w-5 h-5 mb-0.5 text-cyan-300" />
          <span>Copy Page<br />PNG</span>
        </button>
      </>
    )}
    {groupWrap(
      'Send As Format',
      <>
        <button onClick={onExportWord} className={bigBtn(false)}>
          <FileText className="w-5 h-5 mb-0.5 text-blue-400" />
          <span>Word<br />(.docx)</span>
        </button>
        <button onClick={onExportExcel} className={bigBtn(false)}>
          <FileSpreadsheet className="w-5 h-5 mb-0.5 text-emerald-400" />
          <span>Excel<br />(.xlsx)</span>
        </button>
        <button onClick={onExportPowerPoint} className={bigBtn(false)}>
          <Presentation className="w-5 h-5 mb-0.5 text-orange-400" />
          <span>Slides<br />(.pptx)</span>
        </button>
        <button onClick={onExportImages} className={bigBtn(false)}>
          <Images className="w-5 h-5 mb-0.5 text-sky-400" />
          <span>Images<br />(ZIP)</span>
        </button>
      </>
    )}
    {groupWrap(
      'Review Package',
      <>
        <button onClick={onExportCommentsJson} className={bigBtn(false)}>
          <FileUp className="w-5 h-5 mb-0.5 text-amber-300" />
          <span>Export<br />Comments</span>
        </button>
        <button onClick={onOpenCommentsSummary} className={bigBtn(false)}>
          <MessageSquareMore className="w-5 h-5 mb-0.5 text-emerald-300" />
          <span>Share<br />Summary</span>
        </button>
      </>
    )}
  </div>
);

/* ---------- 3. REVIEW RIBBON ---------- */
export const PdfReviewRibbon: React.FC<
  SharedRibbonProps & {
    onToggleCommentsList: () => void;
    onOpenCommentsSummary: () => void;
    onComparePdfs: () => void;
    onRunQcAudit: () => void;
    onToggleSearchPane: () => void;
    onOpenFindReplace: () => void;
  }
> = ({
  activeTool,
  onSelectTool,
  onToggleCommentsList,
  onOpenCommentsSummary,
  onComparePdfs,
  onRunQcAudit,
  onToggleSearchPane,
  onOpenFindReplace,
}) => (
  <div className="bg-[#0B1222] border-b border-slate-800 px-3 py-1.5 flex items-stretch overflow-x-auto shrink-0 select-none">
    {groupWrap(
      'Quick Markup',
      <>
        <button onClick={() => onSelectTool('note')} className={bigBtn(activeTool === 'note')}>
          <StickyNote className="w-5 h-5 mb-0.5 text-amber-300" />
          <span>Sticky<br />Note</span>
        </button>
        <button onClick={() => onSelectTool('highlight')} className={bigBtn(activeTool === 'highlight')}>
          <Highlighter className="w-5 h-5 mb-0.5 text-yellow-300" />
          <span>Highlight<br />Text</span>
        </button>
        <button onClick={() => onSelectTool('strikeout')} className={bigBtn(activeTool === 'strikeout')}>
          <Strikethrough className="w-5 h-5 mb-0.5 text-rose-400" />
          <span>Strikeout</span>
        </button>
      </>
    )}
    {groupWrap(
      'Comments',
      <>
        <button onClick={onToggleCommentsList} className={bigBtn(false)}>
          <List className="w-5 h-5 mb-0.5 text-amber-300" />
          <span>Comments<br />List</span>
        </button>
        <button onClick={onOpenCommentsSummary} className={bigBtn(false)}>
          <MessageSquareMore className="w-5 h-5 mb-0.5 text-sky-400" />
          <span>Summarize<br />Review</span>
        </button>
      </>
    )}
    {groupWrap(
      'Compare & Verify',
      <>
        <button onClick={onComparePdfs} className={bigBtn(false)}>
          <GitCompare className="w-5 h-5 mb-0.5 text-indigo-400" />
          <span>Compare<br />PDFs...</span>
        </button>
        <button onClick={onRunQcAudit} className={bigBtn(false)}>
          <ShieldCheck className="w-5 h-5 mb-0.5 text-emerald-400" />
          <span>QC &amp;<br />Accessibility</span>
        </button>
        <button onClick={onToggleSearchPane} className={bigBtn(false)}>
          <Binoculars className="w-5 h-5 mb-0.5 text-amber-300" />
          <span>Search<br />Document</span>
        </button>
        <button onClick={onOpenFindReplace} className={bigBtn(false)}>
          <Replace className="w-5 h-5 mb-0.5 text-sky-300" />
          <span>Find &amp;<br />Replace</span>
        </button>
      </>
    )}
  </div>
);

/* ---------- 4. BOOKMARKS RIBBON ---------- */
export const PdfBookmarksRibbon: React.FC<{
  pageNumber: number;
  bookmarksCount: number;
  onAddBookmark: () => void;
  onOpenBookmarksPane: () => void;
  onAutoBuildBookmarks: () => void;
  onExportBookmarks: () => void;
  onClearBookmarks: () => void;
}> = ({
  pageNumber,
  bookmarksCount,
  onAddBookmark,
  onOpenBookmarksPane,
  onAutoBuildBookmarks,
  onExportBookmarks,
  onClearBookmarks,
}) => (
  <div className="bg-[#0B1222] border-b border-slate-800 px-3 py-1.5 flex items-stretch overflow-x-auto shrink-0 select-none">
    {groupWrap(
      'Create Bookmarks',
      <>
        <button onClick={onAddBookmark} className={bigBtn(false)}>
          <BookmarkPlus className="w-5 h-5 mb-0.5 text-amber-400" />
          <span>Add<br />(Page {pageNumber})</span>
        </button>
        <button onClick={onAutoBuildBookmarks} className={bigBtn(false)}>
          <Sparkles className="w-5 h-5 mb-0.5 text-violet-400" />
          <span>Auto-Build<br />TOC</span>
        </button>
      </>
    )}
    {groupWrap(
      'Manage Outline',
      <>
        <button onClick={onOpenBookmarksPane} className={bigBtn(false)}>
          <Bookmark className="w-5 h-5 mb-0.5 text-sky-400" />
          <span>Bookmarks<br />Pane ({bookmarksCount})</span>
        </button>
        <button onClick={onExportBookmarks} disabled={bookmarksCount === 0} className={`${bigBtn(false)} disabled:opacity-40`}>
          <Download className="w-5 h-5 mb-0.5 text-emerald-400" />
          <span>Export<br />Outline</span>
        </button>
        <button onClick={onClearBookmarks} disabled={bookmarksCount === 0} className={`${bigBtn(false)} disabled:opacity-40`}>
          <Trash2 className="w-5 h-5 mb-0.5 text-rose-400" />
          <span>Clear All</span>
        </button>
      </>
    )}
  </div>
);

/* ---------- 5. HELP RIBBON ---------- */
export const PdfHelpRibbon: React.FC<{
  onOpenCustomizeToolbars: () => void;
  onShowShortcuts: () => void;
  onOpenProperties: () => void;
  onRunQcAudit: () => void;
}> = ({ onOpenCustomizeToolbars, onShowShortcuts, onOpenProperties, onRunQcAudit }) => (
  <div className="bg-[#0B1222] border-b border-slate-800 px-3 py-1.5 flex items-stretch overflow-x-auto shrink-0 select-none">
    {groupWrap(
      'Workspace & Shortcuts',
      <>
        <button onClick={onShowShortcuts} className={bigBtn(false)}>
          <Keyboard className="w-5 h-5 mb-0.5 text-sky-400" />
          <span>Keyboard<br />Shortcuts</span>
        </button>
        <button onClick={onOpenCustomizeToolbars} className={bigBtn(false)}>
          <SlidersHorizontal className="w-5 h-5 mb-0.5 text-amber-300" />
          <span>Customize<br />Toolbars</span>
        </button>
      </>
    )}
    {groupWrap(
      'Diagnostics & Info',
      <>
        <button onClick={onOpenProperties} className={bigBtn(false)}>
          <Info className="w-5 h-5 mb-0.5 text-emerald-400" />
          <span>Document<br />Properties</span>
        </button>
        <button onClick={onRunQcAudit} className={bigBtn(false)}>
          <ShieldCheck className="w-5 h-5 mb-0.5 text-indigo-300" />
          <span>PDF Health<br />Check</span>
        </button>
      </>
    )}
  </div>
);
