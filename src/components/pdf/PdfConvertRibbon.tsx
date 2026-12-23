import React, { useEffect, useRef, useState } from 'react';
import {
  Hand,
  TextCursorInput,
  Wrench,
  ChevronDown,
  Camera,
  SquarePen,
  MessageSquareText,
  ScanLine,
  Files,
  File,
  Layers,
  Images,
  FileText,
  FileSpreadsheet,
  Presentation,
  ScanText,
  Sparkles,
  MoveRight,
  Palette,
  Image as ImageIcon,
  FileCode2,
  Combine,
  Wand2,
} from 'lucide-react';
import type { HomeTool } from './PdfHomeRibbon';

export type ConvertModalType =
  | null
  | 'scan-camera'
  | 'blank'
  | 'rasterize'
  | 'export-images'
  | 'ocr'
  | 'enhance-scans'
  | 'deskew'
  | 'convert-colors';

interface PdfConvertRibbonProps {
  activeTool: HomeTool;
  onSelectTool: (tool: HomeTool) => void;
  onOpenModal: (modal: ConvertModalType) => void;
  onImportScannedImages: () => void;
  onOpenAiCreator: () => void;
  onImportImagesToPdf: () => void;
  onImportDocsToPdf: () => void;
  onCombineMultiplePdfs: () => void;
  onExportWord: () => void;
  onExportExcel: () => void;
  onExportPowerPoint: () => void;
}

export const PdfConvertRibbon: React.FC<PdfConvertRibbonProps> = ({
  activeTool,
  onSelectTool,
  onOpenModal,
  onImportScannedImages,
  onOpenAiCreator,
  onImportImagesToPdf,
  onImportDocsToPdf,
  onCombineMultiplePdfs,
  onExportWord,
  onExportExcel,
  onExportPowerPoint,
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
  const activeCls = 'bg-amber-400/20 border-amber-400/70 text-amber-100 shadow-inner';

  const bigBtn = (active: boolean) =>
    `flex flex-col items-center justify-center px-2.5 py-1.5 rounded-lg border text-[10px] leading-tight min-w-[60px] h-[68px] transition shrink-0 text-center ${
      active ? activeCls : idleCls
    }`;

  const smallBtn = (active: boolean) =>
    `flex items-center gap-1.5 px-2 py-1 rounded border text-[11px] leading-none transition whitespace-nowrap ${
      active ? activeCls : idleCls
    }`;

  const groupWrap = (label: string, children: React.ReactNode) => (
    <div className="flex flex-col items-stretch border-r border-slate-800/90 pr-2.5 mr-2.5 last:border-r-0 last:pr-0 last:mr-0 shrink-0">
      <div className="flex items-center gap-1 h-[72px]">{children}</div>
      <div className="text-[9px] text-slate-500 text-center uppercase tracking-wider mt-0.5 select-none">{label}</div>
    </div>
  );

  return (
    <div
      ref={rootRef}
      className="bg-[#0B1222] border-b border-slate-800 px-3 py-1.5 flex items-stretch overflow-x-auto shrink-0 select-none"
    >
      {/* 1. TOOLS */}
      {groupWrap(
        'Tools',
        <div className="flex flex-col gap-0.5">
          <button
            onClick={() => onSelectTool('hand')}
            className={smallBtn(activeTool === 'hand')}
            title="Pan canvas (Esc)"
          >
            <Hand className="w-3.5 h-3.5 text-amber-300" /> Hand
          </button>
          <button
            onClick={() => onSelectTool('select-text')}
            className={smallBtn(activeTool === 'select-text')}
            title="Select PDF text"
          >
            <TextCursorInput className="w-3.5 h-3.5 text-sky-300" /> Select Text
          </button>
          <div className="relative">
            <button onClick={() => toggleMenu('other')} className={smallBtn(openMenu === 'other')}>
              <Wrench className="w-3.5 h-3.5 text-slate-300" /> Other Tools <ChevronDown className="w-2.5 h-2.5 opacity-70" />
            </button>
            {openMenu === 'other' && (
              <div className="absolute left-0 top-full mt-1 w-44 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button
                  onClick={() => closeThen(() => onSelectTool('snapshot'))}
                  className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <Camera className="w-3.5 h-3.5 text-sky-400" /> Snapshot Area
                </button>
                <button
                  onClick={() => closeThen(() => onSelectTool('edit-all'))}
                  className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <SquarePen className="w-3.5 h-3.5 text-emerald-400" /> Edit Objects
                </button>
                <button
                  onClick={() => closeThen(() => onSelectTool('select-comments'))}
                  className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <MessageSquareText className="w-3.5 h-3.5 text-amber-300" /> Select Comments
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* 2. CREATE */}
      {groupWrap(
        'Create',
        <>
          <div className="relative">
            <button
              onClick={() => toggleMenu('scan')}
              className={bigBtn(openMenu === 'scan')}
              title="Scan documents via camera or scanned images"
            >
              <ScanLine className="w-5 h-5 mb-0.5 text-sky-400" />
              <span className="flex items-center gap-0.5">
                Scan <ChevronDown className="w-2.5 h-2.5 opacity-70" />
              </span>
            </button>
            {openMenu === 'scan' && (
              <div className="absolute left-0 top-full mt-1 w-56 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button
                  onClick={() => closeThen(() => onOpenModal('scan-camera'))}
                  className="w-full px-2.5 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <Camera className="w-3.5 h-3.5 text-sky-400" /> Scan from Camera...
                </button>
                <button
                  onClick={() => closeThen(onImportScannedImages)}
                  className="w-full px-2.5 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <ImageIcon className="w-3.5 h-3.5 text-emerald-400" /> From Scanned Image(s)...
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button
                  onClick={() => closeThen(onOpenAiCreator)}
                  className="w-full px-2.5 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left text-violet-200"
                >
                  <Wand2 className="w-3.5 h-3.5 text-violet-400" /> Create PDF from Prompt...
                </button>
              </div>
            )}
          </div>

          <div className="relative">
            <button
              onClick={() => toggleMenu('from-files')}
              className={bigBtn(openMenu === 'from-files')}
              title="Create PDF from images, documents, or combine PDFs"
            >
              <Files className="w-5 h-5 mb-0.5 text-blue-400" />
              <span className="flex items-center gap-0.5">
                From<br />Files <ChevronDown className="w-2.5 h-2.5 opacity-70" />
              </span>
            </button>
            {openMenu === 'from-files' && (
              <div className="absolute left-0 top-full mt-1 w-60 rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 text-[11px]">
                <button
                  onClick={() => closeThen(onImportImagesToPdf)}
                  className="w-full px-2.5 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <ImageIcon className="w-3.5 h-3.5 text-emerald-400" /> From Images (PNG/JPG/WEBP)...
                </button>
                <button
                  onClick={() => closeThen(onImportDocsToPdf)}
                  className="w-full px-2.5 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <FileCode2 className="w-3.5 h-3.5 text-sky-400" /> From Word / Excel / TXT / HTML...
                </button>
                <div className="h-px bg-slate-800 my-1" />
                <button
                  onClick={() => closeThen(onCombineMultiplePdfs)}
                  className="w-full px-2.5 py-1.5 rounded hover:bg-slate-800 flex items-center gap-2 text-left"
                >
                  <Combine className="w-3.5 h-3.5 text-amber-300" /> Combine Multiple PDFs...
                </button>
              </div>
            )}
          </div>

          <button
            onClick={() => onOpenModal('blank')}
            className={bigBtn(false)}
            title="Create or append blank PDF pages"
          >
            <File className="w-5 h-5 mb-0.5 text-slate-200" />
            <span>Blank</span>
          </button>
        </>
      )}

      {/* 3. MODIFY */}
      {groupWrap(
        'Modify',
        <button
          onClick={() => onOpenModal('rasterize')}
          className={bigBtn(false)}
          title="Flatten vector pages into rasterized images inside the PDF"
        >
          <Layers className="w-5 h-5 mb-0.5 text-cyan-300" />
          <span>Rasterize<br />Pages</span>
        </button>
      )}

      {/* 4. EXPORT */}
      {groupWrap(
        'Export',
        <>
          <button
            onClick={() => onOpenModal('export-images')}
            className={bigBtn(false)}
            title="Export PDF pages to PNG, JPG, or WEBP (ZIP archive for multi-page)"
          >
            <Images className="w-5 h-5 mb-0.5 text-emerald-400" />
            <span>Export to<br />Image(s)</span>
          </button>
          <button
            onClick={onExportWord}
            className={bigBtn(false)}
            title="Convert PDF to Microsoft Word (.docx)"
          >
            <div className="w-6 h-6 mb-0.5 rounded bg-blue-600/90 flex items-center justify-center shadow-sm">
              <FileText className="w-3.5 h-3.5 text-white" />
            </div>
            <span>To MS-<br />Word</span>
          </button>
          <button
            onClick={onExportExcel}
            className={bigBtn(false)}
            title="Convert PDF tables/data to Microsoft Excel (.xlsx)"
          >
            <div className="w-6 h-6 mb-0.5 rounded bg-emerald-600/90 flex items-center justify-center shadow-sm">
              <FileSpreadsheet className="w-3.5 h-3.5 text-white" />
            </div>
            <span>To MS-<br />Excel</span>
          </button>
          <button
            onClick={onExportPowerPoint}
            className={bigBtn(false)}
            title="Convert PDF pages to Microsoft PowerPoint (.pptx)"
          >
            <div className="w-6 h-6 mb-0.5 rounded bg-orange-600/90 flex items-center justify-center shadow-sm">
              <Presentation className="w-3.5 h-3.5 text-white" />
            </div>
            <span>To MS-<br />PowerPoint</span>
          </button>
        </>
      )}

      {/* 5. OCR */}
      {groupWrap(
        'OCR',
        <button
          onClick={() => onOpenModal('ocr')}
          className={bigBtn(false)}
          title="Recognize text in scanned pages (Arabic / English / French)"
        >
          <ScanText className="w-5 h-5 mb-0.5 text-amber-300" />
          <span>OCR<br />Page(s)</span>
        </button>
      )}

      {/* 6. ENHANCE PAGES */}
      {groupWrap(
        'Enhance Pages',
        <>
          <button
            onClick={() => onOpenModal('enhance-scans')}
            className={bigBtn(false)}
            title="Clean paper background, boost contrast, sharpen scanned pages"
          >
            <Sparkles className="w-5 h-5 mb-0.5 text-sky-400" />
            <span>Enhance<br />Scans</span>
          </button>
          <button
            onClick={() => onOpenModal('deskew')}
            className={bigBtn(false)}
            title="Auto-detect and straighten tilted/skewed scanned pages"
          >
            <MoveRight className="w-5 h-5 mb-0.5 text-indigo-300" />
            <span>Deskew<br />Pages</span>
          </button>
        </>
      )}

      {/* 7. CONVERT COLORS */}
      {groupWrap(
        'Convert Colors',
        <button
          onClick={() => onOpenModal('convert-colors')}
          className={bigBtn(false)}
          title="Convert pages to Grayscale, Black & White, Sepia, Invert, Warm, Muted, or Vivid"
        >
          <div className="w-6 h-6 mb-0.5 rounded-full bg-gradient-to-tr from-rose-500 via-amber-400 to-sky-500 flex items-center justify-center shadow-sm">
            <Palette className="w-3.5 h-3.5 text-slate-950" />
          </div>
          <span>Convert<br />Colors</span>
        </button>
      )}
    </div>
  );
};
