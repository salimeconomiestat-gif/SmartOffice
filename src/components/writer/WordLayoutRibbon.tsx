import React, { useState } from 'react';
import {
  ChevronDown,
  Maximize,
  FileSpreadsheet,
  Columns,
  SplitSquareVertical,
  ListOrdered,
  Pilcrow,
  Indent,
  Outdent,
  MoveVertical,
  LayoutGrid,
  WrapText,
  BringToFront,
  SendToBack,
  MousePointerSquareDashed,
  AlignHorizontalJustifyCenter,
  Group,
  RotateCw,
} from 'lucide-react';
import type { DocxContent } from '../../types/office';

interface WordLayoutRibbonProps {
  content: DocxContent;
  showSelectionPane: boolean;
  hasSelectedObject: boolean;
  indentLeftCm: number;
  indentRightCm: number;
  spacingBeforePt: number;
  spacingAfterPt: number;
  onChange: (next: DocxContent) => void;
  onInsertHtml: (html: string) => void;
  onExec: (command: string, value?: string) => void;
  onUpdateParagraphIndent: (side: 'left' | 'right', cm: number) => void;
  onUpdateParagraphSpacing: (edge: 'before' | 'after', pt: number) => void;
  onToggleSelectionPane: () => void;
  onArrangePosition: (preset: 'inline' | 'top-left' | 'top-center' | 'top-right' | 'center' | 'bottom-center') => void;
  onArrangeWrap: (mode: 'inline' | 'square-left' | 'square-right' | 'tight' | 'top-bottom' | 'behind' | 'front') => void;
  onArrangeLayer: (dir: 'forward' | 'front' | 'backward' | 'back') => void;
  onArrangeAlign: (align: 'left' | 'center' | 'right' | 'justify') => void;
  onArrangeGroup: (action: 'group' | 'ungroup') => void;
  onArrangeRotate: (op: 'cw90' | 'ccw90' | 'flipH' | 'flipV' | 'reset') => void;
  onOpenParagraphDialog: () => void;
  onStatusNote: (msg: string) => void;
}

type LayoutMenuKey =
  | null
  | 'margins'
  | 'orientation'
  | 'size'
  | 'columns'
  | 'breaks'
  | 'linenumbers'
  | 'hyphenation'
  | 'position'
  | 'wrap'
  | 'forward'
  | 'backward'
  | 'align'
  | 'group'
  | 'rotate';

export const WordLayoutRibbon: React.FC<WordLayoutRibbonProps> = ({
  content,
  showSelectionPane,
  hasSelectedObject,
  indentLeftCm,
  indentRightCm,
  spacingBeforePt,
  spacingAfterPt,
  onChange,
  onInsertHtml,
  onExec,
  onUpdateParagraphIndent,
  onUpdateParagraphSpacing,
  onToggleSelectionPane,
  onArrangePosition,
  onArrangeWrap,
  onArrangeLayer,
  onArrangeAlign,
  onArrangeGroup,
  onArrangeRotate,
  onOpenParagraphDialog,
  onStatusNote,
}) => {
  const [openMenu, setOpenMenu] = useState<LayoutMenuKey>(null);

  const customM = content.customMarginsCm || { top: 2.54, bottom: 2.54, left: 2.54, right: 2.54 };

  const toggleMenu = (k: LayoutMenuKey) => setOpenMenu((prev) => (prev === k ? null : k));
  const closeMenus = () => setOpenMenu(null);

  return (
    <div className="w-full">
      <div className="flex flex-wrap items-stretch gap-1 text-[11px]">
        {/* 1. PAGE SETUP GROUP */}
        <div className="flex flex-col justify-between pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            {/* Margins */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('margins')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Page Margins"
              >
                <Maximize className="w-4 h-4 text-blue-600" />
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Margins <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'margins' && (
                <div className="absolute top-12 start-0 z-40 w-64 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-1">
                  {[
                    { id: 'normal', label: 'Normal (2.54 cm all sides)' },
                    { id: 'narrow', label: 'Narrow (1.27 cm all sides)' },
                    { id: 'moderate', label: 'Moderate (2.54 × 1.91 cm)' },
                    { id: 'wide', label: 'Wide (2.54 × 5.08 cm)' },
                    { id: 'mirrored', label: 'Mirrored (Book Binding)' },
                  ].map((m) => (
                    <button
                      key={m.id}
                      type="button"
                      onClick={() => {
                        onChange({
                          ...content,
                          margins: m.id as DocxContent['margins'],
                          customMarginsCm: undefined,
                        });
                        closeMenus();
                      }}
                      className={`w-full text-start px-2.5 py-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                        content.margins === m.id && !content.customMarginsCm
                          ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300'
                          : ''
                      }`}
                    >
                      {m.label}
                    </button>
                  ))}
                  <div className="pt-2 border-t border-slate-100 dark:border-slate-800 space-y-1.5">
                    <div className="text-[10.5px] font-semibold text-slate-500">Custom Margins (cm)</div>
                    <div className="grid grid-cols-2 gap-1.5">
                      {(['top', 'bottom', 'left', 'right'] as const).map((edge) => (
                        <label key={edge} className="flex items-center justify-between gap-1 text-[11px]">
                          <span className="capitalize text-slate-500">{edge}:</span>
                          <input
                            type="number"
                            step={0.25}
                            min={0.5}
                            max={8}
                            value={customM[edge]}
                            onChange={(e) =>
                              onChange({
                                ...content,
                                customMarginsCm: { ...customM, [edge]: Math.max(0.5, Math.min(8, Number(e.target.value) || 1)) },
                              })
                            }
                            className="w-14 h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                          />
                        </label>
                      ))}
                    </div>
                  </div>
                </div>
              )}
            </div>

            {/* Orientation */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('orientation')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Page Orientation"
              >
                <FileSpreadsheet className="w-4 h-4 text-slate-700 dark:text-slate-200" />
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Orientation <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'orientation' && (
                <div className="absolute top-12 start-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button
                    type="button"
                    onClick={() => {
                      onChange({ ...content, orientation: 'portrait' });
                      closeMenus();
                    }}
                    className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                      (content.orientation || 'portrait') === 'portrait' ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                    }`}
                  >
                    Portrait
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onChange({ ...content, orientation: 'landscape' });
                      closeMenus();
                    }}
                    className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                      content.orientation === 'landscape' ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                    }`}
                  >
                    Landscape
                  </button>
                </div>
              )}
            </div>

            {/* Size */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('size')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Page Size"
              >
                <div className="w-3.5 h-4 border border-blue-600 rounded-xs bg-blue-50/40" />
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Size <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'size' && (
                <div className="absolute top-12 start-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {[
                    { id: 'A4', label: 'A4 (21 × 29.7 cm)' },
                    { id: 'Letter', label: 'Letter (21.59 × 27.94 cm)' },
                    { id: 'Legal', label: 'Legal (21.59 × 35.56 cm)' },
                    { id: 'A3', label: 'A3 (29.7 × 42 cm)' },
                    { id: 'A5', label: 'A5 (14.8 × 21 cm)' },
                    { id: 'B5', label: 'B5 (17.6 × 25 cm)' },
                  ].map((s) => (
                    <button
                      key={s.id}
                      type="button"
                      onClick={() => {
                        onChange({ ...content, pageSize: s.id as DocxContent['pageSize'] });
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                        (content.pageSize || 'A4') === s.id ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                      }`}
                    >
                      {s.label}
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Columns */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('columns')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Columns"
              >
                <Columns className="w-4 h-4 text-blue-600" />
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Columns <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'columns' && (
                <div className="absolute top-12 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {[
                    { preset: 'one', cols: 1 as const, label: 'One Column' },
                    { preset: 'two', cols: 2 as const, label: 'Two Columns (IEEE)' },
                    { preset: 'three', cols: 3 as const, label: 'Three Columns' },
                    { preset: 'left', cols: 2 as const, label: 'Left Sidebar Split' },
                    { preset: 'right', cols: 2 as const, label: 'Right Sidebar Split' },
                  ].map((c) => (
                    <button
                      key={c.preset}
                      type="button"
                      onClick={() => {
                        onChange({
                          ...content,
                          columns: c.cols,
                          columnPreset: c.preset as DocxContent['columnPreset'],
                        });
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                        (content.columnPreset || (content.columns === 2 ? 'two' : content.columns === 3 ? 'three' : 'one')) === c.preset
                          ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300'
                          : ''
                      }`}
                    >
                      {c.label}
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Breaks / Line Numbers / Hyphenation */}
            <div className="flex flex-col justify-center gap-0.5 ps-0.5">
              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('breaks')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <SplitSquareVertical className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                    <span>Breaks</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'breaks' && (
                  <div className="absolute top-6 start-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml('<hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" /><p></p>');
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Page Break
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml('<div style="break-after:column;border-top:1px dotted #94a3b8;margin:10px 0;"></div><p></p>');
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Column Break
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml('<br style="clear:both;" />');
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Text Wrapping Break
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml('<hr data-page-break="true" data-section-break="next-page" style="border:none;border-top:2px double #3b82f6;margin:24px 0;" /><p></p>');
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Section Break (Next Page)
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onInsertHtml('<hr style="border:none;border-top:1px dashed #3b82f6;margin:16px 0;" /><p></p>');
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Section Break (Continuous)
                    </button>
                  </div>
                )}
              </div>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('linenumbers')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <ListOrdered className="w-3 h-3 text-blue-600" />
                    <span>Line Numbers</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'linenumbers' && (
                  <div className="absolute top-6 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    {[
                      { id: 'none', label: 'None' },
                      { id: 'continuous', label: 'Continuous (1, 2, 3...)' },
                      { id: 'section', label: 'Restart Each Section' },
                    ].map((ln) => (
                      <button
                        key={ln.id}
                        type="button"
                        onClick={() => {
                          onChange({ ...content, lineNumbers: ln.id as DocxContent['lineNumbers'] });
                          closeMenus();
                        }}
                        className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                          (content.lineNumbers || 'none') === ln.id ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                        }`}
                      >
                        {ln.label}
                      </button>
                    ))}
                  </div>
                )}
              </div>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('hyphenation')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <Pilcrow className="w-3 h-3 text-slate-600 dark:text-slate-300" />
                    <span>Hyphenation</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'hyphenation' && (
                  <div className="absolute top-6 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button
                      type="button"
                      onClick={() => {
                        onChange({ ...content, hyphenation: 'none' });
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                        (content.hyphenation || 'none') === 'none' ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                      }`}
                    >
                      None
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onChange({ ...content, hyphenation: 'auto' });
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                        content.hyphenation === 'auto' ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                      }`}
                    >
                      Automatic Hyphenation
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onExec('insertText', '\u00AD');
                        onStatusNote('Inserted optional soft hyphen at cursor.');
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Manual (Insert Soft Hyphen)
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Page Setup</div>
        </div>

        {/* 2. PARAGRAPH GROUP (Indent Left/Right + Spacing Before/After) */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-start gap-2">
            {/* Indent */}
            <div className="space-y-0.5">
              <div className="text-[10px] font-medium text-slate-500">Indent</div>
              <label className="flex items-center gap-1">
                <Indent className="w-3 h-3 text-blue-600 shrink-0" />
                <span className="w-7 text-[10.5px]">Left:</span>
                <input
                  type="number"
                  step={0.25}
                  min={0}
                  max={8}
                  value={indentLeftCm}
                  onChange={(e) => onUpdateParagraphIndent('left', Math.max(0, Math.min(8, Number(e.target.value) || 0)))}
                  className="w-13 h-5.5 px-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-[10.5px] tabular-nums"
                />
                <span className="text-[9.5px] text-slate-400">cm</span>
              </label>
              <label className="flex items-center gap-1">
                <Outdent className="w-3 h-3 text-blue-600 shrink-0" />
                <span className="w-7 text-[10.5px]">Right:</span>
                <input
                  type="number"
                  step={0.25}
                  min={0}
                  max={8}
                  value={indentRightCm}
                  onChange={(e) => onUpdateParagraphIndent('right', Math.max(0, Math.min(8, Number(e.target.value) || 0)))}
                  className="w-13 h-5.5 px-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-[10.5px] tabular-nums"
                />
                <span className="text-[9.5px] text-slate-400">cm</span>
              </label>
            </div>

            {/* Spacing */}
            <div className="space-y-0.5">
              <div className="text-[10px] font-medium text-slate-500">Spacing</div>
              <label className="flex items-center gap-1">
                <MoveVertical className="w-3 h-3 text-blue-600 shrink-0" />
                <span className="w-8 text-[10.5px]">Before:</span>
                <input
                  type="number"
                  step={2}
                  min={0}
                  max={48}
                  value={spacingBeforePt}
                  onChange={(e) => onUpdateParagraphSpacing('before', Math.max(0, Math.min(48, Number(e.target.value) || 0)))}
                  className="w-13 h-5.5 px-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-[10.5px] tabular-nums"
                />
                <span className="text-[9.5px] text-slate-400">pt</span>
              </label>
              <label className="flex items-center gap-1">
                <MoveVertical className="w-3 h-3 text-blue-600 shrink-0" />
                <span className="w-8 text-[10.5px]">After:</span>
                <input
                  type="number"
                  step={2}
                  min={0}
                  max={48}
                  value={spacingAfterPt}
                  onChange={(e) => onUpdateParagraphSpacing('after', Math.max(0, Math.min(48, Number(e.target.value) || 0)))}
                  className="w-13 h-5.5 px-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-[10.5px] tabular-nums"
                />
                <span className="text-[9.5px] text-slate-400">pt</span>
              </label>
            </div>
          </div>
          <div className="flex items-center justify-between pt-0.5">
            <span className="w-4" />
            <span className="text-[9.5px] text-slate-400">Paragraph</span>
            <button
              type="button"
              onClick={onOpenParagraphDialog}
              title="Paragraph Settings..."
              className="w-3.5 h-3.5 flex items-center justify-center rounded-xs text-[9.5px] text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-blue-600 border border-slate-300/70 dark:border-slate-700"
            >
              ↘
            </button>
          </div>
        </div>

        {/* 3. ARRANGE GROUP */}
        <div className="flex flex-col justify-between ps-1">
          <div className="flex items-stretch gap-0.5">
            {/* Position */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('position')}
                className={`h-full flex flex-col items-center justify-center px-1 py-0.5 rounded ${
                  hasSelectedObject ? 'hover:bg-slate-100 dark:hover:bg-slate-800' : 'opacity-65 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
                title="Object Position on Page"
              >
                <LayoutGrid className="w-4 h-4 text-slate-600 dark:text-slate-300" />
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Position <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'position' && (
                <div className="absolute top-12 end-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {[
                    ['inline', 'In Line with Text'],
                    ['top-left', 'Top Left (Square Wrap)'],
                    ['top-center', 'Top Center'],
                    ['top-right', 'Top Right (Square Wrap)'],
                    ['center', 'Middle Center'],
                    ['bottom-center', 'Bottom Center'],
                  ].map(([id, lbl]) => (
                    <button
                      key={id}
                      type="button"
                      onClick={() => {
                        onArrangePosition(id as Parameters<typeof onArrangePosition>[0]);
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      {lbl}
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Wrap Text */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('wrap')}
                className={`h-full flex flex-col items-center justify-center px-1 py-0.5 rounded ${
                  hasSelectedObject ? 'hover:bg-slate-100 dark:hover:bg-slate-800' : 'opacity-65 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
                title="Wrap Text Around Object"
              >
                <WrapText className="w-4 h-4 text-slate-600 dark:text-slate-300" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Wrap Text <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'wrap' && (
                <div className="absolute top-12 end-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {[
                    ['inline', 'In Line with Text'],
                    ['square-left', 'Square (Float Left)'],
                    ['square-right', 'Square (Float Right)'],
                    ['tight', 'Tight Margin Wrap'],
                    ['top-bottom', 'Top and Bottom'],
                    ['behind', 'Behind Text (z-index)'],
                    ['front', 'In Front of Text (z-index)'],
                  ].map(([id, lbl]) => (
                    <button
                      key={id}
                      type="button"
                      onClick={() => {
                        onArrangeWrap(id as Parameters<typeof onArrangeWrap>[0]);
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      {lbl}
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Bring Forward */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('forward')}
                className={`h-full flex flex-col items-center justify-center px-1 py-0.5 rounded ${
                  hasSelectedObject ? 'hover:bg-slate-100 dark:hover:bg-slate-800' : 'opacity-65 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
                title="Bring Forward"
              >
                <BringToFront className="w-4 h-4 text-slate-600 dark:text-slate-300" />
                <span className="text-[9px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Bring<br />Forward <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'forward' && (
                <div className="absolute top-12 end-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onArrangeLayer('forward'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Bring Forward</button>
                  <button type="button" onClick={() => { onArrangeLayer('front'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Bring to Front</button>
                </div>
              )}
            </div>

            {/* Send Backward */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('backward')}
                className={`h-full flex flex-col items-center justify-center px-1 py-0.5 rounded ${
                  hasSelectedObject ? 'hover:bg-slate-100 dark:hover:bg-slate-800' : 'opacity-65 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
                title="Send Backward"
              >
                <SendToBack className="w-4 h-4 text-slate-600 dark:text-slate-300" />
                <span className="text-[9px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Send<br />Backward <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'backward' && (
                <div className="absolute top-12 end-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onArrangeLayer('backward'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Send Backward</button>
                  <button type="button" onClick={() => { onArrangeLayer('back'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Send to Back</button>
                </div>
              )}
            </div>

            {/* Selection Pane */}
            <button
              type="button"
              onClick={() => {
                closeMenus();
                onToggleSelectionPane();
              }}
              className={`h-full flex flex-col items-center justify-center px-1 py-0.5 rounded ${
                showSelectionPane
                  ? 'bg-blue-50 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Toggle Selection Pane"
            >
              <MousePointerSquareDashed className="w-4 h-4 text-amber-600" />
              <span className="text-[9px] leading-tight text-center mt-0.5">Selection<br />Pane</span>
            </button>

            {/* Align / Group / Rotate */}
            <div className="flex flex-col justify-center gap-0.5 ps-0.5">
              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('align')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <AlignHorizontalJustifyCenter className="w-3 h-3 text-blue-600" />
                    <span>Align</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'align' && (
                  <div className="absolute top-6 end-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onArrangeAlign('left'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Align Left</button>
                    <button type="button" onClick={() => { onArrangeAlign('center'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Align Center</button>
                    <button type="button" onClick={() => { onArrangeAlign('right'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Align Right</button>
                    <button type="button" onClick={() => { onArrangeAlign('justify'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Justify Full Width</button>
                  </div>
                )}
              </div>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('group')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <Group className="w-3 h-3 text-slate-500" />
                    <span>Group</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'group' && (
                  <div className="absolute top-6 end-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onArrangeGroup('group'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Group into Frame</button>
                    <button type="button" onClick={() => { onArrangeGroup('ungroup'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Ungroup Frame</button>
                  </div>
                )}
              </div>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('rotate')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <RotateCw className="w-3 h-3 text-slate-500" />
                    <span>Rotate</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'rotate' && (
                  <div className="absolute top-6 end-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onArrangeRotate('cw90'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Rotate Right 90°</button>
                    <button type="button" onClick={() => { onArrangeRotate('ccw90'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Rotate Left 90°</button>
                    <button type="button" onClick={() => { onArrangeRotate('flipH'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Flip Horizontal</button>
                    <button type="button" onClick={() => { onArrangeRotate('flipV'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Flip Vertical</button>
                    <button type="button" onClick={() => { onArrangeRotate('reset'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500">Reset Transform</button>
                  </div>
                )}
              </div>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Arrange</div>
        </div>
      </div>
    </div>
  );
};
