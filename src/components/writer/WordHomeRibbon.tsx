import React, { useState } from 'react';
import {
  ClipboardPaste,
  Scissors,
  Copy,
  Paintbrush,
  Bold,
  Italic,
  Underline,
  Strikethrough,
  Subscript,
  Superscript,
  Eraser,
  Highlighter,
  List,
  ListOrdered,
  ListTree,
  Outdent,
  Indent,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  ArrowUpDown,
  PaintBucket,
  Grid,
  Pilcrow,
  Search,
  LayoutGrid,
  ChevronDown,
  Save,
  Undo2,
  Redo2,
  Sparkles,
  GraduationCap,
  ShieldCheck,
  BookMarked,
  Sigma,
  Table2,
  FileText,
} from 'lucide-react';
import type { DocxContent } from '../../types/office';

interface WordHomeRibbonProps {
  content: DocxContent;
  copiedFormatActive: boolean;
  onChange: (next: DocxContent) => void;
  onExec: (command: string, value?: string) => void;
  onInsertHtml: (html: string) => void;
  onClipboard: (kind: 'cut' | 'copy' | 'paste' | 'paste_plain') => void;
  onFormatPainter: () => void;
  onApplyFontSizePt: (pt: number) => void;
  onApplyCase: (mode: 'sentence' | 'lower' | 'upper' | 'title' | 'toggle') => void;
  onApplyUnderlineStyle: (style: 'solid' | 'double' | 'dotted' | 'dashed' | 'wavy' | 'none') => void;
  onApplyTextEffect: (effect: 'outline-blue' | 'shadow' | 'glow-gold' | 'small-caps' | 'gradient' | 'clear') => void;
  onApplyListStyle: (kind: 'ul' | 'ol' | 'multilevel', variant: string) => void;
  onApplyParagraphShading: (color: string) => void;
  onApplyParagraphBorder: (borderKind: 'bottom' | 'top' | 'left' | 'right' | 'box' | 'none' | 'hr') => void;
  onSortSelectionOrParagraphs: (dir: 'asc' | 'desc') => void;
  onApplyStylePreset: (preset: string) => void;
  onOpenFind: (replaceFocus?: boolean) => void;
  onSelectAll: () => void;
  onOpenStats: () => void;
  onOpenAcademicAgents: (mode: 'agents' | 'audit') => void;
  onOpenCitations: () => void;
  onOpenBlocks: () => void;
  onToggleMathMenu: () => void;
  onSwitchToInsertTab: () => void;
  onOpenParagraphDialog: () => void;
  autoSave: boolean;
  onToggleAutoSave: () => void;
  onManualSave: () => void;
  dirtySinceSave: boolean;
}

const FONT_FAMILIES = [
  { value: 'Calibri', label: 'Calibri (Body)' },
  { value: 'serif', label: 'Source Serif 4' },
  { value: 'sans', label: 'Plus Jakarta Sans' },
  { value: 'Times New Roman', label: 'Times New Roman' },
  { value: 'Georgia', label: 'Georgia' },
  { value: 'Arial', label: 'Arial' },
  { value: 'Cambria', label: 'Cambria' },
  { value: 'mono', label: 'JetBrains Mono' },
  { value: 'Cairo', label: 'Cairo / Noto Arabic' },
];

const FONT_SIZES_PT = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48];

const HIGHLIGHT_SWATCHES = [
  { label: 'Yellow', color: '#fef08a' },
  { label: 'Bright Green', color: '#bbf7d0' },
  { label: 'Turquoise', color: '#a5f3fc' },
  { label: 'Pink', color: '#fbcfe8' },
  { label: 'Blue', color: '#bfdbfe' },
  { label: 'Red', color: '#fecaca' },
  { label: 'Gray', color: '#e2e8f0' },
  { label: 'No Color', color: 'transparent' },
];

const TEXT_COLOR_SWATCHES = [
  '#0f172a', '#1e3a8a', '#dc2626', '#059669', '#d97706',
  '#7c3aed', '#0284c7', '#be185d', '#475569', '#ffffff',
];

const SHADING_SWATCHES = [
  { label: 'None', color: 'transparent' },
  { label: 'Ice Blue', color: '#eff6ff' },
  { label: 'Slate Tint', color: '#f1f5f9' },
  { label: 'Warm Amber', color: '#fffbeb' },
  { label: 'Mint Sage', color: '#ecfdf5' },
  { label: 'Rose Tint', color: '#fff1f2' },
];

export const WordHomeRibbon: React.FC<WordHomeRibbonProps> = ({
  content,
  copiedFormatActive,
  onChange,
  onExec,
  onClipboard,
  onFormatPainter,
  onApplyFontSizePt,
  onApplyCase,
  onApplyUnderlineStyle,
  onApplyTextEffect,
  onApplyListStyle,
  onApplyParagraphShading,
  onApplyParagraphBorder,
  onSortSelectionOrParagraphs,
  onApplyStylePreset,
  onOpenFind,
  onSelectAll,
  onOpenStats,
  onOpenAcademicAgents,
  onOpenCitations,
  onOpenBlocks,
  onToggleMathMenu,
  onSwitchToInsertTab,
  onOpenParagraphDialog,
  autoSave,
  onToggleAutoSave,
  onManualSave,
  dirtySinceSave,
}) => {
  const [openMenu, setOpenMenu] = useState<string | null>(null);
  const [fontSizePt, setFontSizePt] = useState<number>(12);
  const [activeFontColor, setActiveFontColor] = useState('#dc2626');
  const [activeHighlight, setActiveHighlight] = useState('#fef08a');

  const toggleMenu = (name: string) => {
    setOpenMenu((prev) => (prev === name ? null : name));
  };

  const closeMenus = () => setOpenMenu(null);

  return (
    <div className="w-full space-y-1" onMouseLeave={() => undefined}>
      {/* Main Word Home Ribbon Groups Row */}
      <div className="flex flex-wrap items-stretch gap-1 text-[11px]">
        {/* 1. CLIPBOARD GROUP */}
        <div className="flex items-center gap-0.5 pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="relative flex flex-col items-center">
            <button
              type="button"
              onClick={() => onClipboard('paste')}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Paste"
            >
              <ClipboardPaste className="w-4 h-4 text-amber-600 dark:text-amber-400" />
              <span className="text-[9.5px] leading-tight mt-0.5">Paste</span>
            </button>
            <button
              type="button"
              onClick={() => toggleMenu('paste')}
              className="px-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
              title="Paste Options"
            >
              <ChevronDown className="w-2.5 h-2.5" />
            </button>
            {openMenu === 'paste' && (
              <div className="absolute top-12 start-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                <button type="button" onClick={() => { onClipboard('paste'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">
                  Keep Source Formatting
                </button>
                <button type="button" onClick={() => { onClipboard('paste_plain'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">
                  Keep Text Only (Plain)
                </button>
              </div>
            )}
          </div>

          <div className="flex flex-col gap-0.5">
            <button type="button" onClick={() => onClipboard('cut')} className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Cut (Ctrl+X)">
              <Scissors className="w-3 h-3 text-slate-600 dark:text-slate-300" />
              <span className="text-[10px]">Cut</span>
            </button>
            <button type="button" onClick={() => onClipboard('copy')} className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Copy (Ctrl+C)">
              <Copy className="w-3 h-3 text-slate-600 dark:text-slate-300" />
              <span className="text-[10px]">Copy</span>
            </button>
            <button
              type="button"
              onClick={onFormatPainter}
              className={`flex items-center gap-1 px-1 py-0.5 rounded ${copiedFormatActive ? 'bg-blue-100 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`}
              title="Format Painter"
            >
              <Paintbrush className="w-3 h-3 text-amber-600 dark:text-amber-400" />
              <span className="text-[10px]">Painter</span>
            </button>
          </div>
        </div>

        {/* 2. FONT GROUP */}
        <div className="flex flex-col justify-between gap-0.5 px-1.5 border-e border-slate-200 dark:border-slate-700">
          {/* Top Font Row */}
          <div className="flex flex-wrap items-center gap-0.5">
            <select
              aria-label="Font Family"
              value={content.fontVariant || content.fontFamily || 'Calibri'}
              onChange={(e) => {
                const v = e.target.value;
                const baseFamily: DocxContent['fontFamily'] =
                  v === 'sans' || v === 'Cairo' || v === 'Arial' || v === 'Calibri'
                    ? 'sans'
                    : v === 'mono'
                    ? 'mono'
                    : 'serif';
                onChange({ ...content, fontFamily: baseFamily, fontVariant: v });
                if (v !== 'serif' && v !== 'sans' && v !== 'mono') {
                  onExec('fontName', v);
                }
              }}
              className="h-5.5 px-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 w-28 sm:w-32 text-[11px]"
            >
              {FONT_FAMILIES.map((f) => (
                <option key={f.value} value={f.value}>
                  {f.label}
                </option>
              ))}
            </select>

            <select
              aria-label="Font Size (pt)"
              value={fontSizePt}
              onChange={(e) => {
                const pt = Number(e.target.value);
                setFontSizePt(pt);
                onApplyFontSizePt(pt);
              }}
              className="h-5.5 px-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 w-12 text-[11px] tabular-nums"
            >
              {FONT_SIZES_PT.map((pt) => (
                <option key={pt} value={pt}>
                  {pt}
                </option>
              ))}
            </select>

            <button
              type="button"
              onClick={() => {
                const next = Math.min(48, fontSizePt + 2);
                setFontSizePt(next);
                onApplyFontSizePt(next);
              }}
              className="h-5.5 px-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 font-semibold text-[11px]"
              title="Increase Font Size"
            >
              A^
            </button>
            <button
              type="button"
              onClick={() => {
                const next = Math.max(8, fontSizePt - 2);
                setFontSizePt(next);
                onApplyFontSizePt(next);
              }}
              className="h-5.5 px-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 font-semibold text-[11px]"
              title="Decrease Font Size"
            >
              A⌄
            </button>

            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('case')}
                className="h-5.5 px-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5 text-[11px]"
                title="Change Case"
              >
                <span>Aa</span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'case' && (
                <div className="absolute top-6 start-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onApplyCase('sentence'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Sentence case.</button>
                  <button type="button" onClick={() => { onApplyCase('lower'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">lowercase</button>
                  <button type="button" onClick={() => { onApplyCase('upper'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">UPPERCASE</button>
                  <button type="button" onClick={() => { onApplyCase('title'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Capitalize Each Word</button>
                  <button type="button" onClick={() => { onApplyCase('toggle'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">tOGGLE cASE</button>
                </div>
              )}
            </div>

            <button
              type="button"
              onClick={() => onExec('removeFormat')}
              className="h-5.5 px-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-purple-700 dark:text-purple-300"
              title="Clear All Formatting"
            >
              <Eraser className="w-3.5 h-3.5" />
            </button>
          </div>

          {/* Bottom Font Row */}
          <div className="flex flex-wrap items-center gap-0.5">
            <button type="button" onClick={() => onExec('bold')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Bold (Ctrl+B)"><Bold className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => onExec('italic')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Italic (Ctrl+I)"><Italic className="w-3.5 h-3.5" /></button>

            <div className="relative flex items-center">
              <button type="button" onClick={() => onExec('underline')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Underline (Ctrl+U)">
                <Underline className="w-3.5 h-3.5" />
              </button>
              <button type="button" onClick={() => toggleMenu('underline')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800">
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'underline' && (
                <div className="absolute top-6 start-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onApplyUnderlineStyle('solid'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 underline">Single Underline</button>
                  <button type="button" onClick={() => { onApplyUnderlineStyle('double'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 underline decoration-double">Double Underline</button>
                  <button type="button" onClick={() => { onApplyUnderlineStyle('dotted'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 underline decoration-dotted">Dotted Underline</button>
                  <button type="button" onClick={() => { onApplyUnderlineStyle('dashed'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 underline decoration-dashed">Dashed Underline</button>
                  <button type="button" onClick={() => { onApplyUnderlineStyle('wavy'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 underline decoration-wavy">Wavy Underline</button>
                  <button type="button" onClick={() => { onApplyUnderlineStyle('none'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500">None</button>
                </div>
              )}
            </div>

            <button type="button" onClick={() => onExec('strikeThrough')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Strikethrough"><Strikethrough className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => onExec('subscript')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Subscript"><Subscript className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => onExec('superscript')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Superscript"><Superscript className="w-3.5 h-3.5" /></button>

            {/* Text Effects & Typography */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('effects')}
                className="px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5 font-bold text-blue-600 drop-shadow-[0_0_2px_rgba(37,99,235,0.45)]"
                title="Text Effects and Typography"
              >
                <span>A</span>
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'effects' && (
                <div className="absolute top-6 start-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onApplyTextEffect('outline-blue'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-blue-600 font-semibold">Blue Accent Outline</button>
                  <button type="button" onClick={() => { onApplyTextEffect('shadow'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 drop-shadow-sm">Drop Shadow</button>
                  <button type="button" onClick={() => { onApplyTextEffect('glow-gold'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-amber-700">Amber Glow</button>
                  <button type="button" onClick={() => { onApplyTextEffect('small-caps'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 tracking-wider uppercase text-[10.5px]">Small Caps</button>
                  <button type="button" onClick={() => { onApplyTextEffect('gradient'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-indigo-600 font-semibold">Academic Indigo Tone</button>
                  <button type="button" onClick={() => { onApplyTextEffect('clear'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500 border-t border-slate-100 dark:border-slate-800">Remove Effects</button>
                </div>
              )}
            </div>

            {/* Highlight Color Dropdown */}
            <div className="relative flex items-center">
              <button
                type="button"
                onClick={() => onExec('hiliteColor', activeHighlight)}
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5"
                title="Text Highlight Color"
              >
                <Highlighter className="w-3.5 h-3.5" />
                <span className="w-2.5 h-1 rounded-xs" style={{ backgroundColor: activeHighlight === 'transparent' ? '#cbd5e1' : activeHighlight }} />
              </button>
              <button type="button" onClick={() => toggleMenu('hilite')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800">
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'hilite' && (
                <div className="absolute top-6 start-0 z-40 w-36 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl grid grid-cols-4 gap-1.5">
                  {HIGHLIGHT_SWATCHES.map((s) => (
                    <button
                      key={s.label}
                      type="button"
                      title={s.label}
                      onClick={() => {
                        setActiveHighlight(s.color);
                        onExec('hiliteColor', s.color);
                        closeMenus();
                      }}
                      className="w-6 h-6 rounded border border-slate-300 dark:border-slate-600"
                      style={{ backgroundColor: s.color === 'transparent' ? '#ffffff' : s.color }}
                    />
                  ))}
                </div>
              )}
            </div>

            {/* Font Color Dropdown */}
            <div className="relative flex items-center">
              <button
                type="button"
                onClick={() => onExec('foreColor', activeFontColor)}
                className="px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex flex-col items-center leading-none"
                title="Font Color"
              >
                <span className="font-bold text-[11px]">A</span>
                <span className="w-3 h-1 rounded-xs" style={{ backgroundColor: activeFontColor }} />
              </button>
              <button type="button" onClick={() => toggleMenu('fontcolor')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800">
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'fontcolor' && (
                <div className="absolute top-6 start-0 z-40 w-44 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <div className="grid grid-cols-5 gap-1.5">
                    {TEXT_COLOR_SWATCHES.map((hex) => (
                      <button
                        key={hex}
                        type="button"
                        onClick={() => {
                          setActiveFontColor(hex);
                          onExec('foreColor', hex);
                          closeMenus();
                        }}
                        className="w-6 h-6 rounded border border-slate-300 dark:border-slate-600"
                        style={{ backgroundColor: hex }}
                      />
                    ))}
                  </div>
                  <label className="flex items-center justify-between text-[11px] pt-1 border-t border-slate-100 dark:border-slate-800 cursor-pointer">
                    <span>More Colors...</span>
                    <input
                      type="color"
                      value={activeFontColor}
                      onChange={(e) => {
                        setActiveFontColor(e.target.value);
                        onExec('foreColor', e.target.value);
                      }}
                      className="w-5 h-5 border-0 bg-transparent cursor-pointer"
                    />
                  </label>
                </div>
              )}
            </div>
          </div>
        </div>

        {/* 3. PARAGRAPH GROUP */}
        <div className="flex flex-col justify-between gap-0.5 px-1.5 border-e border-slate-200 dark:border-slate-700">
          {/* Top Paragraph Row: Lists, Multilevel, Indents */}
          <div className="flex flex-wrap items-center gap-0.5">
            {/* Bullets + dropdown */}
            <div className="relative flex items-center">
              <button type="button" onClick={() => onExec('insertUnorderedList')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Bullets">
                <List className="w-3.5 h-3.5" />
              </button>
              <button type="button" onClick={() => toggleMenu('bullets')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800">
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'bullets' && (
                <div className="absolute top-6 start-0 z-40 w-36 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onApplyListStyle('ul', 'disc'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">• Solid Disc</button>
                  <button type="button" onClick={() => { onApplyListStyle('ul', 'circle'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">○ Hollow Circle</button>
                  <button type="button" onClick={() => { onApplyListStyle('ul', 'square'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">▪ Square</button>
                </div>
              )}
            </div>

            {/* Numbering + dropdown */}
            <div className="relative flex items-center">
              <button type="button" onClick={() => onExec('insertOrderedList')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Numbering">
                <ListOrdered className="w-3.5 h-3.5" />
              </button>
              <button type="button" onClick={() => toggleMenu('numbering')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800">
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'numbering' && (
                <div className="absolute top-6 start-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onApplyListStyle('ol', 'decimal'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">1, 2, 3...</button>
                  <button type="button" onClick={() => { onApplyListStyle('ol', 'upper-alpha'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">A, B, C...</button>
                  <button type="button" onClick={() => { onApplyListStyle('ol', 'lower-alpha'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">a, b, c...</button>
                  <button type="button" onClick={() => { onApplyListStyle('ol', 'upper-roman'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">I, II, III...</button>
                  <button type="button" onClick={() => { onApplyListStyle('ol', 'lower-roman'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">i, ii, iii...</button>
                </div>
              )}
            </div>

            {/* Multilevel List */}
            <div className="relative flex items-center">
              <button
                type="button"
                onClick={() => toggleMenu('multilevel')}
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5"
                title="Multilevel List"
              >
                <ListTree className="w-3.5 h-3.5" />
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'multilevel' && (
                <div className="absolute top-6 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onApplyListStyle('multilevel', 'academic'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">1. / 1.1 / 1.1.1 Academic Outline</button>
                  <button type="button" onClick={() => { onApplyListStyle('multilevel', 'legal'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Article I / Section 1.a</button>
                </div>
              )}
            </div>

            <div className="h-3.5 w-px bg-slate-200 dark:bg-slate-700 mx-0.5" />
            <button type="button" onClick={() => onExec('outdent')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Decrease Indent"><Outdent className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => onExec('indent')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Increase Indent"><Indent className="w-3.5 h-3.5" /></button>
          </div>

          {/* Bottom Paragraph Row: Align, Spacing, LTR/RTL, Shading, Borders, Sort, ¶ */}
          <div className="flex flex-wrap items-center gap-0.5">
            <button type="button" onClick={() => onExec('justifyLeft')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Align Left"><AlignLeft className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => onExec('justifyCenter')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Center"><AlignCenter className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => onExec('justifyRight')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Align Right"><AlignRight className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => onExec('justifyFull')} className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Justify"><AlignJustify className="w-3.5 h-3.5" /></button>

            <select
              aria-label="Line & Paragraph Spacing"
              value={content.lineSpacing || '1.5'}
              onChange={(e) => onChange({ ...content, lineSpacing: e.target.value as DocxContent['lineSpacing'] })}
              className="h-5.5 px-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-[10.5px]"
              title="Line and Paragraph Spacing"
            >
              <option value="1.0">↕ 1.0</option>
              <option value="1.15">↕ 1.15</option>
              <option value="1.5">↕ 1.5</option>
              <option value="2.0">↕ 2.0</option>
            </select>

            <div className="h-3.5 w-px bg-slate-200 dark:bg-slate-700 mx-0.5" />

            {/* Separate LTR & RTL Buttons */}
            <button
              type="button"
              onClick={() => onChange({ ...content, direction: 'ltr' })}
              className={`px-1 py-0.5 rounded text-[10.5px] font-medium ${
                content.direction === 'ltr' ? 'bg-slate-200 dark:bg-slate-700 text-slate-900 dark:text-white' : 'hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500'
              }`}
              title="Left-to-Right Text Direction"
            >
              &gt;¶
            </button>
            <button
              type="button"
              onClick={() => onChange({ ...content, direction: 'rtl' })}
              className={`px-1 py-0.5 rounded text-[10.5px] font-medium ${
                content.direction === 'rtl' ? 'bg-slate-200 dark:bg-slate-700 text-slate-900 dark:text-white' : 'hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500'
              }`}
              title="Right-to-Left Text Direction (العربية)"
            >
              ¶&lt;
            </button>

            {/* Shading Bucket */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('shading')}
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5"
                title="Shading"
              >
                <PaintBucket className="w-3.5 h-3.5" />
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'shading' && (
                <div className="absolute top-6 start-0 z-40 w-40 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {SHADING_SWATCHES.map((s) => (
                    <button
                      key={s.label}
                      type="button"
                      onClick={() => { onApplyParagraphShading(s.color); closeMenus(); }}
                      className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                    >
                      <span className="w-3.5 h-3.5 rounded-xs border border-slate-300" style={{ backgroundColor: s.color === 'transparent' ? '#ffffff' : s.color }} />
                      <span>{s.label}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Borders Dropdown */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('borders')}
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5"
                title="Borders"
              >
                <Grid className="w-3.5 h-3.5" />
                <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </button>
              {openMenu === 'borders' && (
                <div className="absolute top-6 start-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onApplyParagraphBorder('bottom'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Bottom Border</button>
                  <button type="button" onClick={() => { onApplyParagraphBorder('top'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Top Border</button>
                  <button type="button" onClick={() => { onApplyParagraphBorder('left'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Left Accent Border</button>
                  <button type="button" onClick={() => { onApplyParagraphBorder('right'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Right Accent Border</button>
                  <button type="button" onClick={() => { onApplyParagraphBorder('box'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Outside Box Borders</button>
                  <button type="button" onClick={() => { onApplyParagraphBorder('hr'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800">Horizontal Line</button>
                  <button type="button" onClick={() => { onApplyParagraphBorder('none'); closeMenus(); }} className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500">No Border</button>
                </div>
              )}
            </div>

            {/* Sort A->Z */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('sort')}
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-0.5"
                title="Sort Paragraphs / List Items"
              >
                <ArrowUpDown className="w-3.5 h-3.5 text-blue-600" />
              </button>
              {openMenu === 'sort' && (
                <div className="absolute top-6 end-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button type="button" onClick={() => { onSortSelectionOrParagraphs('asc'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Sort A → Z (Ascending)</button>
                  <button type="button" onClick={() => { onSortSelectionOrParagraphs('desc'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Sort Z → A (Descending)</button>
                </div>
              )}
            </div>

            {/* Show/Hide ¶ */}
            <button
              type="button"
              onClick={() => onChange({ ...content, showFormattingMarks: !content.showFormattingMarks })}
              className={`p-0.5 rounded ${
                content.showFormattingMarks ? 'bg-blue-100 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Show/Hide Formatting Marks (¶)"
            >
              <Pilcrow className="w-3.5 h-3.5" />
            </button>

            <button
              type="button"
              onClick={onOpenParagraphDialog}
              className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500 hover:text-blue-600 border border-transparent hover:border-slate-300 dark:hover:border-slate-700"
              title="Paragraph Settings..."
            >
              <span className="text-[10.5px] leading-none font-bold">↘</span>
            </button>
          </div>
        </div>

        {/* 4. STYLES GROUP */}
        <div className="relative flex items-center px-1.5 border-e border-slate-200 dark:border-slate-700">
          <button
            type="button"
            onClick={() => toggleMenu('styles')}
            className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            title="Styles Gallery"
          >
            <span className="text-sm font-serif-doc font-bold text-blue-700 dark:text-blue-400 leading-none">Aa</span>
            <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">Styles <ChevronDown className="w-2.5 h-2.5" /></span>
          </button>
          {openMenu === 'styles' && (
            <div className="absolute top-12 end-0 z-40 w-64 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl grid grid-cols-2 gap-1.5">
              {[
                ['p', 'Normal', 'text-xs'],
                ['h1', 'Title / H1', 'text-sm font-bold text-blue-700'],
                ['h2', 'Heading 2', 'text-xs font-semibold text-blue-600'],
                ['h3', 'Heading 3', 'text-xs font-semibold'],
                ['h4', 'Heading 4', 'text-[11px] font-semibold italic'],
                ['subtitle', 'Subtitle', 'text-xs text-slate-500 italic'],
                ['blockquote', 'Intense Quote', 'text-xs italic border-s-2 border-blue-600 ps-1.5'],
                ['callout', 'Abstract Box', 'text-[11px] bg-slate-100 dark:bg-slate-800 px-1 rounded'],
                ['pre', 'Code / Formula', 'text-[11px] font-mono-tabular'],
                ['clear', 'Clear Style', 'text-[11px] text-slate-500'],
              ].map(([id, label, cls]) => (
                <button
                  key={id}
                  type="button"
                  onClick={() => { onApplyStylePreset(id); closeMenus(); }}
                  className={`text-start px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:border-blue-500 ${cls}`}
                >
                  {label}
                </button>
              ))}
            </div>
          )}
        </div>

        {/* 5. EDITING GROUP */}
        <div className="relative flex items-center px-1.5 border-e border-slate-200 dark:border-slate-700">
          <button
            type="button"
            onClick={() => toggleMenu('editing')}
            className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            title="Editing Tools"
          >
            <Search className="w-4 h-4 text-slate-700 dark:text-slate-200" />
            <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">Editing <ChevronDown className="w-2.5 h-2.5" /></span>
          </button>
          {openMenu === 'editing' && (
            <div className="absolute top-12 end-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <button type="button" onClick={() => { onOpenFind(false); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Find (Ctrl+F)</button>
              <button type="button" onClick={() => { onOpenFind(true); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Replace (Ctrl+H)</button>
              <button type="button" onClick={() => { onSelectAll(); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Select All (Ctrl+A)</button>
              <button type="button" onClick={() => { onOpenStats(); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Word Count &amp; Stats</button>
            </div>
          )}
        </div>

        {/* 6. ADD-INS GROUP */}
        <div className="relative flex items-center ps-1">
          <button
            type="button"
            onClick={() => toggleMenu('addins')}
            className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            title="SmartOffice+ Add-ins"
          >
            <LayoutGrid className="w-4 h-4 text-orange-600 dark:text-orange-400" />
            <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">Add-ins <ChevronDown className="w-2.5 h-2.5" /></span>
          </button>
          {openMenu === 'addins' && (
            <div className="absolute top-12 end-0 z-40 w-64 py-1.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <div className="px-3 py-1 text-[10.5px] font-semibold uppercase tracking-wider text-slate-400">
                Smart Writer Add-ins
              </div>
              <button type="button" onClick={() => { onOpenAcademicAgents('agents'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2">
                <GraduationCap className="w-3.5 h-3.5 text-blue-600" />
                <span>Academic AI Agents (Scopus/WoS)</span>
              </button>
              <button type="button" onClick={() => { onOpenAcademicAgents('audit'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2">
                <ShieldCheck className="w-3.5 h-3.5 text-emerald-600" />
                <span>Reviewer #2 Peer-Review Audit</span>
              </button>
              <button type="button" onClick={() => { onOpenCitations(); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2">
                <BookMarked className="w-3.5 h-3.5 text-indigo-600" />
                <span>Citation Manager &amp; BibTeX/RIS</span>
              </button>
              <button type="button" onClick={() => { onOpenBlocks(); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2">
                <Sparkles className="w-3.5 h-3.5 text-amber-600" />
                <span>Cover Pages &amp; Scholarly Blocks</span>
              </button>
              <button type="button" onClick={() => { onToggleMathMenu(); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2">
                <Sigma className="w-3.5 h-3.5 text-slate-600" />
                <span>Math &amp; Econometric Symbols</span>
              </button>
              <button type="button" onClick={() => { onSwitchToInsertTab(); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2">
                <Table2 className="w-3.5 h-3.5 text-emerald-600" />
                <span>Tables &amp; Excel Data Embed</span>
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Quick Access Bar: AutoSave, Save, Undo, Redo/Repeat */}
      <div className="pt-1 border-t border-slate-100 dark:border-slate-800 flex flex-wrap items-center gap-2 text-[10.5px] text-slate-600 dark:text-slate-300">
        <button
          type="button"
          onClick={onToggleAutoSave}
          className="flex items-center gap-1 hover:text-slate-900 dark:hover:text-white"
          title="Toggle AutoSave"
        >
          <span>AutoSave</span>
          <span
            className={`inline-flex items-center w-7 h-3.5 rounded-full p-0.5 transition-colors ${
              autoSave ? 'bg-blue-600 justify-end' : 'bg-slate-300 dark:bg-slate-700 justify-start'
            }`}
          >
            <span className="w-2.5 h-2.5 rounded-full bg-white shadow-xs" />
          </span>
          <span className="font-medium text-[10px]">{autoSave ? 'On' : 'Off'}</span>
        </button>

        <button
          type="button"
          onClick={onManualSave}
          className={`flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
            dirtySinceSave ? 'text-blue-600 dark:text-blue-400 font-medium' : ''
          }`}
          title="Save Document Checkpoint"
        >
          <Save className="w-3 h-3 text-purple-600 dark:text-purple-400" />
          <span>Save{dirtySinceSave ? ' *' : ''}</span>
        </button>

        <button
          type="button"
          onClick={() => onExec('undo')}
          className="flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
          title="Undo (Ctrl+Z)"
        >
          <Undo2 className="w-3 h-3" />
          <span>Undo</span>
        </button>

        <button
          type="button"
          onClick={() => onExec('redo')}
          className="flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
          title="Redo / Repeat (Ctrl+Y)"
        >
          <Redo2 className="w-3 h-3" />
          <span>Redo</span>
        </button>

        <button
          type="button"
          onClick={onOpenStats}
          className="ms-auto flex items-center gap-1 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
        >
          <FileText className="w-3 h-3" />
          <span>Stats</span>
        </button>
      </div>
    </div>
  );
};
