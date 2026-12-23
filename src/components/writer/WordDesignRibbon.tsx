import React, { useState } from 'react';
import {
  ChevronDown,
  PaintBucket,
  Sparkles,
  CheckCircle2,
  AlignJustify,
  Square,
  FileWarning,
} from 'lucide-react';
import type { DocxContent, DocxPageTheme } from '../../types/office';

interface WordDesignRibbonProps {
  content: DocxContent;
  onChange: (next: DocxContent) => void;
  onStatusNote: (msg: string) => void;
}

type DesignMenuKey =
  | null
  | 'themes'
  | 'stylesets'
  | 'colors'
  | 'fonts'
  | 'spacing'
  | 'effects'
  | 'watermark'
  | 'pagecolor'
  | 'pageborders';

export const DESIGN_PALETTES = [
  { id: 'office-blue', label: 'Office Blue', accent: '#1d4ed8', soft: '#eff6ff', colors: ['#1d4ed8', '#3b82f6', '#f97316', '#64748b'] },
  { id: 'academic-navy', label: 'Academic Navy & Gold', accent: '#1e3a8a', soft: '#eef2ff', colors: ['#1e3a8a', '#2563eb', '#d97706', '#334155'] },
  { id: 'oxford-burgundy', label: 'Oxford Crimson', accent: '#7f1d1d', soft: '#fef2f2', colors: ['#7f1d1d', '#dc2626', '#ca8a04', '#475569'] },
  { id: 'sage-research', label: 'Emerald Sage', accent: '#065f46', soft: '#ecfdf5', colors: ['#065f46', '#10b981', '#0ea5e9', '#475569'] },
  { id: 'violet-editorial', label: 'Violet Editorial', accent: '#6d28d9', soft: '#f5f3ff', colors: ['#6d28d9', '#8b5cf6', '#ec4899', '#475569'] },
  { id: 'monochrome', label: 'Monochrome Ink', accent: '#0f172a', soft: '#f1f5f9', colors: ['#0f172a', '#334155', '#64748b', '#94a3b8'] },
];

const STYLE_SET_CARDS = [
  { id: 'simple', label: 'Basic (Simple)', titleCls: 'text-slate-900 font-semibold', h1Cls: 'text-blue-600 font-medium', centered: false, caps: false },
  { id: 'elegant', label: 'Basic (Elegant)', titleCls: 'text-slate-700 font-normal tracking-wide uppercase text-[10px]', h1Cls: 'text-slate-600 border-b border-slate-300', centered: false, caps: true },
  { id: 'stylish', label: 'Basic (Stylish)', titleCls: 'text-sky-600 font-light', h1Cls: 'text-sky-600 uppercase text-[8px]', centered: false, caps: false },
  { id: 'bw-classic', label: 'B&W (Classic)', titleCls: 'text-slate-900 font-serif font-bold', h1Cls: 'text-emerald-700 font-semibold', centered: false, caps: false },
  { id: 'bw-numbered', label: 'B&W (Numbered)', titleCls: 'text-slate-900 font-semibold', h1Cls: 'text-slate-800 font-bold', centered: false, caps: false },
  { id: 'casual', label: 'Casual', titleCls: 'text-slate-800 font-extrabold', h1Cls: 'text-blue-700 font-semibold', centered: false, caps: false },
  { id: 'centered', label: 'Centered', titleCls: 'text-slate-700 font-semibold text-center', h1Cls: 'text-slate-600 text-center', centered: true, caps: false },
  { id: 'lines', label: 'Lines (Distinctive)', titleCls: 'text-slate-700 font-medium border-y border-blue-400 text-center', h1Cls: 'text-blue-600 text-center', centered: true, caps: false },
  { id: 'minimalist', label: 'Minimalist', titleCls: 'text-slate-800 font-light', h1Cls: 'text-slate-500', centered: false, caps: false },
  { id: 'shaded', label: 'Shaded', titleCls: 'text-blue-900 font-bold bg-blue-50 px-1', h1Cls: 'text-blue-700 font-semibold', centered: false, caps: false },
];

const THEMES_LIST: Array<{
  id: DocxPageTheme;
  label: string;
  palette: string;
  font: 'serif' | 'sans' | 'mono';
  styleSet: string;
}> = [
  { id: 'classic', label: 'Office Classic', palette: 'office-blue', font: 'sans', styleSet: 'simple' },
  { id: 'academic-navy', label: 'Academic Navy', palette: 'academic-navy', font: 'serif', styleSet: 'elegant' },
  { id: 'oxford-burgundy', label: 'Oxford Burgundy', palette: 'oxford-burgundy', font: 'serif', styleSet: 'bw-classic' },
  { id: 'sage-research', label: 'Sage Research', palette: 'sage-research', font: 'sans', styleSet: 'minimalist' },
  { id: 'slate-modern', label: 'Slate Modern', palette: 'monochrome', font: 'sans', styleSet: 'lines' },
  { id: 'executive-gold', label: 'Executive Gold', palette: 'academic-navy', font: 'serif', styleSet: 'shaded' },
  { id: 'minimal-ink', label: 'Minimalist Ink', palette: 'monochrome', font: 'mono', styleSet: 'bw-numbered' },
];

const PAGE_COLORS = [
  { label: 'Default White', hex: '' },
  { label: 'Warm Cream', hex: '#fefce8' },
  { label: 'Soft Ivory', hex: '#faf7f0' },
  { label: 'Ice Blue', hex: '#eff6ff' },
  { label: 'Mint Paper', hex: '#ecfdf5' },
  { label: 'Slate Tint', hex: '#f1f5f9' },
  { label: 'Soft Rose', hex: '#fff1f2' },
  { label: 'Charcoal Paper', hex: '#1e293b' },
];

export const WordDesignRibbon: React.FC<WordDesignRibbonProps> = ({
  content,
  onChange,
  onStatusNote,
}) => {
  const [openMenu, setOpenMenu] = useState<DesignMenuKey>(null);

  const toggleMenu = (k: DesignMenuKey) => setOpenMenu((prev) => (prev === k ? null : k));
  const closeMenus = () => setOpenMenu(null);

  const handleSetAsDefault = () => {
    const preset = {
      pageTheme: content.pageTheme || 'classic',
      styleSet: content.styleSet || 'simple',
      colorPalette: content.colorPalette || 'office-blue',
      fontFamily: content.fontFamily || 'serif',
      fontVariant: content.fontVariant || '',
      lineSpacing: content.lineSpacing || '1.5',
      spacingAfter: content.spacingAfter ?? 140,
      visualEffects: content.visualEffects || 'classic',
      pageColor: content.pageColor || '',
      pageBorder: Boolean(content.pageBorder),
      pageBorderStyle: content.pageBorderStyle || 'none',
      pageBorderColor: content.pageBorderColor || '#64748b',
    };
    try {
      localStorage.setItem('smartoffice_word_default_design', JSON.stringify(preset));
      onStatusNote('Saved current Document Formatting & Page Design as default template.');
    } catch {
      onStatusNote('Applied default design settings for current session.');
    }
  };

  return (
    <div className="w-full">
      <div className="flex flex-wrap items-stretch gap-1 text-[11px]">
        {/* 1. DOCUMENT FORMATTING GROUP */}
        <div className="flex flex-col justify-between pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-1">
            {/* Themes Button */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('themes')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Document Themes"
              >
                <div className="w-6 h-6 border border-slate-400 rounded-xs bg-white dark:bg-slate-800 flex flex-col items-center justify-center overflow-hidden">
                  <span className="text-[10px] font-bold text-slate-800 dark:text-slate-100 leading-none">Aa</span>
                  <div className="flex w-full h-1 mt-0.5">
                    <span className="flex-1 bg-blue-600" />
                    <span className="flex-1 bg-amber-500" />
                    <span className="flex-1 bg-emerald-500" />
                    <span className="flex-1 bg-rose-500" />
                  </div>
                </div>
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Themes <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>

              {openMenu === 'themes' && (
                <div className="absolute top-14 start-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {THEMES_LIST.map((t) => (
                    <button
                      key={t.id}
                      type="button"
                      onClick={() => {
                        onChange({
                          ...content,
                          pageTheme: t.id,
                          colorPalette: t.palette,
                          fontFamily: t.font,
                          styleSet: t.styleSet,
                        });
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between ${
                        (content.pageTheme || 'classic') === t.id ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-700 dark:text-blue-300 font-semibold' : ''
                      }`}
                    >
                      <span>{t.label}</span>
                      <span className="text-[10px] text-slate-400">{t.font}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Visual Style Set Gallery Strip */}
            <div className="relative flex items-stretch border border-slate-200 dark:border-slate-700 rounded bg-slate-50/70 dark:bg-slate-950/40 overflow-hidden">
              <div className="flex items-stretch gap-1 p-0.5 max-w-[260px] lg:max-w-[340px] xl:max-w-[400px] overflow-x-auto">
                {STYLE_SET_CARDS.slice(0, 7).map((card) => {
                  const active = (content.styleSet || 'simple') === card.id;
                  return (
                    <button
                      key={card.id}
                      type="button"
                      onClick={() => onChange({ ...content, styleSet: card.id })}
                      title={`Style Set: ${card.label}`}
                      className={`w-[60px] shrink-0 text-start p-1 rounded-xs bg-white dark:bg-slate-900 border transition-all flex flex-col justify-between ${
                        active
                          ? 'border-blue-600 ring-1 ring-blue-500 shadow-xs'
                          : 'border-slate-200 dark:border-slate-700 hover:border-blue-400'
                      }`}
                    >
                      <div>
                        <div className={`text-[9.5px] leading-tight truncate ${card.titleCls}`}>Title</div>
                        <div className={`text-[7.5px] leading-tight mt-0.5 truncate ${card.h1Cls}`}>Heading 1</div>
                      </div>
                      <div className={`text-[6px] leading-[1.15] text-slate-400 mt-0.5 line-clamp-2 ${card.centered ? 'text-center' : ''}`}>
                        Coordinate document look.
                      </div>
                    </button>
                  );
                })}
              </div>
              <button
                type="button"
                onClick={() => toggleMenu('stylesets')}
                className="px-1 border-s border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-center"
                title="Expand All Style Sets"
              >
                <ChevronDown className="w-3 h-3 text-slate-500" />
              </button>

              {openMenu === 'stylesets' && (
                <div className="absolute top-14 end-0 z-40 w-80 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl grid grid-cols-2 gap-1.5">
                  {STYLE_SET_CARDS.map((card) => {
                    const active = (content.styleSet || 'simple') === card.id;
                    return (
                      <button
                        key={card.id}
                        type="button"
                        onClick={() => {
                          onChange({ ...content, styleSet: card.id });
                          closeMenus();
                        }}
                        className={`p-2 rounded border text-start ${
                          active ? 'border-blue-600 bg-blue-50/50 dark:bg-blue-950/30' : 'border-slate-200 dark:border-slate-700 hover:border-blue-400'
                        }`}
                      >
                        <div className={`text-xs ${card.titleCls}`}>{card.label}</div>
                        <div className={`text-[10px] ${card.h1Cls}`}>Heading 1 Preview</div>
                      </button>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Colors Button */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('colors')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Document Color Palette"
              >
                <div className="w-5 h-5 grid grid-cols-2 border border-slate-300 rounded-xs overflow-hidden">
                  <span className="bg-slate-700" />
                  <span className="bg-slate-300" />
                  <span className="bg-blue-500" />
                  <span className="bg-orange-500" />
                </div>
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Colors <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>

              {openMenu === 'colors' && (
                <div className="absolute top-14 end-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {DESIGN_PALETTES.map((pal) => (
                    <button
                      key={pal.id}
                      type="button"
                      onClick={() => {
                        onChange({ ...content, colorPalette: pal.id });
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between ${
                        (content.colorPalette || 'office-blue') === pal.id ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold' : ''
                      }`}
                    >
                      <span>{pal.label}</span>
                      <div className="flex items-center gap-0.5">
                        {pal.colors.map((c) => (
                          <span key={c} className="w-2.5 h-2.5 rounded-xs" style={{ backgroundColor: c }} />
                        ))}
                      </div>
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Fonts Button */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('fonts')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Document Typography Font Set"
              >
                <div className="w-5 h-5 border border-slate-400 rounded-xs bg-white dark:bg-slate-800 flex items-center justify-center font-serif font-bold text-slate-800 dark:text-slate-100 text-[11px]">
                  أ
                </div>
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Fonts <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>

              {openMenu === 'fonts' && (
                <div className="absolute top-14 end-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {[
                    { id: 'sans', variant: 'Plus Jakarta Sans', label: 'Calibri / Sans Modern' },
                    { id: 'serif', variant: 'Source Serif 4', label: 'Source Serif 4 (Academic)' },
                    { id: 'serif', variant: 'Times New Roman', label: 'Times New Roman (Classic)' },
                    { id: 'serif', variant: 'Georgia', label: 'Georgia Editorial' },
                    { id: 'sans', variant: 'Cairo', label: 'Cairo / Noto Arabic (RTL)' },
                    { id: 'mono', variant: 'JetBrains Mono', label: 'JetBrains Mono (Technical)' },
                  ].map((f) => (
                    <button
                      key={f.variant}
                      type="button"
                      onClick={() => {
                        onChange({
                          ...content,
                          fontFamily: f.id as DocxContent['fontFamily'],
                          fontVariant: f.variant,
                        });
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                        content.fontVariant === f.variant ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                      }`}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Paragraph Spacing / Effects / Set as Default stacked column */}
            <div className="flex flex-col justify-center gap-0.5 ps-0.5">
              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('spacing')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <AlignJustify className="w-3 h-3 text-blue-600" />
                    <span>Paragraph Spacing</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'spacing' && (
                  <div className="absolute top-6 end-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    {[
                      { label: 'No Paragraph Space', after: 0, line: '1.0' as const },
                      { label: 'Compact', after: 80, line: '1.15' as const },
                      { label: 'Tight', after: 110, line: '1.15' as const },
                      { label: 'Open (Default)', after: 140, line: '1.5' as const },
                      { label: 'Relaxed', after: 200, line: '1.5' as const },
                      { label: 'Double Spaced (APA/Thesis)', after: 240, line: '2.0' as const },
                    ].map((sp) => (
                      <button
                        key={sp.label}
                        type="button"
                        onClick={() => {
                          onChange({ ...content, spacingAfter: sp.after, lineSpacing: sp.line });
                          closeMenus();
                        }}
                        className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                          (content.spacingAfter ?? 140) === sp.after && (content.lineSpacing || '1.5') === sp.line
                            ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300'
                            : ''
                        }`}
                      >
                        {sp.label}
                      </button>
                    ))}
                  </div>
                )}
              </div>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('effects')}
                  className="w-full flex items-center justify-between gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <span className="flex items-center gap-1">
                    <Sparkles className="w-3 h-3 text-sky-500" />
                    <span>Effects</span>
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </button>
                {openMenu === 'effects' && (
                  <div className="absolute top-6 end-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    {[
                      ['classic', 'Office Classic'],
                      ['soft-shadow', 'Soft Shadows'],
                      ['crisp-border', 'Crisp Hairline Borders'],
                      ['rounded-cards', 'Rounded Modern Cards'],
                      ['flat-print', 'Print-Ready Flat'],
                    ].map(([id, label]) => (
                      <button
                        key={id}
                        type="button"
                        onClick={() => {
                          onChange({ ...content, visualEffects: id as DocxContent['visualEffects'] });
                          closeMenus();
                        }}
                        className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ${
                          (content.visualEffects || 'classic') === id ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300' : ''
                        }`}
                      >
                        {label}
                      </button>
                    ))}
                  </div>
                )}
              </div>

              <button
                type="button"
                onClick={handleSetAsDefault}
                className="w-full flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                title="Save current formatting as default for documents"
              >
                <CheckCircle2 className="w-3 h-3 text-emerald-600" />
                <span>Set as Default</span>
              </button>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Document Formatting</div>
        </div>

        {/* 2. PAGE BACKGROUND GROUP */}
        <div className="flex flex-col justify-between ps-1">
          <div className="flex items-stretch gap-0.5">
            {/* Watermark */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('watermark')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Page Watermark"
              >
                <div className="relative w-5 h-6 border border-slate-400 rounded-xs bg-white dark:bg-slate-800 flex items-center justify-center">
                  <span className="text-rose-500 font-bold text-[10px] -rotate-20">A</span>
                </div>
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Watermark <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'watermark' && (
                <div className="absolute top-14 end-0 z-40 w-60 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <div className="text-[11px] font-semibold">Watermark Presets &amp; Custom Text</div>
                  <div className="grid grid-cols-2 gap-1">
                    {['CONFIDENTIAL', 'DRAFT', 'DO NOT COPY', 'PEER REVIEW'].map((wm) => (
                      <button
                        key={wm}
                        type="button"
                        onClick={() => {
                          onChange({ ...content, watermark: wm });
                          closeMenus();
                        }}
                        className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-[10.5px] font-medium"
                      >
                        {wm}
                      </button>
                    ))}
                  </div>
                  <input
                    type="text"
                    value={content.watermark || ''}
                    onChange={(e) => onChange({ ...content, watermark: e.target.value })}
                    placeholder="Custom watermark text..."
                    className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                  <label className="flex items-center justify-between gap-2 text-[11px]">
                    <span className="text-slate-500">Opacity ({Math.round((content.watermarkOpacity ?? 0.14) * 100)}%)</span>
                    <input
                      type="range"
                      min={5}
                      max={45}
                      value={Math.round((content.watermarkOpacity ?? 0.14) * 100)}
                      onChange={(e) => onChange({ ...content, watermarkOpacity: Number(e.target.value) / 100 })}
                      className="w-24"
                    />
                  </label>
                  <button
                    type="button"
                    onClick={() => {
                      onChange({ ...content, watermark: '' });
                      closeMenus();
                    }}
                    className="w-full py-1 rounded border border-red-200 text-red-600 hover:bg-red-50 flex items-center justify-center gap-1"
                  >
                    <FileWarning className="w-3 h-3" />
                    Remove Watermark
                  </button>
                </div>
              )}
            </div>

            {/* Page Color */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('pagecolor')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Page Background Color"
              >
                <PaintBucket className="w-4 h-4 text-blue-600" />
                <span className="text-[9.5px] mt-0.5 flex items-center gap-0.5">
                  Page Color <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'pagecolor' && (
                <div className="absolute top-14 end-0 z-40 w-52 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <div className="text-[11px] font-semibold">Page Paper Color</div>
                  <div className="grid grid-cols-2 gap-1.5">
                    {PAGE_COLORS.map((pc) => (
                      <button
                        key={pc.label}
                        type="button"
                        onClick={() => {
                          onChange({ ...content, pageColor: pc.hex || undefined });
                          closeMenus();
                        }}
                        className={`px-2 py-1 rounded border text-start flex items-center gap-1.5 text-[11px] ${
                          (content.pageColor || '') === pc.hex ? 'border-blue-600 font-semibold' : 'border-slate-200 dark:border-slate-700'
                        }`}
                      >
                        <span
                          className="w-3.5 h-3.5 rounded-xs border border-slate-300 shrink-0"
                          style={{ backgroundColor: pc.hex || '#ffffff' }}
                        />
                        <span className="truncate">{pc.label}</span>
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>

            {/* Page Borders */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('pageborders')}
                className={`h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                  content.pageBorder ? 'bg-amber-50 dark:bg-amber-950/30 text-amber-700 dark:text-amber-300' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
                title="Page Borders"
              >
                <Square className="w-4 h-4 text-amber-600" />
                <span className="text-[9.5px] mt-0.5">Page Borders</span>
              </button>
              {openMenu === 'pageborders' && (
                <div className="absolute top-14 end-0 z-40 w-56 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
                  <div className="text-[11px] font-semibold">Page Border Style</div>
                  <div className="space-y-1">
                    {[
                      { id: 'none', label: 'None (No Page Border)' },
                      { id: 'thin', label: 'Box (Clean Thin Frame)' },
                      { id: 'double', label: 'Double Classic Frame' },
                      { id: 'shadow', label: 'Shadowed Certificate Frame' },
                      { id: 'accent', label: 'Bold Editorial Frame' },
                    ].map((b) => (
                      <button
                        key={b.id}
                        type="button"
                        onClick={() => {
                          onChange({
                            ...content,
                            pageBorder: b.id !== 'none',
                            pageBorderStyle: b.id as DocxContent['pageBorderStyle'],
                          });
                          closeMenus();
                        }}
                        className={`w-full text-start px-2.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                          (content.pageBorderStyle || (content.pageBorder ? 'thin' : 'none')) === b.id
                            ? 'bg-blue-50 dark:bg-blue-950/40 font-semibold text-blue-700 dark:text-blue-300'
                            : ''
                        }`}
                      >
                        {b.label}
                      </button>
                    ))}
                  </div>
                  <div className="pt-1.5 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between">
                    <span className="text-[11px] text-slate-500">Color:</span>
                    <div className="flex items-center gap-1">
                      {['#64748b', '#1e3a8a', '#7f1d1d', '#b45309', '#065f46'].map((col) => (
                        <button
                          key={col}
                          type="button"
                          onClick={() =>
                            onChange({
                              ...content,
                              pageBorder: true,
                              pageBorderStyle: content.pageBorderStyle && content.pageBorderStyle !== 'none' ? content.pageBorderStyle : 'thin',
                              pageBorderColor: col,
                            })
                          }
                          className={`w-4 h-4 rounded-full border ${
                            content.pageBorderColor === col ? 'ring-2 ring-blue-500 ring-offset-1' : 'border-slate-300'
                          }`}
                          style={{ backgroundColor: col }}
                          title={`Border Color ${col}`}
                        />
                      ))}
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Page Background</div>
        </div>
      </div>
    </div>
  );
};
