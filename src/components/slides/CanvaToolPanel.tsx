import React, { useRef, useState } from 'react';
import {
  LayoutTemplate,
  Shapes,
  Type as TypeIcon,
  UploadCloud,
  Palette,
  Layers,
  X,
  Lock,
  Unlock,
  Trash2,
  Copy,
  ArrowUp,
  ArrowDown,
  AlignStartVertical,
  AlignCenterVertical,
  AlignEndVertical,
  AlignStartHorizontal,
  AlignCenterHorizontal,
  AlignEndHorizontal,
  Maximize2,
  FileUp,
  Plus,
  ImagePlus,
  Sparkles,
} from 'lucide-react';
import type { SlideElement, SlideItem, SlideShapeType } from '../../types/office';

export type CanvaRailTab = 'templates' | 'elements' | 'text' | 'uploads' | 'background' | 'layers' | null;

interface CanvaToolPanelProps {
  activeTab: CanvaRailTab;
  onSelectTab: (tab: CanvaRailTab) => void;
  activeSlide: SlideItem | undefined;
  selectedElement: SlideElement | undefined;
  accentHex: string;
  onAddElement: (el: Omit<SlideElement, 'id'>) => void;
  onUpdateElement: (elId: string, patch: Partial<SlideElement>) => void;
  onDeleteElement: (elId: string) => void;
  onDuplicateElement: (elId: string) => void;
  onSelectElement: (elId: string | null) => void;
  onSetElementLayer: (elId: string, action: 'front' | 'back' | 'forward' | 'backward') => void;
  onUpdateSlide: (patch: Partial<SlideItem>) => void;
  onApplyBgToAll: (patch: Pick<SlideItem, 'customBgColor' | 'customBgGradient' | 'customBgImage'>) => void;
  onApplyStarterLayout: (elements: SlideElement[], bg: { color?: string; gradient?: string }) => void;
  onImportDeckClick: () => void;
}

const SOLID_SWATCHES = [
  '#FFFFFF',
  '#F8FAFC',
  '#F1F5F9',
  '#FEF3C7',
  '#ECFDF5',
  '#EFF6FF',
  '#F5F3FF',
  '#FFF1F2',
  '#0F172A',
  '#1E293B',
  '#111827',
  '#064E3B',
  '#1E3A8A',
  '#4C1D95',
  '#881337',
  '#2563EB',
  '#7C3AED',
  '#059669',
  '#D97706',
  '#DC2626',
];

const GRADIENT_PRESETS = [
  { name: 'Midnight', css: 'linear-gradient(135deg, #0F172A 0%, #1E3A8A 55%, #0EA5E9 100%)' },
  { name: 'Royal', css: 'linear-gradient(135deg, #1E1B4B 0%, #5B21B6 55%, #EC4899 100%)' },
  { name: 'Emerald', css: 'linear-gradient(135deg, #064E3B 0%, #059669 60%, #34D399 100%)' },
  { name: 'Sunset', css: 'linear-gradient(135deg, #7C2D12 0%, #EA580C 50%, #FBBF24 100%)' },
  { name: 'Ocean', css: 'linear-gradient(135deg, #0C4A6E 0%, #0284C7 55%, #38BDF8 100%)' },
  { name: 'Soft Paper', css: 'linear-gradient(135deg, #FFFFFF 0%, #F1F5F9 50%, #E2E8F0 100%)' },
  { name: 'Warm Sand', css: 'linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 50%, #FDE68A 100%)' },
  { name: 'Cool Mist', css: 'linear-gradient(135deg, #F0F9FF 0%, #E0E7FF 55%, #FAE8FF 100%)' },
  { name: 'Obsidian', css: 'linear-gradient(160deg, #020617 0%, #1E293B 50%, #0F172A 100%)' },
  { name: 'Coral Dusk', css: 'linear-gradient(135deg, #881337 0%, #E11D48 55%, #FB7185 100%)' },
];

const VECTOR_STICKERS: Array<{ label: string; svg: string }> = [
  {
    label: 'Star',
    svg: '<svg viewBox="0 0 100 100" fill="#F59E0B" xmlns="http://www.w3.org/2000/svg"><polygon points="50,5 63,36 96,38 71,60 79,93 50,75 21,93 29,60 4,38 37,36"/></svg>',
  },
  {
    label: 'Check',
    svg: '<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg"><circle cx="50" cy="50" r="46" fill="#10B981"/><path d="M28 52 L44 68 L74 34" stroke="#FFFFFF" stroke-width="10" stroke-linecap="round" stroke-linejoin="round" fill="none"/></svg>',
  },
  {
    label: 'Bolt',
    svg: '<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg"><polygon points="58,4 16,56 48,56 40,96 84,42 52,42" fill="#3B82F6"/></svg>',
  },
  {
    label: 'Alert',
    svg: '<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg"><polygon points="50,8 94,88 6,88" fill="#F97316"/><rect x="45" y="34" width="10" height="30" rx="5" fill="#FFF"/><circle cx="50" cy="74" r="5.5" fill="#FFF"/></svg>',
  },
  {
    label: 'Trend Up',
    svg: '<svg viewBox="0 0 120 80" xmlns="http://www.w3.org/2000/svg"><polyline points="10,66 40,42 66,52 108,14" fill="none" stroke="#10B981" stroke-width="8" stroke-linecap="round" stroke-linejoin="round"/><polyline points="84,14 108,14 108,38" fill="none" stroke="#10B981" stroke-width="8" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  },
  {
    label: 'Target',
    svg: '<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg"><circle cx="50" cy="50" r="44" fill="none" stroke="#EF4444" stroke-width="8"/><circle cx="50" cy="50" r="26" fill="none" stroke="#EF4444" stroke-width="8"/><circle cx="50" cy="50" r="10" fill="#EF4444"/></svg>',
  },
  {
    label: 'Sparkle',
    svg: '<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg"><path d="M50 4 C54 34, 66 46, 96 50 C66 54, 54 66, 50 96 C46 66, 34 54, 4 50 C34 46, 46 34, 50 4 Z" fill="#8B5CF6"/></svg>',
  },
  {
    label: 'Ribbon',
    svg: '<svg viewBox="0 0 160 50" xmlns="http://www.w3.org/2000/svg"><rect x="4" y="6" width="152" height="38" rx="19" fill="#2563EB"/><circle cx="25" cy="25" r="7" fill="#93C5FD"/></svg>',
  },
];

function makeStarterTemplates(): Array<{
  id: string;
  name: string;
  previewBg: string;
  previewText: string;
  build: () => { bg: { color?: string; gradient?: string }; elements: SlideElement[] };
}> {
  const uid = () => `tpl-${Date.now()}-${Math.floor(Math.random() * 99999)}`;
  return [
    {
      id: 'clean-blank',
      name: 'Blank White',
      previewBg: '#FFFFFF',
      previewText: '#94A3B8',
      build: () => ({ bg: { color: '#FFFFFF' }, elements: [] }),
    },
    {
      id: 'hero-dark',
      name: 'Modern Hero',
      previewBg: 'linear-gradient(135deg, #0F172A, #1E3A8A)',
      previewText: '#FFFFFF',
      build: () => ({
        bg: { gradient: 'linear-gradient(135deg, #0F172A 0%, #1E3A8A 60%, #0EA5E9 100%)' },
        elements: [
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 8, y: 20, w: 18, h: 6, zIndex: 1, fillColor: '#38BDF8', textColor: '#0F172A', text: 'PRESENTATION', fontSize: 11, fontWeight: '700', borderRadius: 999, align: 'center', valign: 'middle' },
          { id: uid(), kind: 'textbox', x: 8, y: 31, w: 80, h: 22, zIndex: 2, text: 'Your Compelling Title Here', textColor: '#FFFFFF', fontSize: 44, fontWeight: '800', align: 'left', valign: 'middle' },
          { id: uid(), kind: 'textbox', x: 8, y: 55, w: 62, h: 12, zIndex: 3, text: 'Double-click any block to customize text, colors, images, and layout.', textColor: '#CBD5E1', fontSize: 18, align: 'left', valign: 'top' },
          { id: uid(), kind: 'line', x: 8, y: 74, w: 22, h: 1, zIndex: 4, borderColor: '#38BDF8', borderWidth: 3, borderStyle: 'solid' },
          { id: uid(), kind: 'textbox', x: 8, y: 78, w: 45, h: 8, zIndex: 5, text: 'Author / Organization · 2026', textColor: '#94A3B8', fontSize: 13, align: 'left', valign: 'top' },
        ],
      }),
    },
    {
      id: 'arabic-rtl-hero',
      name: 'Arabic RTL Hero',
      previewBg: 'linear-gradient(135deg, #064E3B, #0F172A)',
      previewText: '#FFFFFF',
      build: () => ({
        bg: { gradient: 'linear-gradient(135deg, #064E3B 0%, #0F172A 100%)' },
        elements: [
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 74, y: 18, w: 18, h: 6, zIndex: 1, fillColor: '#10B981', textColor: '#FFFFFF', text: 'عرض تقديمي', fontSize: 12, fontWeight: '700', borderRadius: 999, dir: 'rtl', align: 'center', valign: 'middle' },
          { id: uid(), kind: 'textbox', x: 10, y: 30, w: 82, h: 20, zIndex: 2, text: 'عنوان العرض التقديمي الرئيسي', textColor: '#FFFFFF', fontSize: 42, fontWeight: '800', fontFamily: 'Noto Sans Arabic', dir: 'rtl', align: 'right', valign: 'middle' },
          { id: uid(), kind: 'textbox', x: 18, y: 54, w: 74, h: 14, zIndex: 3, text: 'انقر مرتين لتعديل النص أو أضف الصور والأشكال والجداول بحرية تامة مثل كانفا.', textColor: '#D1FAE5', fontSize: 18, fontFamily: 'Noto Sans Arabic', dir: 'rtl', align: 'right', valign: 'top' },
          { id: uid(), kind: 'line', x: 68, y: 74, w: 24, h: 1, zIndex: 4, borderColor: '#34D399', borderWidth: 3, borderStyle: 'solid' },
        ],
      }),
    },
    {
      id: 'bento-3cards',
      name: '3-Card Bento',
      previewBg: '#F8FAFC',
      previewText: '#0F172A',
      build: () => ({
        bg: { color: '#F8FAFC' },
        elements: [
          { id: uid(), kind: 'textbox', x: 6, y: 8, w: 88, h: 12, zIndex: 1, text: 'Three Core Pillars', textColor: '#0F172A', fontSize: 32, fontWeight: '800', align: 'left', valign: 'middle' },
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 6, y: 26, w: 27, h: 58, zIndex: 2, fillColor: '#FFFFFF', borderColor: '#E2E8F0', borderWidth: 1, borderRadius: 16, shadow: true },
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 36.5, y: 26, w: 27, h: 58, zIndex: 3, fillColor: '#FFFFFF', borderColor: '#E2E8F0', borderWidth: 1, borderRadius: 16, shadow: true },
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 67, y: 26, w: 27, h: 58, zIndex: 4, fillColor: '#0F172A', borderRadius: 16, shadow: true },
          { id: uid(), kind: 'textbox', x: 9, y: 33, w: 21, h: 10, zIndex: 5, text: '01 · Strategy', textColor: '#2563EB', fontSize: 18, fontWeight: '700', align: 'left' },
          { id: uid(), kind: 'textbox', x: 9, y: 46, w: 21, h: 30, zIndex: 6, text: 'Define clear objectives, KPIs, and target milestones.', textColor: '#475569', fontSize: 14, align: 'left' },
          { id: uid(), kind: 'textbox', x: 39.5, y: 33, w: 21, h: 10, zIndex: 7, text: '02 · Analytics', textColor: '#7C3AED', fontSize: 18, fontWeight: '700', align: 'left' },
          { id: uid(), kind: 'textbox', x: 39.5, y: 46, w: 21, h: 30, zIndex: 8, text: 'Connect live datasets and econometric insights.', textColor: '#475569', fontSize: 14, align: 'left' },
          { id: uid(), kind: 'textbox', x: 70, y: 33, w: 21, h: 10, zIndex: 9, text: '03 · Impact', textColor: '#34D399', fontSize: 18, fontWeight: '700', align: 'left' },
          { id: uid(), kind: 'textbox', x: 70, y: 46, w: 21, h: 30, zIndex: 10, text: 'Deliver measurable growth across all units.', textColor: '#E2E8F0', fontSize: 14, align: 'left' },
        ],
      }),
    },
    {
      id: 'kpi-metrics',
      name: 'KPI Dashboard',
      previewBg: '#FFFFFF',
      previewText: '#1E293B',
      build: () => ({
        bg: { color: '#FFFFFF' },
        elements: [
          { id: uid(), kind: 'textbox', x: 6, y: 8, w: 88, h: 12, zIndex: 1, text: 'Key Performance Highlights', textColor: '#0F172A', fontSize: 30, fontWeight: '800', align: 'left' },
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 6, y: 26, w: 28, h: 28, zIndex: 2, fillColor: '#EFF6FF', borderColor: '#BFDBFE', borderWidth: 1, borderRadius: 14 },
          { id: uid(), kind: 'textbox', x: 9, y: 31, w: 22, h: 12, zIndex: 3, text: '+42%', textColor: '#1D4ED8', fontSize: 36, fontWeight: '800', align: 'center', valign: 'middle' },
          { id: uid(), kind: 'textbox', x: 9, y: 44, w: 22, h: 7, zIndex: 4, text: 'Productivity Lift', textColor: '#475569', fontSize: 13, align: 'center' },
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 36, y: 26, w: 28, h: 28, zIndex: 5, fillColor: '#ECFDF5', borderColor: '#A7F3D0', borderWidth: 1, borderRadius: 14 },
          { id: uid(), kind: 'textbox', x: 39, y: 31, w: 22, h: 12, zIndex: 6, text: '94.8%', textColor: '#047857', fontSize: 36, fontWeight: '800', align: 'center', valign: 'middle' },
          { id: uid(), kind: 'textbox', x: 39, y: 44, w: 22, h: 7, zIndex: 7, text: 'Model Accuracy', textColor: '#475569', fontSize: 13, align: 'center' },
          { id: uid(), kind: 'shape', shapeType: 'roundRect', x: 66, y: 26, w: 28, h: 28, zIndex: 8, fillColor: '#F5F3FF', borderColor: '#DDD6FE', borderWidth: 1, borderRadius: 14 },
          { id: uid(), kind: 'textbox', x: 69, y: 31, w: 22, h: 12, zIndex: 9, text: '3.2x', textColor: '#6D28D9', fontSize: 36, fontWeight: '800', align: 'center', valign: 'middle' },
          { id: uid(), kind: 'textbox', x: 69, y: 44, w: 22, h: 7, zIndex: 10, text: 'Execution Speed', textColor: '#475569', fontSize: 13, align: 'center' },
          { id: uid(), kind: 'table', x: 6, y: 60, w: 88, h: 28, zIndex: 11, fontSize: 12, tableData: [['Segment', 'Baseline', '2026 Target', 'Variance'], ['Core Platform', '100', '142', '+42%'], ['Data Ops', '76', '118', '+55%']] },
        ],
      }),
    },
    {
      id: 'editorial-quote',
      name: 'Quote Spotlight',
      previewBg: 'linear-gradient(135deg, #FEF3C7, #FDE68A)',
      previewText: '#78350F',
      build: () => ({
        bg: { gradient: 'linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 100%)' },
        elements: [
          { id: uid(), kind: 'textbox', x: 10, y: 12, w: 15, h: 22, zIndex: 1, text: '“', textColor: '#D97706', fontSize: 88, fontWeight: '800', align: 'left' },
          { id: uid(), kind: 'textbox', x: 14, y: 30, w: 72, h: 32, zIndex: 2, text: 'Great design makes complex ideas instantly clear and actionable.', textColor: '#1E293B', fontSize: 32, fontWeight: '700', fontFamily: 'Georgia', textItalic: true, align: 'center', valign: 'middle' },
          { id: uid(), kind: 'line', x: 42, y: 68, w: 16, h: 1, zIndex: 3, borderColor: '#D97706', borderWidth: 3 },
          { id: uid(), kind: 'textbox', x: 25, y: 72, w: 50, h: 10, zIndex: 4, text: 'Executive Summary · Key Takeaway', textColor: '#78350F', fontSize: 14, fontWeight: '600', align: 'center' },
        ],
      }),
    },
  ];
}

export const CanvaToolPanel: React.FC<CanvaToolPanelProps> = ({
  activeTab,
  onSelectTab,
  activeSlide,
  selectedElement,
  accentHex,
  onAddElement,
  onUpdateElement,
  onDeleteElement,
  onDuplicateElement,
  onSelectElement,
  onSetElementLayer,
  onUpdateSlide,
  onApplyBgToAll,
  onApplyStarterLayout,
  onImportDeckClick,
}) => {
  const uploadInputRef = useRef<HTMLInputElement>(null);
  const bgUploadInputRef = useRef<HTMLInputElement>(null);
  const [uploadedAssets, setUploadedAssets] = useState<Array<{ id: string; name: string; dataUrl: string }>>([]);

  const templates = React.useMemo(() => makeStarterTemplates(), []);

  const handleUploadAsset = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    e.target.value = '';
    files.forEach((file) => {
      const reader = new FileReader();
      reader.onload = () => {
        const dataUrl = String(reader.result || '');
        if (!dataUrl) return;
        setUploadedAssets((prev) => [{ id: `up-${Date.now()}-${Math.random()}`, name: file.name, dataUrl }, ...prev].slice(0, 24));
      };
      reader.readAsDataURL(file);
    });
  };

  const handleBgUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      onUpdateSlide({ customBgImage: String(reader.result || ''), customBgGradient: undefined });
    };
    reader.readAsDataURL(file);
  };

  const railItems: Array<{ id: Exclude<CanvaRailTab, null>; label: string; icon: React.ReactNode }> = [
    { id: 'templates', label: 'Design', icon: <LayoutTemplate className="w-4 h-4" /> },
    { id: 'elements', label: 'Elements', icon: <Shapes className="w-4 h-4" /> },
    { id: 'text', label: 'Text', icon: <TypeIcon className="w-4 h-4" /> },
    { id: 'uploads', label: 'Uploads', icon: <UploadCloud className="w-4 h-4" /> },
    { id: 'background', label: 'BG', icon: <Palette className="w-4 h-4" /> },
    { id: 'layers', label: 'Layers', icon: <Layers className="w-4 h-4" /> },
  ];

  const sortedLayers = (activeSlide?.elements || []).slice().sort((a, b) => (b.zIndex || 1) - (a.zIndex || 1));

  return (
    <div className="flex shrink-0 h-full border-e border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
      {/* Narrow Canva Icon Rail */}
      <div className="w-[62px] flex flex-col items-center py-2 gap-1 border-e border-slate-200 dark:border-slate-800 bg-slate-50/80 dark:bg-slate-950/60">
        {railItems.map((item) => {
          const isActive = activeTab === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => onSelectTab(isActive ? null : item.id)}
              className={`w-12 py-2 rounded-lg flex flex-col items-center justify-center gap-1 text-[10px] font-medium transition-colors ${
                isActive
                  ? 'bg-violet-600 text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800'
              }`}
              title={item.label}
            >
              {item.icon}
              <span>{item.label}</span>
            </button>
          );
        })}
        <div className="mt-auto pt-2 border-t border-slate-200 dark:border-slate-800 w-10 flex justify-center">
          <button
            type="button"
            onClick={onImportDeckClick}
            title="Import .pptx / .json / .md / .txt"
            className="w-11 py-2 rounded-lg flex flex-col items-center gap-1 text-[9px] font-medium text-emerald-700 dark:text-emerald-400 hover:bg-emerald-50 dark:hover:bg-emerald-950/40"
          >
            <FileUp className="w-4 h-4" />
            <span>Import</span>
          </button>
        </div>
      </div>

      {/* Expandable Tool Drawer */}
      {activeTab && (
        <div className="w-60 h-full overflow-y-auto p-3 text-xs space-y-3 bg-white dark:bg-slate-900">
          <div className="flex items-center justify-between pb-1.5 border-b border-slate-200 dark:border-slate-800">
            <span className="font-semibold capitalize text-slate-800 dark:text-slate-100">{activeTab}</span>
            <button
              type="button"
              onClick={() => onSelectTab(null)}
              className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-400"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>

          {activeTab === 'templates' && (
            <div className="space-y-2.5">
              <p className="text-[11px] text-slate-500 dark:text-slate-400">
                Editable Canva-style layouts built from draggable blocks.
              </p>
              <div className="grid grid-cols-2 gap-2">
                {templates.map((tpl) => (
                  <button
                    key={tpl.id}
                    type="button"
                    onClick={() => {
                      const built = tpl.build();
                      onApplyStarterLayout(built.elements, built.bg);
                    }}
                    className="group text-left rounded-md border border-slate-200 dark:border-slate-700 overflow-hidden hover:border-violet-500 transition-colors"
                  >
                    <div
                      className="aspect-video flex items-center justify-center p-1.5 text-[9px] font-bold"
                      style={{ background: tpl.previewBg, color: tpl.previewText }}
                    >
                      <span className="truncate">{tpl.name}</span>
                    </div>
                    <div className="px-1.5 py-1 text-[10px] font-medium bg-slate-50 dark:bg-slate-800 truncate">
                      {tpl.name}
                    </div>
                  </button>
                ))}
              </div>
              <button
                type="button"
                onClick={onImportDeckClick}
                className="w-full py-2 px-3 rounded-md bg-emerald-600 hover:bg-emerald-500 text-white font-medium flex items-center justify-center gap-1.5"
              >
                <FileUp className="w-3.5 h-3.5" />
                Import PowerPoint (.pptx)
              </button>
            </div>
          )}

          {activeTab === 'elements' && (
            <div className="space-y-3">
              <div>
                <div className="text-[10px] font-semibold uppercase tracking-wide text-slate-400 mb-1.5">Shapes</div>
                <div className="grid grid-cols-4 gap-1.5">
                  {(
                    [
                      { st: 'rect', label: 'Rect', cls: 'rounded-none' },
                      { st: 'roundRect', label: 'Card', cls: 'rounded-md' },
                      { st: 'circle', label: 'Circle', cls: 'rounded-full' },
                      { st: 'diamond', label: 'Diam', cls: 'rotate-45 scale-75' },
                      { st: 'triangle', label: 'Tri', cls: '[clip-path:polygon(50%_0%,0%_100%,100%_100%)]' },
                      { st: 'hexagon', label: 'Hex', cls: '[clip-path:polygon(25%_0%,75%_0%,100%_50%,75%_100%,25%_100%,0%_50%)]' },
                      { st: 'arrow', label: 'Arrow', cls: '[clip-path:polygon(0%_25%,65%_25%,65%_0%,100%_50%,65%_100%,65%_75%,0%_75%)]' },
                      { st: 'callout', label: 'Badge', cls: 'rounded-lg' },
                    ] as Array<{ st: SlideShapeType; label: string; cls: string }>
                  ).map((item) => (
                    <button
                      key={item.st}
                      type="button"
                      title={`Add ${item.label}`}
                      onClick={() =>
                        onAddElement({
                          kind: 'shape',
                          shapeType: item.st,
                          x: 34,
                          y: 34,
                          w: 22,
                          h: item.st === 'circle' ? 28 : 20,
                          fillColor: accentHex || '#2563EB',
                          textColor: '#FFFFFF',
                          text: '',
                          borderRadius: item.st === 'roundRect' ? 14 : item.st === 'callout' ? 999 : undefined,
                        })
                      }
                      className="h-11 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 flex items-center justify-center bg-slate-50 dark:bg-slate-800/70"
                    >
                      <div className={`w-6 h-5 bg-violet-500 ${item.cls}`} />
                    </button>
                  ))}
                </div>
              </div>

              <div>
                <div className="text-[10px] font-semibold uppercase tracking-wide text-slate-400 mb-1.5">Lines &amp; Dividers</div>
                <div className="space-y-1.5">
                  <button
                    type="button"
                    onClick={() => onAddElement({ kind: 'line', x: 18, y: 48, w: 45, h: 1, borderWidth: 2, borderColor: '#334155', borderStyle: 'solid' })}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 flex items-center"
                  >
                    <div className="w-full border-t-2 border-slate-600 dark:border-slate-300" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onAddElement({ kind: 'line', x: 18, y: 52, w: 45, h: 1, borderWidth: 2, borderColor: '#64748B', borderStyle: 'dashed' })}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 flex items-center"
                  >
                    <div className="w-full border-t-2 border-dashed border-slate-500" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onAddElement({ kind: 'line', x: 18, y: 56, w: 45, h: 1, borderWidth: 4, borderColor: '#7C3AED', borderStyle: 'solid' })}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 flex items-center"
                  >
                    <div className="w-full border-t-4 border-violet-600" />
                  </button>
                </div>
              </div>

              <div>
                <div className="text-[10px] font-semibold uppercase tracking-wide text-slate-400 mb-1.5">Icons &amp; Graphics</div>
                <div className="grid grid-cols-4 gap-1.5">
                  {VECTOR_STICKERS.map((s) => (
                    <button
                      key={s.label}
                      type="button"
                      title={`Add ${s.label}`}
                      onClick={() =>
                        onAddElement({
                          kind: 'svg',
                          x: 42,
                          y: 38,
                          w: 14,
                          h: 20,
                          svgCode: s.svg,
                        })
                      }
                      className="h-11 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 p-1.5 flex items-center justify-center bg-slate-50 dark:bg-slate-800/70 [&>svg]:w-full [&>svg]:h-full"
                      dangerouslySetInnerHTML={{ __html: s.svg }}
                    />
                  ))}
                </div>
              </div>

              <div>
                <div className="text-[10px] font-semibold uppercase tracking-wide text-slate-400 mb-1.5">Data Blocks</div>
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onClick={() =>
                      onAddElement({
                        kind: 'table',
                        x: 15,
                        y: 32,
                        w: 62,
                        h: 34,
                        fontSize: 12,
                        tableData: [
                          ['Metric', '2025', '2026'],
                          ['Growth', '4.1%', '5.3%'],
                          ['Margin', '22%', '28%'],
                        ],
                      })
                    }
                    className="py-2 px-2 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 font-medium"
                  >
                    + Table
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      onAddElement({
                        kind: 'chart',
                        x: 15,
                        y: 28,
                        w: 56,
                        h: 44,
                        chartData: {
                          title: 'Performance',
                          seriesName: 'Index',
                          chartType: 'column',
                          labels: ['Q1', 'Q2', 'Q3', 'Q4'],
                          values: [32, 48, 65, 84],
                        },
                      })
                    }
                    className="py-2 px-2 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 font-medium"
                  >
                    + Chart
                  </button>
                </div>
              </div>
            </div>
          )}

          {activeTab === 'text' && (
            <div className="space-y-2">
              <button
                type="button"
                onClick={() =>
                  onAddElement({
                    kind: 'textbox',
                    x: 12,
                    y: 20,
                    w: 68,
                    h: 14,
                    text: 'Add a heading',
                    textColor: '#0F172A',
                    fontSize: 36,
                    fontWeight: '800',
                    align: 'left',
                  })
                }
                className="w-full p-3 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:border-violet-500 text-left font-extrabold text-lg"
              >
                Add a heading
              </button>
              <button
                type="button"
                onClick={() =>
                  onAddElement({
                    kind: 'textbox',
                    x: 12,
                    y: 36,
                    w: 60,
                    h: 10,
                    text: 'Add a subheading',
                    textColor: '#334155',
                    fontSize: 22,
                    fontWeight: '600',
                    align: 'left',
                  })
                }
                className="w-full p-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:border-violet-500 text-left font-semibold text-sm"
              >
                Add a subheading
              </button>
              <button
                type="button"
                onClick={() =>
                  onAddElement({
                    kind: 'textbox',
                    x: 12,
                    y: 50,
                    w: 58,
                    h: 14,
                    text: 'Add a little bit of body text. Double-click to edit.',
                    textColor: '#475569',
                    fontSize: 15,
                    fontWeight: '400',
                    align: 'left',
                  })
                }
                className="w-full p-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:border-violet-500 text-left text-xs"
              >
                Add a little bit of body text
              </button>
              <button
                type="button"
                dir="rtl"
                onClick={() =>
                  onAddElement({
                    kind: 'textbox',
                    x: 20,
                    y: 24,
                    w: 68,
                    h: 14,
                    text: 'أضف عنواناً رئيسياً',
                    textColor: '#0F172A',
                    fontSize: 34,
                    fontWeight: '800',
                    fontFamily: 'Noto Sans Arabic',
                    dir: 'rtl',
                    align: 'right',
                  })
                }
                className="w-full p-2.5 rounded-lg border border-emerald-300 dark:border-emerald-800 bg-emerald-50/70 dark:bg-emerald-950/30 hover:border-emerald-500 text-right font-bold text-sm"
              >
                أضف عنواناً عربياً (RTL)
              </button>
              <div className="pt-2 border-t border-slate-200 dark:border-slate-800 space-y-1.5">
                <div className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">Text Styles</div>
                <button
                  type="button"
                  onClick={() =>
                    onAddElement({
                      kind: 'textbox',
                      x: 18,
                      y: 32,
                      w: 64,
                      h: 18,
                      text: '“Design is intelligence made visible.”',
                      textColor: '#1E293B',
                      fontSize: 24,
                      fontFamily: 'Georgia',
                      textItalic: true,
                      fontWeight: '600',
                      align: 'center',
                      valign: 'middle',
                    })
                  }
                  className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 italic font-serif text-center"
                >
                  “Editorial Quote Block”
                </button>
                <button
                  type="button"
                  onClick={() =>
                    onAddElement({
                      kind: 'shape',
                      shapeType: 'roundRect',
                      x: 34,
                      y: 34,
                      w: 28,
                      h: 14,
                      text: '94.2% KPI',
                      fillColor: '#1E293B',
                      textColor: '#38BDF8',
                      fontSize: 24,
                      fontWeight: '800',
                      borderRadius: 14,
                      align: 'center',
                      valign: 'middle',
                    })
                  }
                  className="w-full p-2 rounded bg-slate-900 text-sky-400 font-extrabold text-center hover:ring-2 hover:ring-violet-500"
                >
                  94.2% KPI Badge
                </button>
              </div>
            </div>
          )}

          {activeTab === 'uploads' && (
            <div className="space-y-2.5">
              <input ref={uploadInputRef} type="file" accept="image/*" multiple className="hidden" onChange={handleUploadAsset} />
              <button
                type="button"
                onClick={() => uploadInputRef.current?.click()}
                className="w-full py-2.5 px-3 rounded-lg bg-violet-600 hover:bg-violet-500 text-white font-medium flex items-center justify-center gap-1.5"
              >
                <ImagePlus className="w-4 h-4" />
                Upload Images
              </button>
              <button
                type="button"
                onClick={onImportDeckClick}
                className="w-full py-2 px-3 rounded-lg border border-emerald-400 dark:border-emerald-800 text-emerald-700 dark:text-emerald-300 font-medium flex items-center justify-center gap-1.5 hover:bg-emerald-50 dark:hover:bg-emerald-950/30"
              >
                <FileUp className="w-3.5 h-3.5" />
                Import Deck (.pptx / .json)
              </button>
              <p className="text-[10px] text-slate-400">
                Tip: You can also drag &amp; drop any image directly onto the slide canvas.
              </p>
              {uploadedAssets.length > 0 ? (
                <div className="grid grid-cols-2 gap-1.5 pt-1">
                  {uploadedAssets.map((asset) => (
                    <button
                      key={asset.id}
                      type="button"
                      title={`Insert ${asset.name}`}
                      onClick={() =>
                        onAddElement({
                          kind: 'image',
                          x: 24,
                          y: 22,
                          w: 44,
                          h: 46,
                          imageDataUrl: asset.dataUrl,
                          imageFit: 'contain',
                          maskShape: 'none',
                        })
                      }
                      className="aspect-square rounded border border-slate-200 dark:border-slate-700 overflow-hidden hover:border-violet-500 bg-slate-100 dark:bg-slate-800"
                    >
                      <img src={asset.dataUrl} alt={asset.name} className="w-full h-full object-cover" />
                    </button>
                  ))}
                </div>
              ) : (
                <div className="p-4 rounded-lg border border-dashed border-slate-300 dark:border-slate-700 text-center text-[11px] text-slate-400">
                  No images uploaded yet
                </div>
              )}
            </div>
          )}

          {activeTab === 'background' && (
            <div className="space-y-3">
              <div>
                <div className="flex items-center justify-between mb-1.5">
                  <span className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">Solid Color</span>
                  <input
                    type="color"
                    value={activeSlide?.customBgColor?.startsWith('#') ? activeSlide.customBgColor.slice(0, 7) : '#FFFFFF'}
                    onChange={(e) => onUpdateSlide({ customBgColor: e.target.value, customBgGradient: undefined, customBgImage: undefined })}
                    className="w-5 h-5 cursor-pointer"
                  />
                </div>
                <div className="grid grid-cols-5 gap-1.5">
                  {SOLID_SWATCHES.map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      title={hex}
                      onClick={() => onUpdateSlide({ customBgColor: hex, customBgGradient: undefined, customBgImage: undefined })}
                      style={{ backgroundColor: hex }}
                      className="h-7 rounded border border-slate-300 dark:border-slate-600 hover:scale-105 transition-transform"
                    />
                  ))}
                </div>
              </div>

              <div>
                <div className="text-[10px] font-semibold uppercase tracking-wide text-slate-400 mb-1.5">Gradients</div>
                <div className="grid grid-cols-2 gap-1.5">
                  {GRADIENT_PRESETS.map((g) => (
                    <button
                      key={g.name}
                      type="button"
                      onClick={() => onUpdateSlide({ customBgGradient: g.css, customBgImage: undefined })}
                      style={{ background: g.css }}
                      className="h-9 rounded border border-slate-200 dark:border-slate-700 hover:scale-[1.02] transition-transform flex items-end p-1"
                    >
                      <span className="text-[9px] font-semibold text-white drop-shadow">{g.name}</span>
                    </button>
                  ))}
                </div>
              </div>

              <div className="space-y-1.5 pt-1 border-t border-slate-200 dark:border-slate-800">
                <input ref={bgUploadInputRef} type="file" accept="image/*" className="hidden" onChange={handleBgUpload} />
                <button
                  type="button"
                  onClick={() => bgUploadInputRef.current?.click()}
                  className="w-full py-1.5 px-2.5 rounded border border-slate-200 dark:border-slate-700 hover:border-violet-500 font-medium flex items-center justify-center gap-1.5"
                >
                  <ImagePlus className="w-3.5 h-3.5" />
                  Upload Background Image
                </button>
                {activeSlide?.customBgImage && (
                  <button
                    type="button"
                    onClick={() => onUpdateSlide({ customBgImage: undefined })}
                    className="w-full py-1 text-[11px] text-red-500 hover:underline"
                  >
                    Remove Background Image
                  </button>
                )}
                <button
                  type="button"
                  onClick={() =>
                    onApplyBgToAll({
                      customBgColor: activeSlide?.customBgColor,
                      customBgGradient: activeSlide?.customBgGradient,
                      customBgImage: activeSlide?.customBgImage,
                    })
                  }
                  className="w-full py-1.5 px-2.5 rounded bg-slate-900 dark:bg-violet-600 text-white font-medium flex items-center justify-center gap-1.5"
                >
                  <Sparkles className="w-3.5 h-3.5" />
                  Apply to All Slides
                </button>
              </div>
            </div>
          )}

          {activeTab === 'layers' && (
            <div className="space-y-3">
              {selectedElement && (
                <div className="p-2 rounded-lg border border-violet-200 dark:border-violet-900 bg-violet-50/40 dark:bg-violet-950/20 space-y-2">
                  <div className="text-[10px] font-semibold uppercase tracking-wide text-violet-700 dark:text-violet-300">
                    Align to Page
                  </div>
                  <div className="grid grid-cols-6 gap-1">
                    <button type="button" title="Align Left" onClick={() => onUpdateElement(selectedElement.id, { x: 0 })} className="p-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 flex justify-center"><AlignStartVertical className="w-3.5 h-3.5" /></button>
                    <button type="button" title="Center Horizontally" onClick={() => onUpdateElement(selectedElement.id, { x: Number((50 - selectedElement.w / 2).toFixed(2)) })} className="p-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 flex justify-center"><AlignCenterVertical className="w-3.5 h-3.5" /></button>
                    <button type="button" title="Align Right" onClick={() => onUpdateElement(selectedElement.id, { x: Number((100 - selectedElement.w).toFixed(2)) })} className="p-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 flex justify-center"><AlignEndVertical className="w-3.5 h-3.5" /></button>
                    <button type="button" title="Align Top" onClick={() => onUpdateElement(selectedElement.id, { y: 0 })} className="p-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 flex justify-center"><AlignStartHorizontal className="w-3.5 h-3.5" /></button>
                    <button type="button" title="Center Vertically" onClick={() => onUpdateElement(selectedElement.id, { y: Number((50 - selectedElement.h / 2).toFixed(2)) })} className="p-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 flex justify-center"><AlignCenterHorizontal className="w-3.5 h-3.5" /></button>
                    <button type="button" title="Align Bottom" onClick={() => onUpdateElement(selectedElement.id, { y: Number((100 - selectedElement.h).toFixed(2)) })} className="p-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 flex justify-center"><AlignEndHorizontal className="w-3.5 h-3.5" /></button>
                  </div>
                  <div className="grid grid-cols-2 gap-1.5 text-[10px]">
                    <label className="flex items-center justify-between bg-white dark:bg-slate-950 px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700">
                      <span>X%</span>
                      <input type="number" step={0.5} value={selectedElement.x} onChange={(e) => onUpdateElement(selectedElement.id, { x: Number(e.target.value) })} className="w-12 text-right bg-transparent outline-none" />
                    </label>
                    <label className="flex items-center justify-between bg-white dark:bg-slate-950 px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700">
                      <span>Y%</span>
                      <input type="number" step={0.5} value={selectedElement.y} onChange={(e) => onUpdateElement(selectedElement.id, { y: Number(e.target.value) })} className="w-12 text-right bg-transparent outline-none" />
                    </label>
                    <label className="flex items-center justify-between bg-white dark:bg-slate-950 px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700">
                      <span>W%</span>
                      <input type="number" step={0.5} min={1} value={selectedElement.w} onChange={(e) => onUpdateElement(selectedElement.id, { w: Math.max(1, Number(e.target.value)) })} className="w-12 text-right bg-transparent outline-none" />
                    </label>
                    <label className="flex items-center justify-between bg-white dark:bg-slate-950 px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700">
                      <span>H%</span>
                      <input type="number" step={0.5} min={0.5} value={selectedElement.h} onChange={(e) => onUpdateElement(selectedElement.id, { h: Math.max(0.5, Number(e.target.value)) })} className="w-12 text-right bg-transparent outline-none" />
                    </label>
                    <label className="flex items-center justify-between bg-white dark:bg-slate-950 px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700 col-span-2">
                      <span>Rotation (°)</span>
                      <input type="number" value={selectedElement.rotation || 0} onChange={(e) => onUpdateElement(selectedElement.id, { rotation: Number(e.target.value) || undefined })} className="w-14 text-right bg-transparent outline-none" />
                    </label>
                  </div>
                  <button
                    type="button"
                    onClick={() => onUpdateElement(selectedElement.id, { x: 0, y: 0, w: 100, h: 100 })}
                    className="w-full py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-[10px] font-medium flex items-center justify-center gap-1"
                  >
                    <Maximize2 className="w-3 h-3" /> Fit Full Slide
                  </button>
                </div>
              )}

              <div className="space-y-1">
                <div className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                  Stack Order ({sortedLayers.length})
                </div>
                {sortedLayers.length === 0 ? (
                  <p className="text-[11px] text-slate-400 p-2">
                    No elements yet. Add shapes, text, or images from the left rail.
                  </p>
                ) : (
                  sortedLayers.map((el) => {
                    const isSel = selectedElement?.id === el.id;
                    return (
                      <div
                        key={el.id}
                        onClick={() => onSelectElement(el.id)}
                        className={`p-1.5 rounded border cursor-pointer flex items-center gap-1.5 ${
                          isSel
                            ? 'border-violet-500 bg-violet-50/70 dark:bg-violet-950/40'
                            : 'border-slate-200 dark:border-slate-800 hover:border-slate-300'
                        }`}
                      >
                        <div className="flex-1 min-w-0">
                          <div className="font-medium capitalize truncate text-[11px]">{el.kind}</div>
                          <div className="text-[9px] text-slate-400 truncate">
                            {el.text || (el.kind === 'image' ? 'Image' : el.shapeType || `z:${el.zIndex || 1}`)}
                          </div>
                        </div>
                        <button type="button" onClick={(e) => { e.stopPropagation(); onSetElementLayer(el.id, 'forward'); }} title="Forward" className="p-0.5 hover:text-violet-600"><ArrowUp className="w-3 h-3" /></button>
                        <button type="button" onClick={(e) => { e.stopPropagation(); onSetElementLayer(el.id, 'backward'); }} title="Backward" className="p-0.5 hover:text-violet-600"><ArrowDown className="w-3 h-3" /></button>
                        <button type="button" onClick={(e) => { e.stopPropagation(); onDuplicateElement(el.id); }} title="Duplicate" className="p-0.5 hover:text-violet-600"><Copy className="w-3 h-3" /></button>
                        <button type="button" onClick={(e) => { e.stopPropagation(); onUpdateElement(el.id, { locked: !el.locked }); }} title="Lock/Unlock" className="p-0.5">
                          {el.locked ? <Lock className="w-3 h-3 text-amber-500" /> : <Unlock className="w-3 h-3 text-slate-400" />}
                        </button>
                        <button type="button" onClick={(e) => { e.stopPropagation(); onDeleteElement(el.id); }} title="Delete" className="p-0.5 text-red-500"><Trash2 className="w-3 h-3" /></button>
                      </div>
                    );
                  })
                )}
              </div>

              {selectedElement && (
                <button
                  type="button"
                  onClick={() => onAddElement({ kind: 'textbox', x: 15, y: 15, w: 30, h: 10, text: 'New Note', textColor: '#0F172A', fontSize: 16 })}
                  className="w-full py-1.5 rounded border border-dashed border-slate-300 dark:border-slate-700 text-[11px] flex items-center justify-center gap-1 text-slate-500 hover:border-violet-500"
                >
                  <Plus className="w-3 h-3" /> Quick Text Layer
                </button>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
