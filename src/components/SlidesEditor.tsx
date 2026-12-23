import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Plus,
  Trash2,
  Copy,
  ArrowUp,
  ArrowDown,
  Play,
  Download,
  Upload,
  FileText,
  Sparkles,
  ArrowLeftRight,
  ChevronLeft,
  ChevronRight,
  Image as ImageIcon,
  Square,
  Circle,
  Type as TypeIcon,
  Grid,
  Crosshair,
  Clock,
  X,
  LayoutTemplate,
  Layers,
  Wand2,
  Palette,
  Undo2,
  BarChart3,
  RefreshCw,
  FileCode2,
  ShieldCheck,
  Building2,
  Eye,
  Lock,
  Unlock,
  Bot,
  Cpu,
  Bold,
  Italic,
  Underline,
  AlignLeft,
  AlignCenter,
  AlignRight,
  FlipHorizontal,
  FlipVertical,
  RotateCw,
  ImagePlus,
  ArrowUpToLine,
  ArrowDownToLine,
  Minus,
  Table2,
} from 'lucide-react';
import type {
  PptxContent,
  SlideItem,
  SlideLayoutType,
  SlideElement,
  SlideTransitionType,
  SlideAnimationType,
  SlideAnimationTrigger,
  SlideChartType,
  SlideDiagramKind,
  SlideShapeType,
  SlideBrandKit,
  SlideUserTemplate,
  SlideGeneratedAsset,
  DocumentSummary,
  XlsxContent,
} from '../types/office';
import {
  exportPptxFile,
  importPptxFile,
  exportSlidesPdfFile,
  exportThemeJsonFile,
  exportSlideLibraryFile,
  auditPptxExportCompatibility,
  type ExportCompatibilityItem,
} from '../engines/officeExport';
import { evaluateCell, colIndexToLetter } from '../engines/formulaEngine';
import {
  SLIDE_PRESETS,
  SLIDE_TEMPLATE_CATALOG,
  getPresetById,
  resolveSlideTokens,
  type SlideAssetItem,
} from '../data/slideTemplates';
import { ALL_CHART_TYPES, SlideChartRenderer } from './slides/SlideChartRenderer';
import { SlideDiagramRenderer } from './slides/SlideDiagramRenderer';
import { SlideDesignGallery } from './slides/SlideDesignGallery';
import { SlideAssetDrawer } from './slides/SlideAssetDrawer';
import { SlideQualityModal } from './slides/SlideQualityModal';
import { SlideAiStudioModal, type AiStudioSection } from './slides/SlideAiStudioModal';
import { CanvaToolPanel, type CanvaRailTab } from './slides/CanvaToolPanel';
import { evaluatePresentationQuality, type SlideQualityIssue } from '../engines/slideQualityEngine';

interface SlidesEditorProps {
  title: string;
  content: PptxContent;
  onChange: (next: PptxContent) => void;
  documents: DocumentSummary[];
  aiModel: string;
}

type PptRibbonTab =
  | 'File'
  | 'Home'
  | 'Insert'
  | 'Design'
  | 'Transitions'
  | 'Animations'
  | 'Slide Show'
  | 'Review'
  | 'View';

const PPT_TABS: PptRibbonTab[] = [
  'File',
  'Home',
  'Insert',
  'Design',
  'Transitions',
  'Animations',
  'Slide Show',
  'Review',
  'View',
];

const LAYOUT_OPTIONS: Array<{ id: SlideLayoutType; label: string }> = [
  { id: 'blank', label: 'Blank / Free Canvas (Canva)' },
  { id: 'title', label: 'Title Hero' },
  { id: 'section', label: 'Section Divider' },
  { id: 'bullets', label: 'Executive Summary / Bullets' },
  { id: 'two-col', label: 'Comparison / Two Columns' },
  { id: 'split-image', label: 'Split-Screen Media' },
  { id: 'full-bleed', label: 'Full-Bleed Visual' },
  { id: 'big-type', label: 'Large Typography' },
  { id: 'editorial', label: 'Editorial / Magazine' },
  { id: 'grid', label: 'Bento Grid Cards' },
  { id: 'kpi', label: 'KPI Dashboard' },
  { id: 'timeline', label: 'Timeline Roadmap' },
  { id: 'process', label: 'Process Workflow' },
  { id: 'map', label: 'Geographic / GIS Focus' },
  { id: 'infographic', label: 'Infographic Storytelling' },
  { id: 'gallery', label: 'Image Gallery' },
  { id: 'chart', label: 'Data Chart' },
  { id: 'table', label: 'Structured Data Table' },
  { id: 'quote', label: 'Quote & Testimonial' },
  { id: 'closing', label: 'Closing Slide' },
];

const FONT_PAIRINGS = [
  { label: 'Plus Jakarta Sans + Source Serif', heading: '"Plus Jakarta Sans", sans-serif', body: '"Plus Jakarta Sans", sans-serif' },
  { label: 'Source Serif 4 + Jakarta (Editorial)', heading: '"Source Serif 4", Georgia, serif', body: '"Plus Jakarta Sans", sans-serif' },
  { label: 'Noto Sans Arabic + Cairo (RTL)', heading: '"Noto Sans Arabic", "Plus Jakarta Sans", sans-serif', body: '"Noto Sans Arabic", "Plus Jakarta Sans", sans-serif' },
  { label: 'Technical Mono + Sans', heading: '"Plus Jakarta Sans", sans-serif', body: '"JetBrains Mono", monospace' },
];

export const SlidesEditor: React.FC<SlidesEditorProps> = ({
  title,
  content,
  onChange,
  documents,
  aiModel,
}) => {
  const imageInputRef = useRef<HTMLInputElement>(null);
  const svgInputRef = useRef<HTMLInputElement>(null);
  const logoInputRef = useRef<HTMLInputElement>(null);
  const canvasRef = useRef<HTMLDivElement>(null);

  const [ribbonTab, setRibbonTab] = useState<PptRibbonTab>('Home');
  const [selectedIdx, setSelectedIdx] = useState(0);
  const [selectedElementId, setSelectedElementId] = useState<string | null>(null);

  // Guides, layers, undo history
  const [showGrid, setShowGrid] = useState(false);
  const [showMarginGuides, setShowMarginGuides] = useState(true);
  const [showLayerPanel, setShowLayerPanel] = useState(false);
  const [canvaTab, setCanvaTab] = useState<CanvaRailTab>('elements');
  const [zoomPct, setZoomPct] = useState(100);
  const [designUndoStack, setDesignUndoStack] = useState<PptxContent[]>([]);
  const deckFileInputRef = useRef<HTMLInputElement>(null);
  const replaceImgInputRef = useRef<HTMLInputElement>(null);
  const insertImgInputRef = useRef<HTMLInputElement>(null);
  const bgImgInputRef = useRef<HTMLInputElement>(null);
  const [importNotice, setImportNotice] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [importingDeck, setImportingDeck] = useState(false);

  // Canva-style editing states: move / 8-point resize / rotate / snap guides / inline text edit
  const [editingElementId, setEditingElementId] = useState<string | null>(null);
  const [snapGuides, setSnapGuides] = useState<{ x: number | null; y: number | null }>({ x: null, y: null });
  const actionRef = useRef<{
    mode: 'move' | 'resize' | 'rotate';
    elId: string;
    handle?: 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
    startX: number;
    startY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
    centerX: number;
    centerY: number;
    startAngle: number;
    origRot: number;
  } | null>(null);
  const [liveAngle, setLiveAngle] = useState<number | null>(null);

  // Modals & Drawers
  const [galleryOpen, setGalleryOpen] = useState(false);
  const [aiStudioOpen, setAiStudioOpen] = useState(false);
  const [aiStudioSection, setAiStudioSection] = useState<AiStudioSection>('presentation');
  const [assetDrawerOpen, setAssetDrawerOpen] = useState(false);
  const [qualityOpen, setQualityOpen] = useState(false);
  const [compatReport, setCompatReport] = useState<ExportCompatibilityItem[] | null>(null);
  const [chartDataEditorOpen, setChartDataEditorOpen] = useState(false);

  // Brand kits & user templates
  const [brandKits, setBrandKits] = useState<SlideBrandKit[]>([]);
  const [userTemplates, setUserTemplates] = useState<SlideUserTemplate[]>([]);
  const [brandKitModalOpen, setBrandKitModalOpen] = useState(false);
  const [newKitName, setNewKitName] = useState('Executive Custom Brand');
  const [newKitOrg, setNewKitOrg] = useState('My Organization');
  const [newKitPrimary, setNewKitPrimary] = useState('#1677FF');
  const [newKitAccent, setNewKitAccent] = useState('#F5B942');
  const [newKitBg, setNewKitBg] = useState('#07152F');
  const [newKitFg, setNewKitFg] = useState('#FFFFFF');
  const [newKitLogo, setNewKitLogo] = useState('');

  // Slide Show & Rehearsal
  const [presenting, setPresenting] = useState(false);
  const [presenterView, setPresenterView] = useState(false);
  const [laserMode, setLaserMode] = useState(false);
  const [rehearseSeconds, setRehearseSeconds] = useState(0);
  const [slideTimings, setSlideTimings] = useState<Record<number, number>>({});
  const [animPreviewNonce, setAnimPreviewNonce] = useState(0);

  // AI Designer state
  const [showAiGen, setShowAiGen] = useState(false);
  const [aiPrompt, setAiPrompt] = useState('');
  const [aiSlideCount, setAiSlideCount] = useState(8);
  const [aiLanguage, setAiLanguage] = useState('English');
  const [sourceDocId, setSourceDocId] = useState('');
  const [aiBusy, setAiBusy] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);

  // Design Concepts & Redesign / Style Transfer Compare
  const [concepts, setConcepts] = useState<
    Array<{
      name: string;
      presetId: string;
      rationale: string;
      typographyPairing: string;
      accentHex: string;
      recommendedLayouts: string[];
    }>
  >([]);
  const [redesignCompare, setRedesignCompare] = useState<{
    before: PptxContent;
    after: PptxContent;
    summary: string;
  } | null>(null);

  const safeIdx = Math.min(selectedIdx, Math.max(0, content.slides.length - 1));
  const activeSlide = content.slides[safeIdx];
  const tokens = useMemo(() => resolveSlideTokens(content, activeSlide), [content, activeSlide]);
  const xlsxDocs = useMemo(() => documents.filter((d) => d.type === 'xlsx'), [documents]);
  const qualityReport = useMemo(() => (qualityOpen ? evaluatePresentationQuality(content) : null), [qualityOpen, content]);

  const loadBrandAssets = async () => {
    try {
      const [kRes, tRes] = await Promise.all([fetch('/api/slides/brand-kits'), fetch('/api/slides/templates')]);
      if (kRes.ok) {
        const kd = await kRes.json();
        setBrandKits(kd.kits || []);
      }
      if (tRes.ok) {
        const td = await tRes.json();
        setUserTemplates(td.templates || []);
      }
    } catch {
      // ignore initial offline load
    }
  };

  useEffect(() => {
    void loadBrandAssets();
  }, []);

  useEffect(() => {
    if (!presenting) {
      setRehearseSeconds(0);
      return;
    }
    const timer = window.setInterval(() => {
      setRehearseSeconds((s) => s + 1);
      setSlideTimings((prev) => ({ ...prev, [safeIdx]: (prev[safeIdx] || 0) + 1 }));
    }, 1000);
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setPresenting(false);
      if (e.key === 'ArrowRight' || e.key === ' ') {
        setSelectedIdx((i) => Math.min(content.slides.length - 1, i + 1));
      }
      if (e.key === 'ArrowLeft') {
        setSelectedIdx((i) => Math.max(0, i - 1));
      }
    };
    window.addEventListener('keydown', onKey);
    return () => {
      window.clearInterval(timer);
      window.removeEventListener('keydown', onKey);
    };
  }, [presenting, content.slides.length, safeIdx]);

  // Canva-style pointer move / 8-point resize / rotate with smart snap guides
  useEffect(() => {
    const onMove = (e: MouseEvent) => {
      const act = actionRef.current;
      if (!act || !canvasRef.current) return;
      const rect = canvasRef.current.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;

      if (act.mode === 'move') {
        const dxPct = ((e.clientX - act.startX) / rect.width) * 100;
        const dyPct = ((e.clientY - act.startY) / rect.height) * 100;
        let nextX = Math.max(-20, Math.min(98, act.origX + dxPct));
        let nextY = Math.max(-20, Math.min(98, act.origY + dyPct));
        let gx: number | null = null;
        let gy: number | null = null;

        if (!e.shiftKey) {
          if (showGrid) {
            nextX = Math.round(nextX / 2) * 2;
            nextY = Math.round(nextY / 2) * 2;
          }
          // Smart magnetic snap to slide center
          const cx = nextX + act.origW / 2;
          const cy = nextY + act.origH / 2;
          if (Math.abs(cx - 50) < 1.2) {
            nextX = 50 - act.origW / 2;
            gx = 50;
          }
          if (Math.abs(cy - 50) < 1.2) {
            nextY = 50 - act.origH / 2;
            gy = 50;
          }
          // Snap to other elements' centers
          const others = (activeSlide?.elements || []).filter((o) => o.id !== act.elId);
          for (const o of others) {
            const ocx = o.x + o.w / 2;
            const ocy = o.y + o.h / 2;
            if (gx === null && Math.abs(cx - ocx) < 1.0) {
              nextX = ocx - act.origW / 2;
              gx = ocx;
            }
            if (gy === null && Math.abs(cy - ocy) < 1.0) {
              nextY = ocy - act.origH / 2;
              gy = ocy;
            }
          }
        }
        setSnapGuides({ x: gx, y: gy });
        updateElement(act.elId, { x: Number(nextX.toFixed(2)), y: Number(nextY.toFixed(2)) });
      } else if (act.mode === 'resize' && act.handle) {
        const dxPct = ((e.clientX - act.startX) / rect.width) * 100;
        const dyPct = ((e.clientY - act.startY) / rect.height) * 100;
        let x = act.origX;
        let y = act.origY;
        let w = act.origW;
        let h = act.origH;
        const minW = 1.5;
        const minH = 0.8;
        if (act.handle.includes('e')) {
          w = Math.max(minW, act.origW + dxPct);
        }
        if (act.handle.includes('s')) {
          h = Math.max(minH, act.origH + dyPct);
        }
        if (act.handle.includes('w')) {
          const proposed = act.origW - dxPct;
          if (proposed >= minW) {
            x = act.origX + dxPct;
            w = proposed;
          }
        }
        if (act.handle.includes('n')) {
          const proposed = act.origH - dyPct;
          if (proposed >= minH) {
            y = act.origY + dyPct;
            h = proposed;
          }
        }
        updateElement(act.elId, {
          x: Number(x.toFixed(2)),
          y: Number(y.toFixed(2)),
          w: Number(w.toFixed(2)),
          h: Number(h.toFixed(2)),
        });
      } else if (act.mode === 'rotate') {
        const curAngle = (Math.atan2(e.clientY - act.centerY, e.clientX - act.centerX) * 180) / Math.PI;
        let rot = act.origRot + (curAngle - act.startAngle);
        if (e.shiftKey) rot = Math.round(rot / 15) * 15;
        else if (Math.abs(((rot % 90) + 90) % 90) < 3) rot = Math.round(rot / 90) * 90;
        rot = ((Math.round(rot) % 360) + 360) % 360;
        setLiveAngle(rot);
        updateElement(act.elId, { rotation: rot === 0 ? undefined : rot });
      }
    };
    const onUp = () => {
      actionRef.current = null;
      setSnapGuides({ x: null, y: null });
      setLiveAngle(null);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  });

  // Canva-style keyboard shortcuts
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (presenting) return;
      const target = e.target as HTMLElement | null;
      const inInput =
        target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT' || target.isContentEditable);

      if (e.key === 'Escape') {
        if (editingElementId) {
          setEditingElementId(null);
          return;
        }
        if (selectedElementId && !inInput) {
          setSelectedElementId(null);
          return;
        }
      }

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z' && !inInput) {
        if (designUndoStack.length > 0) {
          e.preventDefault();
          handleUndoDesign();
        }
        return;
      }

      if (!selectedElementId || inInput) return;
      const el = (activeSlide?.elements || []).find((item) => item.id === selectedElementId);
      if (!el) return;

      if ((e.key === 'Delete' || e.key === 'Backspace') && !el.locked) {
        e.preventDefault();
        pushUndoSnapshot();
        deleteElement(selectedElementId);
      } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'd') {
        e.preventDefault();
        duplicateElement(selectedElementId);
      } else if (!el.locked && ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) {
        e.preventDefault();
        const step = e.shiftKey ? 2 : 0.5;
        if (e.key === 'ArrowLeft') updateElement(el.id, { x: Number((el.x - step).toFixed(2)) });
        if (e.key === 'ArrowRight') updateElement(el.id, { x: Number((el.x + step).toFixed(2)) });
        if (e.key === 'ArrowUp') updateElement(el.id, { y: Number((el.y - step).toFixed(2)) });
        if (e.key === 'ArrowDown') updateElement(el.id, { y: Number((el.y + step).toFixed(2)) });
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  });

  const pushUndoSnapshot = () => {
    setDesignUndoStack((prev) => [...prev.slice(-8), structuredClone(content)]);
  };

  const handleUndoDesign = () => {
    if (!designUndoStack.length) return;
    const prev = designUndoStack[designUndoStack.length - 1];
    setDesignUndoStack((s) => s.slice(0, -1));
    onChange(prev);
  };

  const flashImportNotice = (type: 'ok' | 'err', text: string) => {
    setImportNotice({ type, text });
    window.setTimeout(() => {
      setImportNotice((curr) => (curr?.text === text ? null : curr));
    }, 5500);
  };

  const handleClearSlides = () => {
    pushUndoSnapshot();
    onChange({
      ...content,
      slides: [
        {
          id: `s-${Date.now()}`,
          layout: 'blank',
          title: '',
          subtitle: '',
          customBgColor: '#FFFFFF',
          elements: [],
          notes: '',
        },
      ],
    });
    setSelectedIdx(0);
    setSelectedElementId(null);
    setEditingElementId(null);
    flashImportNotice('ok', 'Cleared presentation to a completely blank slide.');
  };

  const handleImportDeckFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    const ext = file.name.split('.').pop()?.toLowerCase() || '';
    setImportingDeck(true);
    try {
      let nextDeck: PptxContent | null = null;

      if (ext === 'pptx') {
        const buffer = await file.arrayBuffer();
        const parsed = await importPptxFile(buffer);
        nextDeck = parsed;
      } else if (ext === 'json') {
        const raw = await file.text();
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.slides) && parsed.slides.length > 0) {
          const normalizedSlides: SlideItem[] = parsed.slides.map((s: Partial<SlideItem>, i: number) => ({
            ...s,
            id: s.id || `imported-json-${Date.now()}-${i}`,
            layout: s.layout || (i === 0 ? 'title' : 'bullets'),
            title: typeof s.title === 'string' ? s.title : '',
            subtitle: typeof s.subtitle === 'string' ? s.subtitle : undefined,
            bullets: Array.isArray(s.bullets) ? s.bullets.map(String) : undefined,
            rightBullets: Array.isArray(s.rightBullets) ? s.rightBullets.map(String) : undefined,
            notes: typeof s.notes === 'string' ? s.notes : '',
            kicker: typeof s.kicker === 'string' ? s.kicker : undefined,
            kpis: Array.isArray(s.kpis) ? s.kpis : undefined,
          }));
          nextDeck = {
            ...content,
            ...parsed,
            theme: typeof parsed.theme === 'string' ? parsed.theme : content.theme,
            direction: parsed.direction === 'rtl' ? 'rtl' : 'ltr',
            slides: normalizedSlides,
          };
        } else if (Array.isArray(parsed) && parsed.length > 0) {
          const normalizedSlides: SlideItem[] = parsed.map((s: Partial<SlideItem>, i: number) => ({
            id: s.id || `imported-json-${Date.now()}-${i}`,
            layout: s.layout || (i === 0 ? 'title' : 'bullets'),
            title: typeof s.title === 'string' ? s.title : '',
            subtitle: typeof s.subtitle === 'string' ? s.subtitle : undefined,
            bullets: Array.isArray(s.bullets) ? s.bullets.map(String) : undefined,
            notes: typeof s.notes === 'string' ? s.notes : '',
          }));
          nextDeck = {
            ...content,
            slides: normalizedSlides,
          };
        } else {
          throw new Error('JSON file does not contain a valid slides array.');
        }
      } else if (ext === 'md' || ext === 'markdown' || ext === 'txt') {
        const text = (await file.text()).replace(/\r\n/g, '\n').trim();
        if (!text) {
          throw new Error('Selected file is empty.');
        }
        const sections =
          ext === 'md' || ext === 'markdown'
            ? text.split(/(?=^#{1,3}\s+)/m).map((sec) => sec.trim()).filter(Boolean)
            : text.split(/\n{2,}/).map((sec) => sec.trim()).filter(Boolean);

        const slides: SlideItem[] = sections.map((sec, i) => {
          const lines = sec
            .split('\n')
            .map((l) => l.trim())
            .filter(Boolean);
          const heading = (lines[0] || `Slide ${i + 1}`).replace(/^#+\s+/, '').trim();
          const bodyLines = lines
            .slice(1)
            .map((l) => l.replace(/^[-*•]\s+/, '').trim())
            .filter(Boolean);
          if (i === 0) {
            return {
              id: `imported-txt-${Date.now()}-${i}`,
              layout: 'title' as SlideLayoutType,
              title: heading,
              subtitle: bodyLines.join(' · '),
              notes: '',
            };
          }
          return {
            id: `imported-txt-${Date.now()}-${i}`,
            layout: (bodyLines.length > 0 ? 'bullets' : 'title') as SlideLayoutType,
            title: heading,
            bullets: bodyLines.length > 0 ? bodyLines : undefined,
            notes: '',
          };
        });
        const hasArabic = /[\u0600-\u06FF]/.test(text);
        nextDeck = {
          ...content,
          direction: hasArabic ? 'rtl' : 'ltr',
          slides: slides.length ? slides : [{ id: 's1', layout: 'title', title: '', subtitle: '', notes: '' }],
        };
      } else {
        throw new Error(`Unsupported file format ".${ext}". Please import .pptx, .json, .md, or .txt.`);
      }

      if (nextDeck) {
        pushUndoSnapshot();
        onChange(nextDeck);
        setSelectedIdx(0);
        setSelectedElementId(null);
        const totalElements = nextDeck.slides.reduce((acc, s) => acc + (s.elements?.length || 0), 0);
        const elemSuffix = totalElements > 0 ? `, ${totalElements} editable elements` : '';
        flashImportNotice(
          'ok',
          `Imported "${file.name}" (${nextDeck.slides.length} slide${nextDeck.slides.length === 1 ? '' : 's'}${elemSuffix}). Click any element to move, resize, rotate, or double-click text to edit.`
        );
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Could not import presentation file.';
      flashImportNotice('err', `Import failed: ${msg}`);
    } finally {
      setImportingDeck(false);
    }
  };

  const updateSlide = (idx: number, patch: Partial<SlideItem>) => {
    onChange({
      ...content,
      slides: content.slides.map((s, i) => (i === idx ? { ...s, ...patch } : s)),
    });
  };

  const applyPreset = (presetId: string) => {
    pushUndoSnapshot();
    const preset = getPresetById(presetId);
    onChange({
      ...content,
      theme: preset.id,
      presetId: preset.id,
      designTokens: preset.tokens,
    });
  };

  const addSlide = (layout: SlideLayoutType = 'blank') => {
    if (layout === 'blank') {
      const blankSlide: SlideItem = {
        id: `slide-${Date.now()}`,
        layout: 'blank',
        title: '',
        subtitle: '',
        customBgColor: '#FFFFFF',
        elements: [],
        notes: '',
      };
      const nextSlides = [...content.slides];
      nextSlides.splice(safeIdx + 1, 0, blankSlide);
      onChange({ ...content, slides: nextSlides });
      setSelectedIdx(safeIdx + 1);
      setSelectedElementId(null);
      setEditingElementId(null);
      return;
    }
    const newSlide: SlideItem = {
      id: `slide-${Date.now()}`,
      layout,
      kicker: layout === 'section' ? 'Section Divider' : undefined,
      title:
        layout === 'kpi'
          ? 'Key Performance Indicators'
          : layout === 'big-type'
          ? 'Decisive Impact at Enterprise Scale'
          : layout === 'closing'
          ? 'Thank You & Next Steps'
          : 'New Slide Title',
      subtitle:
        layout === 'title' || layout === 'section' || layout === 'big-type' || layout === 'closing'
          ? 'Contextual framing subtitle'
          : undefined,
      bullets: ['Key insight one', 'Quantitative driver two', 'Strategic recommendation three'],
      rightBullets:
        layout === 'two-col' || layout === 'editorial'
          ? ['Supporting evidence one', 'Operational outcome two']
          : undefined,
      kpis:
        layout === 'kpi'
          ? [
              { label: 'Adoption Rate', value: '88.4%', delta: '+14.2%' },
              { label: 'Time Saved', value: '42%', delta: '-11 hrs/wk' },
              { label: 'Forecast R²', value: '0.92', delta: 'Verified' },
            ]
          : undefined,
      quote: layout === 'quote' ? 'Design is how complex evidence becomes clear executive judgment.' : undefined,
      author: layout === 'quote' ? 'SmartOffice+ Editorial Studio' : undefined,
      tableData:
        layout === 'table'
          ? [
              ['Dimension', 'Baseline', 'Target', 'Variance'],
              ['Efficiency', '62%', '91%', '+29 pts'],
              ['Latency', '240ms', '95ms', '-60%'],
            ]
          : undefined,
      chartData:
        layout === 'chart'
          ? {
              title: 'Quarterly Comparison',
              seriesName: 'Index',
              chartType: 'column',
              labels: ['Q1', 'Q2', 'Q3', 'Q4'],
              values: [32, 48, 67, 89],
              secondaryValues: [28, 39, 52, 68],
            }
          : undefined,
      transition: 'fade',
      animation: 'fadeIn',
      notes: '',
    };
    const nextSlides = [...content.slides];
    nextSlides.splice(safeIdx + 1, 0, newSlide);
    onChange({ ...content, slides: nextSlides });
    setSelectedIdx(safeIdx + 1);
  };

  const addCustomElement = (el: Omit<SlideElement, 'id'>) => {
    const newEl: SlideElement = {
      zIndex: (activeSlide?.elements?.length || 0) + 1,
      opacity: 1,
      ...el,
      id: `el-${Date.now()}-${Math.floor(Math.random() * 999)}`,
    };
    updateSlide(safeIdx, { elements: [...(activeSlide.elements || []), newEl] });
    setSelectedElementId(newEl.id);
  };

  const updateElement = (elId: string, patch: Partial<SlideElement>) => {
    if (!activeSlide) return;
    updateSlide(safeIdx, {
      elements: (activeSlide.elements || []).map((el) => (el.id === elId ? { ...el, ...patch } : el)),
    });
  };

  const deleteElement = (elId: string) => {
    if (!activeSlide) return;
    updateSlide(safeIdx, {
      elements: (activeSlide.elements || []).filter((el) => el.id !== elId),
    });
    if (selectedElementId === elId) setSelectedElementId(null);
    if (editingElementId === elId) setEditingElementId(null);
  };

  const duplicateElement = (elId: string) => {
    if (!activeSlide) return;
    const orig = (activeSlide.elements || []).find((el) => el.id === elId);
    if (!orig) return;
    pushUndoSnapshot();
    const maxZ = Math.max(0, ...(activeSlide.elements || []).map((e) => e.zIndex || 1));
    const clone: SlideElement = {
      ...structuredClone(orig),
      id: `el-${Date.now()}-${Math.floor(Math.random() * 999)}`,
      x: Math.min(92, orig.x + 3),
      y: Math.min(92, orig.y + 3),
      zIndex: maxZ + 1,
      locked: false,
    };
    updateSlide(safeIdx, { elements: [...(activeSlide.elements || []), clone] });
    setSelectedElementId(clone.id);
  };

  const setElementLayer = (elId: string, action: 'front' | 'back' | 'forward' | 'backward') => {
    if (!activeSlide) return;
    const els = activeSlide.elements || [];
    const target = els.find((e) => e.id === elId);
    if (!target) return;
    const zs = els.map((e) => e.zIndex || 1);
    const maxZ = Math.max(...zs, 1);
    const minZ = Math.min(...zs, 1);
    const curZ = target.zIndex || 1;
    let nextZ = curZ;
    if (action === 'front') nextZ = maxZ + 1;
    else if (action === 'back') nextZ = Math.max(0, minZ - 1);
    else if (action === 'forward') nextZ = curZ + 1;
    else if (action === 'backward') nextZ = Math.max(0, curZ - 1);
    updateElement(elId, { zIndex: nextZ });
  };

  const handleInsertImageFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      addCustomElement({
        kind: 'image',
        x: 25,
        y: 22,
        w: 42,
        h: 46,
        imageDataUrl: String(reader.result || ''),
        imageFit: 'contain',
        maskShape: 'none',
      });
    };
    reader.readAsDataURL(file);
  };

  const handleReplaceElementImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !selectedElementId) return;
    const reader = new FileReader();
    reader.onload = () => {
      pushUndoSnapshot();
      updateElement(selectedElementId, { imageDataUrl: String(reader.result || '') });
    };
    reader.readAsDataURL(file);
  };

  const handleUploadBgImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      pushUndoSnapshot();
      updateSlide(safeIdx, { customBgImage: String(reader.result || '') });
    };
    reader.readAsDataURL(file);
  };

  const insertDiagram = (kind: SlideDiagramKind) => {
    const nodeSets: Record<SlideDiagramKind, SlideElement['diagramNodes']> = {
      flowchart: [
        { id: 'f1', label: 'Ingest Data', sub: 'Word / Sheet / PDF', color: '#1677FF' },
        { id: 'f2', label: 'Validate Model', sub: 'OLS & Quality Check', parentId: 'f1', color: '#773BFF' },
        { id: 'f3', label: 'Publish Deck', sub: 'PPTX & PDF Export', parentId: 'f2', color: '#10B981' },
      ],
      orgchart: [
        { id: 'o1', label: 'Executive Director', sub: 'Strategy & Governance', color: '#07152F' },
        { id: 'o2', label: 'AI & Data Lab', sub: 'Econometrics', parentId: 'o1', color: '#1677FF' },
        { id: 'o3', label: 'Design Systems', sub: 'Brand & Visuals', parentId: 'o1', color: '#773BFF' },
      ],
      mindmap: [
        { id: 'm1', label: 'Core Thesis', sub: 'SmartOffice+', color: '#1677FF' },
        { id: 'm2', label: 'Automation', sub: '40% faster cycles', parentId: 'm1', color: '#773BFF' },
        { id: 'm3', label: 'Multilingual', sub: 'AR / FR / EN', parentId: 'm1', color: '#0284C7' },
        { id: 'm4', label: 'Evidence', sub: 'Zero hallucination', parentId: 'm1', color: '#10B981' },
      ],
      timeline: [
        { id: 't1', label: 'Q1 Foundation', sub: 'Brand & Architecture', color: '#1677FF' },
        { id: 't2', label: 'Q2 Expansion', sub: 'GIS & Econometrics', parentId: 't1', color: '#773BFF' },
        { id: 't3', label: 'Q3 Rollout', sub: 'Global Release', parentId: 't2', color: '#10B981' },
      ],
      process: [
        { id: 'p1', label: '1. Discover', sub: 'Audit context', color: '#1E293B' },
        { id: 'p2', label: '2. Design', sub: 'Apply tokens', parentId: 'p1', color: '#1677FF' },
        { id: 'p3', label: '3. Verify', sub: 'Quality checks', parentId: 'p2', color: '#773BFF' },
        { id: 'p4', label: '4. Deliver', sub: 'Present live', parentId: 'p3', color: '#059669' },
      ],
      gis: [
        { id: 'g1', label: 'North Hub', sub: 'Score 84.2', color: '#1677FF' },
        { id: 'g2', label: 'East Corridor', sub: 'Score 76.8', parentId: 'g1', color: '#16C8F4' },
        { id: 'g3', label: 'South Zone', sub: 'Score 69.5', parentId: 'g1', color: '#F5B942' },
      ],
    };
    addCustomElement({
      kind: 'diagram',
      diagramKind: kind,
      x: 50,
      y: 25,
      w: 44,
      h: 58,
      diagramNodes: nodeSets[kind],
    });
  };

  const handleSlideImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        addCustomElement({
          kind: 'image',
          x: 58,
          y: 24,
          w: 36,
          h: 50,
          maskShape: 'rounded',
          imageFilter: 'none',
          imageDataUrl: reader.result,
        });
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const handleSvgUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        const cleanSvg = reader.result.replace(/<script[\s\S]*?<\/script>/gi, '');
        addCustomElement({
          kind: 'svg',
          x: 56,
          y: 24,
          w: 36,
          h: 52,
          svgCode: cleanSvg,
        });
      }
    };
    reader.readAsText(file);
    e.target.value = '';
  };

  const exportSelectedSvg = () => {
    const el = selectedElement;
    if (!el?.svgCode) return;
    const blob = new Blob([el.svgCode], { type: 'image/svg+xml' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `slide_${safeIdx + 1}_vector.svg`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const importExcelIntoSlide = async (sheetDocId: string, overrideChartType?: SlideChartType) => {
    const res = await fetch(`/api/documents/${encodeURIComponent(sheetDocId)}`);
    if (!res.ok) return;
    const data = await res.json();
    const xlsx = data.document?.content as XlsxContent | undefined;
    const sheet = xlsx?.sheets?.[0];
    if (!sheet) return;
    const labels: string[] = [];
    const values: number[] = [];
    const secValues: number[] = [];
    for (let r = 2; r <= 8; r++) {
      const lbl = String(evaluateCell(`${colIndexToLetter(0)}${r}`, sheet.cells) || '');
      const val = Number(evaluateCell(`${colIndexToLetter(1)}${r}`, sheet.cells));
      const val2 = Number(evaluateCell(`${colIndexToLetter(2)}${r}`, sheet.cells));
      if (lbl && !/total/i.test(lbl) && Number.isFinite(val)) {
        labels.push(lbl);
        values.push(val);
        if (Number.isFinite(val2)) secValues.push(val2);
      }
    }
    if (labels.length) {
      updateSlide(safeIdx, {
        layout: 'chart',
        title: data.document.title,
        attribution: `Linked from Smart Sheets: ${data.document.title} (${sheet.name})`,
        chartData: {
          title: sheet.name,
          seriesName: String(evaluateCell('B1', sheet.cells) || 'Value'),
          chartType: overrideChartType || activeSlide?.chartData?.chartType || 'column',
          labels,
          values,
          secondaryValues: secValues.length === labels.length ? secValues : undefined,
          sourceSheetDocId: sheetDocId,
          sourceSheetName: sheet.name,
        },
      });
    }
  };

  const exportActiveSlideImage = (fmt: 'png' | 'jpeg', scale = 2) => {
    if (!activeSlide) return;
    const canvas = document.createElement('canvas');
    canvas.width = 1280 * (scale === 2 ? 1.5 : 1);
    canvas.height = (content.aspectRatio === '4:3' ? 960 : 720) * (scale === 2 ? 1.5 : 1);
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.scale(scale === 2 ? 1.5 : 1, scale === 2 ? 1.5 : 1);
    ctx.fillStyle = tokens.bgHex;
    ctx.fillRect(0, 0, 1280, 720);
    ctx.fillStyle = tokens.accentHex;
    ctx.fillRect(72, 62, 64, 5);
    ctx.fillStyle = tokens.fgHex;
    ctx.font = 'bold 42px sans-serif';
    ctx.fillText(activeSlide.title, 72, 126, 1136);
    ctx.font = '22px sans-serif';
    ctx.fillStyle = tokens.subHex;
    const lines = [
      activeSlide.subtitle || '',
      ...(activeSlide.kpis || []).map((k) => `${k.label}: ${k.value} (${k.delta || ''})`),
      ...(activeSlide.bullets || []).map((b) => `• ${b}`),
    ].filter(Boolean);
    lines.forEach((l, i) => ctx.fillText(l, 72, 200 + i * 44, 1136));
    const url = canvas.toDataURL(fmt === 'jpeg' ? 'image/jpeg' : 'image/png', 0.94);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${title.replace(/\.pptx$/i, '')}_slide_${safeIdx + 1}.${fmt}`;
    a.click();
  };

  const duplicateSlide = (idx: number) => {
    const src = content.slides[idx];
    if (!src) return;
    const copy: SlideItem = { ...structuredClone(src), id: `slide-${Date.now()}` };
    const nextSlides = [...content.slides];
    nextSlides.splice(idx + 1, 0, copy);
    onChange({ ...content, slides: nextSlides });
    setSelectedIdx(idx + 1);
  };

  const moveSlide = (idx: number, delta: -1 | 1) => {
    const target = idx + delta;
    if (target < 0 || target >= content.slides.length) return;
    const nextSlides = [...content.slides];
    const [item] = nextSlides.splice(idx, 1);
    nextSlides.splice(target, 0, item);
    onChange({ ...content, slides: nextSlides });
    setSelectedIdx(target);
  };

  const deleteSlide = (idx: number) => {
    if (content.slides.length <= 1) return;
    const nextSlides = content.slides.filter((_, i) => i !== idx);
    onChange({ ...content, slides: nextSlides });
    setSelectedIdx(Math.max(0, idx - 1));
  };

  const handleAiDeckGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!aiPrompt.trim() && !sourceDocId) return;
    pushUndoSnapshot();
    setAiBusy(true);
    setAiError(null);
    try {
      const res = await fetch('/api/ai/pptx/generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: aiPrompt || 'Transform the selected document into a balanced executive presentation.',
          slideCount: aiSlideCount,
          language: aiLanguage,
          sourceDocId: sourceDocId || undefined,
          model: aiModel,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to generate slides');
      const preset = getPresetById(data.recommendedPresetId);
      onChange({
        ...content,
        theme: preset.id,
        presetId: preset.id,
        designTokens: preset.tokens,
        direction: data.direction === 'rtl' ? 'rtl' : 'ltr',
        slides: data.slides,
      });
      setSelectedIdx(0);
      setShowAiGen(false);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Slide generation failed');
    } finally {
      setAiBusy(false);
    }
  };

  const handleProposeConcepts = async () => {
    setAiBusy(true);
    setAiError(null);
    try {
      const summary = content.slides.map((s) => `${s.title}: ${(s.bullets || []).join(', ')}`).join('\n');
      const res = await fetch('/api/ai/pptx/concepts', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ deckTitle: title, deckSummary: summary, model: aiModel }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to propose concepts');
      setConcepts(data.concepts || []);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Concept proposal failed');
    } finally {
      setAiBusy(false);
    }
  };

  const handleRedesignDeck = async (targetStyle: string, presetId: string) => {
    setAiBusy(true);
    setAiError(null);
    try {
      const res = await fetch('/api/ai/pptx/redesign', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          deck: content,
          targetStyle,
          presetId,
          preserveContent: true,
          model: aiModel,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Redesign failed');
      const preset = getPresetById(data.presetId || presetId);
      const after: PptxContent = {
        ...content,
        theme: preset.id,
        presetId: preset.id,
        designTokens: preset.tokens,
        slides: data.slides,
      };
      setRedesignCompare({ before: structuredClone(content), after, summary: data.summary });
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Redesign failed');
    } finally {
      setAiBusy(false);
    }
  };

  const handleSingleSlideAi = async (
    action: 'regenerate' | 'paragraph_to_diagram' | 'generate_svg_illustration' | 'balance_layout'
  ) => {
    if (!activeSlide) return;
    pushUndoSnapshot();
    setAiBusy(true);
    setAiError(null);
    try {
      const res = await fetch('/api/ai/pptx/regenerate-slide', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          slide: activeSlide,
          instruction: aiPrompt || `Improve slide composition (${action})`,
          action,
          model: aiModel,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Single slide update failed');
      updateSlide(safeIdx, data.slide);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Single slide action failed');
    } finally {
      setAiBusy(false);
    }
  };

  const handleApplyQualityFix = (issue: SlideQualityIssue) => {
    if (issue.fixKind === 'unify_transitions') {
      onChange({
        ...content,
        slides: content.slides.map((s) => ({ ...s, transition: 'fade' })),
      });
      return;
    }
    if (issue.slideIndex < 0) return;
    const s = content.slides[issue.slideIndex];
    if (!s) return;

    if (issue.fixKind === 'auto_split' && s.bullets && s.bullets.length > 3) {
      const mid = Math.ceil(s.bullets.length / 2);
      updateSlide(issue.slideIndex, {
        layout: 'two-col',
        bullets: s.bullets.slice(0, mid),
        rightBullets: s.bullets.slice(mid),
      });
    } else if (issue.fixKind === 'add_notes') {
      updateSlide(issue.slideIndex, {
        notes: `Key talking point for "${s.title}": walk through headline evidence clearly and pause for questions.`,
      });
    } else if (issue.fixKind === 'apply_alt_attribution') {
      updateSlide(issue.slideIndex, {
        attribution: 'Source: SmartOffice+ Workspace Verified Dataset (2026)',
        notes: s.notes || 'Source attributed to verified workspace analytics.',
      });
    }
  };

  const saveBrandKitToDb = async (e: React.FormEvent) => {
    e.preventDefault();
    const res = await fetch('/api/slides/brand-kits', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        name: newKitName,
        organization: newKitOrg,
        primaryHex: newKitPrimary,
        secondaryHex: '#773BFF',
        accentHex: newKitAccent,
        bgHex: newKitBg,
        fgHex: newKitFg,
        headingFont: '"Plus Jakarta Sans", sans-serif',
        bodyFont: '"Plus Jakarta Sans", sans-serif',
        logoDataUrl: newKitLogo,
        logoPosition: 'top-right',
        footerText: `${newKitOrg} · ${newKitName}`,
      }),
    });
    if (res.ok) {
      const data = await res.json();
      await loadBrandAssets();
      pushUndoSnapshot();
      onChange({ ...content, brandKit: data.kit, masterFooter: data.kit.footerText });
      setBrandKitModalOpen(false);
    }
  };

  const saveCurrentDeckAsTemplate = async (scope: 'my_design' | 'organization', name: string) => {
    await fetch('/api/slides/templates', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        name,
        category: scope === 'organization' ? 'Organization Master' : 'My Designs',
        industry: 'Enterprise',
        style: 'Executive',
        scope,
        presetId: content.presetId || content.theme,
        deck: content,
      }),
    });
    await loadBrandAssets();
  };

  const renderPatternOverlay = (pattern: string, accentHex: string) => {
    if (pattern === 'grid') {
      return (
        <div
          className="pointer-events-none absolute inset-0 opacity-[0.07]"
          style={{
            backgroundImage: `linear-gradient(to right, ${accentHex} 1px, transparent 1px), linear-gradient(to bottom, ${accentHex} 1px, transparent 1px)`,
            backgroundSize: '32px 32px',
          }}
        />
      );
    }
    if (pattern === 'dots') {
      return (
        <div
          className="pointer-events-none absolute inset-0 opacity-[0.1]"
          style={{
            backgroundImage: `radial-gradient(${accentHex} 1.2px, transparent 1.2px)`,
            backgroundSize: '20px 20px',
          }}
        />
      );
    }
    if (pattern === 'orbital') {
      return (
        <svg className="pointer-events-none absolute right-0 top-0 w-72 h-72 opacity-15" viewBox="0 0 240 240" fill="none">
          <circle cx="200" cy="40" r="110" stroke={accentHex} strokeWidth="1.5" strokeDasharray="6 4" />
          <circle cx="200" cy="40" r="155" stroke={accentHex} strokeWidth="1" />
        </svg>
      );
    }
    return null;
  };

  const renderSlideContent = (slide: SlideItem, editable: boolean) => {
    const tk = resolveSlideTokens(content, slide);
    const dir = content.direction;
    const animClass =
      slide.animation === 'riseUp'
        ? 'animate-[fadeScaleIn_0.45s_ease-out]'
        : slide.animation === 'zoomIn'
        ? 'animate-[fadeScaleIn_0.35s_ease-out]'
        : slide.animation === 'pulse'
        ? 'animate-pulse'
        : '';

    const isBlankCanvas = slide.layout === 'blank';
    const isCenteredHero =
      slide.layout === 'title' || slide.layout === 'section' || slide.layout === 'closing' || slide.layout === 'full-bleed';

    const titleFontSize = slide.autoFitTypography && slide.title.length > 52 ? 'text-xl md:text-2xl' : 'text-2xl md:text-3xl';

    const canvasStyle: React.CSSProperties = {
      backgroundColor: slide.customBgColor || (isBlankCanvas ? '#FFFFFF' : tk.bgHex),
      backgroundImage: slide.customBgImage
        ? `url(${slide.customBgImage})`
        : slide.customBgGradient || (!isBlankCanvas ? tk.gradientCss : undefined),
      backgroundSize: slide.customBgImage ? '100% 100%' : undefined,
      backgroundPosition: slide.customBgImage ? 'center' : undefined,
      backgroundRepeat: slide.customBgImage ? 'no-repeat' : undefined,
      color: isBlankCanvas ? '#0F172A' : tk.fgHex,
      fontFamily: tk.bodyFont,
    };

    return (
      <div
        key={`${slide.id}-${animPreviewNonce}`}
        ref={editable ? canvasRef : undefined}
        dir={isBlankCanvas ? 'ltr' : dir}
        style={canvasStyle}
        onClick={() => {
          if (!editable) return;
          setSelectedElementId(null);
          setEditingElementId(null);
        }}
        onDragOver={(e) => {
          if (!editable) return;
          e.preventDefault();
        }}
        onDrop={(e) => {
          if (!editable || !canvasRef.current) return;
          const file = e.dataTransfer.files?.[0];
          if (!file || !file.type.startsWith('image/')) return;
          e.preventDefault();
          const rect = canvasRef.current.getBoundingClientRect();
          const dropX = Math.max(0, Math.min(80, ((e.clientX - rect.left) / rect.width) * 100 - 15));
          const dropY = Math.max(0, Math.min(80, ((e.clientY - rect.top) / rect.height) * 100 - 15));
          const reader = new FileReader();
          reader.onload = () => {
            addCustomElement({
              kind: 'image',
              x: Number(dropX.toFixed(1)),
              y: Number(dropY.toFixed(1)),
              w: 36,
              h: 38,
              imageDataUrl: String(reader.result || ''),
              imageFit: 'contain',
              maskShape: 'none',
            });
          };
          reader.readAsDataURL(file);
        }}
        className={`relative w-full h-full flex flex-col overflow-hidden select-none ${animClass}`}
      >
        {!isBlankCanvas && renderPatternOverlay(tk.bgPattern, tk.accentHex)}

        {/* Editor Alignment & Margin Guides */}
        {editable && showGrid && (
          <div
            className="pointer-events-none absolute inset-0 opacity-20 z-30"
            style={{
              backgroundImage:
                'linear-gradient(to right, #94a3b8 1px, transparent 1px), linear-gradient(to bottom, #94a3b8 1px, transparent 1px)',
              backgroundSize: '24px 24px',
            }}
          />
        )}
        {editable && showMarginGuides && !isBlankCanvas && (
          <div className="pointer-events-none absolute inset-5 border border-dashed border-sky-400/20 rounded-xs" />
        )}

        {/* Canva-style dynamic snap alignment guides */}
        {editable && snapGuides.x !== null && (
          <div
            className="pointer-events-none absolute top-0 bottom-0 w-px bg-fuchsia-500 z-[999]"
            style={{ left: `${snapGuides.x}%` }}
          />
        )}
        {editable && snapGuides.y !== null && (
          <div
            className="pointer-events-none absolute left-0 right-0 h-px bg-fuchsia-500 z-[999]"
            style={{ top: `${snapGuides.y}%` }}
          />
        )}

        {/* Brand Kit Logo */}
        {content.brandKit?.logoDataUrl && (
          <img
            src={content.brandKit.logoDataUrl}
            alt="Brand Logo"
            className={`absolute h-7 w-auto object-contain z-20 ${
              content.brandKit.logoPosition === 'top-left'
                ? 'top-4 left-6'
                : content.brandKit.logoPosition === 'bottom-right'
                ? 'bottom-8 right-6'
                : 'top-4 right-6'
            }`}
          />
        )}

        {isCenteredHero && (
          <div className="relative z-10 flex flex-col items-center justify-center h-full text-center px-12 gap-4">
            {(slide.kicker || editable) &&
              (editable ? (
                <input
                  type="text"
                  value={slide.kicker || ''}
                  onChange={(e) => updateSlide(safeIdx, { kicker: e.target.value })}
                  placeholder="Optional section kicker..."
                  style={{ color: tk.accentHex }}
                  className="w-full text-center text-xs font-semibold tracking-wide bg-transparent outline-none"
                />
              ) : (
                slide.kicker && (
                  <div className="text-xs font-semibold tracking-wide" style={{ color: tk.accentHex }}>
                    {slide.kicker}
                  </div>
                )
              ))}

            {editable ? (
              <>
                <input
                  type="text"
                  value={slide.title}
                  onChange={(e) => updateSlide(safeIdx, { title: e.target.value })}
                  placeholder="Click to add title..."
                  style={{ fontFamily: tk.headingFont, color: tk.fgHex }}
                  className="w-full text-center text-3xl md:text-4xl font-bold bg-transparent outline-none border-b border-transparent focus:border-blue-400/50 placeholder:opacity-35"
                />
                <textarea
                  rows={2}
                  value={slide.subtitle || ''}
                  onChange={(e) => updateSlide(safeIdx, { subtitle: e.target.value })}
                  placeholder="Add subtitle..."
                  style={{ color: tk.subHex }}
                  className="w-full max-w-2xl text-center text-base bg-transparent outline-none resize-none"
                />
              </>
            ) : (
              <>
                <h1 className="text-4xl md:text-5xl font-bold text-balance" style={{ fontFamily: tk.headingFont }}>
                  {slide.title}
                </h1>
                {slide.subtitle && (
                  <p className="text-lg max-w-2xl" style={{ color: tk.subHex }}>
                    {slide.subtitle}
                  </p>
                )}
              </>
            )}
            {slide.attribution && (
              <div className="text-xs font-medium mt-2" style={{ color: tk.accentSecondaryHex }}>
                {slide.attribution}
              </div>
            )}
          </div>
        )}

        {slide.layout === 'big-type' && (
          <div className="relative z-10 flex flex-col justify-center h-full px-14 gap-5">
            {editable ? (
              <>
                <textarea
                  rows={2}
                  value={slide.title}
                  onChange={(e) => updateSlide(safeIdx, { title: e.target.value })}
                  style={{ fontFamily: tk.headingFont, color: tk.accentHex }}
                  className="w-full text-4xl md:text-5xl font-extrabold leading-tight bg-transparent outline-none resize-none"
                />
                <input
                  type="text"
                  value={slide.subtitle || ''}
                  onChange={(e) => updateSlide(safeIdx, { subtitle: e.target.value })}
                  placeholder="Supporting insight..."
                  style={{ color: tk.fgHex }}
                  className="w-full text-lg bg-transparent outline-none"
                />
              </>
            ) : (
              <>
                <h2 className="text-5xl font-extrabold leading-tight text-balance" style={{ fontFamily: tk.headingFont, color: tk.accentHex }}>
                  {slide.title}
                </h2>
                {slide.subtitle && <p className="text-xl max-w-3xl">{slide.subtitle}</p>}
              </>
            )}
          </div>
        )}

        {slide.layout === 'quote' && (
          <div className="relative z-10 flex flex-col items-center justify-center h-full text-center px-14 gap-4">
            {editable ? (
              <>
                <textarea
                  rows={3}
                  value={slide.quote || slide.title}
                  onChange={(e) => updateSlide(safeIdx, { quote: e.target.value, title: e.target.value })}
                  style={{ fontFamily: tk.headingFont, color: tk.fgHex }}
                  className="w-full text-center text-2xl italic bg-transparent outline-none resize-none"
                />
                <input
                  type="text"
                  value={slide.author || ''}
                  onChange={(e) => updateSlide(safeIdx, { author: e.target.value })}
                  placeholder="Author / Source"
                  style={{ color: tk.accentHex }}
                  className="text-center text-sm font-medium bg-transparent outline-none"
                />
              </>
            ) : (
              <>
                <blockquote className="text-3xl italic max-w-3xl" style={{ fontFamily: tk.headingFont }}>
                  &ldquo;{slide.quote || slide.title}&rdquo;
                </blockquote>
                {slide.author && (
                  <p className="text-sm font-medium" style={{ color: tk.accentHex }}>
                    — {slide.author}
                  </p>
                )}
              </>
            )}
          </div>
        )}

        {!isBlankCanvas && !isCenteredHero && slide.layout !== 'big-type' && slide.layout !== 'quote' && (
          <div className="relative z-10 flex flex-col h-full p-8 md:p-10 gap-4">
            <div>
              {editable ? (
                <input
                  type="text"
                  value={slide.title}
                  onChange={(e) => updateSlide(safeIdx, { title: e.target.value })}
                  style={{ fontFamily: tk.headingFont, color: tk.fgHex }}
                  className={`w-full ${titleFontSize} font-bold bg-transparent outline-none border-b border-transparent focus:border-blue-400/50`}
                />
              ) : (
                <h2 className="text-3xl font-bold" style={{ fontFamily: tk.headingFont }}>
                  {slide.title}
                </h2>
              )}
              {(slide.subtitle || editable) &&
                (editable ? (
                  <input
                    type="text"
                    value={slide.subtitle || ''}
                    onChange={(e) => updateSlide(safeIdx, { subtitle: e.target.value })}
                    placeholder="Optional slide subtitle..."
                    style={{ color: tk.subHex }}
                    className="w-full mt-1 text-sm bg-transparent outline-none"
                  />
                ) : (
                  slide.subtitle && (
                    <p className="mt-1 text-base" style={{ color: tk.subHex }}>
                      {slide.subtitle}
                    </p>
                  )
                ))}
            </div>

            {slide.layout === 'kpi' && (
              <div className="grid grid-cols-2 md:grid-cols-4 gap-4 flex-1 items-center">
                {(slide.kpis?.length
                  ? slide.kpis
                  : [
                      { label: 'Core Metric', value: '94.2%', delta: '+12.4%' },
                      { label: 'Efficiency Lift', value: '3.4x', delta: '+41%' },
                      { label: 'Adoption Index', value: '82.1', delta: '+16 pts' },
                    ]
                ).map((kpi, kIdx) => (
                  <div
                    key={kIdx}
                    style={{
                      backgroundColor: tk.surfaceHex,
                      borderColor: tk.borderHex,
                      borderRadius: `${tk.cardRadius}px`,
                    }}
                    className="border p-4 flex flex-col justify-between h-36"
                  >
                    {editable ? (
                      <>
                        <input
                          type="text"
                          value={kpi.label}
                          onChange={(e) => {
                            const list = [...(slide.kpis || [])];
                            list[kIdx] = { ...kpi, label: e.target.value };
                            updateSlide(safeIdx, { kpis: list });
                          }}
                          style={{ color: tk.subHex }}
                          className="text-xs font-medium bg-transparent outline-none"
                        />
                        <input
                          type="text"
                          value={kpi.value}
                          onChange={(e) => {
                            const list = [...(slide.kpis || [])];
                            list[kIdx] = { ...kpi, value: e.target.value };
                            updateSlide(safeIdx, { kpis: list });
                          }}
                          style={{ color: tk.accentHex }}
                          className="text-2xl font-bold font-mono-tabular bg-transparent outline-none"
                        />
                        <input
                          type="text"
                          value={kpi.delta || ''}
                          onChange={(e) => {
                            const list = [...(slide.kpis || [])];
                            list[kIdx] = { ...kpi, delta: e.target.value };
                            updateSlide(safeIdx, { kpis: list });
                          }}
                          style={{ color: tk.accentSecondaryHex }}
                          className="text-xs font-medium bg-transparent outline-none"
                        />
                      </>
                    ) : (
                      <>
                        <div className="text-xs font-medium" style={{ color: tk.subHex }}>{kpi.label}</div>
                        <div className="text-3xl font-bold font-mono-tabular" style={{ color: tk.accentHex }}>{kpi.value}</div>
                        {kpi.delta && <div className="text-xs font-medium" style={{ color: tk.accentSecondaryHex }}>{kpi.delta}</div>}
                      </>
                    )}
                  </div>
                ))}
              </div>
            )}

            {(slide.layout === 'two-col' || slide.layout === 'editorial') && (
              <div className="grid grid-cols-2 gap-6 flex-1 min-h-0">
                <div
                  style={{ backgroundColor: tk.surfaceHex, borderColor: tk.borderHex, borderRadius: `${tk.cardRadius}px` }}
                  className="p-5 border"
                >
                  {editable ? (
                    <textarea
                      value={(slide.bullets || []).join('\n')}
                      onChange={(e) => updateSlide(safeIdx, { bullets: e.target.value.split('\n') })}
                      className="w-full h-full bg-transparent outline-none resize-none text-sm leading-7"
                    />
                  ) : (
                    <ul className="space-y-2.5 text-base list-disc ps-5">
                      {(slide.bullets || []).map((b, i) => <li key={i}>{b}</li>)}
                    </ul>
                  )}
                </div>
                <div
                  style={{ backgroundColor: tk.surfaceHex, borderColor: tk.borderHex, borderRadius: `${tk.cardRadius}px` }}
                  className="p-5 border"
                >
                  {editable ? (
                    <textarea
                      value={(slide.rightBullets || []).join('\n')}
                      onChange={(e) => updateSlide(safeIdx, { rightBullets: e.target.value.split('\n') })}
                      className="w-full h-full bg-transparent outline-none resize-none text-sm leading-7"
                    />
                  ) : (
                    <ul className="space-y-2.5 text-base list-disc ps-5">
                      {(slide.rightBullets || []).map((b, i) => <li key={i}>{b}</li>)}
                    </ul>
                  )}
                </div>
              </div>
            )}

            {(slide.layout === 'timeline' || slide.layout === 'process' || slide.layout === 'grid' || slide.layout === 'infographic' || slide.layout === 'gallery') && (
              <div className="grid grid-cols-2 md:grid-cols-3 gap-4 flex-1 items-stretch min-h-0">
                {(slide.bullets?.length ? slide.bullets : ['01. Discovery', '02. Analysis', '03. Delivery']).slice(0, 6).map((b, i) => (
                  <div
                    key={i}
                    style={{ backgroundColor: tk.surfaceHex, borderColor: tk.borderHex, borderRadius: `${tk.cardRadius}px` }}
                    className="border p-4 flex flex-col justify-between"
                  >
                    <div className="text-lg font-bold font-mono-tabular" style={{ color: tk.accentHex }}>
                      0{i + 1}
                    </div>
                    {editable ? (
                      <textarea
                        rows={3}
                        value={b}
                        onChange={(e) => {
                          const next = [...(slide.bullets || [])];
                          next[i] = e.target.value;
                          updateSlide(safeIdx, { bullets: next });
                        }}
                        className="w-full bg-transparent text-xs leading-relaxed outline-none resize-none mt-2"
                      />
                    ) : (
                      <p className="text-sm leading-relaxed mt-2">{b}</p>
                    )}
                  </div>
                ))}
              </div>
            )}

            {(slide.layout === 'bullets' || slide.layout === 'split-image' || slide.layout === 'map') && (
              <div className={`flex-1 min-h-0 ${(slide.layout === 'split-image' || slide.layout === 'map') ? 'w-[46%]' : 'w-full'}`}>
                {editable ? (
                  <textarea
                    value={(slide.bullets || []).join('\n')}
                    onChange={(e) => updateSlide(safeIdx, { bullets: e.target.value.split('\n') })}
                    style={{ lineHeight: tk.lineHeight }}
                    className="w-full h-full bg-transparent outline-none resize-none text-base leading-8"
                  />
                ) : (
                  <ul className="space-y-3 text-lg list-disc ps-6">
                    {(slide.bullets || []).map((b, i) => <li key={i}>{b}</li>)}
                  </ul>
                )}
              </div>
            )}

            {slide.layout === 'table' && slide.tableData && (
              <div className="flex-1 overflow-auto">
                <table className="w-full border-collapse text-sm font-mono-tabular">
                  <tbody>
                    {slide.tableData.map((row, rIdx) => (
                      <tr
                        key={rIdx}
                        style={{
                          backgroundColor: rIdx === 0 ? tk.accentHex : tk.surfaceHex,
                          color: rIdx === 0 ? '#FFFFFF' : tk.fgHex,
                        }}
                      >
                        {row.map((cell, cIdx) => (
                          <td key={cIdx} style={{ borderColor: tk.borderHex }} className="border px-3 py-2">
                            {editable ? (
                              <input
                                type="text"
                                value={cell}
                                onChange={(e) => {
                                  const nextTable = slide.tableData!.map((r, ri) =>
                                    ri === rIdx ? r.map((c, ci) => (ci === cIdx ? e.target.value : c)) : r
                                  );
                                  updateSlide(safeIdx, { tableData: nextTable });
                                }}
                                className="w-full bg-transparent outline-none"
                              />
                            ) : (
                              cell
                            )}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {slide.layout === 'chart' && slide.chartData && (
              <div
                style={{ backgroundColor: tk.surfaceHex, borderColor: tk.borderHex, borderRadius: `${tk.cardRadius}px` }}
                className="flex-1 p-4 border flex flex-col justify-between min-h-0"
              >
                <div className="flex items-center justify-between text-xs font-semibold" style={{ color: tk.subHex }}>
                  <span>{slide.chartData.title}</span>
                  <span>{slide.chartData.chartType || 'column'}</span>
                </div>
                <div className="flex-1 min-h-0">
                  <SlideChartRenderer chart={slide.chartData} tokens={tk} />
                </div>
              </div>
            )}
          </div>
        )}

        {/* Canva-like Free-form Shapes, Textboxes, Lines, Tables, Charts, SVGs, Diagrams & Images */}
        {(slide.elements || [])
          .slice()
          .sort((a, b) => (a.zIndex || 1) - (b.zIndex || 1))
          .map((el) => {
            const isSel = editable && selectedElementId === el.id;
            const isEditing = editable && editingElementId === el.id;
            const filterCss =
              el.imageFilter === 'grayscale'
                ? 'grayscale(100%)'
                : el.imageFilter === 'contrast'
                ? 'contrast(130%)'
                : el.imageFilter === 'warm'
                ? 'sepia(38%) saturate(135%)'
                : el.imageFilter === 'cool'
                ? 'hue-rotate(190deg) saturate(110%)'
                : el.imageFilter === 'blur'
                ? 'blur(1.5px)'
                : undefined;

            const shapeClipPath =
              el.kind === 'shape'
                ? el.shapeType === 'diamond'
                  ? 'polygon(50% 0%, 100% 50%, 50% 100%, 0% 50%)'
                  : el.shapeType === 'hexagon'
                  ? 'polygon(25% 0%, 75% 0%, 100% 50%, 75% 100%, 25% 100%, 0% 50%)'
                  : el.shapeType === 'triangle'
                  ? 'polygon(50% 0%, 0% 100%, 100% 100%)'
                  : el.shapeType === 'arrow'
                  ? 'polygon(0% 25%, 65% 25%, 65% 0%, 100% 50%, 65% 100%, 65% 75%, 0% 75%)'
                  : undefined
                : undefined;

            const radiusCss =
              el.borderRadius !== undefined
                ? `${el.borderRadius}px`
                : el.maskShape === 'circle' || el.shapeType === 'circle'
                ? '9999px'
                : el.maskShape === 'rounded' || el.shapeType === 'roundRect'
                ? '12px'
                : '0px';

            const transforms: string[] = [];
            if (el.rotation) transforms.push(`rotate(${el.rotation}deg)`);
            if (el.flipH) transforms.push('scaleX(-1)');
            if (el.flipV) transforms.push('scaleY(-1)');

            const justifyCss =
              el.valign === 'top' ? 'flex-start' : el.valign === 'bottom' ? 'flex-end' : 'center';

            const textStyle: React.CSSProperties = {
              fontSize: el.fontSize ? `${el.fontSize}px` : undefined,
              fontFamily: el.fontFamily || undefined,
              fontWeight: el.fontWeight || undefined,
              fontStyle: el.textItalic ? 'italic' : 'normal',
              textDecoration: el.textUnderline ? 'underline' : 'none',
              textAlign: el.align || (el.kind === 'shape' ? 'center' : 'left'),
              color: el.textColor || (el.kind === 'shape' ? '#ffffff' : '#0F172A'),
              lineHeight: el.lineHeight || '1.25',
              letterSpacing: el.letterSpacing || undefined,
              whiteSpace: 'pre-wrap',
              wordBreak: 'break-word',
            };

            const startResize = (
              e: React.MouseEvent,
              handle: 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'
            ) => {
              e.stopPropagation();
              e.preventDefault();
              pushUndoSnapshot();
              actionRef.current = {
                mode: 'resize',
                elId: el.id,
                handle,
                startX: e.clientX,
                startY: e.clientY,
                origX: el.x,
                origY: el.y,
                origW: el.w,
                origH: el.h,
                centerX: 0,
                centerY: 0,
                startAngle: 0,
                origRot: el.rotation || 0,
              };
            };

            const startRotate = (e: React.MouseEvent) => {
              e.stopPropagation();
              e.preventDefault();
              if (!canvasRef.current) return;
              const rect = canvasRef.current.getBoundingClientRect();
              const cx = rect.left + ((el.x + el.w / 2) / 100) * rect.width;
              const cy = rect.top + ((el.y + el.h / 2) / 100) * rect.height;
              const startAngle = (Math.atan2(e.clientY - cy, e.clientX - cx) * 180) / Math.PI;
              pushUndoSnapshot();
              actionRef.current = {
                mode: 'rotate',
                elId: el.id,
                startX: e.clientX,
                startY: e.clientY,
                origX: el.x,
                origY: el.y,
                origW: el.w,
                origH: el.h,
                centerX: cx,
                centerY: cy,
                startAngle,
                origRot: el.rotation || 0,
              };
            };

            return (
              <div
                key={el.id}
                onMouseDown={(e) => {
                  if (!editable || isEditing) return;
                  e.stopPropagation();
                  setSelectedElementId(el.id);
                  if (el.locked) return;
                  actionRef.current = {
                    mode: 'move',
                    elId: el.id,
                    startX: e.clientX,
                    startY: e.clientY,
                    origX: el.x,
                    origY: el.y,
                    origW: el.w,
                    origH: el.h,
                    centerX: 0,
                    centerY: 0,
                    startAngle: 0,
                    origRot: el.rotation || 0,
                  };
                }}
                onClick={(e) => {
                  if (!editable) return;
                  e.stopPropagation();
                  setSelectedElementId(el.id);
                }}
                onDoubleClick={(e) => {
                  if (!editable || el.locked) return;
                  if (el.kind === 'textbox' || el.kind === 'shape') {
                    e.stopPropagation();
                    setSelectedElementId(el.id);
                    setEditingElementId(el.id);
                  }
                }}
                style={{
                  left: `${el.x}%`,
                  top: `${el.y}%`,
                  width: `${el.w}%`,
                  height: `${el.h}%`,
                  zIndex: (el.zIndex || 1) + 10,
                  opacity: el.opacity ?? 1,
                  transform: transforms.length ? transforms.join(' ') : undefined,
                  overflow: 'visible',
                }}
                className={`absolute ${editable && !el.locked && !isEditing ? 'cursor-move' : ''}`}
              >
                {/* Actual Visual Layer */}
                <div
                  dir={el.dir || (isBlankCanvas ? 'ltr' : dir)}
                  style={{
                    background:
                      el.kind === 'line'
                        ? undefined
                        : el.gradientBg ||
                          (el.kind === 'shape'
                            ? el.fillColor
                            : el.kind === 'textbox'
                            ? el.fillColor
                            : undefined),
                    border:
                      el.kind === 'line'
                        ? undefined
                        : el.borderWidth && el.borderColor
                        ? `${el.borderWidth}px ${el.borderStyle || 'solid'} ${el.borderColor}`
                        : undefined,
                    borderRadius: el.kind === 'line' ? undefined : radiusCss,
                    clipPath: shapeClipPath,
                    boxShadow: el.shadow ? '0 8px 24px rgba(0,0,0,0.22)' : undefined,
                    justifyContent: justifyCss,
                  }}
                  className={`w-full h-full flex flex-col overflow-hidden ${
                    el.kind === 'image' || el.kind === 'table' || el.kind === 'chart' || el.kind === 'line' ? '' : 'px-1.5 py-1'
                  }`}
                >
                  {el.kind === 'line' ? (
                    <div className="w-full h-full flex items-center justify-center">
                      <div
                        style={
                          el.h > el.w * 1.5
                            ? {
                                height: '100%',
                                borderLeft: `${Math.max(1, el.borderWidth || 2)}px ${el.borderStyle || 'solid'} ${el.borderColor || '#64748B'}`,
                              }
                            : {
                                width: '100%',
                                borderTop: `${Math.max(1, el.borderWidth || 2)}px ${el.borderStyle || 'solid'} ${el.borderColor || '#64748B'}`,
                              }
                        }
                      />
                    </div>
                  ) : el.kind === 'image' && el.imageDataUrl ? (
                    <img
                      src={el.imageDataUrl}
                      alt={el.text || 'Slide visual'}
                      draggable={false}
                      style={{
                        filter: filterCss,
                        objectFit: el.imageFit || 'fill',
                        objectPosition: el.cropPosition || 'center',
                      }}
                      className="w-full h-full pointer-events-none select-none"
                    />
                  ) : el.kind === 'svg' && el.svgCode ? (
                    <div
                      className="w-full h-full flex items-center justify-center [&>svg]:w-full [&>svg]:h-full pointer-events-none"
                      dangerouslySetInnerHTML={{ __html: el.svgCode }}
                    />
                  ) : el.kind === 'diagram' ? (
                    <SlideDiagramRenderer
                      kind={el.diagramKind || 'process'}
                      nodes={el.diagramNodes || []}
                      tokens={tk}
                    />
                  ) : el.kind === 'chart' && el.chartData ? (
                    <div className="w-full h-full bg-white/95 dark:bg-slate-900/90 rounded p-1.5 pointer-events-none">
                      <SlideChartRenderer chart={el.chartData} tokens={tk} />
                    </div>
                  ) : el.kind === 'table' && el.tableData ? (
                    <table className="w-full h-full border-collapse table-fixed bg-white/95">
                      <tbody>
                        {el.tableData.map((row, rIdx) => (
                          <tr key={rIdx}>
                            {row.map((cell, cIdx) => {
                              const cellBg = el.tableCellColors?.[rIdx]?.[cIdx] || (rIdx === 0 ? '#1E293B' : rIdx % 2 === 0 ? '#F8FAFC' : '#FFFFFF');
                              const cellFg = el.tableCellTextColors?.[rIdx]?.[cIdx] || (rIdx === 0 ? '#FFFFFF' : '#0F172A');
                              return (
                                <td
                                  key={cIdx}
                                  style={{ backgroundColor: cellBg, color: cellFg, fontSize: `${el.fontSize || 11}px` }}
                                  className="border border-slate-300/70 px-1.5 py-0.5 align-middle overflow-hidden"
                                >
                                  {editable && isSel ? (
                                    <input
                                      type="text"
                                      value={cell}
                                      onMouseDown={(e) => e.stopPropagation()}
                                      onChange={(e) => {
                                        const nextTbl = el.tableData!.map((rr, ri) =>
                                          ri === rIdx ? rr.map((cc, ci) => (ci === cIdx ? e.target.value : cc)) : rr
                                        );
                                        updateElement(el.id, { tableData: nextTbl });
                                      }}
                                      style={{ color: cellFg }}
                                      className="w-full bg-transparent outline-none"
                                    />
                                  ) : (
                                    <span className={rIdx === 0 ? 'font-semibold' : ''}>{cell}</span>
                                  )}
                                </td>
                              );
                            })}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  ) : isEditing ? (
                    <textarea
                      autoFocus
                      value={el.text || ''}
                      onMouseDown={(e) => e.stopPropagation()}
                      onChange={(e) => updateElement(el.id, { text: e.target.value })}
                      onBlur={() => setEditingElementId(null)}
                      style={textStyle}
                      dir={el.dir || (isBlankCanvas ? 'ltr' : dir)}
                      className="w-full h-full bg-transparent outline-none resize-none"
                      placeholder="Type text..."
                    />
                  ) : el.text ? (
                    <div style={textStyle} className="w-full pointer-events-none select-none">
                      {el.text}
                    </div>
                  ) : editable && el.kind === 'textbox' ? (
                    <div className="text-[11px] opacity-40 text-center pointer-events-none">Double-click to type</div>
                  ) : null}
                </div>

                {/* Canva-style Selection Frame + 8 Resize Handles + Rotation Knob */}
                {isSel && (
                  <div className="pointer-events-none absolute -inset-[1.5px] border-[1.5px] border-violet-500 rounded-[2px]">
                    {/* Locked badge */}
                    {el.locked && (
                      <div className="absolute -top-5 left-1/2 -translate-x-1/2 px-1.5 py-0.5 rounded bg-slate-800 text-white text-[9px] flex items-center gap-0.5 whitespace-nowrap">
                        <Lock className="w-2.5 h-2.5" /> Locked
                      </div>
                    )}
                    {!el.locked && (
                      <>
                        {/* Rotation handle */}
                        <div className="absolute -top-6 left-1/2 -translate-x-1/2 flex flex-col items-center pointer-events-auto">
                          <button
                            type="button"
                            onMouseDown={startRotate}
                            title="Drag to rotate (Shift = 15° snap)"
                            className="w-4 h-4 rounded-full bg-white border-[1.5px] border-violet-500 shadow flex items-center justify-center cursor-grab active:cursor-grabbing hover:bg-violet-50"
                          >
                            <RotateCw className="w-2.5 h-2.5 text-violet-600" />
                          </button>
                          <div className="w-px h-2 bg-violet-500" />
                          {liveAngle !== null && (
                            <span className="absolute -top-5 px-1 py-0.5 rounded bg-slate-900 text-white text-[9px] font-mono">
                              {liveAngle}°
                            </span>
                          )}
                        </div>

                        {/* 4 Corner Handles */}
                        {(['nw', 'ne', 'se', 'sw'] as const).map((h) => {
                          const pos =
                            h === 'nw'
                              ? '-top-1.5 -left-1.5 cursor-nwse-resize'
                              : h === 'ne'
                              ? '-top-1.5 -right-1.5 cursor-nesw-resize'
                              : h === 'se'
                              ? '-bottom-1.5 -right-1.5 cursor-nwse-resize'
                              : '-bottom-1.5 -left-1.5 cursor-nesw-resize';
                          return (
                            <div
                              key={h}
                              onMouseDown={(e) => startResize(e, h)}
                              className={`pointer-events-auto absolute ${pos} w-3 h-3 rounded-full bg-white border-[1.5px] border-violet-600 shadow-sm`}
                            />
                          );
                        })}

                        {/* 4 Edge Handles */}
                        <div onMouseDown={(e) => startResize(e, 'n')} className="pointer-events-auto absolute -top-1 left-1/2 -translate-x-1/2 w-5 h-2 rounded-full bg-white border border-violet-500 cursor-ns-resize shadow-sm" />
                        <div onMouseDown={(e) => startResize(e, 's')} className="pointer-events-auto absolute -bottom-1 left-1/2 -translate-x-1/2 w-5 h-2 rounded-full bg-white border border-violet-500 cursor-ns-resize shadow-sm" />
                        <div onMouseDown={(e) => startResize(e, 'w')} className="pointer-events-auto absolute -left-1 top-1/2 -translate-y-1/2 w-2 h-5 rounded-full bg-white border border-violet-500 cursor-ew-resize shadow-sm" />
                        <div onMouseDown={(e) => startResize(e, 'e')} className="pointer-events-auto absolute -right-1 top-1/2 -translate-y-1/2 w-2 h-5 rounded-full bg-white border border-violet-500 cursor-ew-resize shadow-sm" />
                      </>
                    )}
                  </div>
                )}
              </div>
            );
          })}

        {(content.masterFooter || content.brandKit?.footerText || slide.attribution) && (
          <div className="relative z-10 mt-auto px-8 pb-3 text-[11px] opacity-70 flex justify-between" style={{ color: tk.subHex }}>
            <span className="truncate">{slide.attribution || content.masterFooter || content.brandKit?.footerText}</span>
            <span className="font-mono-tabular shrink-0">{safeIdx + 1}</span>
          </div>
        )}
      </div>
    );
  };

  const selectedElement = (activeSlide?.elements || []).find((e) => e.id === selectedElementId);

  return (
    <div className="flex flex-col h-full bg-slate-100/70 dark:bg-slate-950">
      {/* Top Studio Ribbon */}
      <div className="bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center justify-between px-4 pt-1.5 border-b border-slate-100 dark:border-slate-800 overflow-x-auto gap-4">
          <div className="flex items-center gap-1">
            {PPT_TABS.map((tab) => (
              <button
                key={tab}
                type="button"
                onClick={() => setRibbonTab(tab)}
                className={`px-3 py-1.5 text-xs font-medium rounded-t transition-colors whitespace-nowrap shrink-0 ${
                  ribbonTab === tab
                    ? 'bg-slate-100 dark:bg-slate-800 text-blue-700 dark:text-blue-400 border-b-2 border-blue-600'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                {tab}
              </button>
            ))}
          </div>

          <div className="flex items-center gap-2 pb-1 shrink-0">
            <button
              type="button"
              onClick={() => {
                setAiStudioSection('presentation');
                setAiStudioOpen(true);
              }}
              className="px-2.5 py-1 text-xs font-medium rounded bg-indigo-600 text-white hover:bg-indigo-500 flex items-center gap-1.5 whitespace-nowrap"
            >
              <Bot className="w-3.5 h-3.5" />
              AI Studio (11 Agents)
            </button>
            <button
              type="button"
              onClick={() => setGalleryOpen(true)}
              className="px-2.5 py-1 text-xs font-medium rounded bg-blue-600 text-white hover:bg-blue-500 flex items-center gap-1.5 whitespace-nowrap"
            >
              <LayoutTemplate className="w-3.5 h-3.5" />
              Design Gallery ({SLIDE_TEMPLATE_CATALOG.length})
            </button>
            {designUndoStack.length > 0 && (
              <button
                type="button"
                onClick={handleUndoDesign}
                className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1 whitespace-nowrap"
              >
                <Undo2 className="w-3.5 h-3.5" />
                Undo
              </button>
            )}
            <input
              ref={deckFileInputRef}
              type="file"
              accept=".pptx,.json,.md,.markdown,.txt"
              className="hidden"
              onChange={handleImportDeckFile}
            />
            <button
              type="button"
              disabled={importingDeck}
              onClick={() => deckFileInputRef.current?.click()}
              title="Import presentation file (.pptx, .json, .md, .txt)"
              className="px-2.5 py-1 text-xs font-medium rounded border border-emerald-500/40 bg-emerald-600/15 text-emerald-700 dark:text-emerald-300 hover:bg-emerald-600/25 flex items-center gap-1.5 whitespace-nowrap disabled:opacity-60"
            >
              <Upload className="w-3.5 h-3.5" />
              {importingDeck ? 'Importing...' : 'Import File'}
            </button>
            <span className="text-[11px] text-slate-400 tabular-nums whitespace-nowrap">
              Slide {safeIdx + 1}/{content.slides.length} · {content.aspectRatio || '16:9'}
            </span>
          </div>
        </div>

        {/* Ribbon Controls */}
        <div className="px-4 py-2 flex flex-wrap items-center gap-2 text-xs min-h-[46px]">
          {ribbonTab === 'File' && (
            <>
              <button
                type="button"
                disabled={importingDeck}
                onClick={() => deckFileInputRef.current?.click()}
                title="Import .pptx, .json, .md, or .txt"
                className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-emerald-600 hover:bg-emerald-500 text-white font-medium whitespace-nowrap disabled:opacity-60"
              >
                <Upload className="w-3.5 h-3.5" />
                {importingDeck ? 'Importing...' : 'Import File (.pptx, .json, .md, .txt)'}
              </button>
              <button
                type="button"
                onClick={handleClearSlides}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-red-300 dark:border-red-900/70 text-red-600 dark:text-red-400 hover:bg-red-50 dark:hover:bg-red-950/30 whitespace-nowrap"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Clear Slides
              </button>
              <button type="button" onClick={() => exportPptxFile(title, content)} className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap">
                <Download className="w-3.5 h-3.5" />
                Export PPTX
              </button>
              <button type="button" onClick={() => exportSlidesPdfFile(title, content)} className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <FileText className="w-3.5 h-3.5" />
                Export PDF
              </button>
              <button type="button" onClick={() => exportActiveSlideImage('png', 2)} className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <ImageIcon className="w-3.5 h-3.5" />
                Hi-Res PNG
              </button>
              <button type="button" onClick={() => exportActiveSlideImage('jpeg', 2)} className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <ImageIcon className="w-3.5 h-3.5" />
                JPEG
              </button>
              <button type="button" onClick={() => exportThemeJsonFile(title, content)} className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                Export Theme (.json)
              </button>
              <button type="button" onClick={() => exportSlideLibraryFile(title, content)} className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                Export Slide Library
              </button>
              <button
                type="button"
                onClick={() => setCompatReport(compatReport ? null : auditPptxExportCompatibility(content))}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-blue-300 dark:border-blue-800 text-blue-700 dark:text-blue-300 whitespace-nowrap"
              >
                <ShieldCheck className="w-3.5 h-3.5" />
                PPTX Compatibility Audit
              </button>
            </>
          )}

          {ribbonTab === 'Home' && (
            <>
              <button type="button" onClick={() => addSlide('blank')} className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap">
                <Plus className="w-3.5 h-3.5" />
                New Blank Slide
              </button>
              <button
                type="button"
                disabled={importingDeck}
                onClick={() => deckFileInputRef.current?.click()}
                title="Import .pptx, .json, .md, or .txt"
                className="flex items-center gap-1.5 px-2.5 py-1.5 rounded border border-emerald-500/40 bg-emerald-600/10 text-emerald-700 dark:text-emerald-300 hover:bg-emerald-600/20 font-medium whitespace-nowrap disabled:opacity-60"
              >
                <Upload className="w-3.5 h-3.5" />
                Import PPTX
              </button>
              <button type="button" onClick={() => duplicateSlide(safeIdx)} className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <Copy className="w-3.5 h-3.5" />
                Duplicate
              </button>
              <select
                aria-label="Slide layout"
                value={activeSlide?.layout || 'bullets'}
                onChange={(e) => {
                  const nextLayout = e.target.value as SlideLayoutType;
                  updateSlide(safeIdx, {
                    layout: nextLayout,
                    bullets: activeSlide.bullets || ['Strategic driver one', 'Quantitative outcome two', 'Execution milestone three'],
                    rightBullets: activeSlide.rightBullets || ['Supporting analysis', 'Risk mitigation'],
                    kpis: activeSlide.kpis || [
                      { label: 'Core KPI', value: '94.2%', delta: '+12.4%' },
                      { label: 'Speed', value: '3.2x', delta: '+44%' },
                      { label: 'Adoption', value: '81.5%', delta: '+18 pts' },
                    ],
                    tableData: activeSlide.tableData || [['Dimension', 'Baseline', 'Target'], ['Efficiency', '100', '134']],
                    chartData: activeSlide.chartData || { title: 'Metric Overview', seriesName: 'Score', chartType: 'column', labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [24, 41, 55, 78] },
                  });
                }}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 max-w-[190px]"
              >
                {LAYOUT_OPTIONS.map((l) => (
                  <option key={l.id} value={l.id}>{l.label}</option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => updateSlide(safeIdx, { autoFitTypography: !activeSlide?.autoFitTypography })}
                className={`px-2.5 py-1.5 rounded border whitespace-nowrap ${
                  activeSlide?.autoFitTypography ? 'bg-blue-50 border-blue-300 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300' : 'border-slate-200 dark:border-slate-700'
                }`}
              >
                Auto-Fit Text
              </button>
              <button
                type="button"
                onClick={() => onChange({ ...content, direction: content.direction === 'rtl' ? 'ltr' : 'rtl' })}
                className={`flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                  content.direction === 'rtl' ? 'bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300' : ''
                }`}
              >
                <ArrowLeftRight className="w-3.5 h-3.5" />
                {content.direction === 'rtl' ? 'Arabic RTL' : 'LTR'}
              </button>
              <button type="button" onClick={() => setShowAiGen((v) => !v)} className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-blue-600 text-white hover:bg-blue-500 whitespace-nowrap">
                <Sparkles className="w-3.5 h-3.5" />
                AI Designer
              </button>
              <button
                type="button"
                disabled={aiBusy}
                onClick={() => handleSingleSlideAi('regenerate')}
                className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                Regenerate Slide
              </button>
              <button
                type="button"
                disabled={aiBusy}
                onClick={() => handleSingleSlideAi('paragraph_to_diagram')}
                className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <Wand2 className="w-3.5 h-3.5" />
                Text → Diagram
              </button>
            </>
          )}

          {ribbonTab === 'Insert' && (
            <>
              <button
                type="button"
                onClick={() => addCustomElement({ kind: 'textbox', x: 12, y: 20, w: 38, h: 12, text: 'Double-click to edit text', textColor: activeSlide?.layout === 'blank' ? '#0F172A' : '#FFFFFF', fontSize: 18 })}
                className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              >
                <TypeIcon className="w-3.5 h-3.5" />
                Text Box
              </button>
              <button
                type="button"
                onClick={() => insertImgInputRef.current?.click()}
                className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              >
                <ImagePlus className="w-3.5 h-3.5" />
                Image
              </button>
              <button
                type="button"
                onClick={() => addCustomElement({ kind: 'line', x: 15, y: 50, w: 35, h: 1, borderWidth: 2, borderColor: tokens.accentHex, borderStyle: 'solid' })}
                className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              >
                <Minus className="w-3.5 h-3.5" />
                Line
              </button>
              <button
                type="button"
                onClick={() =>
                  addCustomElement({
                    kind: 'table',
                    x: 15,
                    y: 30,
                    w: 55,
                    h: 32,
                    fontSize: 11,
                    tableData: [
                      ['Column 1', 'Column 2', 'Column 3'],
                      ['Item A', '120', '24%'],
                      ['Item B', '240', '48%'],
                    ],
                  })
                }
                className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              >
                <Table2 className="w-3.5 h-3.5" />
                Table
              </button>
              <select
                aria-label="Insert shape"
                defaultValue=""
                onChange={(e) => {
                  const st = e.target.value as SlideShapeType;
                  if (st) {
                    addCustomElement({ kind: 'shape', shapeType: st, x: 58, y: 58, w: 24, h: 20, text: 'Key Node', fillColor: tokens.accentHex, textColor: '#ffffff' });
                  }
                  e.target.value = '';
                }}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                <option value="">+ Shape...</option>
                <option value="roundRect">Rounded Rectangle</option>
                <option value="rect">Rectangle</option>
                <option value="circle">Circle / Badge</option>
                <option value="arrow">Arrow</option>
                <option value="diamond">Diamond</option>
                <option value="hexagon">Hexagon</option>
                <option value="triangle">Triangle</option>
                <option value="callout">Callout</option>
              </select>
              <select
                aria-label="Insert Smart Diagram"
                defaultValue=""
                onChange={(e) => {
                  if (e.target.value) insertDiagram(e.target.value as SlideDiagramKind);
                  e.target.value = '';
                }}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                <option value="">+ Smart Diagram...</option>
                <option value="flowchart">Flowchart</option>
                <option value="orgchart">Organization Chart</option>
                <option value="mindmap">Mind Map</option>
                <option value="timeline">Timeline</option>
                <option value="process">Process Steps</option>
                <option value="gis">Geographic GIS Diagram</option>
              </select>
              <select
                aria-label="Chart type"
                value={activeSlide?.chartData?.chartType || 'column'}
                onChange={(e) => {
                  const chartType = e.target.value as SlideChartType;
                  updateSlide(safeIdx, {
                    layout: 'chart',
                    chartData: activeSlide.chartData
                      ? { ...activeSlide.chartData, chartType }
                      : { title: 'Data Visualization', seriesName: 'Series A', chartType, labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [28, 46, 63, 84], secondaryValues: [22, 34, 49, 61] },
                  });
                }}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                {ALL_CHART_TYPES.map((ct) => (
                  <option key={ct.id} value={ct.id}>Chart: {ct.label}</option>
                ))}
              </select>
              {activeSlide?.layout === 'chart' && (
                <button
                  type="button"
                  onClick={() => setChartDataEditorOpen((v) => !v)}
                  className="px-2.5 py-1.5 rounded border border-blue-300 dark:border-blue-800 text-blue-700 dark:text-blue-300 flex items-center gap-1 whitespace-nowrap"
                >
                  <BarChart3 className="w-3.5 h-3.5" />
                  Edit Chart Table
                </button>
              )}
              <input ref={imageInputRef} type="file" accept="image/*" onChange={handleSlideImageUpload} className="hidden" />
              <button type="button" onClick={() => imageInputRef.current?.click()} className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <ImageIcon className="w-3.5 h-3.5" />
                Image
              </button>
              <input ref={svgInputRef} type="file" accept=".svg,image/svg+xml" onChange={handleSvgUpload} className="hidden" />
              <button type="button" onClick={() => svgInputRef.current?.click()} className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <FileCode2 className="w-3.5 h-3.5" />
                Import SVG
              </button>
              <button type="button" onClick={() => setAssetDrawerOpen(true)} className="px-2.5 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white whitespace-nowrap">
                Asset Library
              </button>
              <button
                type="button"
                onClick={() => {
                  setAiStudioSection('images');
                  setAiStudioOpen(true);
                }}
                className="px-2.5 py-1.5 rounded bg-indigo-600 text-white hover:bg-indigo-500 flex items-center gap-1 whitespace-nowrap"
              >
                <Sparkles className="w-3.5 h-3.5" />
                Image Studio
              </button>
              <button
                type="button"
                disabled={aiBusy}
                onClick={() => handleSingleSlideAi('generate_svg_illustration')}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1 whitespace-nowrap"
              >
                <Sparkles className="w-3.5 h-3.5" />
                AI SVG Visual
              </button>
              {xlsxDocs.length > 0 && (
                <select
                  aria-label="Import Excel Chart"
                  defaultValue=""
                  onChange={(e) => {
                    if (e.target.value) importExcelIntoSlide(e.target.value);
                    e.target.value = '';
                  }}
                  className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 max-w-[175px]"
                >
                  <option value="">Link Smart Sheet...</option>
                  {xlsxDocs.map((d) => <option key={d.id} value={d.id}>{d.title}</option>)}
                </select>
              )}
              {activeSlide?.chartData?.sourceSheetDocId && (
                <button
                  type="button"
                  onClick={() => importExcelIntoSlide(activeSlide.chartData!.sourceSheetDocId!)}
                  className="px-2.5 py-1.5 rounded bg-emerald-600 text-white flex items-center gap-1 whitespace-nowrap"
                >
                  <RefreshCw className="w-3 h-3" />
                  Sync Sheet Data
                </button>
              )}
            </>
          )}

          {ribbonTab === 'Design' && (
            <>
              <select
                aria-label="Design Preset"
                value={content.presetId || content.theme}
                onChange={(e) => applyPreset(e.target.value)}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                {SLIDE_PRESETS.map((p) => (
                  <option key={p.id} value={p.id}>Preset: {p.name}</option>
                ))}
              </select>
              <select
                aria-label="Font Pairing"
                value={tokens.headingFont}
                onChange={(e) => {
                  const pair = FONT_PAIRINGS.find((fp) => fp.heading === e.target.value);
                  if (!pair) return;
                  pushUndoSnapshot();
                  onChange({
                    ...content,
                    designTokens: { ...tokens, headingFont: pair.heading, bodyFont: pair.body },
                  });
                }}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 max-w-[200px]"
              >
                {FONT_PAIRINGS.map((fp) => (
                  <option key={fp.label} value={fp.heading}>{fp.label}</option>
                ))}
              </select>
              <select
                aria-label="Brand Kit"
                value={content.brandKit?.id || ''}
                onChange={(e) => {
                  const kit = brandKits.find((k) => k.id === e.target.value);
                  pushUndoSnapshot();
                  onChange({
                    ...content,
                    brandKit: kit,
                    masterFooter: kit ? kit.footerText || content.masterFooter : content.masterFooter,
                  });
                }}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 max-w-[190px]"
              >
                <option value="">No Brand Kit</option>
                {brandKits.map((k) => (
                  <option key={k.id} value={k.id}>Kit: {k.name}</option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => setBrandKitModalOpen((v) => !v)}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1 whitespace-nowrap"
              >
                <Building2 className="w-3.5 h-3.5" />
                New Brand Kit
              </button>
              <select
                aria-label="Section Theme Override"
                value={activeSlide?.sectionThemePresetId || ''}
                onChange={(e) => updateSlide(safeIdx, { sectionThemePresetId: e.target.value || undefined })}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 max-w-[165px]"
              >
                <option value="">Section Theme: Inherit</option>
                {SLIDE_PRESETS.map((p) => (
                  <option key={p.id} value={p.id}>Slide Only: {p.name}</option>
                ))}
              </select>
              <button
                type="button"
                disabled={aiBusy}
                onClick={handleProposeConcepts}
                className="px-2.5 py-1.5 rounded bg-blue-600 text-white flex items-center gap-1 whitespace-nowrap"
              >
                <Palette className="w-3.5 h-3.5" />
                3 AI Concepts
              </button>
              <button
                type="button"
                disabled={aiBusy}
                onClick={() => handleRedesignDeck('Executive Corporate Boardroom', 'smartoffice-signature')}
                className="px-2.5 py-1.5 rounded border border-blue-300 dark:border-blue-800 text-blue-700 dark:text-blue-300 whitespace-nowrap"
              >
                Style Transfer: Corporate
              </button>
              <button
                type="button"
                onClick={() => {
                  setAiStudioSection('models');
                  setAiStudioOpen(true);
                }}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1 whitespace-nowrap"
              >
                <Cpu className="w-3.5 h-3.5" />
                AI Models
              </button>
            </>
          )}

          {ribbonTab === 'Transitions' && (
            <>
              <span className="text-slate-500">Slide Transition:</span>
              {(['none', 'fade', 'slide', 'zoom', 'morph'] as SlideTransitionType[]).map((tr) => (
                <button
                  key={tr}
                  type="button"
                  onClick={() => updateSlide(safeIdx, { transition: tr })}
                  className={`px-2.5 py-1 rounded border capitalize ${
                    (activeSlide?.transition || 'none') === tr ? 'bg-blue-50 border-blue-400 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300' : 'border-slate-200 dark:border-slate-700'
                  }`}
                >
                  {tr}
                </button>
              ))}
              <label className="flex items-center gap-1 text-slate-500">
                Duration(ms):
                <input
                  type="number"
                  min={150}
                  max={2500}
                  step={50}
                  value={activeSlide?.transitionDurationMs || 450}
                  onChange={(e) => updateSlide(safeIdx, { transitionDurationMs: Number(e.target.value) })}
                  className="w-16 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 font-mono-tabular"
                />
              </label>
              <button
                type="button"
                onClick={() =>
                  onChange({
                    ...content,
                    slides: content.slides.map((s) => ({
                      ...s,
                      transition: activeSlide?.transition || 'fade',
                      transitionDurationMs: activeSlide?.transitionDurationMs || 450,
                    })),
                  })
                }
                className="px-2.5 py-1 rounded bg-slate-900 dark:bg-blue-600 text-white"
              >
                Apply to All
              </button>
            </>
          )}

          {ribbonTab === 'Animations' && (
            <>
              <span className="text-slate-500">Slide Effect:</span>
              {(['none', 'fadeIn', 'riseUp', 'zoomIn', 'slideLeft', 'pulse', 'exitFade'] as SlideAnimationType[]).map((an) => (
                <button
                  key={an}
                  type="button"
                  onClick={() => updateSlide(safeIdx, { animation: an })}
                  className={`px-2.5 py-1 rounded border ${
                    (activeSlide?.animation || 'none') === an ? 'bg-blue-50 border-blue-400 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300' : 'border-slate-200 dark:border-slate-700'
                  }`}
                >
                  {an}
                </button>
              ))}
              {selectedElement && (
                <select
                  aria-label="Object trigger"
                  value={selectedElement.animationTrigger || 'onLoad'}
                  onChange={(e) => updateElement(selectedElement.id, { animationTrigger: e.target.value as SlideAnimationTrigger })}
                  className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="onLoad">Trigger: On Slide Load</option>
                  <option value="onClick">Trigger: On Click</option>
                  <option value="withPrevious">Trigger: With Previous</option>
                  <option value="afterPrevious">Trigger: After Previous</option>
                </select>
              )}
              <button type="button" onClick={() => setAnimPreviewNonce((n) => n + 1)} className="px-3 py-1 rounded bg-blue-600 text-white">
                Preview Timeline
              </button>
            </>
          )}

          {ribbonTab === 'Slide Show' && (
            <>
              <button
                type="button"
                onClick={() => {
                  setPresenterView(false);
                  setPresenting(true);
                }}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap"
              >
                <Play className="w-3.5 h-3.5" />
                From Current Slide
              </button>
              <button
                type="button"
                onClick={() => {
                  setPresenterView(true);
                  setPresenting(true);
                }}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              >
                <Clock className="w-3.5 h-3.5" />
                Presenter &amp; Rehearsal Mode
              </button>
            </>
          )}

          {ribbonTab === 'Review' && (
            <>
              <button
                type="button"
                onClick={() => setQualityOpen(true)}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap"
              >
                <ShieldCheck className="w-3.5 h-3.5" />
                Smart Quality Assistant (13 Checks)
              </button>
              <button
                type="button"
                disabled={aiBusy}
                onClick={() => handleRedesignDeck('Academic Research White', 'academic-white')}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              >
                Transfer: Academic Style
              </button>
            </>
          )}

          {ribbonTab === 'View' && (
            <>
              <button
                type="button"
                onClick={() => setShowGrid((g) => !g)}
                className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded border ${showGrid ? 'bg-blue-50 border-blue-300 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300' : 'border-slate-200 dark:border-slate-700'}`}
              >
                <Grid className="w-3.5 h-3.5" />
                Snap Grid
              </button>
              <button
                type="button"
                onClick={() => setShowMarginGuides((m) => !m)}
                className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded border ${showMarginGuides ? 'bg-blue-50 border-blue-300 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300' : 'border-slate-200 dark:border-slate-700'}`}
              >
                Margin Guides
              </button>
              <button
                type="button"
                onClick={() => setShowLayerPanel((l) => !l)}
                className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded border ${showLayerPanel ? 'bg-blue-50 border-blue-300 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300' : 'border-slate-200 dark:border-slate-700'}`}
              >
                <Layers className="w-3.5 h-3.5" />
                Layers &amp; Objects ({activeSlide?.elements?.length || 0})
              </button>
              <select
                aria-label="Aspect Ratio"
                value={content.aspectRatio || '16:9'}
                onChange={(e) => onChange({ ...content, aspectRatio: e.target.value as '16:9' | '4:3' })}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                <option value="16:9">16:9 Widescreen</option>
                <option value="4:3">4:3 Classic</option>
              </select>
            </>
          )}
        </div>
      </div>

      {importNotice && (
        <div
          className={`px-4 py-2 text-xs flex items-center justify-between border-b ${
            importNotice.type === 'ok'
              ? 'bg-emerald-50 dark:bg-emerald-950/30 border-emerald-200 dark:border-emerald-900 text-emerald-700 dark:text-emerald-300'
              : 'bg-red-50 dark:bg-red-950/30 border-red-200 dark:border-red-900 text-red-700 dark:text-red-300'
          }`}
        >
          <span>{importNotice.text}</span>
          <button type="button" onClick={() => setImportNotice(null)} aria-label="Dismiss notice">
            <X className="w-3.5 h-3.5 opacity-70 hover:opacity-100" />
          </button>
        </div>
      )}

      {/* Compatibility Report Strip */}
      {compatReport && (
        <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs space-y-1.5">
          <div className="flex items-center justify-between font-semibold">
            <span>PowerPoint &amp; LibreOffice Compatibility Report</span>
            <button type="button" onClick={() => setCompatReport(null)}><X className="w-4 h-4 text-slate-400" /></button>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
            {compatReport.map((item, idx) => (
              <div key={idx} className="p-2 rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950">
                <div className="font-semibold">
                  {item.category} ·{' '}
                  <span className={item.status === 'Native Editable' ? 'text-emerald-600' : 'text-amber-600'}>
                    {item.status}
                  </span>
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">{item.detail}</div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* 3 AI Design Concepts Bar */}
      {concepts.length > 0 && (
        <div className="px-4 py-3 bg-blue-50/60 dark:bg-blue-950/30 border-b border-blue-200 dark:border-blue-900 text-xs space-y-2">
          <div className="flex items-center justify-between">
            <span className="font-semibold">Alternative Visual Design Concepts (Preview &amp; Select)</span>
            <button type="button" onClick={() => setConcepts([])}><X className="w-4 h-4 text-slate-400" /></button>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
            {concepts.map((c, idx) => (
              <div key={idx} className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-col justify-between gap-2">
                <div>
                  <div className="font-bold flex items-center gap-2">
                    <span className="w-3 h-3 rounded-xs shrink-0" style={{ backgroundColor: c.accentHex }} />
                    {c.name}
                  </div>
                  <p className="text-[11px] text-slate-500 mt-1">{c.rationale}</p>
                  <p className="text-[10px] text-slate-400 mt-1">Fonts: {c.typographyPairing}</p>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => applyPreset(c.presetId)}
                    className="flex-1 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800"
                  >
                    Apply Theme
                  </button>
                  <button
                    type="button"
                    onClick={() => handleRedesignDeck(c.name, c.presetId)}
                    className="flex-1 py-1 rounded bg-blue-600 text-white"
                  >
                    Full Redesign
                  </button>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Side-by-Side Redesign Compare Bar */}
      {redesignCompare && (
        <div className="px-4 py-3 bg-slate-900 text-white border-b border-slate-800 text-xs flex flex-wrap items-center justify-between gap-3">
          <div>
            <div className="font-semibold flex items-center gap-2">
              <Eye className="w-4 h-4 text-sky-400" />
              Redesign Preview Ready — {redesignCompare.summary}
            </div>
            <div className="text-[11px] text-slate-300 mt-0.5">
              Original: {getPresetById(redesignCompare.before.presetId || redesignCompare.before.theme).name} ({redesignCompare.before.slides.length} slides) → Redesigned: {getPresetById(redesignCompare.after.presetId).name} ({redesignCompare.after.slides.length} slides, original data preserved)
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => {
                pushUndoSnapshot();
                onChange(redesignCompare.after);
                setRedesignCompare(null);
              }}
              className="px-3 py-1.5 rounded bg-blue-600 text-white font-medium"
            >
              Accept Redesign
            </button>
            <button
              type="button"
              onClick={() => setRedesignCompare(null)}
              className="px-3 py-1.5 rounded bg-slate-800 text-slate-200"
            >
              Keep Original
            </button>
          </div>
        </div>
      )}

      {/* Brand Kit Creator Drawer */}
      {brandKitModalOpen && (
        <form onSubmit={saveBrandKitToDb} className="px-4 py-3 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-2.5 text-xs">
          <span className="font-semibold">Create Corporate / University Brand Kit:</span>
          <input type="text" value={newKitName} onChange={(e) => setNewKitName(e.target.value)} placeholder="Kit name" className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950" />
          <input type="text" value={newKitOrg} onChange={(e) => setNewKitOrg(e.target.value)} placeholder="Organization" className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950" />
          <label className="flex items-center gap-1">Primary <input type="color" value={newKitPrimary} onChange={(e) => setNewKitPrimary(e.target.value)} className="w-6 h-6" /></label>
          <label className="flex items-center gap-1">Accent <input type="color" value={newKitAccent} onChange={(e) => setNewKitAccent(e.target.value)} className="w-6 h-6" /></label>
          <label className="flex items-center gap-1">BG <input type="color" value={newKitBg} onChange={(e) => setNewKitBg(e.target.value)} className="w-6 h-6" /></label>
          <label className="flex items-center gap-1">Text <input type="color" value={newKitFg} onChange={(e) => setNewKitFg(e.target.value)} className="w-6 h-6" /></label>
          <input
            ref={logoInputRef}
            type="file"
            accept="image/*"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (!f) return;
              const r = new FileReader();
              r.onload = () => { if (typeof r.result === 'string') setNewKitLogo(r.result); };
              r.readAsDataURL(f);
            }}
          />
          <button type="button" onClick={() => logoInputRef.current?.click()} className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700">
            {newKitLogo ? 'Logo Attached' : 'Upload Logo'}
          </button>
          <button type="submit" className="h-8 px-3 rounded bg-blue-600 text-white font-medium">Save &amp; Apply Kit</button>
          <button type="button" onClick={() => setBrandKitModalOpen(false)} className="text-slate-400">Cancel</button>
        </form>
      )}

      {/* Hidden file pickers for Canva-style image insert / replace / slide background */}
      <input ref={insertImgInputRef} type="file" accept="image/*" className="hidden" onChange={handleInsertImageFile} />
      <input ref={replaceImgInputRef} type="file" accept="image/*" className="hidden" onChange={handleReplaceElementImage} />
      <input ref={bgImgInputRef} type="file" accept="image/*" className="hidden" onChange={handleUploadBgImage} />

      {/* Canva-style Contextual Inspector Toolbar */}
      {selectedElement ? (
        <div className="px-3 py-1.5 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-1.5 text-[11px] shadow-xs">
          <span className="font-semibold text-violet-600 dark:text-violet-400 uppercase tracking-wide text-[10px] mr-1">
            {selectedElement.kind}
          </span>

          {/* Text Formatting */}
          {(selectedElement.kind === 'textbox' || selectedElement.kind === 'shape') && (
            <>
              <select
                aria-label="Font family"
                value={selectedElement.fontFamily || 'Calibri'}
                onChange={(e) => updateElement(selectedElement.id, { fontFamily: e.target.value })}
                className="h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 max-w-[115px]"
              >
                <option value="Calibri">Calibri</option>
                <option value="Arial">Arial</option>
                <option value="Plus Jakarta Sans">Plus Jakarta Sans</option>
                <option value="Noto Sans Arabic">Noto Sans Arabic</option>
                <option value="Cairo">Cairo</option>
                <option value="Georgia">Georgia</option>
                <option value="Times New Roman">Times New Roman</option>
                <option value="Courier New">Courier New</option>
              </select>
              <div className="flex items-center border border-slate-200 dark:border-slate-700 rounded overflow-hidden">
                <button
                  type="button"
                  onClick={() => updateElement(selectedElement.id, { fontSize: Math.max(8, (selectedElement.fontSize || 16) - 2) })}
                  className="px-1.5 h-6 hover:bg-slate-100 dark:hover:bg-slate-800"
                >
                  −
                </button>
                <input
                  type="number"
                  min={8}
                  max={120}
                  value={selectedElement.fontSize || 16}
                  onChange={(e) => updateElement(selectedElement.id, { fontSize: Math.max(8, Number(e.target.value) || 16) })}
                  className="w-10 h-6 text-center bg-transparent outline-none font-mono-tabular"
                />
                <button
                  type="button"
                  onClick={() => updateElement(selectedElement.id, { fontSize: Math.min(120, (selectedElement.fontSize || 16) + 2) })}
                  className="px-1.5 h-6 hover:bg-slate-100 dark:hover:bg-slate-800"
                >
                  +
                </button>
              </div>
              <button
                type="button"
                title="Bold"
                onClick={() => updateElement(selectedElement.id, { fontWeight: selectedElement.fontWeight === '700' ? '400' : '700' })}
                className={`p-1 rounded border ${selectedElement.fontWeight === '700' || selectedElement.fontWeight === '800' ? 'bg-violet-100 border-violet-400 text-violet-700' : 'border-slate-200 dark:border-slate-700'}`}
              >
                <Bold className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                title="Italic"
                onClick={() => updateElement(selectedElement.id, { textItalic: !selectedElement.textItalic })}
                className={`p-1 rounded border ${selectedElement.textItalic ? 'bg-violet-100 border-violet-400 text-violet-700' : 'border-slate-200 dark:border-slate-700'}`}
              >
                <Italic className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                title="Underline"
                onClick={() => updateElement(selectedElement.id, { textUnderline: !selectedElement.textUnderline })}
                className={`p-1 rounded border ${selectedElement.textUnderline ? 'bg-violet-100 border-violet-400 text-violet-700' : 'border-slate-200 dark:border-slate-700'}`}
              >
                <Underline className="w-3.5 h-3.5" />
              </button>
              <label className="flex items-center gap-0.5 border border-slate-200 dark:border-slate-700 rounded px-1 h-6" title="Text color">
                <span className="font-bold text-[10px]">A</span>
                <input
                  type="color"
                  value={selectedElement.textColor?.startsWith('#') ? selectedElement.textColor.slice(0, 7) : '#0F172A'}
                  onChange={(e) => updateElement(selectedElement.id, { textColor: e.target.value })}
                  className="w-4 h-4 bg-transparent cursor-pointer"
                />
              </label>
              <div className="flex items-center border border-slate-200 dark:border-slate-700 rounded overflow-hidden">
                {(['left', 'center', 'right'] as const).map((al) => (
                  <button
                    key={al}
                    type="button"
                    title={`Align ${al}`}
                    onClick={() => updateElement(selectedElement.id, { align: al })}
                    className={`p-1 ${selectedElement.align === al ? 'bg-violet-100 text-violet-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`}
                  >
                    {al === 'left' ? <AlignLeft className="w-3 h-3" /> : al === 'center' ? <AlignCenter className="w-3 h-3" /> : <AlignRight className="w-3 h-3" />}
                  </button>
                ))}
              </div>
              <button
                type="button"
                title="Toggle text direction (LTR / RTL)"
                onClick={() => updateElement(selectedElement.id, { dir: selectedElement.dir === 'rtl' ? 'ltr' : 'rtl' })}
                className="px-1.5 h-6 rounded border border-slate-200 dark:border-slate-700 font-medium"
              >
                {selectedElement.dir === 'rtl' ? 'RTL' : 'LTR'}
              </button>
            </>
          )}

          {/* Shape Fill & Border Controls */}
          {(selectedElement.kind === 'shape' || selectedElement.kind === 'textbox') && (
            <>
              <label className="flex items-center gap-1 border border-slate-200 dark:border-slate-700 rounded px-1 h-6" title="Fill color">
                <span>Fill</span>
                <input
                  type="color"
                  value={selectedElement.fillColor?.startsWith('#') ? selectedElement.fillColor.slice(0, 7) : '#2563EB'}
                  onChange={(e) => updateElement(selectedElement.id, { fillColor: e.target.value, gradientBg: undefined })}
                  className="w-4 h-4 cursor-pointer"
                />
              </label>
              <button
                type="button"
                title="Clear fill (transparent)"
                onClick={() => updateElement(selectedElement.id, { fillColor: undefined, gradientBg: undefined })}
                className="px-1.5 h-6 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                No Fill
              </button>
              <label className="flex items-center gap-1 border border-slate-200 dark:border-slate-700 rounded px-1 h-6" title="Border color">
                <span>Border</span>
                <input
                  type="color"
                  value={selectedElement.borderColor?.startsWith('#') ? selectedElement.borderColor.slice(0, 7) : '#64748B'}
                  onChange={(e) => updateElement(selectedElement.id, { borderColor: e.target.value, borderWidth: selectedElement.borderWidth || 1 })}
                  className="w-4 h-4 cursor-pointer"
                />
                <input
                  type="number"
                  min={0}
                  max={12}
                  value={selectedElement.borderWidth || 0}
                  onChange={(e) => updateElement(selectedElement.id, { borderWidth: Math.max(0, Number(e.target.value)) })}
                  className="w-8 bg-transparent text-center outline-none font-mono-tabular"
                />
              </label>
            </>
          )}

          {selectedElement.kind === 'line' && (
            <>
              <label className="flex items-center gap-1 border border-slate-200 dark:border-slate-700 rounded px-1 h-6">
                <span>Line</span>
                <input
                  type="color"
                  value={selectedElement.borderColor?.startsWith('#') ? selectedElement.borderColor.slice(0, 7) : '#64748B'}
                  onChange={(e) => updateElement(selectedElement.id, { borderColor: e.target.value })}
                  className="w-4 h-4 cursor-pointer"
                />
              </label>
              <label className="flex items-center gap-1">
                W
                <input
                  type="number"
                  min={1}
                  max={12}
                  value={selectedElement.borderWidth || 2}
                  onChange={(e) => updateElement(selectedElement.id, { borderWidth: Math.max(1, Number(e.target.value)) })}
                  className="w-10 h-6 px-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
                />
              </label>
              <select
                value={selectedElement.borderStyle || 'solid'}
                onChange={(e) => updateElement(selectedElement.id, { borderStyle: e.target.value as 'solid' | 'dashed' | 'dotted' })}
                className="h-6 px-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
              >
                <option value="solid">Solid</option>
                <option value="dashed">Dashed</option>
                <option value="dotted">Dotted</option>
              </select>
            </>
          )}

          {/* Image Controls */}
          {selectedElement.kind === 'image' && (
            <>
              <button
                type="button"
                onClick={() => replaceImgInputRef.current?.click()}
                className="px-2 h-6 rounded border border-violet-300 text-violet-700 dark:text-violet-300 flex items-center gap-1 hover:bg-violet-50 dark:hover:bg-violet-950/30"
              >
                <ImagePlus className="w-3 h-3" /> Replace
              </button>
              <select
                value={selectedElement.imageFit || 'fill'}
                onChange={(e) => updateElement(selectedElement.id, { imageFit: e.target.value as 'cover' | 'contain' | 'fill' })}
                className="h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
              >
                <option value="fill">Fit: Stretch (PPTX)</option>
                <option value="contain">Fit: Contain</option>
                <option value="cover">Fit: Cover</option>
              </select>
              <select
                value={selectedElement.maskShape || 'none'}
                onChange={(e) => updateElement(selectedElement.id, { maskShape: e.target.value as SlideElement['maskShape'] })}
                className="h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
              >
                <option value="none">Mask: Square</option>
                <option value="rounded">Mask: Rounded</option>
                <option value="circle">Mask: Circle</option>
              </select>
              <select
                value={selectedElement.imageFilter || 'none'}
                onChange={(e) => updateElement(selectedElement.id, { imageFilter: e.target.value as SlideElement['imageFilter'] })}
                className="h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
              >
                <option value="none">Filter: None</option>
                <option value="grayscale">Grayscale</option>
                <option value="contrast">High Contrast</option>
                <option value="warm">Warm</option>
                <option value="cool">Cool</option>
              </select>
            </>
          )}

          {/* Table Controls */}
          {selectedElement.kind === 'table' && selectedElement.tableData && (
            <>
              <button
                type="button"
                onClick={() => {
                  const cols = selectedElement.tableData![0]?.length || 3;
                  updateElement(selectedElement.id, {
                    tableData: [...selectedElement.tableData!, Array(cols).fill('')],
                  });
                }}
                className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700"
              >
                + Row
              </button>
              <button
                type="button"
                onClick={() =>
                  updateElement(selectedElement.id, {
                    tableData: selectedElement.tableData!.map((r) => [...r, '']),
                  })
                }
                className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700"
              >
                + Col
              </button>
            </>
          )}

          {/* Chart Element Controls */}
          {selectedElement.kind === 'chart' && selectedElement.chartData && (
            <select
              value={selectedElement.chartData.chartType || 'column'}
              onChange={(e) =>
                updateElement(selectedElement.id, {
                  chartData: { ...selectedElement.chartData!, chartType: e.target.value as SlideChartType },
                })
              }
              className="h-6 px-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
            >
              {ALL_CHART_TYPES.map((ct) => (
                <option key={ct.id} value={ct.id}>{ct.label}</option>
              ))}
            </select>
          )}

          {selectedElement.kind === 'svg' && (
            <button type="button" onClick={exportSelectedSvg} className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700">Export SVG</button>
          )}

          <span className="h-4 w-px bg-slate-200 dark:bg-slate-700 mx-0.5" />

          {/* Corner Radius, Opacity, Flip, Shadow, Layers, Duplicate, Lock, Delete */}
          {(selectedElement.kind === 'shape' || selectedElement.kind === 'image' || selectedElement.kind === 'textbox') && (
            <label className="flex items-center gap-1" title="Corner Radius">
              <span className="opacity-70">R</span>
              <input
                type="range"
                min={0}
                max={48}
                step={2}
                value={selectedElement.borderRadius ?? 0}
                onChange={(e) => updateElement(selectedElement.id, { borderRadius: Number(e.target.value) })}
                className="w-12"
              />
            </label>
          )}
          <label className="flex items-center gap-1" title="Opacity">
            <span className="opacity-70">α</span>
            <input type="range" min={0.1} max={1} step={0.05} value={selectedElement.opacity ?? 1} onChange={(e) => updateElement(selectedElement.id, { opacity: Number(e.target.value) })} className="w-14" />
          </label>
          <button type="button" title="Flip Horizontal" onClick={() => updateElement(selectedElement.id, { flipH: !selectedElement.flipH })} className={`p-1 rounded border ${selectedElement.flipH ? 'bg-violet-100 border-violet-400 text-violet-700' : 'border-slate-200 dark:border-slate-700'}`}>
            <FlipHorizontal className="w-3.5 h-3.5" />
          </button>
          <button type="button" title="Flip Vertical" onClick={() => updateElement(selectedElement.id, { flipV: !selectedElement.flipV })} className={`p-1 rounded border ${selectedElement.flipV ? 'bg-violet-100 border-violet-400 text-violet-700' : 'border-slate-200 dark:border-slate-700'}`}>
            <FlipVertical className="w-3.5 h-3.5" />
          </button>
          <button type="button" onClick={() => updateElement(selectedElement.id, { shadow: !selectedElement.shadow })} className={`px-1.5 h-6 rounded border ${selectedElement.shadow ? 'bg-violet-100 border-violet-400 text-violet-700' : 'border-slate-200 dark:border-slate-700'}`}>Shadow</button>
          <button type="button" title="Bring to Front" onClick={() => setElementLayer(selectedElement.id, 'front')} className="p-1 rounded border border-slate-200 dark:border-slate-700">
            <ArrowUpToLine className="w-3.5 h-3.5" />
          </button>
          <button type="button" title="Send to Back" onClick={() => setElementLayer(selectedElement.id, 'back')} className="p-1 rounded border border-slate-200 dark:border-slate-700">
            <ArrowDownToLine className="w-3.5 h-3.5" />
          </button>
          <button type="button" title="Duplicate (Ctrl+D)" onClick={() => duplicateElement(selectedElement.id)} className="p-1 rounded border border-slate-200 dark:border-slate-700">
            <Copy className="w-3.5 h-3.5" />
          </button>
          <button type="button" onClick={() => updateElement(selectedElement.id, { locked: !selectedElement.locked })} className={`p-1 rounded border ${selectedElement.locked ? 'bg-amber-100 border-amber-400 text-amber-700' : 'border-slate-200 dark:border-slate-700'}`} title="Lock / Unlock">
            {selectedElement.locked ? <Lock className="w-3.5 h-3.5" /> : <Unlock className="w-3.5 h-3.5" />}
          </button>
          <button type="button" title="Delete (Del)" onClick={() => { pushUndoSnapshot(); deleteElement(selectedElement.id); }} className="text-red-600 p-1 rounded border border-red-200 dark:border-red-900 hover:bg-red-50 dark:hover:bg-red-950/30">
            <Trash2 className="w-3.5 h-3.5" />
          </button>
          <button type="button" onClick={() => setSelectedElementId(null)} className="ml-auto p-1 text-slate-400 hover:text-slate-600"><X className="w-3.5 h-3.5" /></button>
        </div>
      ) : activeSlide?.layout === 'blank' ? (
        <div className="px-3 py-1 bg-slate-50 dark:bg-slate-900/60 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-2 text-[11px] text-slate-600 dark:text-slate-300">
          <span className="font-medium">Canvas:</span>
          <button
            type="button"
            onClick={() => addCustomElement({ kind: 'textbox', x: 12, y: 18, w: 38, h: 12, text: 'New Text', textColor: '#0F172A', fontSize: 18 })}
            className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 flex items-center gap-1"
          >
            <TypeIcon className="w-3 h-3" /> + Text
          </button>
          <button
            type="button"
            onClick={() => addCustomElement({ kind: 'shape', shapeType: 'roundRect', x: 35, y: 35, w: 22, h: 18, text: '', fillColor: tokens.accentHex, textColor: '#FFFFFF', borderRadius: 12 })}
            className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 flex items-center gap-1"
          >
            <Square className="w-3 h-3" /> + Shape
          </button>
          <button
            type="button"
            onClick={() => insertImgInputRef.current?.click()}
            className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 flex items-center gap-1"
          >
            <ImagePlus className="w-3 h-3" /> + Image
          </button>
          <button
            type="button"
            onClick={() => addCustomElement({ kind: 'line', x: 20, y: 50, w: 35, h: 1, borderWidth: 2, borderColor: '#334155', borderStyle: 'solid' })}
            className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 flex items-center gap-1"
          >
            <Minus className="w-3 h-3" /> + Line
          </button>
          <span className="h-3.5 w-px bg-slate-300 dark:bg-slate-700" />
          <label className="flex items-center gap-1">
            BG
            <input
              type="color"
              value={activeSlide.customBgColor?.startsWith('#') ? activeSlide.customBgColor.slice(0, 7) : '#FFFFFF'}
              onChange={(e) => updateSlide(safeIdx, { customBgColor: e.target.value, customBgGradient: undefined, customBgImage: undefined })}
              className="w-4 h-4 cursor-pointer"
            />
          </label>
          <button
            type="button"
            onClick={() => bgImgInputRef.current?.click()}
            className="px-2 h-6 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
          >
            BG Image
          </button>
          {activeSlide.customBgImage && (
            <button
              type="button"
              onClick={() => updateSlide(safeIdx, { customBgImage: undefined })}
              className="text-red-500 hover:underline"
            >
              Clear BG
            </button>
          )}
          <span className="ml-auto text-[10px] text-slate-400">
            Click to select · Drag to move · Double-click text to edit · Del to remove
          </span>
        </div>
      ) : null}

      {/* Inline Editable Chart Data Table Drawer */}
      {chartDataEditorOpen && activeSlide?.chartData && (
        <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs flex flex-wrap items-center gap-2">
          <span className="font-semibold">Chart Data:</span>
          {activeSlide.chartData.labels.map((lbl, idx) => (
            <div key={idx} className="flex items-center gap-1 bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded px-1.5 py-1">
              <input
                type="text"
                value={lbl}
                onChange={(e) => {
                  const labels = [...activeSlide.chartData!.labels];
                  labels[idx] = e.target.value;
                  updateSlide(safeIdx, { chartData: { ...activeSlide.chartData!, labels } });
                }}
                className="w-16 bg-transparent outline-none font-medium"
              />
              <input
                type="number"
                value={activeSlide.chartData!.values[idx] ?? 0}
                onChange={(e) => {
                  const values = [...activeSlide.chartData!.values];
                  values[idx] = Number(e.target.value);
                  updateSlide(safeIdx, { chartData: { ...activeSlide.chartData!, values } });
                }}
                className="w-14 bg-transparent outline-none font-mono-tabular text-right text-blue-600"
              />
            </div>
          ))}
          <button
            type="button"
            onClick={() =>
              updateSlide(safeIdx, {
                chartData: {
                  ...activeSlide.chartData!,
                  labels: [...activeSlide.chartData!.labels, `P${activeSlide.chartData!.labels.length + 1}`],
                  values: [...activeSlide.chartData!.values, 50],
                },
              })
            }
            className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700"
          >
            + Point
          </button>
          <button type="button" onClick={() => setChartDataEditorOpen(false)} className="ml-auto text-slate-400"><X className="w-4 h-4" /></button>
        </div>
      )}

      {/* AI Presentation Designer Bar */}
      {showAiGen && (
        <form
          onSubmit={handleAiDeckGenerate}
          className="flex flex-wrap items-center gap-2 px-4 py-2.5 bg-blue-50/70 dark:bg-blue-950/30 border-b border-blue-200 dark:border-blue-900 text-xs"
        >
          <input
            type="text"
            value={aiPrompt}
            onChange={(e) => setAiPrompt(e.target.value)}
            placeholder="Describe presentation topic, audience, or paste document instructions..."
            className="flex-1 min-w-[240px] h-8 px-3 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
          />
          <select value={sourceDocId} onChange={(e) => setSourceDocId(e.target.value)} className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 max-w-[185px]">
            <option value="">No source file</option>
            {documents.map((d) => <option key={d.id} value={d.id}>From: {d.title}</option>)}
          </select>
          <select value={aiSlideCount} onChange={(e) => setAiSlideCount(Number(e.target.value))} className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900">
            <option value={5}>5 slides</option>
            <option value={8}>8 slides</option>
            <option value={12}>12 slides</option>
            <option value={20}>20 slides</option>
          </select>
          <select value={aiLanguage} onChange={(e) => setAiLanguage(e.target.value)} className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900">
            <option value="English">English</option>
            <option value="French">French</option>
            <option value="Arabic">Arabic (RTL)</option>
          </select>
          <button type="submit" disabled={aiBusy} className="h-8 px-4 rounded bg-blue-600 text-white font-medium hover:bg-blue-500 disabled:opacity-50 whitespace-nowrap">
            {aiBusy ? 'Designing Deck...' : 'Generate Deck'}
          </button>
          <button type="button" onClick={() => setShowAiGen(false)} className="p-1 text-slate-400"><X className="w-4 h-4" /></button>
          {aiError && <span className="text-red-600 dark:text-red-400 w-full">{aiError}</span>}
        </form>
      )}

      {/* Main Split Workspace: Canva Tool Rail + Filmstrip + Slide Canvas + Optional Layer Panel */}
      <div className="flex-1 flex min-h-0 overflow-hidden">
        <CanvaToolPanel
          activeTab={canvaTab}
          onSelectTab={setCanvaTab}
          activeSlide={activeSlide}
          selectedElement={selectedElement}
          accentHex={tokens.accentHex}
          onAddElement={addCustomElement}
          onUpdateElement={updateElement}
          onDeleteElement={(elId) => {
            pushUndoSnapshot();
            deleteElement(elId);
          }}
          onDuplicateElement={duplicateElement}
          onSelectElement={setSelectedElementId}
          onSetElementLayer={setElementLayer}
          onUpdateSlide={(patch) => updateSlide(safeIdx, patch)}
          onApplyBgToAll={(bgPatch) => {
            pushUndoSnapshot();
            onChange({
              ...content,
              slides: content.slides.map((s) => ({ ...s, ...bgPatch })),
            });
            flashImportNotice('ok', 'Applied background to all slides.');
          }}
          onApplyStarterLayout={(elements, bg) => {
            pushUndoSnapshot();
            updateSlide(safeIdx, {
              layout: 'blank',
              customBgColor: bg.color || '#FFFFFF',
              customBgGradient: bg.gradient,
              customBgImage: undefined,
              elements,
            });
            setSelectedElementId(null);
            setEditingElementId(null);
          }}
          onImportDeckClick={() => deckFileInputRef.current?.click()}
        />

        <div className="w-44 border-e border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-y-auto p-2.5 space-y-2 shrink-0">
          {content.slides.map((s, idx) => {
            const stk = resolveSlideTokens(content, s);
            return (
              <div
                key={s.id}
                onClick={() => {
                  setSelectedIdx(idx);
                  setSelectedElementId(null);
                }}
                className={`group rounded-md border p-2 cursor-pointer transition-colors ${
                  idx === safeIdx
                    ? 'border-blue-600 bg-blue-50/50 dark:bg-blue-950/30'
                    : 'border-slate-200 dark:border-slate-800 hover:border-slate-300 dark:hover:border-slate-700'
                }`}
              >
                <div className="flex items-center justify-between text-[11px] text-slate-400 mb-1.5 tabular-nums">
                  <span>{idx + 1} · {s.layout}</span>
                  <div className="hidden group-hover:flex items-center gap-0.5">
                    <button type="button" onClick={(e) => { e.stopPropagation(); moveSlide(idx, -1); }}><ArrowUp className="w-3 h-3" /></button>
                    <button type="button" onClick={(e) => { e.stopPropagation(); moveSlide(idx, 1); }}><ArrowDown className="w-3 h-3" /></button>
                    <button type="button" onClick={(e) => { e.stopPropagation(); duplicateSlide(idx); }}><Copy className="w-3 h-3" /></button>
                    <button type="button" onClick={(e) => { e.stopPropagation(); deleteSlide(idx); }} className="hover:text-red-600"><Trash2 className="w-3 h-3" /></button>
                  </div>
                </div>
                <div
                  className="relative aspect-video rounded overflow-hidden text-[9px] leading-tight border border-slate-200/40"
                  style={{
                    backgroundColor: s.customBgColor || (s.layout === 'blank' ? '#FFFFFF' : stk.bgHex),
                    backgroundImage: s.customBgImage
                      ? `url(${s.customBgImage})`
                      : s.customBgGradient || (s.layout !== 'blank' ? stk.gradientCss : undefined),
                    backgroundSize: s.customBgImage ? '100% 100%' : undefined,
                    color: s.layout === 'blank' ? '#0F172A' : stk.fgHex,
                  }}
                >
                  {s.layout === 'blank' && (s.elements || []).length > 0 ? (
                    (s.elements || [])
                      .slice()
                      .sort((a, b) => (a.zIndex || 1) - (b.zIndex || 1))
                      .slice(0, 30)
                      .map((el) => (
                        <div
                          key={el.id}
                          style={{
                            left: `${el.x}%`,
                            top: `${el.y}%`,
                            width: `${el.w}%`,
                            height: `${el.h}%`,
                            zIndex: el.zIndex || 1,
                            opacity: el.opacity ?? 1,
                            transform: el.rotation ? `rotate(${el.rotation}deg)` : undefined,
                            background:
                              el.kind === 'line'
                                ? el.borderColor || '#64748B'
                                : el.gradientBg || el.fillColor || (el.kind === 'table' ? 'rgba(226,232,240,0.8)' : undefined),
                            border: el.borderWidth && el.borderColor && el.kind !== 'line' ? `1px solid ${el.borderColor}` : undefined,
                            borderRadius: el.shapeType === 'circle' || el.maskShape === 'circle' ? '9999px' : undefined,
                            color: el.textColor || '#0F172A',
                            fontSize: '4px',
                            lineHeight: 1.1,
                            overflow: 'hidden',
                          }}
                          className="absolute pointer-events-none"
                        >
                          {el.kind === 'image' && el.imageDataUrl ? (
                            <img src={el.imageDataUrl} alt="" className="w-full h-full object-fill" />
                          ) : el.text ? (
                            <div className="truncate px-[1px]">{el.text}</div>
                          ) : null}
                        </div>
                      ))
                  ) : (
                    <div className="p-2">
                      <div className="font-semibold truncate">{s.title || 'Empty slide'}</div>
                      <div className="mt-1 truncate opacity-75" style={{ color: stk.subHex }}>
                        {s.subtitle || s.bullets?.[0] || s.kpis?.[0]?.value || (s.title ? s.layout : 'Click to edit or import')}
                      </div>
                    </div>
                  )}
                </div>
              </div>
            );
          })}
          <button
            type="button"
            onClick={() => addSlide('blank')}
            className="w-full py-2 rounded-md border border-dashed border-slate-300 dark:border-slate-700 text-[11px] font-medium text-slate-500 hover:border-violet-500 hover:text-violet-600 flex items-center justify-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Add Page
          </button>
        </div>

        <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
          <div className="flex-1 p-5 md:p-8 flex items-center justify-center overflow-auto" onClick={() => { setSelectedElementId(null); setEditingElementId(null); }}>
            {activeSlide && (
              <div
                style={{
                  transform: zoomPct !== 100 ? `scale(${zoomPct / 100})` : undefined,
                  transformOrigin: 'center center',
                  transition: 'transform 120ms ease',
                }}
                className={`w-full ${
                  content.aspectRatio === '4:3' ? 'max-w-[760px] aspect-[4/3]' : 'max-w-[940px] aspect-video'
                } rounded-lg shadow-lg overflow-hidden ring-1 ring-slate-200/80 dark:ring-slate-700/80`}
              >
                {renderSlideContent(activeSlide, true)}
              </div>
            )}
          </div>

          <div className="h-20 border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 px-5 py-2 flex flex-col gap-1 shrink-0">
            <div className="flex items-center justify-between text-[11px] text-slate-400 gap-3">
              <span className="font-medium">Speaker Notes</span>
              <div className="flex items-center gap-2 ml-auto">
                <span className="text-[10px]">Zoom</span>
                <input
                  type="range"
                  min={50}
                  max={150}
                  step={5}
                  value={zoomPct}
                  onChange={(e) => setZoomPct(Number(e.target.value))}
                  className="w-20"
                />
                <button
                  type="button"
                  onClick={() => setZoomPct(100)}
                  title="Reset zoom to 100%"
                  className="font-mono-tabular text-[10px] px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
                >
                  {zoomPct}%
                </button>
                <span className="font-mono-tabular hidden sm:inline">Preset: {tokens.name}</span>
                <span className="hidden md:inline font-medium text-slate-500 dark:text-slate-400">· Developed by Slimani Salim</span>
              </div>
            </div>
            <textarea
              value={activeSlide?.notes || ''}
              onChange={(e) => updateSlide(safeIdx, { notes: e.target.value })}
              placeholder="Add presenter speaker notes for this slide..."
              className="flex-1 w-full bg-transparent text-xs text-slate-700 dark:text-slate-200 outline-none resize-none"
            />
          </div>
        </div>

        {showLayerPanel && activeSlide && (
          <div className="w-60 border-s border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 overflow-y-auto text-xs space-y-2 shrink-0">
            <div className="font-semibold text-slate-800 dark:text-slate-100 flex items-center justify-between">
              <span>Slide Layers</span>
              <button type="button" onClick={() => setShowLayerPanel(false)}><X className="w-3.5 h-3.5 text-slate-400" /></button>
            </div>
            {(activeSlide.elements || []).length === 0 ? (
              <p className="text-[11px] text-slate-400">No floating objects on this slide. Use Insert to add shapes, SVG vectors, or diagrams.</p>
            ) : (
              (activeSlide.elements || []).map((el, i) => (
                <div
                  key={el.id}
                  onClick={() => setSelectedElementId(el.id)}
                  className={`p-2 rounded border cursor-pointer flex items-center justify-between ${
                    selectedElementId === el.id ? 'border-blue-500 bg-blue-50/50 dark:bg-blue-950/30' : 'border-slate-200 dark:border-slate-800'
                  }`}
                >
                  <span className="truncate">{i + 1}. {el.kind} {el.text ? `(${el.text})` : ''}</span>
                  <button type="button" onClick={(e) => { e.stopPropagation(); deleteElement(el.id); }} className="text-red-500"><Trash2 className="w-3 h-3" /></button>
                </div>
              ))
            )}
          </div>
        )}
      </div>

      {/* Fullscreen Presenter & Rehearsal Mode */}
      {presenting && activeSlide && (
        <div className={`fixed inset-0 z-50 bg-black flex flex-col ${laserMode ? 'cursor-crosshair' : ''}`}>
          <div className="flex-1 flex items-center justify-center p-6 gap-6">
            <div className={`w-full ${presenterView ? 'max-w-4xl' : 'max-w-6xl'} aspect-video rounded-lg overflow-hidden shadow-2xl`}>
              {renderSlideContent(activeSlide, false)}
            </div>
            {presenterView && (
              <div className="w-80 h-[72vh] rounded-lg bg-slate-900 border border-slate-800 p-5 flex flex-col justify-between text-slate-200">
                <div className="space-y-3 overflow-y-auto">
                  <div className="text-xs font-semibold text-slate-400">Speaker Notes</div>
                  <p className="text-sm leading-relaxed whitespace-pre-wrap">
                    {activeSlide.notes || 'No speaker notes for this slide.'}
                  </p>
                </div>
                <div className="pt-4 border-t border-slate-800 space-y-1 text-xs font-mono-tabular">
                  <div className="flex justify-between">
                    <span>Current Slide</span>
                    <span>{slideTimings[safeIdx] || 0}s</span>
                  </div>
                  <div className="flex justify-between">
                    <span>Total Rehearsal</span>
                    <span>
                      {String(Math.floor(rehearseSeconds / 60)).padStart(2, '0')}:
                      {String(rehearseSeconds % 60).padStart(2, '0')}
                    </span>
                  </div>
                </div>
              </div>
            )}
          </div>
          <div className="h-14 px-6 bg-slate-950/90 text-slate-200 flex items-center justify-between text-xs">
            <span className="tabular-nums">
              Slide {safeIdx + 1} of {content.slides.length}
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setLaserMode((l) => !l)}
                className={`px-3 py-1.5 rounded flex items-center gap-1 ${laserMode ? 'bg-red-600 text-white' : 'bg-slate-800'}`}
              >
                <Crosshair className="w-3.5 h-3.5" />
                Laser Pointer
              </button>
              <button type="button" onClick={() => setPresenterView((p) => !p)} className="px-3 py-1.5 rounded bg-slate-800">
                {presenterView ? 'Hide Notes' : 'Presenter View'}
              </button>
              <button type="button" onClick={() => setSelectedIdx((i) => Math.max(0, i - 1))} className="px-3 py-1.5 rounded bg-slate-800 flex items-center gap-1">
                <ChevronLeft className="w-4 h-4" /> Prev
              </button>
              <button type="button" onClick={() => setSelectedIdx((i) => Math.min(content.slides.length - 1, i + 1))} className="px-3 py-1.5 rounded bg-slate-800 flex items-center gap-1">
                Next <ChevronRight className="w-4 h-4" />
              </button>
              <button type="button" onClick={() => setPresenting(false)} className="px-3 py-1.5 rounded bg-red-600 text-white ml-2">
                Exit (Esc)
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Design Gallery Modal */}
      <SlideDesignGallery
        open={galleryOpen}
        onClose={() => setGalleryOpen(false)}
        currentDeckTitle={title}
        currentDeck={content}
        userTemplates={userTemplates}
        onApplyTemplateDeck={(deck) => {
          pushUndoSnapshot();
          onChange(deck);
          setSelectedIdx(0);
        }}
        onApplyPresetThemeOnly={applyPreset}
        onSaveCurrentAsTemplate={saveCurrentDeckAsTemplate}
      />

      {/* Asset Library Drawer */}
      <SlideAssetDrawer
        open={assetDrawerOpen}
        onClose={() => setAssetDrawerOpen(false)}
        onInsertSvgAsset={(asset: SlideAssetItem) => {
          if (asset.svgCode) {
            addCustomElement({
              kind: 'svg',
              x: 56,
              y: 25,
              w: 36,
              h: 52,
              svgCode: asset.svgCode,
              text: asset.title,
            });
            if (activeSlide && !activeSlide.attribution) {
              updateSlide(safeIdx, { attribution: `Asset: ${asset.attribution} (${asset.license})` });
            }
          }
        }}
        onApplyBackgroundAsset={(gradientCss) => updateSlide(safeIdx, { customBgGradient: gradientCss })}
      />

      {/* Quality Assistant Modal */}
      <SlideQualityModal
        open={qualityOpen}
        report={qualityReport}
        onClose={() => setQualityOpen(false)}
        onJumpToSlide={(idx) => setSelectedIdx(idx)}
        onApplyFix={handleApplyQualityFix}
      />

      {/* Multi-Agent AI Presentation & Image Generation Studio Modal */}
      <SlideAiStudioModal
        open={aiStudioOpen}
        initialSection={aiStudioSection}
        currentTitle={title}
        currentDeck={content}
        activeSlide={activeSlide}
        documents={documents}
        onClose={() => setAiStudioOpen(false)}
        onApproveDeck={(deck) => {
          pushUndoSnapshot();
          onChange(deck);
          setSelectedIdx(0);
        }}
        onInsertSlide={(slide) => {
          pushUndoSnapshot();
          const nextSlides = [...content.slides];
          nextSlides.splice(safeIdx + 1, 0, slide);
          onChange({ ...content, slides: nextSlides });
          setSelectedIdx(safeIdx + 1);
        }}
        onInsertDiagram={(kind, labels) => {
          const palette = ['#1677FF', '#773BFF', '#10B981', '#0284C7', '#F59E0B', '#EC4899'];
          const nodes = labels.slice(0, 6).map((label, idx) => ({
            id: `dg-${Date.now()}-${idx}`,
            label,
            sub: idx === 0 ? 'Root / Input' : `Step ${idx + 1}`,
            parentId: idx === 0 ? undefined : `dg-${Date.now()}-${kind === 'mindmap' || kind === 'orgchart' ? 0 : idx - 1}`,
            color: palette[idx % palette.length],
          }));
          // Normalize parentId links against exact generated IDs
          const fixedNodes = nodes.map((n, idx) => ({
            ...n,
            parentId: idx === 0 ? undefined : nodes[kind === 'mindmap' || kind === 'orgchart' ? 0 : idx - 1].id,
          }));
          addCustomElement({
            kind: 'diagram',
            diagramKind: kind,
            x: 48,
            y: 22,
            w: 46,
            h: 60,
            diagramNodes: fixedNodes,
          });
        }}
        onInsertGeneratedAsset={(asset: SlideGeneratedAsset) => {
          addCustomElement({
            kind: 'image',
            x: 56,
            y: 22,
            w: 38,
            h: 54,
            maskShape: 'rounded',
            imageFilter: 'none',
            imageDataUrl: asset.dataUrl,
            text: asset.prompt.slice(0, 60),
          });
          if (activeSlide && !activeSlide.attribution) {
            updateSlide(safeIdx, {
              attribution: `Visual: ${asset.modelName} (${asset.license})`,
            });
          }
        }}
        onApplyGeneratedBackground={(asset: SlideGeneratedAsset) => {
          pushUndoSnapshot();
          updateSlide(safeIdx, {
            customBgGradient: `url("${asset.dataUrl}") center/cover no-repeat`,
          });
        }}
        onApplyPreset={applyPreset}
        onRunRedesign={handleRedesignDeck}
        onLinkExcelChart={(docId, chartType) => {
          void importExcelIntoSlide(docId, chartType);
        }}
      />
    </div>
  );
};
