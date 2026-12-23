import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { PDFDocument, degrees, rgb } from 'pdf-lib';
import * as XLSX from 'xlsx';
import {
  Home,
  Eye,
  PenTool,
  Layers,
  Shield,
  ArrowLeftRight,
  Bot,
  BarChart3,
  ScanText,
  Sparkles,
  ShieldCheck,
  Upload,
  Download,
  Undo2,
  ZoomIn,
  ZoomOut,
  ChevronLeft,
  ChevronRight,
  Search,
  RotateCw,
  Copy,
  FilePlus,
  Trash2,
  ArrowUp,
  ArrowDown,
  Scissors,
  Bookmark,
  GitCompare,
  Wrench,
  Minimize2,
  Loader2,
  Highlighter,
  Underline,
  Strikethrough,
  Brush,
  Type as TypeIcon,
  Image as ImageIcon,
  Stamp,
  X,
  Table2,
  CheckCircle2,
  AlertCircle,
  Link2,
  StickyNote,
  FileSignature,
  Square,
  ArrowUpRight,
  MessageSquare,
  Share2,
  ClipboardCheck,
  HelpCircle,
  SlidersHorizontal,
  Lock,
  ChevronsLeft,
  ChevronsRight,
  Printer,
  Maximize2,
} from 'lucide-react';
import type {
  PdfContent,
  PdfAnnotation,
  PdfBookmark,
  PdfPageObject,
  PdfWatermarkItem,
  PdfHistoryItem,
  DocModuleType,
  DocumentContent,
} from '../types/office';
import {
  base64ToUint8Array,
  uint8ArrayToBase64,
  createBlankPdfBase64,
  extractAllPagesText,
  extractPageTextBoxes,
  rotateSinglePdfPage,
  embedPageObjectsIntoPdf,
  renderAllThumbnails,
  renderPageToDataUrl,
  embedTextBlockOnPage,
  embedImageDataUrlOnPage,
  applyWatermarkToAllPages,
  applyHeaderFooterToAllPages,
  applyPageNumbers,
  applyPageBorderAndBackground,
  PAGE_SIZE_PRESETS,
  reorderPdfPage,
  swapPdfPages,
  movePdfPages,
  deletePdfPages,
  duplicatePdfPages,
  reversePdfPages,
  rotatePdfPages,
  cropPdfPages,
  resetPdfCropBoxes,
  removeCroppedContent,
  getPdfPageSize,
  insertBlankPageAt,
  insertPdfFileAt,
  insertImagesAsPdfPages,
  insertTextAsPdfPages,
  enhanceImageAsScanDataUrl,
  rebuildPdfWithWatermarks,
  splitPdfIntoChunks,
  applyBatesNumbering,
  applyBackgroundImageToAllPages,
  cropAllPagesByMargin,
  resizePdfPages,
  extractPageIndices,
  mergeMultiplePdfs,
  parsePageRange,
  compressPdf,
  repairPdf,
  readPdfFormFields,
  createAcroFormField,
  fillPdfFormFields,
  exportFormFieldsToXlsxBlob,
  exportFormFieldsToCsvBlob,
  replacePdfPageWithPdf,
  enhanceScannedPage,
  compareTwoPdfs,
  runPdfQualityAudit,
  triggerBlobDownload,
  rasterizePdfPages,
  exportPdfPagesToImagesBundle,
  enhanceScannedPagesBatch,
  deskewPdfPages,
  convertPdfColors,
  type CompressionPreset,
  type FormFieldInfo,
  type PdfDiffItem,
  type PdfQualityReport,
  type QcIssue,
  type PdfTextBoxItem,
} from '../engines/pdfEngine';
import {
  detectTablesFromText,
  convertPdfToFormat,
  convertFilesToPdfBase64,
} from '../engines/pdfConverter';
import { PdfAgentsPanel } from './pdf/PdfAgentsPanel';
import { PdfConverterHub } from './pdf/PdfConverterHub';
import { PdfVisualLab, type VisualLabSeed } from './pdf/PdfVisualLab';
import { PdfDocCreatorModal } from './pdf/PdfDocCreatorModal';
import { PdfQualityModal } from './pdf/PdfQualityModal';
import { PdfHomeRibbon, type HomeTool, type HomeSidebarPanel } from './pdf/PdfHomeRibbon';
import { PdfInteractiveLayer } from './pdf/PdfInteractiveLayer';
import {
  PdfSignModal,
  PdfLinkModal,
  PdfSnapshotModal,
  PdfFindReplaceModal,
  PdfBookmarkModal,
} from './pdf/PdfHomeModals';
import { PdfOrganizeRibbon, type OrganizeModalType } from './pdf/PdfOrganizeRibbon';
import { PdfOrganizeModals } from './pdf/PdfOrganizeModals';
import {
  PdfViewRibbon,
  DEFAULT_VIEW_SETTINGS,
  type PdfViewSettings,
} from './pdf/PdfViewRibbon';
import {
  PdfRulers,
  PdfGridAndGuides,
  PdfLoupeLens,
  PdfPanAndZoomWindow,
  PdfPageSizeBadge,
  PdfAutoscrollBar,
  PdfSplitPane,
  PdfMultiPageCanvas,
  type ViewGuide,
} from './pdf/PdfViewOverlays';
import {
  PdfCommentRibbon,
  DEFAULT_COMMENT_STYLE,
  type CommentStyleConfig,
  type CommentVisibilityFilter,
} from './pdf/PdfCommentRibbon';
import {
  PdfSoundModal,
  PdfAdd3dModal,
  PdfCommentsSummaryModal,
  PdfCommentStylesModal,
} from './pdf/PdfCommentModals';
import { PdfConvertRibbon, type ConvertModalType } from './pdf/PdfConvertRibbon';
import { PdfConvertModals } from './pdf/PdfConvertModals';
import {
  DEFAULT_TOOLBAR_CONFIG,
  PdfCustomizeToolbarsModal,
  PdfQuickFindAndToolbarsStrip,
  PdfToolbarsDropdownMenu,
  type MainTabId,
  type QuickLaunchAction,
  type ToolbarConfig,
} from './pdf/PdfToolbarManager';
import { PdfSearchPane } from './pdf/PdfSearchPane';
import {
  PdfBookmarksRibbon,
  PdfHelpRibbon,
  PdfProtectRibbon,
  PdfReviewRibbon,
  PdfShareRibbon,
} from './pdf/PdfExtraRibbons';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface PdfStudioProps {
  title: string;
  content: PdfContent;
  onChange: (next: PdfContent) => void;
  onCreateConvertedDoc: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
  aiModel: string;
}

type StudioTab = MainTabId;
type DrawMode = 'none' | 'pen' | 'highlight' | 'underline' | 'strikeout';

const TABS: Array<{ id: StudioTab; label: string; icon: React.ComponentType<{ className?: string }> }> = [
  { id: 'home', label: 'Home', icon: Home },
  { id: 'view', label: 'View', icon: Eye },
  { id: 'comment', label: 'Comment', icon: MessageSquare },
  { id: 'protect', label: 'Protect', icon: Lock },
  { id: 'forms', label: 'Form', icon: Shield },
  { id: 'organize', label: 'Organize', icon: Layers },
  { id: 'convert', label: 'Convert', icon: ArrowLeftRight },
  { id: 'share', label: 'Share', icon: Share2 },
  { id: 'review', label: 'Review', icon: ClipboardCheck },
  { id: 'bookmarks', label: 'Bookmarks', icon: Bookmark },
  { id: 'help', label: 'Help', icon: HelpCircle },
  { id: 'edit', label: 'Edit & Design', icon: PenTool },
  { id: 'agents', label: 'AI Agents (26)', icon: Bot },
  { id: 'visuals', label: 'Charts & Mind Maps', icon: BarChart3 },
  { id: 'ocr', label: 'OCR & Extract', icon: ScanText },
];

export const PdfStudio: React.FC<PdfStudioProps> = ({
  title,
  content,
  onChange,
  onCreateConvertedDoc,
  aiModel,
}) => {
  const [activeTab, setActiveTab] = useState<StudioTab>('home');
  const [pageNumber, setPageNumber] = useState(1);
  const [zoom, setZoom] = useState(1.1);
  const [searchQuery, setSearchQuery] = useState('');
  const [busy, setBusy] = useState<string | null>(null);
  const [toast, setToast] = useState<{ kind: 'ok' | 'err'; text: string } | null>(null);
  const [undoStack, setUndoStack] = useState<PdfContent[]>([]);
  const [thumbs, setThumbs] = useState<Array<{ page: number; dataUrl: string }>>([]);
  const [showThumbs, setShowThumbs] = useState(true);

  // Home Tab (PDF-XChange-style interactive editing state)
  const [homeTool, setHomeTool] = useState<HomeTool>('edit-all');
  const [homeSidebar, setHomeSidebar] = useState<HomeSidebarPanel>('pages');
  const [homeFullscreen, setHomeFullscreen] = useState(false);
  const [selectedObjectId, setSelectedObjectId] = useState<string | null>(null);
  const [clipboardObj, setClipboardObj] = useState<PdfPageObject | null>(null);
  const [pageTextBoxes, setPageTextBoxes] = useState<PdfTextBoxItem[]>([]);
  const [signModalOpen, setSignModalOpen] = useState(false);
  const [linkModalDraft, setLinkModalDraft] = useState<Partial<PdfPageObject> | null>(null);
  const [snapshotDataUrl, setSnapshotDataUrl] = useState<string | null>(null);
  const [findReplaceOpen, setFindReplaceOpen] = useState(false);
  const [bookmarkModalOpen, setBookmarkModalOpen] = useState(false);
  const [replaceImageTargetId, setReplaceImageTargetId] = useState<string | null>(null);

  // View Tab State (PDF-XChange-style view display controls)
  const [viewSettings, setViewSettings] = useState<PdfViewSettings>(DEFAULT_VIEW_SETTINGS);
  const [viewHistory, setViewHistory] = useState<Array<{ page: number; zoom: number }>>([{ page: 1, zoom: 1.1 }]);
  const [viewHistIdx, setViewHistIdx] = useState(0);
  const [guides, setGuides] = useState<ViewGuide[]>([
    { id: 'g-v-1', axis: 'v', ratio: 0.5 },
    { id: 'g-h-1', axis: 'h', ratio: 0.5 },
  ]);
  const [loupePos, setLoupePos] = useState<{ x: number; y: number; clientX: number; clientY: number } | null>(null);
  const [cursorPt, setCursorPt] = useState<{ xPt: number; yPt: number } | null>(null);
  const [canvasDim, setCanvasDim] = useState<{ w: number; h: number }>({ w: 0, h: 0 });
  const [pageSizePt, setPageSizePt] = useState<{ w: number; h: number }>({ w: 595, h: 842 });
  const [autoscrollPaused, setAutoscrollPaused] = useState(false);
  const [viewportRatio, setViewportRatio] = useState({ x: 0, y: 0, w: 1, h: 1 });
  const contZoomRef = useRef<{ startY: number; startZoom: number } | null>(null);
  const zoomMarqueeRef = useRef<{ startX: number; startY: number } | null>(null);
  const [zoomMarquee, setZoomMarquee] = useState<{ x: number; y: number; w: number; h: number } | null>(null);

  // Comment Tab State (PDF-XChange-style annotations, measure, media & manage comments)
  const [commentStyle, setCommentStyle] = useState<CommentStyleConfig>(DEFAULT_COMMENT_STYLE);
  const [commentFilter, setCommentFilter] = useState<CommentVisibilityFilter>('all');
  const [soundModalOpen, setSoundModalOpen] = useState(false);
  const [add3dModalOpen, setAdd3dModalOpen] = useState(false);
  const [summaryModalOpen, setSummaryModalOpen] = useState(false);
  const [stylesModalOpen, setStylesModalOpen] = useState(false);

  // Toolbars Customization, Quick Find / Quick Launch & Advanced Search Pane
  const [toolbarConfig, setToolbarConfig] = useState<ToolbarConfig>(() => {
    try {
      const saved = localStorage.getItem('smartoffice_pdf_toolbars_v1');
      if (saved) {
        const parsed = JSON.parse(saved) as Partial<ToolbarConfig>;
        return {
          ...DEFAULT_TOOLBAR_CONFIG,
          ...parsed,
          mainTabs: { ...DEFAULT_TOOLBAR_CONFIG.mainTabs, ...(parsed.mainTabs || {}) },
          otherToolbars: { ...DEFAULT_TOOLBAR_CONFIG.otherToolbars, ...(parsed.otherToolbars || {}) },
          documentToolbars: { ...DEFAULT_TOOLBAR_CONFIG.documentToolbars, ...(parsed.documentToolbars || {}) },
        };
      }
    } catch {
      // ignore storage errors
    }
    return DEFAULT_TOOLBAR_CONFIG;
  });
  const [toolbarsMenuOpen, setToolbarsMenuOpen] = useState(false);
  const [customizeToolbarsOpen, setCustomizeToolbarsOpen] = useState(false);
  const [searchPaneOpen, setSearchPaneOpen] = useState(false);
  const [shortcutsModalOpen, setShortcutsModalOpen] = useState(false);

  const updateToolbarConfig = useCallback((next: ToolbarConfig) => {
    setToolbarConfig(next);
    try {
      localStorage.setItem('smartoffice_pdf_toolbars_v1', JSON.stringify(next));
    } catch {
      // ignore storage errors
    }
  }, []);

  // Modals
  const [docCreatorOpen, setDocCreatorOpen] = useState(false);
  const [convertModal, setConvertModal] = useState<ConvertModalType>(null);
  const [docCreatorPrompt, setDocCreatorPrompt] = useState('');
  const [qcOpen, setQcOpen] = useState(false);
  const [qcLoading, setQcLoading] = useState(false);
  const [qcReport, setQcReport] = useState<PdfQualityReport | null>(null);

  // Edit & Design states
  const [stampText, setStampText] = useState('');
  const [stampColor, setStampColor] = useState('#0F172A');
  const [stampSize, setStampSize] = useState(14);
  const [stampX, setStampX] = useState(0.1);
  const [stampY, setStampY] = useState(0.12);
  const [stampBg, setStampBg] = useState('');
  const [watermarkText, setWatermarkText] = useState('CONFIDENTIAL');
  const [headerText, setHeaderText] = useState('');
  const [footerText, setFooterText] = useState('');
  const [borderColor, setBorderColor] = useState('#2563EB');
  const [tintColor, setTintColor] = useState('#F8FAFC');
  const [pageNumFormat, setPageNumFormat] = useState<'short' | 'full' | 'ar'>('full');
  const [drawMode, setDrawMode] = useState<DrawMode>('none');
  const [drawColor, setDrawColor] = useState('#FACC15');
  const [sigDrawing, setSigDrawing] = useState(false);
  const [noteInput, setNoteInput] = useState('');
  const [bookmarkTitle, setBookmarkTitle] = useState('');

  // Organize states
  const [compareResults, setCompareResults] = useState<PdfDiffItem[] | null>(null);
  const [orgModal, setOrgModal] = useState<OrganizeModalType>(null);
  const [selectedPages, setSelectedPages] = useState<number[]>([1]);
  const [dragFromIdx, setDragFromIdx] = useState<number | null>(null);
  const [dragOverIdx, setDragOverIdx] = useState<number | null>(null);
  const [thumbCols, setThumbCols] = useState(5);

  // Forms & Security states
  const [formFields, setFormFields] = useState<FormFieldInfo[]>([]);
  const [formValues, setFormValues] = useState<Record<string, string>>({});
  const [newFieldName, setNewFieldName] = useState('');
  const [newFieldType, setNewFieldType] = useState<'text' | 'checkbox' | 'dropdown' | 'radio'>('text');
  const [newFieldOptions, setNewFieldOptions] = useState('Option A, Option B, Option C');
  const [metadata, setMetadata] = useState({ title: '', author: '', subject: '', keywords: '' });
  const [redactPct, setRedactPct] = useState({ x: 10, y: 20, w: 40, h: 8 });

  // Visual lab seed
  const [visualSeed, setVisualSeed] = useState<VisualLabSeed | null>(null);

  // OCR states
  const [ocrLang, setOcrLang] = useState<'Arabic + English + French' | 'Arabic' | 'English' | 'French'>('Arabic + English + French');
  const [ocrText, setOcrText] = useState('');

  // Refs
  const pdfCanvasRef = useRef<HTMLCanvasElement>(null);
  const overlayCanvasRef = useRef<HTMLCanvasElement>(null);
  const sigCanvasRef = useRef<HTMLCanvasElement>(null);
  const openPdfInputRef = useRef<HTMLInputElement>(null);
  const mergePdfInputRef = useRef<HTMLInputElement>(null);
  const comparePdfInputRef = useRef<HTMLInputElement>(null);
  const replacePageInputRef = useRef<HTMLInputElement>(null);
  const insertImgInputRef = useRef<HTMLInputElement>(null);
  const homeImgInputRef = useRef<HTMLInputElement>(null);
  const insertPdfPagesInputRef = useRef<HTMLInputElement>(null);
  const insertImgPagesInputRef = useRef<HTMLInputElement>(null);
  const insertScannedInputRef = useRef<HTMLInputElement>(null);
  const bgImageInputRef = useRef<HTMLInputElement>(null);
  const attachFileInputRef = useRef<HTMLInputElement>(null);
  const importCommentsInputRef = useRef<HTMLInputElement>(null);
  const convertDocsInputRef = useRef<HTMLInputElement>(null);
  const convertCombineInputRef = useRef<HTMLInputElement>(null);
  const convertImagesInputRef = useRef<HTMLInputElement>(null);
  const viewportScrollRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const handPanRef = useRef<{ x: number; y: number; sl: number; st: number } | null>(null);
  const drawingRef = useRef(false);
  const lastPtRef = useRef<{ x: number; y: number } | null>(null);

  const showNotice = useCallback((kind: 'ok' | 'err', text: string) => {
    setToast({ kind, text });
    setTimeout(() => setToast((prev) => (prev?.text === text ? null : prev)), 4500);
  }, []);

  const pushHistory = useCallback(
    (base: PdfContent, action: string, detail: string): PdfHistoryItem[] => {
      const item: PdfHistoryItem = {
        id: crypto.randomUUID(),
        action,
        detail,
        timestamp: new Date().toLocaleTimeString(),
      };
      return [item, ...(base.history || []).slice(0, 39)];
    },
    []
  );

  const commitPdfChange = useCallback(
    async (
      nextBase64: string,
      action: string,
      detail: string,
      extra?: Partial<PdfContent>
    ) => {
      setUndoStack((prev) => [content, ...prev.slice(0, 14)]);
      let pageCount = content.pageCount || 1;
      let extractedText = extra?.extractedText !== undefined ? extra.extractedText : (content.extractedText || '');
      try {
        const ext = await extractAllPagesText(nextBase64);
        pageCount = ext.pageCount;
        if (extra?.extractedText === undefined) {
          extractedText = ext.combinedText;
        }
      } catch {
        // Keep previous metadata if pdfjs text extraction fails on exotic doc
      }
      onChange({
        ...content,
        ...extra,
        pdfBase64: nextBase64,
        pageCount,
        extractedText,
        history: pushHistory(content, action, detail),
      });
      if (pageNumber > pageCount) setPageNumber(Math.max(1, pageCount));
      showNotice('ok', `${action}: ${detail}`);
      return nextBase64;
    },
    [content, onChange, pageNumber, pushHistory, showNotice]
  );

  // Create blank PDF automatically if document opened completely empty
  useEffect(() => {
    if (!content.pdfBase64) {
      createBlankPdfBase64().then((b64) => {
        onChange({
          ...content,
          pdfBase64: b64,
          fileName: content.fileName || `${title || 'Untitled'}.pdf`,
          pageCount: 1,
          extractedText: '',
          annotations: content.annotations || [],
        });
      });
    }
  }, [content.pdfBase64]);

  const isCanvasTab = (tab: StudioTab) =>
    tab === 'home' ||
    tab === 'view' ||
    tab === 'comment' ||
    tab === 'protect' ||
    tab === 'share' ||
    tab === 'review' ||
    tab === 'bookmarks' ||
    tab === 'help' ||
    tab === 'edit' ||
    tab === 'forms';

  const isInteractiveTab = (tab: StudioTab) =>
    tab === 'home' ||
    tab === 'view' ||
    tab === 'comment' ||
    tab === 'protect' ||
    tab === 'share' ||
    tab === 'review' ||
    tab === 'bookmarks' ||
    tab === 'help';

  // Render active page on canvas
  useEffect(() => {
    if (!content.pdfBase64 || !pdfCanvasRef.current) return;
    if (!isCanvasTab(activeTab)) return;
    if (activeTab === 'view' && viewSettings.layout !== 'single') return;
    let cancelled = false;
    (async () => {
      try {
        const data = base64ToUint8Array(content.pdfBase64);
        const pdf = await pdfjsLib.getDocument({ data }).promise;
        if (cancelled) return;
        const clamped = Math.max(1, Math.min(pdf.numPages, pageNumber));
        const page = await pdf.getPage(clamped);
        const effectiveRot = (page.rotate + (viewSettings.viewRotation || 0)) % 360;
        const vp1 = page.getViewport({ scale: 1, rotation: effectiveRot });
        const vp = page.getViewport({ scale: zoom, rotation: effectiveRot });
        const canvas = pdfCanvasRef.current;
        if (!canvas || cancelled) return;
        canvas.width = Math.max(1, Math.floor(vp.width));
        canvas.height = Math.max(1, Math.floor(vp.height));
        setCanvasDim({ w: canvas.width, h: canvas.height });
        setPageSizePt({ w: vp1.width, h: vp1.height });
        const ctx = canvas.getContext('2d')!;
        if (viewSettings.transparencyGrid) {
          ctx.clearRect(0, 0, canvas.width, canvas.height);
        } else {
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
        }
        await page.render({ canvasContext: ctx, canvas, viewport: vp }).promise;

        // Resize transparent drawing overlay canvas to match
        if (overlayCanvasRef.current) {
          overlayCanvasRef.current.width = canvas.width;
          overlayCanvasRef.current.height = canvas.height;
        }
      } catch (e) {
        if (!cancelled) {
          showNotice('err', `Could not render page: ${e instanceof Error ? e.message : 'invalid PDF'}`);
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [content.pdfBase64, pageNumber, zoom, activeTab, viewSettings.viewRotation, viewSettings.transparencyGrid, viewSettings.layout, showNotice]);

  // Smooth Autoscroll loop
  useEffect(() => {
    if (!viewSettings.autoscroll || autoscrollPaused) return;
    let rafId = 0;
    const tick = () => {
      const el = viewportScrollRef.current;
      if (el) {
        const step = viewSettings.autoscrollSpeed * 0.65;
        el.scrollTop += step;
        if (el.scrollTop + el.clientHeight >= el.scrollHeight - 2 && pageNumber < (content.pageCount || 1)) {
          setPageNumber((p) => Math.min(content.pageCount || 1, p + 1));
          el.scrollTop = 0;
        }
      }
      rafId = requestAnimationFrame(tick);
    };
    rafId = requestAnimationFrame(tick);
    return () => cancelAnimationFrame(rafId);
  }, [viewSettings.autoscroll, autoscrollPaused, viewSettings.autoscrollSpeed, pageNumber, content.pageCount]);

  // View History helpers
  const updateViewSettings = useCallback((patch: Partial<PdfViewSettings>) => {
    setViewSettings((cur) => ({ ...cur, ...patch }));
    if (patch.autoscroll === true) setAutoscrollPaused(false);
  }, []);

  const navigateWithHistory = useCallback(
    (nextPage: number, nextZoom = zoom) => {
      const clampedP = Math.max(1, Math.min(content.pageCount || 1, nextPage));
      const clampedZ = Math.max(0.25, Math.min(4, Number(nextZoom.toFixed(2))));
      setPageNumber(clampedP);
      setZoom(clampedZ);
      setViewHistory((prev) => {
        const base = prev.slice(0, viewHistIdx + 1);
        const last = base[base.length - 1];
        if (last && last.page === clampedP && Math.abs(last.zoom - clampedZ) < 0.01) return base;
        const next = [...base, { page: clampedP, zoom: clampedZ }].slice(-40);
        setViewHistIdx(next.length - 1);
        return next;
      });
    },
    [content.pageCount, zoom, viewHistIdx]
  );

  const handlePrevView = useCallback(() => {
    if (viewHistIdx <= 0) return;
    const targetIdx = viewHistIdx - 1;
    const item = viewHistory[targetIdx];
    if (item) {
      setViewHistIdx(targetIdx);
      setPageNumber(item.page);
      setZoom(item.zoom);
    }
  }, [viewHistIdx, viewHistory]);

  const handleNextView = useCallback(() => {
    if (viewHistIdx >= viewHistory.length - 1) return;
    const targetIdx = viewHistIdx + 1;
    const item = viewHistory[targetIdx];
    if (item) {
      setViewHistIdx(targetIdx);
      setPageNumber(item.page);
      setZoom(item.zoom);
    }
  }, [viewHistIdx, viewHistory]);

  const handleFitVisible = useCallback(() => {
    const el = viewportScrollRef.current;
    if (!el || !pageSizePt.w) return;
    const availW = Math.max(240, el.clientWidth - 28);
    const nextZ = Math.max(0.4, Math.min(3.5, (availW / (pageSizePt.w * 0.88))));
    navigateWithHistory(pageNumber, nextZ);
  }, [navigateWithHistory, pageNumber, pageSizePt.w]);

  const syncViewportRatio = useCallback(() => {
    const el = viewportScrollRef.current;
    if (!el) return;
    const sw = Math.max(1, el.scrollWidth);
    const sh = Math.max(1, el.scrollHeight);
    setViewportRatio({
      x: Math.max(0, Math.min(1, el.scrollLeft / sw)),
      y: Math.max(0, Math.min(1, el.scrollTop / sh)),
      w: Math.max(0.08, Math.min(1, el.clientWidth / sw)),
      h: Math.max(0.08, Math.min(1, el.clientHeight / sh)),
    });
  }, []);

  useEffect(() => {
    syncViewportRatio();
  }, [zoom, canvasDim, pageNumber, syncViewportRatio]);

  // Extract positioned PDF text boxes for Select Text, Edit Text, Web Links & Find highlights
  useEffect(() => {
    if (!content.pdfBase64 || !isInteractiveTab(activeTab)) return;
    let cancelled = false;
    extractPageTextBoxes(content.pdfBase64, pageNumber)
      .then((boxes) => {
        if (!cancelled) setPageTextBoxes(boxes);
      })
      .catch(() => {
        if (!cancelled) setPageTextBoxes([]);
      });
    return () => {
      cancelled = true;
    };
  }, [content.pdfBase64, pageNumber, activeTab]);

  // Render thumbnails lazily when PDF changes
  useEffect(() => {
    if (!content.pdfBase64) return;
    let cancelled = false;
    renderAllThumbnails(content.pdfBase64, 0.22, 36)
      .then((list) => {
        if (!cancelled) setThumbs(list);
      })
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, [content.pdfBase64]);

  // Load metadata & form fields when entering Forms tab
  useEffect(() => {
    if (!content.pdfBase64 || activeTab !== 'forms') return;
    (async () => {
      try {
        const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
        setMetadata({
          title: doc.getTitle() || '',
          author: doc.getAuthor() || '',
          subject: doc.getSubject() || '',
          keywords: doc.getKeywords() || '',
        });
        const fields = await readPdfFormFields(content.pdfBase64);
        setFormFields(fields);
        const map: Record<string, string> = {};
        fields.forEach((f) => {
          map[f.name] = f.value;
        });
        setFormValues(map);
      } catch {
        setFormFields([]);
      }
    })();
  }, [content.pdfBase64, activeTab]);

  // Entities & Tables extracted from text
  const extractedEntities = useMemo(() => {
    const txt = content.extractedText || '';
    const emails = Array.from(new Set(txt.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g) || [])).slice(0, 15);
    const urls = Array.from(new Set(txt.match(/https?:\/\/[^\s)>"']+/g) || [])).slice(0, 15);
    const amounts = Array.from(new Set(txt.match(/(?:[$€£]|DZD|DA|USD|EUR)\s?[\d,.]+|\b[\d,.]+\s?(?:%|M|B|million|billion)\b/gi) || [])).slice(0, 20);
    const dates = Array.from(new Set(txt.match(/\b(?:\d{4}-\d{2}-\d{2}|\d{1,2}\/\d{1,2}\/\d{2,4}|\b(?:19|20)\d{2}\b)/g) || [])).slice(0, 20);
    return { emails, urls, amounts, dates };
  }, [content.extractedText]);

  const detectedTables = useMemo(() => detectTablesFromText(ocrText || content.extractedText || ''), [ocrText, content.extractedText]);

  const searchMatches = useMemo(() => {
    if (!searchQuery.trim() || !content.extractedText) return 0;
    const escaped = searchQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return (content.extractedText.match(new RegExp(escaped, 'gi')) || []).length;
  }, [searchQuery, content.extractedText]);

  const handleUndo = () => {
    if (!undoStack.length) return;
    const [prev, ...rest] = undoStack;
    setUndoStack(rest);
    onChange(prev);
    showNotice('ok', 'Undid last PDF modification.');
  };

  const handleOpenLocalPdf = async (file: File | null) => {
    if (!file) return;
    setBusy('Opening PDF...');
    try {
      const ab = await file.arrayBuffer();
      const b64 = uint8ArrayToBase64(new Uint8Array(ab));
      await commitPdfChange(b64, 'Imported PDF', file.name, { fileName: file.name, annotations: [] });
      setPageNumber(1);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Failed to open PDF.');
    } finally {
      setBusy(null);
    }
  };

  const pageObjects = content.pageObjects || [];
  const selectedObject = useMemo(
    () => pageObjects.find((o) => o.id === selectedObjectId) || null,
    [pageObjects, selectedObjectId]
  );

  const setObjects = useCallback(
    (updater: (prev: PdfPageObject[]) => PdfPageObject[]) => {
      const next = updater(content.pageObjects || []);
      onChange({ ...content, pageObjects: next });
    },
    [content, onChange]
  );

  const handleCreateObject = useCallback(
    (obj: PdfPageObject) => {
      setObjects((prev) => [...prev, obj]);
    },
    [setObjects]
  );

  const handleUpdateObject = useCallback(
    (id: string, patch: Partial<PdfPageObject>) => {
      setObjects((prev) => prev.map((o) => (o.id === id ? { ...o, ...patch } : o)));
    },
    [setObjects]
  );

  const handleDeleteObject = useCallback(
    (id: string) => {
      setObjects((prev) => prev.filter((o) => o.id !== id));
      setSelectedObjectId((cur) => (cur === id ? null : cur));
    },
    [setObjects]
  );

  const handleDuplicateObject = useCallback(
    (id: string) => {
      const src = (content.pageObjects || []).find((o) => o.id === id);
      if (!src) return;
      const copy: PdfPageObject = {
        ...src,
        id: crypto.randomUUID(),
        x: Math.min(0.9, src.x + 0.025),
        y: Math.min(0.9, src.y + 0.025),
        zIndex: (content.pageObjects || []).length + 1,
        createdAt: new Date().toISOString(),
      };
      setObjects((prev) => [...prev, copy]);
      setSelectedObjectId(copy.id);
    },
    [content.pageObjects, setObjects]
  );

  const handleShiftZ = useCallback(
    (id: string, dir: 'up' | 'down') => {
      setObjects((prev) =>
        prev.map((o) =>
          o.id === id ? { ...o, zIndex: Math.max(1, (o.zIndex ?? 1) + (dir === 'up' ? 2 : -2)) } : o
        )
      );
    },
    [setObjects]
  );

  const handleFlattenObjects = useCallback(async () => {
    const list = content.pageObjects || [];
    if (!list.length) return;
    setBusy(`Embedding ${list.length} object(s) into PDF...`);
    try {
      const next = await embedPageObjectsIntoPdf(content.pdfBase64, list);
      await commitPdfChange(next, 'Applied Objects', `Embedded ${list.length} text/image/comment/link object(s).`, {
        pageObjects: [],
      });
      setSelectedObjectId(null);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Failed to embed objects into PDF.');
    } finally {
      setBusy(null);
    }
  }, [content.pageObjects, content.pdfBase64, commitPdfChange, showNotice]);

  const handleExportPdf = async () => {
    if (!content.pdfBase64) return;
    let exportBase64 = content.pdfBase64;
    if ((content.pageObjects || []).length > 0) {
      setBusy('Embedding edits before export...');
      try {
        exportBase64 = await embedPageObjectsIntoPdf(content.pdfBase64, content.pageObjects || []);
      } catch {
        exportBase64 = content.pdfBase64;
      } finally {
        setBusy(null);
      }
    }
    const bytes = base64ToUint8Array(exportBase64);
    triggerBlobDownload(
      new Blob([bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer], { type: 'application/pdf' }),
      content.fileName?.endsWith('.pdf') ? content.fileName : `${title || 'document'}.pdf`
    );
    showNotice('ok', 'PDF exported with all edits and links.');
  };

  const handleAddImageDataUrlAsObject = useCallback(
    (dataUrl: string, kind: 'image' | 'signature' = 'image', targetReplaceId?: string | null) => {
      const img = new Image();
      img.onload = () => {
        if (targetReplaceId) {
          handleUpdateObject(targetReplaceId, { imageDataUrl: dataUrl });
          setSelectedObjectId(targetReplaceId);
          showNotice('ok', 'Image replaced.');
          return;
        }
        const ratio = (img.naturalHeight || 300) / Math.max(1, img.naturalWidth || 400);
        const w = kind === 'signature' ? 0.24 : 0.36;
        const h = Math.max(0.05, Math.min(0.45, w * ratio * 0.75));
        const id = crypto.randomUUID();
        handleCreateObject({
          id,
          page: pageNumber,
          kind,
          x: kind === 'signature' ? 0.66 : 0.32,
          y: kind === 'signature' ? 0.8 : 0.25,
          w,
          h,
          imageDataUrl: dataUrl,
          aspectLock: true,
          opacity: 1,
          zIndex: (content.pageObjects || []).length + 1,
          createdAt: new Date().toISOString(),
        });
        setSelectedObjectId(id);
        setHomeTool(kind === 'signature' ? 'edit-all' : 'edit-image');
        showNotice('ok', `${kind === 'signature' ? 'Signature' : 'Image'} placed — drag & resize freely, then click Apply to embed.`);
      };
      img.onerror = () => showNotice('err', 'Could not load image file.');
      img.src = dataUrl;
    },
    [content.pageObjects, handleCreateObject, handleUpdateObject, pageNumber, showNotice]
  );

  const handlePasteImageFromOs = async () => {
    try {
      if (!navigator.clipboard || !navigator.clipboard.read) {
        throw new Error('Clipboard image read unavailable in this browser.');
      }
      const items = await navigator.clipboard.read();
      for (const item of items) {
        const imgType = item.types.find((t) => t.startsWith('image/'));
        if (imgType) {
          const blob = await item.getType(imgType);
          const r = new FileReader();
          r.onload = () => handleAddImageDataUrlAsObject(String(r.result), 'image');
          r.readAsDataURL(blob);
          return;
        }
      }
      showNotice('err', 'No image found in system clipboard.');
    } catch {
      showNotice('err', 'Clipboard image paste blocked — use Add Image from File instead.');
    }
  };

  const handleCopyPageAsPng = async () => {
    const canvas = pdfCanvasRef.current;
    if (!canvas) return;
    try {
      const blob = await new Promise<Blob | null>((res) => canvas.toBlob(res, 'image/png'));
      if (!blob) throw new Error('No image blob.');
      if (navigator.clipboard && 'ClipboardItem' in window) {
        await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
        showNotice('ok', `Copied page ${pageNumber} image to clipboard.`);
      } else {
        triggerBlobDownload(blob, `page_${pageNumber}.png`);
        showNotice('ok', `Downloaded page ${pageNumber} as PNG.`);
      }
    } catch {
      canvas.toBlob((blob) => {
        if (blob) triggerBlobDownload(blob, `page_${pageNumber}.png`);
      }, 'image/png');
      showNotice('ok', `Downloaded page ${pageNumber} as PNG.`);
    }
  };

  const handleSnapshotRect = (rect: { x: number; y: number; w: number; h: number }) => {
    const src = pdfCanvasRef.current;
    if (!src) return;
    const sx = Math.max(0, Math.floor(rect.x * src.width));
    const sy = Math.max(0, Math.floor(rect.y * src.height));
    const sw = Math.max(10, Math.floor(rect.w * src.width));
    const sh = Math.max(10, Math.floor(rect.h * src.height));
    const out = document.createElement('canvas');
    out.width = sw;
    out.height = sh;
    out.getContext('2d')!.drawImage(src, sx, sy, sw, sh, 0, 0, sw, sh);
    setSnapshotDataUrl(out.toDataURL('image/png'));
    setHomeTool('edit-all');
  };

  const handleAutoDetectWebLinks = () => {
    const urlRx = /(https?:\/\/[^\s,)>"]+|www\.[^\s,)>"]+|[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/gi;
    const existing = new Set((content.pageObjects || []).filter((o) => o.kind === 'link' && o.page === pageNumber).map((o) => o.linkTarget));
    const created: PdfPageObject[] = [];
    for (const tb of pageTextBoxes) {
      const matches = tb.str.match(urlRx);
      if (!matches) continue;
      for (const m of matches) {
        const target = m.includes('@') && !m.startsWith('http') ? `mailto:${m}` : m.startsWith('www.') ? `https://${m}` : m;
        if (existing.has(target)) continue;
        existing.add(target);
        created.push({
          id: crypto.randomUUID(),
          page: pageNumber,
          kind: 'link',
          x: tb.xRatio,
          y: tb.yRatio,
          w: Math.max(0.06, tb.wRatio),
          h: Math.max(0.018, tb.hRatio),
          linkType: 'url',
          linkTarget: target,
          text: m.slice(0, 28),
          borderColor: '#0284C7',
          opacity: 1,
          zIndex: (content.pageObjects || []).length + created.length + 1,
          createdAt: new Date().toISOString(),
        });
      }
    }
    if (!created.length) {
      showNotice('err', `No new web URLs or emails detected on page ${pageNumber}.`);
      return;
    }
    setObjects((prev) => [...prev, ...created]);
    setHomeSidebar('links');
    showNotice('ok', `Detected ${created.length} clickable link(s) on page ${pageNumber}.`);
  };

  const handleFitPage = () => {
    const vp = viewportScrollRef.current;
    const canvas = pdfCanvasRef.current;
    if (!vp || !canvas || !canvas.width || !canvas.height) return;
    const baseW = canvas.width / zoom;
    const baseH = canvas.height / zoom;
    const fitW = (vp.clientWidth - 48) / baseW;
    const fitH = (vp.clientHeight - 48) / baseH;
    setZoom(Math.max(0.4, Math.min(2.6, Number(Math.min(fitW, fitH).toFixed(2)))));
  };

  const handleFitWidth = () => {
    const vp = viewportScrollRef.current;
    const canvas = pdfCanvasRef.current;
    if (!vp || !canvas || !canvas.width) return;
    const baseW = canvas.width / zoom;
    setZoom(Math.max(0.4, Math.min(2.6, Number(((vp.clientWidth - 52) / baseW).toFixed(2)))));
  };

  const handleFindJump = async (q: string) => {
    setSearchQuery(q);
    try {
      const ext = await extractAllPagesText(content.pdfBase64);
      const low = q.toLowerCase();
      const idx = ext.pageTexts.findIndex((t, i) => i >= pageNumber - 1 && t.toLowerCase().includes(low));
      const foundIdx = idx >= 0 ? idx : ext.pageTexts.findIndex((t) => t.toLowerCase().includes(low));
      if (foundIdx >= 0) {
        setPageNumber(foundIdx + 1);
        showNotice('ok', `Found "${q}" on page ${foundIdx + 1}.`);
      } else {
        showNotice('err', `No matches found for "${q}".`);
      }
    } catch {
      // Ignore extraction failure
    }
  };

  const handleReplaceOnPage = (findStr: string, replaceStr: string) => {
    const rx = new RegExp(findStr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
    let objHits = 0;
    const updatedObjs = (content.pageObjects || []).map((o) => {
      if (o.text && rx.test(o.text)) {
        objHits++;
        return { ...o, text: o.text.replace(rx, replaceStr) };
      }
      return o;
    });
    const overlays: PdfPageObject[] = [];
    for (const tb of pageTextBoxes) {
      if (rx.test(tb.str)) {
        overlays.push({
          id: crypto.randomUUID(),
          page: pageNumber,
          kind: 'text',
          x: tb.xRatio,
          y: tb.yRatio,
          w: Math.max(0.14, Math.min(0.95 - tb.xRatio, tb.wRatio + 0.04)),
          h: Math.max(0.032, tb.hRatio + 0.01),
          text: tb.str.replace(rx, replaceStr),
          fontSize: Math.max(8, Math.round(tb.fontSizePt)),
          fontFamily: 'Cairo',
          color: '#0F172A',
          bgColor: '#FFFFFF',
          maskOriginal: true,
          dir: tb.dir,
          align: tb.dir === 'rtl' ? 'right' : 'left',
          opacity: 1,
          zIndex: updatedObjs.length + overlays.length + 1,
          createdAt: new Date().toISOString(),
        });
      }
    }
    if (!objHits && !overlays.length) {
      showNotice('err', `No occurrences of "${findStr}" found on page ${pageNumber}.`);
      return;
    }
    onChange({ ...content, pageObjects: [...updatedObjs, ...overlays] });
    showNotice('ok', `Replaced ${objHits + overlays.length} occurrence(s) on page ${pageNumber}.`);
  };

  // Keyboard shortcuts for Home, View, Comment & Review tab navigation/editing
  useEffect(() => {
    if (!isInteractiveTab(activeTab)) return;
    const onKey = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const inInput =
        target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT' || target.isContentEditable);
      if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        setSearchPaneOpen(true);
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        searchInputRef.current?.focus();
        return;
      }
      if (e.altKey && e.key === 'ArrowLeft') {
        e.preventDefault();
        handlePrevView();
        return;
      }
      if (e.altKey && e.key === 'ArrowRight') {
        e.preventDefault();
        handleNextView();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 't') {
        e.preventDefault();
        setActiveTab('organize');
        setOrgModal('crop');
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'i') {
        e.preventDefault();
        insertPdfPagesInputRef.current?.click();
        return;
      }
      if (inInput) return;
      if (e.key === 'Escape') {
        setSelectedObjectId(null);
        setHomeTool('hand');
        setViewSettings((s) => ({ ...s, zoomTool: 'none', autoscroll: false }));
      } else if ((e.key === 'Delete' || e.key === 'Backspace') && selectedObjectId) {
        e.preventDefault();
        handleDeleteObject(selectedObjectId);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'd' && selectedObjectId) {
        e.preventDefault();
        handleDuplicateObject(selectedObjectId);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c' && selectedObject) {
        setClipboardObj(selectedObject);
        showNotice('ok', `Copied ${selectedObject.kind}.`);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'x' && selectedObject) {
        setClipboardObj(selectedObject);
        handleDeleteObject(selectedObject.id);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'v' && clipboardObj) {
        const copy: PdfPageObject = {
          ...clipboardObj,
          id: crypto.randomUUID(),
          page: pageNumber,
          x: Math.min(0.88, clipboardObj.x + 0.03),
          y: Math.min(0.88, clipboardObj.y + 0.03),
          zIndex: (content.pageObjects || []).length + 1,
          createdAt: new Date().toISOString(),
        };
        handleCreateObject(copy);
        setSelectedObjectId(copy.id);
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [activeTab, selectedObjectId, selectedObject, clipboardObj, pageNumber, content.pageObjects, handleDeleteObject, handleDuplicateObject, handleCreateObject, handlePrevView, handleNextView, showNotice]);

  // Managed Watermarks (Add, Toggle, Delete, Remove All) backed by a clean base PDF snapshot
  const handleAddWatermark = async (opts: {
    text: string;
    color?: string;
    opacity?: number;
    angle?: number;
    fontSize?: number;
  }) => {
    const cleanText = opts.text.trim();
    if (!cleanText) return;
    setBusy(`Applying watermark "${cleanText}"...`);
    try {
      const base = content.watermarkBasePdfBase64 || content.pdfBase64;
      const item: PdfWatermarkItem = {
        id: crypto.randomUUID(),
        text: cleanText,
        color: opts.color || '#64748B',
        opacity: opts.opacity ?? 0.24,
        angle: opts.angle ?? 28,
        fontSize: opts.fontSize ?? 42,
        enabled: true,
        createdAt: new Date().toISOString(),
      };
      const nextItems = [...(content.watermarks || []), item];
      const nextPdf = await rebuildPdfWithWatermarks(base, nextItems);
      await commitPdfChange(nextPdf, 'Watermark', cleanText, {
        watermarks: nextItems,
        watermarkBasePdfBase64: base,
      });
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Failed to apply watermark.');
    } finally {
      setBusy(null);
    }
  };

  const handleToggleWatermark = async (id: string) => {
    const base = content.watermarkBasePdfBase64;
    if (!base) return showNotice('err', 'Watermark base snapshot not found; use Undo to revert.');
    const nextItems = (content.watermarks || []).map((w) => (w.id === id ? { ...w, enabled: !w.enabled } : w));
    setBusy('Updating watermarks...');
    try {
      const nextPdf = await rebuildPdfWithWatermarks(base, nextItems);
      await commitPdfChange(nextPdf, 'Watermarks', 'Toggled watermark visibility.', {
        watermarks: nextItems,
        watermarkBasePdfBase64: base,
      });
    } finally {
      setBusy(null);
    }
  };

  const handleDeleteWatermark = async (id: string) => {
    const base = content.watermarkBasePdfBase64;
    if (!base) return showNotice('err', 'Watermark base snapshot not found; use Undo to revert.');
    const nextItems = (content.watermarks || []).filter((w) => w.id !== id);
    setBusy('Removing watermark...');
    try {
      const nextPdf = await rebuildPdfWithWatermarks(base, nextItems);
      await commitPdfChange(nextPdf, 'Watermarks', 'Deleted watermark.', {
        watermarks: nextItems,
        watermarkBasePdfBase64: nextItems.length ? base : undefined,
      });
    } finally {
      setBusy(null);
    }
  };

  const handleRemoveAllWatermarks = async () => {
    const base = content.watermarkBasePdfBase64;
    if (!base || !(content.watermarks || []).length) {
      return showNotice('err', 'No managed watermarks recorded; use Undo to revert older flattened stamps.');
    }
    setBusy('Removing all watermarks...');
    try {
      await commitPdfChange(base, 'Watermarks Removed', 'Restored document without managed watermarks.', {
        watermarks: [],
        watermarkBasePdfBase64: undefined,
      });
    } finally {
      setBusy(null);
    }
  };

  const handleCropRectOnCanvas = async (rect: { x: number; y: number; w: number; h: number }) => {
    setBusy(`Cropping page ${pageNumber}...`);
    try {
      const { width, height } = await getPdfPageSize(content.pdfBase64, pageNumber);
      const margins = {
        left: Math.max(0, rect.x * width),
        top: Math.max(0, rect.y * height),
        right: Math.max(0, (1 - rect.x - rect.w) * width),
        bottom: Math.max(0, (1 - rect.y - rect.h) * height),
      };
      const next = await cropPdfPages(content.pdfBase64, [pageNumber], margins);
      await commitPdfChange(next, 'Cropped Page', `Applied interactive crop on page ${pageNumber}.`);
      setHomeTool('hand');
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Interactive crop failed.');
    } finally {
      setBusy(null);
    }
  };

  const handleOpenQc = async () => {
    setQcOpen(true);
    setQcLoading(true);
    try {
      const report = await runPdfQualityAudit(content.pdfBase64, content.fileName || `${title}.pdf`);
      setQcReport(report);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Quality audit failed.');
    } finally {
      setQcLoading(false);
    }
  };

  const handleQcAutoFix = async (action: NonNullable<QcIssue['fixAction']>) => {
    setBusy(`Applying fix: ${action}...`);
    try {
      let latestBase64 = content.pdfBase64;
      if (action === 'set-metadata') {
        const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
        doc.setTitle(doc.getTitle() || title || 'Smart PDF Document');
        doc.setAuthor(doc.getAuthor() || 'SmartOffice+ User');
        doc.setProducer('Smart PDF AI');
        latestBase64 = await commitPdfChange(uint8ArrayToBase64(await doc.save()), 'Metadata Fixed', 'Added title & author.');
      } else if (action === 'add-page-numbers') {
        const next = await applyPageNumbers(content.pdfBase64, { format: pageNumFormat });
        latestBase64 = await commitPdfChange(next, 'Page Numbers', 'Applied running pagination.');
      } else if (action === 'compress') {
        const res = await compressPdf(content.pdfBase64, 'balanced');
        latestBase64 = await commitPdfChange(res.pdfBase64, 'Compressed', `${res.ratioPct}% size change (${Math.round(res.afterBytes / 1024)} KB).`);
      } else if (action === 'remove-blanks' && qcReport) {
        const dropSet = new Set([...qcReport.duplicatePages, ...qcReport.blankPages]);
        const keep = Array.from({ length: content.pageCount }, (_, i) => i + 1).filter((p) => !dropSet.has(p));
        if (keep.length > 0 && keep.length < content.pageCount) {
          const next = await extractPageIndices(content.pdfBase64, keep);
          latestBase64 = await commitPdfChange(next, 'Cleaned Pages', `Removed ${dropSet.size} duplicate/blank page(s).`);
        }
      } else if (action === 'run-ocr') {
        setQcOpen(false);
        setActiveTab('ocr');
        return;
      }
      const fresh = await runPdfQualityAudit(latestBase64, content.fileName || `${title}.pdf`);
      setQcReport(fresh);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Auto-fix failed.');
    } finally {
      setBusy(null);
    }
  };

  // Overlay Canvas Drawing (Pen, Highlight, Underline, Strikeout)
  const startOverlayDraw = (e: React.MouseEvent<HTMLCanvasElement>) => {
    if (drawMode === 'none' || !overlayCanvasRef.current) return;
    const rect = overlayCanvasRef.current.getBoundingClientRect();
    const x = (e.clientX - rect.left) * (overlayCanvasRef.current.width / rect.width);
    const y = (e.clientY - rect.top) * (overlayCanvasRef.current.height / rect.height);
    drawingRef.current = true;
    lastPtRef.current = { x, y };
  };

  const moveOverlayDraw = (e: React.MouseEvent<HTMLCanvasElement>) => {
    if (!drawingRef.current || drawMode === 'none' || !overlayCanvasRef.current || !lastPtRef.current) return;
    const ctx = overlayCanvasRef.current.getContext('2d')!;
    const rect = overlayCanvasRef.current.getBoundingClientRect();
    const x = (e.clientX - rect.left) * (overlayCanvasRef.current.width / rect.width);
    const y = (e.clientY - rect.top) * (overlayCanvasRef.current.height / rect.height);

    ctx.save();
    ctx.strokeStyle = drawColor;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    if (drawMode === 'highlight') {
      ctx.globalAlpha = 0.28;
      ctx.lineWidth = 22;
      ctx.beginPath();
      ctx.moveTo(lastPtRef.current.x, lastPtRef.current.y);
      ctx.lineTo(x, lastPtRef.current.y);
      ctx.stroke();
    } else if (drawMode === 'underline' || drawMode === 'strikeout') {
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(lastPtRef.current.x, lastPtRef.current.y);
      ctx.lineTo(x, lastPtRef.current.y);
      ctx.stroke();
    } else {
      ctx.lineWidth = 3.5;
      ctx.beginPath();
      ctx.moveTo(lastPtRef.current.x, lastPtRef.current.y);
      ctx.lineTo(x, y);
      ctx.stroke();
      lastPtRef.current = { x, y };
    }
    ctx.restore();
  };

  const endOverlayDraw = () => {
    drawingRef.current = false;
    lastPtRef.current = null;
  };

  const handleBurnOverlay = async () => {
    const oc = overlayCanvasRef.current;
    if (!oc) return;
    const ctx = oc.getContext('2d')!;
    const pixels = ctx.getImageData(0, 0, oc.width, oc.height).data;
    const hasInk = pixels.some((v, idx) => idx % 4 === 3 && v > 0);
    if (!hasInk) {
      showNotice('err', 'Draw a highlight, underline, strikeout, or freehand stroke first.');
      return;
    }
    setBusy('Burning annotations...');
    try {
      const next = await embedImageDataUrlOnPage(content.pdfBase64, {
        pageNumber,
        dataUrl: oc.toDataURL('image/png'),
        xRatio: 0.5,
        yRatio: 0.5,
        widthRatio: 1.0,
      });
      ctx.clearRect(0, 0, oc.width, oc.height);
      await commitPdfChange(next, 'Annotated Page', `Burned ${drawMode} overlay onto page ${pageNumber}.`);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Failed to burn annotation.');
    } finally {
      setBusy(null);
    }
  };

  const clearOverlay = () => {
    const oc = overlayCanvasRef.current;
    if (oc) oc.getContext('2d')?.clearRect(0, 0, oc.width, oc.height);
  };

  // Signature pad
  const handleSigBurn = async () => {
    const sc = sigCanvasRef.current;
    if (!sc) return;
    setBusy('Embedding signature...');
    try {
      const next = await embedImageDataUrlOnPage(content.pdfBase64, {
        pageNumber,
        dataUrl: sc.toDataURL('image/png'),
        xRatio: 0.78,
        yRatio: 0.86,
        widthRatio: 0.28,
      });
      sc.getContext('2d')?.clearRect(0, 0, sc.width, sc.height);
      await commitPdfChange(next, 'Signed Page', `Embedded signature on page ${pageNumber}.`);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'Failed to embed signature.');
    } finally {
      setBusy(null);
    }
  };

  // Page Operations
  const handleRotatePage = async (idx0: number) => {
    setBusy('Rotating page...');
    try {
      const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
      const p = doc.getPage(idx0);
      p.setRotation(degrees((p.getRotation().angle + 90) % 360));
      await commitPdfChange(uint8ArrayToBase64(await doc.save()), 'Rotated', `Rotated page ${idx0 + 1} by 90°.`);
    } finally {
      setBusy(null);
    }
  };

  const handleDuplicatePage = async (idx0: number) => {
    setBusy('Duplicating page...');
    try {
      const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
      const [copied] = await doc.copyPages(doc, [idx0]);
      doc.insertPage(idx0 + 1, copied);
      await commitPdfChange(uint8ArrayToBase64(await doc.save()), 'Duplicated', `Duplicated page ${idx0 + 1}.`);
    } finally {
      setBusy(null);
    }
  };

  const handleDeletePage = async (idx0: number) => {
    if (content.pageCount <= 1) {
      showNotice('err', 'Cannot delete the last remaining page.');
      return;
    }
    setBusy('Deleting page...');
    try {
      const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
      doc.removePage(idx0);
      await commitPdfChange(uint8ArrayToBase64(await doc.save()), 'Deleted', `Removed page ${idx0 + 1}.`);
    } finally {
      setBusy(null);
    }
  };

  const handleInsertBlankPage = async () => {
    setBusy('Adding blank page...');
    try {
      const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
      const ref = doc.getPage(Math.max(0, Math.min(doc.getPageCount() - 1, pageNumber - 1)));
      const { width, height } = ref.getSize();
      doc.insertPage(pageNumber, [width, height]);
      await commitPdfChange(uint8ArrayToBase64(await doc.save()), 'Inserted Blank', `Added page after page ${pageNumber}.`);
    } finally {
      setBusy(null);
    }
  };

  const handleMergeFiles = async (files: FileList | null) => {
    if (!files || !files.length) return;
    setBusy('Merging PDFs...');
    try {
      const list = [content.pdfBase64];
      for (const f of Array.from(files)) {
        list.push(uint8ArrayToBase64(new Uint8Array(await f.arrayBuffer())));
      }
      const merged = await mergeMultiplePdfs(list);
      await commitPdfChange(merged, 'Merged PDFs', `Merged ${files.length} PDF file(s).`);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'PDF merge failed.');
    } finally {
      setBusy(null);
    }
  };

  const handleCompareFile = async (file: File | null) => {
    if (!file) return;
    setBusy('Comparing PDFs...');
    try {
      const b64B = uint8ArrayToBase64(new Uint8Array(await file.arrayBuffer()));
      const diffs = await compareTwoPdfs(content.pdfBase64, b64B);
      setCompareResults(diffs);
      showNotice('ok', `Compared ${diffs.length} page(s) against "${file.name}".`);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'PDF comparison failed.');
    } finally {
      setBusy(null);
    }
  };

  const handleRunOcr = async () => {
    setBusy('Running multilingual OCR...');
    try {
      const rendered = await renderPageToDataUrl(content.pdfBase64, pageNumber, { scale: 2.0, format: 'png' });
      const resp = await fetch('/api/ai/pdf/ocr', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          imageBase64: rendered.dataUrl.split(',')[1],
          language: ocrLang,
          model: aiModel,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || `OCR failed (${resp.status})`);
      const txt = String(data.text || '').trim();
      setOcrText(txt);
      showNotice('ok', `OCR extracted ${txt.length} characters from page ${pageNumber}.`);
    } catch (e) {
      showNotice('err', e instanceof Error ? e.message : 'OCR failed.');
    } finally {
      setBusy(null);
    }
  };

  const handleExportTablesXlsx = () => {
    if (!detectedTables.length) {
      showNotice('err', 'No tabular rows detected yet. Run OCR or inspect a table page.');
      return;
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(detectedTables), 'ExtractedTable');
    const arr = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    triggerBlobDownload(
      new Blob([arr], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
      `${(content.fileName || 'pdf').replace(/\.pdf$/i, '')}_tables.xlsx`
    );
    showNotice('ok', `Exported ${detectedTables.length} row(s) to Excel.`);
  };

  const handleWorkspaceDocHandoff = async (
    type: 'docx' | 'xlsx' | 'pptx' | 'md',
    newTitle: string,
    data: unknown
  ) => {
    await onCreateConvertedDoc(newTitle, type, data as DocumentContent);
    showNotice('ok', `Created "${newTitle}" in Smart ${type.toUpperCase()}!`);
  };

  return (
    <div className="flex flex-col h-full bg-[#070C17] text-slate-100 overflow-hidden select-none">
      {/* Hidden File Inputs */}
      <input ref={openPdfInputRef} type="file" accept=".pdf" className="hidden" onChange={(e) => { handleOpenLocalPdf(e.target.files?.[0] || null); e.target.value = ''; }} />
      <input ref={mergePdfInputRef} type="file" accept=".pdf" multiple className="hidden" onChange={(e) => { handleMergeFiles(e.target.files); e.target.value = ''; }} />
      <input ref={comparePdfInputRef} type="file" accept=".pdf" className="hidden" onChange={(e) => { handleCompareFile(e.target.files?.[0] || null); e.target.value = ''; }} />
      <input
        ref={replacePageInputRef}
        type="file"
        accept=".pdf"
        className="hidden"
        onChange={async (e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (!f) return;
          setBusy(`Replacing page ${pageNumber}...`);
          try {
            const replB64 = uint8ArrayToBase64(new Uint8Array(await f.arrayBuffer()));
            const next = await replacePdfPageWithPdf(content.pdfBase64, pageNumber, replB64);
            await commitPdfChange(next, 'Replaced Page', `Replaced page ${pageNumber} using "${f.name}".`);
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Replace page failed.');
          } finally {
            setBusy(null);
          }
        }}
      />
      <input
        ref={insertPdfPagesInputRef}
        type="file"
        accept=".pdf"
        className="hidden"
        onChange={async (e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (!f) return;
          setBusy(`Inserting pages from ${f.name}...`);
          try {
            const otherB64 = uint8ArrayToBase64(new Uint8Array(await f.arrayBuffer()));
            const next = await insertPdfFileAt(content.pdfBase64, otherB64, pageNumber);
            await commitPdfChange(next, 'Inserted PDF', `Inserted "${f.name}" after page ${pageNumber}.`);
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Insert PDF pages failed.');
          } finally {
            setBusy(null);
          }
        }}
      />
      <input
        ref={insertImgPagesInputRef}
        type="file"
        accept="image/*"
        multiple
        className="hidden"
        onChange={async (e) => {
          const files = e.target.files;
          if (!files || !files.length) return;
          setBusy(`Converting ${files.length} image(s) to pages...`);
          try {
            const urls: string[] = [];
            for (const f of Array.from(files)) {
              const url = await new Promise<string>((res, rej) => {
                const r = new FileReader();
                r.onload = () => res(String(r.result));
                r.onerror = () => rej(new Error('Failed to read image.'));
                r.readAsDataURL(f);
              });
              urls.push(url);
            }
            const next = await insertImagesAsPdfPages(content.pdfBase64, urls, pageNumber);
            await commitPdfChange(next, 'Inserted Images', `Added ${urls.length} image page(s) after page ${pageNumber}.`);
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Insert image pages failed.');
          } finally {
            setBusy(null);
            e.target.value = '';
          }
        }}
      />
      <input
        ref={convertDocsInputRef}
        type="file"
        multiple
        accept=".txt,.md,.csv,.html,.htm,.xml,.json,.docx,.doc,.xlsx,.xls,.rtf,.svg,.png,.jpg,.jpeg,.webp"
        className="hidden"
        onChange={async (e) => {
          const list = Array.from(e.target.files || []);
          e.target.value = '';
          if (!list.length) return;
          setBusy(`Converting ${list.length} file(s) to PDF...`);
          try {
            const res = await convertFilesToPdfBase64(list);
            const firstBase = list[0].name.replace(/\.[^.]+$/, '') || 'converted';
            await commitPdfChange(res.pdfBase64, 'Converted Files to PDF', res.summary, {
              fileName: `${firstBase}.pdf`,
            });
            setPageNumber(1);
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'File conversion failed.');
          } finally {
            setBusy(null);
          }
        }}
      />
      <input
        ref={convertImagesInputRef}
        type="file"
        multiple
        accept="image/*"
        className="hidden"
        onChange={async (e) => {
          const list = Array.from(e.target.files || []);
          e.target.value = '';
          if (!list.length) return;
          setBusy(`Converting ${list.length} image(s) to PDF...`);
          try {
            const res = await convertFilesToPdfBase64(list);
            const firstBase = list[0].name.replace(/\.[^.]+$/, '') || 'images';
            await commitPdfChange(res.pdfBase64, 'Images to PDF', res.summary, {
              fileName: `${firstBase}.pdf`,
            });
            setPageNumber(1);
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Image to PDF conversion failed.');
          } finally {
            setBusy(null);
          }
        }}
      />
      <input
        ref={convertCombineInputRef}
        type="file"
        multiple
        accept="application/pdf,.pdf"
        className="hidden"
        onChange={async (e) => {
          const list = Array.from(e.target.files || []);
          e.target.value = '';
          if (!list.length) return;
          setBusy(`Combining ${list.length} PDF(s)...`);
          try {
            const b64List: string[] = [];
            for (const f of list) {
              const b64 = await new Promise<string>((res, rej) => {
                const r = new FileReader();
                r.onload = () => res(String(r.result).split(',')[1] || String(r.result));
                r.onerror = () => rej(new Error(`Failed to read ${f.name}`));
                r.readAsDataURL(f);
              });
              b64List.push(b64);
            }
            const merged = await mergeMultiplePdfs(b64List);
            await commitPdfChange(merged, 'Combined PDFs', `Merged ${list.length} PDF file(s).`, {
              fileName: `combined_${Date.now()}.pdf`,
            });
            setPageNumber(1);
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Combining PDFs failed.');
          } finally {
            setBusy(null);
          }
        }}
      />
      <input
        ref={insertScannedInputRef}
        type="file"
        accept="image/*"
        multiple
        capture="environment"
        className="hidden"
        onChange={async (e) => {
          const files = e.target.files;
          if (!files || !files.length) return;
          setBusy(`Enhancing ${files.length} scanned page(s)...`);
          try {
            const urls: string[] = [];
            for (const f of Array.from(files)) {
              const rawUrl = await new Promise<string>((res, rej) => {
                const r = new FileReader();
                r.onload = () => res(String(r.result));
                r.onerror = () => rej(new Error('Failed to read scanned image.'));
                r.readAsDataURL(f);
              });
              const enhanced = await enhanceImageAsScanDataUrl(rawUrl, { grayscale: true, contrast: 1.28, brightness: 1.06 });
              urls.push(enhanced);
            }
            const next = await insertImagesAsPdfPages(content.pdfBase64, urls, pageNumber);
            await commitPdfChange(next, 'Inserted Scanned', `Enhanced & inserted ${urls.length} scanned page(s) after page ${pageNumber}.`);
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Insert scanned pages failed.');
          } finally {
            setBusy(null);
            e.target.value = '';
          }
        }}
      />
      <input
        ref={bgImageInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (!f) return;
          const r = new FileReader();
          r.onload = async () => {
            setBusy('Applying background image...');
            try {
              const next = await applyBackgroundImageToAllPages(content.pdfBase64, String(r.result), 0.22);
              await commitPdfChange(next, 'Background Image', `Applied "${f.name}" to all pages.`);
            } catch (err) {
              showNotice('err', err instanceof Error ? err.message : 'Background image failed.');
            } finally {
              setBusy(null);
            }
          };
          r.readAsDataURL(f);
          e.target.value = '';
        }}
      />
      <input
        ref={attachFileInputRef}
        type="file"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (!f) return;
          const r = new FileReader();
          r.onload = () => {
            const id = crypto.randomUUID();
            handleCreateObject({
              id,
              page: pageNumber,
              kind: 'attachment',
              x: 0.14,
              y: 0.18,
              w: 0.24,
              h: 0.055,
              text: f.name,
              attachmentName: f.name,
              attachmentMime: f.type || 'application/octet-stream',
              attachmentSize: f.size,
              attachmentDataUrl: String(r.result),
              author: commentStyle.author,
              color: commentStyle.strokeColor,
              opacity: commentStyle.opacity,
              zIndex: (content.pageObjects || []).length + 1,
              createdAt: new Date().toISOString(),
            });
            setSelectedObjectId(id);
            showNotice('ok', `Attached "${f.name}" on page ${pageNumber}.`);
          };
          r.readAsDataURL(f);
        }}
      />
      <input
        ref={importCommentsInputRef}
        type="file"
        accept=".json,application/json"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (!f) return;
          const r = new FileReader();
          r.onload = () => {
            try {
              const parsed = JSON.parse(String(r.result)) as {
                pageObjects?: PdfPageObject[];
                annotations?: PdfAnnotation[];
              };
              const incomingObjs = Array.isArray(parsed.pageObjects)
                ? parsed.pageObjects.map((o, i) => ({
                    ...o,
                    id: crypto.randomUUID(),
                    page: Math.max(1, Math.min(content.pageCount || 1, o.page || 1)),
                    zIndex: (content.pageObjects || []).length + i + 1,
                  }))
                : [];
              const incomingAnns = Array.isArray(parsed.annotations)
                ? parsed.annotations.map((a) => ({
                    ...a,
                    id: crypto.randomUUID(),
                    page: Math.max(1, Math.min(content.pageCount || 1, a.page || 1)),
                  }))
                : [];
              onChange({
                ...content,
                pageObjects: [...(content.pageObjects || []), ...incomingObjs],
                annotations: [...incomingAnns, ...(content.annotations || [])],
              });
              showNotice('ok', `Imported ${incomingObjs.length} comment object(s) & ${incomingAnns.length} note(s).`);
            } catch {
              showNotice('err', 'Invalid comments JSON file.');
            }
          };
          r.readAsText(f);
        }}
      />
      <input
        ref={insertImgInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (!f) return;
          const r = new FileReader();
          r.onload = async () => {
            setBusy('Embedding image...');
            try {
              const next = await embedImageDataUrlOnPage(content.pdfBase64, {
                pageNumber,
                dataUrl: String(r.result),
                xRatio: 0.5,
                yRatio: 0.5,
                widthRatio: 0.5,
              });
              await commitPdfChange(next, 'Embedded Image', `${f.name} on page ${pageNumber}.`);
            } finally {
              setBusy(null);
            }
          };
          r.readAsDataURL(f);
          e.target.value = '';
        }}
      />
      <input
        ref={homeImgInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (!f) return;
          const targetId = replaceImageTargetId;
          setReplaceImageTargetId(null);
          const r = new FileReader();
          r.onload = () => handleAddImageDataUrlAsObject(String(r.result), 'image', targetId);
          r.readAsDataURL(f);
          e.target.value = '';
        }}
      />

      {/* Top Studio Header */}
      <header className="px-3 py-2 bg-[#0B1222] border-b border-slate-800 flex flex-wrap items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <div className="w-7 h-7 rounded-lg bg-gradient-to-br from-blue-600 to-indigo-600 flex items-center justify-center text-[11px] font-black text-white shrink-0">
            PDF
          </div>
          <div className="min-w-0">
            <div className="text-xs font-bold text-white truncate max-w-[220px]">{content.fileName || title}</div>
            <div className="text-[10px] text-slate-400">
              {content.pageCount || 1} page(s) • {Math.round(((content.pdfBase64?.length || 0) * 0.75) / 1024)} KB • Arabic RTL Safe
            </div>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            onClick={() => {
              setDocCreatorPrompt('');
              setDocCreatorOpen(true);
            }}
            className="px-2.5 py-1.5 rounded-lg bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-xs font-semibold text-white flex items-center gap-1.5 shadow"
          >
            <Sparkles className="w-3.5 h-3.5" /> AI Create PDF
          </button>
          <button
            onClick={handleOpenQc}
            className="px-2.5 py-1.5 rounded-lg bg-emerald-600/20 hover:bg-emerald-600/35 border border-emerald-500/40 text-xs text-emerald-200 flex items-center gap-1.5"
          >
            <ShieldCheck className="w-3.5 h-3.5" /> QC Report
          </button>
          <button
            onClick={() => openPdfInputRef.current?.click()}
            className="px-2.5 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs text-slate-100 flex items-center gap-1.5"
          >
            <Upload className="w-3.5 h-3.5" /> Open PDF
          </button>
          <button
            onClick={handleUndo}
            disabled={!undoStack.length}
            className="px-2 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 border border-slate-700 text-xs text-slate-200 flex items-center gap-1"
            title="Undo last PDF edit"
          >
            <Undo2 className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={handleExportPdf}
            className="px-3 py-1.5 rounded-lg bg-blue-600/20 hover:bg-blue-600/40 border border-blue-500/40 text-xs font-semibold text-blue-200 flex items-center gap-1.5"
          >
            <Download className="w-3.5 h-3.5" /> Export PDF
          </button>
          <button
            onClick={() => setToolbarsMenuOpen((v) => !v)}
            className={`px-2.5 py-1.5 rounded-lg border text-xs flex items-center gap-1.5 ${
              toolbarsMenuOpen
                ? 'bg-amber-500/20 border-amber-400/70 text-amber-100'
                : 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-200'
            }`}
            title="Show/Hide Main Tabs, Other Main Toolbars, Document Toolbars & Lock settings"
          >
            <SlidersHorizontal className="w-3.5 h-3.5" /> Toolbars
          </button>
        </div>
      </header>

      <PdfToolbarsDropdownMenu
        open={toolbarsMenuOpen}
        config={toolbarConfig}
        onChange={updateToolbarConfig}
        onJumpToTab={(tab) => setActiveTab(tab)}
        onOpenCustomize={() => setCustomizeToolbarsOpen(true)}
        onClose={() => setToolbarsMenuOpen(false)}
      />

      {/* Main Studio Tab Ribbon (right-click for Toolbars menu; can be toggled from View → Window → Document Tabs) */}
      {viewSettings.showTabStrip ? (
        <nav
          onContextMenu={(e) => {
            e.preventDefault();
            setToolbarsMenuOpen((v) => !v);
          }}
          className="px-2 py-1.5 bg-[#09101E] border-b border-slate-800 flex items-center gap-1 overflow-x-auto shrink-0"
          title="Right-click to customize visible tabs and toolbars"
        >
          {TABS.filter((t) => toolbarConfig.mainTabs[t.id] !== false).map((t) => {
            const Icon = t.icon;
            const active = activeTab === t.id;
            return (
              <button
                key={t.id}
                onClick={() => setActiveTab(t.id)}
                className={`px-3 py-1.5 rounded-lg text-xs font-medium flex items-center gap-1.5 whitespace-nowrap transition ${
                  active
                    ? 'bg-blue-600 text-white shadow'
                    : 'text-slate-300 hover:bg-slate-800/80 hover:text-white'
                }`}
              >
                <Icon className="w-3.5 h-3.5" />
                {t.label}
              </button>
            );
          })}
          {busy && (
            <div className="ml-auto flex items-center gap-1.5 text-[11px] text-blue-300 px-2 shrink-0">
              <Loader2 className="w-3.5 h-3.5 animate-spin" /> {busy}
            </div>
          )}
        </nav>
      ) : (
        <div className="px-3 py-1 bg-[#09101E] border-b border-slate-800 flex items-center justify-between text-[11px] shrink-0">
          <button
            onClick={() => updateViewSettings({ showTabStrip: true })}
            className="px-2 py-0.5 rounded bg-slate-800 hover:bg-slate-700 text-sky-300 font-semibold"
          >
            Show Document Tabs
          </button>
          {busy && (
            <span className="flex items-center gap-1.5 text-blue-300">
              <Loader2 className="w-3 h-3 animate-spin" /> {busy}
            </span>
          )}
        </div>
      )}

      {/* Quick Access / Quick Find (Find... & Search...) / Quick Launch Strip */}
      <PdfQuickFindAndToolbarsStrip
        config={toolbarConfig}
        searchOpen={searchPaneOpen}
        canUndo={undoStack.length > 0}
        onNewBlank={() => {
          setActiveTab('convert');
          setConvertModal('blank');
        }}
        onExportPdf={handleExportPdf}
        onUndo={handleUndo}
        onPrint={() => window.print()}
        onClickFind={() => {
          if (!isCanvasTab(activeTab)) setActiveTab('home');
          setTimeout(() => {
            searchInputRef.current?.focus();
            searchInputRef.current?.select();
          }, 40);
        }}
        onToggleSearchPane={() => {
          if (!isCanvasTab(activeTab)) setActiveTab('home');
          setSearchPaneOpen((v) => !v);
        }}
        quickActions={[
          { id: 'home', label: 'Home Tab (Edit Text & Images)', category: 'Tab', run: () => setActiveTab('home') },
          { id: 'view', label: 'View Tab (Zoom, Loupe, Split)', category: 'Tab', run: () => setActiveTab('view') },
          { id: 'comment', label: 'Comment Tab (Markup, Measure, Sound)', category: 'Tab', run: () => setActiveTab('comment') },
          { id: 'protect', label: 'Protect Tab (Sign, Redact, Security)', category: 'Tab', run: () => setActiveTab('protect') },
          { id: 'organize', label: 'Organize Tab (Insert, Crop, Watermark)', category: 'Tab', run: () => setActiveTab('organize') },
          { id: 'convert', label: 'Convert Tab (OCR, Scan, Deskew, Export)', category: 'Tab', run: () => setActiveTab('convert') },
          { id: 'search', label: 'Open Document Search Pane', category: 'Find', run: () => { if (!isCanvasTab(activeTab)) setActiveTab('home'); setSearchPaneOpen(true); } },
          { id: 'sign', label: 'Sign Document', category: 'Protect', run: () => setSignModalOpen(true) },
          { id: 'bookmark', label: 'Add Bookmark on Current Page', category: 'Bookmarks', run: () => setBookmarkModalOpen(true) },
          { id: 'qc', label: 'Run Quality Control Audit', category: 'Review', run: handleOpenQc },
          { id: 'customize', label: 'Customize Toolbars & Tabs...', category: 'UI', run: () => setCustomizeToolbarsOpen(true) },
        ] satisfies QuickLaunchAction[]}
      />

      {/* Toast Notification */}
      {toast && (
        <div
          className={`px-4 py-1.5 text-xs flex items-center gap-2 shrink-0 ${
            toast.kind === 'ok'
              ? 'bg-emerald-600/20 text-emerald-200 border-b border-emerald-500/30'
              : 'bg-red-600/20 text-red-200 border-b border-red-500/30'
          }`}
        >
          {toast.kind === 'ok' ? <CheckCircle2 className="w-3.5 h-3.5" /> : <AlertCircle className="w-3.5 h-3.5" />}
          <span>{toast.text}</span>
          <button onClick={() => setToast(null)} className="ml-auto opacity-70 hover:opacity-100">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Workspace Area */}
      <div className="flex-1 flex overflow-hidden min-h-0">
        {/* === AI AGENTS (26) === */}
        {activeTab === 'agents' && (
          <div className="flex-1 overflow-hidden">
            <PdfAgentsPanel
              fileName={content.fileName || title}
              pageCount={content.pageCount || 1}
              extractedText={content.extractedText || ''}
              aiModel={aiModel}
              onJumpTab={(tab) => setActiveTab(tab)}
              onInsertTextIntoPdf={async (txt) => {
                const next = await embedTextBlockOnPage(content.pdfBase64, {
                  pageNumber,
                  text: txt.slice(0, 600),
                  xRatio: 0.08,
                  yRatio: 0.14,
                  fontSize: 10,
                  bgColor: '#F8FAFC',
                  borderColor: '#2563EB',
                });
                await commitPdfChange(next, 'AI Stamp', `Stamped agent output onto page ${pageNumber}.`);
                setActiveTab('home');
              }}
              onSendToVisualLab={(kind, data) => {
                setVisualSeed({ kind, data });
                setActiveTab('visuals');
              }}
              onCreateWorkspaceDoc={handleWorkspaceDocHandoff}
              onOpenDocCreator={(p) => {
                setDocCreatorPrompt(p || '');
                setDocCreatorOpen(true);
              }}
            />
          </div>
        )}

        {/* === CONVERTER HUB === */}
        {activeTab === 'convert' && (
          <div className="flex-1 flex flex-col overflow-hidden min-h-0">
            <PdfConvertRibbon
              activeTool={homeTool}
              onSelectTool={(t) => {
                setHomeTool(t);
                setActiveTab('home');
              }}
              onOpenModal={setConvertModal}
              onImportScannedImages={() => insertScannedInputRef.current?.click()}
              onOpenAiCreator={() => setDocCreatorOpen(true)}
              onImportImagesToPdf={() => convertImagesInputRef.current?.click()}
              onImportDocsToPdf={() => convertDocsInputRef.current?.click()}
              onCombineMultiplePdfs={() => convertCombineInputRef.current?.click()}
              onExportWord={async () => {
                setBusy('Exporting to MS-Word (.docx)...');
                try {
                  const res = await convertPdfToFormat(content.pdfBase64, content.fileName || title || 'document', 'docx');
                  triggerBlobDownload(res.blob, res.filename);
                  showNotice('ok', res.note || `Exported ${res.filename}`);
                } catch (err) {
                  showNotice('err', err instanceof Error ? err.message : 'Word export failed.');
                } finally {
                  setBusy(null);
                }
              }}
              onExportExcel={async () => {
                setBusy('Exporting to MS-Excel (.xlsx)...');
                try {
                  const res = await convertPdfToFormat(content.pdfBase64, content.fileName || title || 'document', 'xlsx');
                  triggerBlobDownload(res.blob, res.filename);
                  showNotice('ok', res.note || `Exported ${res.filename}`);
                } catch (err) {
                  showNotice('err', err instanceof Error ? err.message : 'Excel export failed.');
                } finally {
                  setBusy(null);
                }
              }}
              onExportPowerPoint={async () => {
                setBusy('Exporting to MS-PowerPoint (.pptx)...');
                try {
                  const res = await convertPdfToFormat(content.pdfBase64, content.fileName || title || 'document', 'pptx');
                  triggerBlobDownload(res.blob, res.filename);
                  showNotice('ok', res.note || `Exported ${res.filename}`);
                } catch (err) {
                  showNotice('err', err instanceof Error ? err.message : 'PowerPoint export failed.');
                } finally {
                  setBusy(null);
                }
              }}
            />
            <div className="flex-1 overflow-hidden min-h-0">
              <PdfConverterHub
                pdfBase64={content.pdfBase64}
                fileName={content.fileName || title}
                activePage={pageNumber}
                onReplaceActivePdf={async (b64, name, note) => {
                  await commitPdfChange(b64, 'Converted to PDF', note, { fileName: name });
                  setPageNumber(1);
                  setActiveTab('home');
                }}
                onCreateWorkspaceDoc={handleWorkspaceDocHandoff}
              />
            </div>
          </div>
        )}

        {/* === VISUAL LAB (Charts, Diagrams, Mind Maps, SVG Covers) === */}
        {activeTab === 'visuals' && (
          <div className="flex-1 overflow-hidden">
            <PdfVisualLab
              seed={visualSeed}
              activePage={pageNumber}
              onEmbedDataUrlIntoPdf={async (dataUrl, label, widthRatio) => {
                const next = await embedImageDataUrlOnPage(content.pdfBase64, {
                  pageNumber,
                  dataUrl,
                  xRatio: 0.5,
                  yRatio: 0.5,
                  widthRatio: widthRatio ?? 0.78,
                });
                await commitPdfChange(next, 'Embedded Visual', `${label} on page ${pageNumber}.`);
                setActiveTab('home');
              }}
            />
          </div>
        )}

        {/* === ORGANIZE TAB (PDF-XChange-Style Ribbon + Multi-Select Drag-and-Drop Grid) === */}
        {activeTab === 'organize' && (
          <div className="flex-1 flex flex-col overflow-hidden bg-[#090F1D]">
            <PdfOrganizeRibbon
              selectedCount={selectedPages.length}
              pageCount={content.pageCount || 1}
              onJumpHomeTool={(tool) => {
                setHomeTool(tool);
                setActiveTab('home');
              }}
              onOpenModal={(m) => setOrgModal(m)}
              onInsertPdfFile={() => insertPdfPagesInputRef.current?.click()}
              onInsertImagesAsPages={() => insertImgPagesInputRef.current?.click()}
              onInsertScannedPages={() => {
                showNotice('ok', 'Select camera or scanner image(s) to enhance as grayscale PDF pages.');
                insertScannedInputRef.current?.click();
              }}
              onDeleteSelected={async () => {
                const targets = selectedPages.length ? selectedPages : [pageNumber];
                setBusy('Deleting pages...');
                try {
                  const next = await deletePdfPages(content.pdfBase64, targets);
                  await commitPdfChange(next, 'Deleted Pages', `Removed page(s) ${targets.join(', ')}.`);
                  setSelectedPages([1]);
                } catch (e) {
                  showNotice('err', e instanceof Error ? e.message : 'Delete failed.');
                } finally {
                  setBusy(null);
                }
              }}
              onDeleteOddEven={async (parity) => {
                const total = content.pageCount || 1;
                const targets = Array.from({ length: total }, (_, i) => i + 1).filter((p) =>
                  parity === 'odd' ? p % 2 === 1 : p % 2 === 0
                );
                setBusy(`Deleting ${parity} pages...`);
                try {
                  const next = await deletePdfPages(content.pdfBase64, targets);
                  await commitPdfChange(next, `Deleted ${parity}`, `Removed ${targets.length} ${parity} page(s).`);
                  setSelectedPages([1]);
                } catch (e) {
                  showNotice('err', e instanceof Error ? e.message : 'Delete failed.');
                } finally {
                  setBusy(null);
                }
              }}
              onDeleteBlanksDuplicates={async () => {
                setBusy('Scanning blank/duplicate pages...');
                try {
                  const rep = await runPdfQualityAudit(content.pdfBase64, content.fileName || title);
                  const drop = new Set([...rep.blankPages, ...rep.duplicatePages]);
                  if (!drop.size) {
                    showNotice('ok', 'No blank or duplicate pages found.');
                    return;
                  }
                  const keep = Array.from({ length: content.pageCount }, (_, i) => i + 1).filter((p) => !drop.has(p));
                  if (!keep.length) {
                    showNotice('err', 'All pages appear blank/empty (cannot remove every page).');
                    return;
                  }
                  const next = await extractPageIndices(content.pdfBase64, keep);
                  await commitPdfChange(next, 'Cleaned Pages', `Removed ${drop.size} blank/duplicate page(s).`);
                  setSelectedPages([1]);
                } finally {
                  setBusy(null);
                }
              }}
              onMergePdfFiles={() => mergePdfInputRef.current?.click()}
              onSplitSinglePages={async () => {
                setBusy('Splitting PDF into single pages...');
                try {
                  const chunks = await splitPdfIntoChunks(content.pdfBase64, 1);
                  const baseName = (content.fileName || 'document').replace(/\.pdf$/i, '');
                  chunks.forEach((ch, idx) => {
                    setTimeout(() => {
                      const bytes = base64ToUint8Array(ch.pdfBase64);
                      triggerBlobDownload(
                        new Blob([bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer], { type: 'application/pdf' }),
                        `${baseName}_${ch.label}.pdf`
                      );
                    }, idx * 180);
                  });
                  showNotice('ok', `Exported ${chunks.length} individual PDF file(s).`);
                } finally {
                  setBusy(null);
                }
              }}
              onDuplicateSelected={async () => {
                const targets = selectedPages.length ? selectedPages : [pageNumber];
                setBusy('Duplicating pages...');
                try {
                  const next = await duplicatePdfPages(content.pdfBase64, targets, 1);
                  await commitPdfChange(next, 'Duplicated Pages', `Duplicated page(s) ${targets.join(', ')}.`);
                } finally {
                  setBusy(null);
                }
              }}
              onReplacePageFile={() => replacePageInputRef.current?.click()}
              onActivateCropTool={() => {
                setHomeTool('crop-page');
                setActiveTab('home');
                showNotice('ok', 'Drag a rectangle on the page to crop it.');
              }}
              onRemoveCroppedContent={async () => {
                setBusy('Removing cropped-out content...');
                try {
                  const res = await removeCroppedContent(content.pdfBase64);
                  if (res.croppedCount === 0) {
                    showNotice('ok', 'No cropped margins detected on any page.');
                    return;
                  }
                  await commitPdfChange(
                    res.pdfBase64,
                    'Removed Cropped Content',
                    `Permanently trimmed ${res.croppedCount} cropped page(s) (rasterized to crop box).`
                  );
                } catch (e) {
                  showNotice('err', e instanceof Error ? e.message : 'Failed to remove cropped content.');
                } finally {
                  setBusy(null);
                }
              }}
              onResetCrop={async () => {
                setBusy('Resetting crop boxes...');
                try {
                  const all = Array.from({ length: content.pageCount || 1 }, (_, i) => i + 1);
                  const next = await resetPdfCropBoxes(content.pdfBase64, all);
                  await commitPdfChange(next, 'Reset Crop', 'Restored original media boxes.');
                } finally {
                  setBusy(null);
                }
              }}
              onRemoveAllWatermarks={handleRemoveAllWatermarks}
              onQuickWatermark={(txt) => handleAddWatermark({ text: txt })}
              onAddBackgroundImage={() => bgImageInputRef.current?.click()}
              onRepairPdf={async () => {
                setBusy('Repairing xref...');
                try {
                  const res = await repairPdf(content.pdfBase64);
                  await commitPdfChange(res.pdfBase64, 'Repaired PDF', res.message);
                } catch (e) {
                  showNotice('err', e instanceof Error ? e.message : 'Repair failed.');
                } finally {
                  setBusy(null);
                }
              }}
              onComparePdf={() => comparePdfInputRef.current?.click()}
              onEnhanceScan={async () => {
                setBusy('Enhancing scan...');
                try {
                  const next = await enhanceScannedPage(content.pdfBase64, pageNumber, { grayscale: true, contrast: 1.3 });
                  await commitPdfChange(next, 'Scan Enhanced', `Grayscale + contrast boost on page ${pageNumber}.`);
                } catch (e) {
                  showNotice('err', e instanceof Error ? e.message : 'Scan enhancement failed.');
                } finally {
                  setBusy(null);
                }
              }}
              onReversePages={async () => {
                setBusy('Reversing page order...');
                try {
                  const next = await reversePdfPages(content.pdfBase64);
                  await commitPdfChange(next, 'Reversed Pages', `Reversed all ${content.pageCount} page(s).`);
                } finally {
                  setBusy(null);
                }
              }}
            />

            {/* Multi-select & Grid Control Bar */}
            <div className="px-4 py-1.5 bg-[#0B1222]/90 border-b border-slate-800 flex flex-wrap items-center justify-between gap-2 text-[11px]">
              <div className="flex flex-wrap items-center gap-1.5">
                <span className="font-semibold text-slate-300">
                  Selected: <span className="text-sky-300">{selectedPages.length}</span> / {content.pageCount || 1}
                </span>
                <button onClick={() => setSelectedPages(Array.from({ length: content.pageCount || 1 }, (_, i) => i + 1))} className="px-2 py-0.5 rounded bg-slate-800 hover:bg-slate-700">All</button>
                <button onClick={() => setSelectedPages(Array.from({ length: content.pageCount || 1 }, (_, i) => i + 1).filter((p) => p % 2 === 1))} className="px-2 py-0.5 rounded bg-slate-800 hover:bg-slate-700">Odd</button>
                <button onClick={() => setSelectedPages(Array.from({ length: content.pageCount || 1 }, (_, i) => i + 1).filter((p) => p % 2 === 0))} className="px-2 py-0.5 rounded bg-slate-800 hover:bg-slate-700">Even</button>
                <button onClick={() => setSelectedPages([])} className="px-2 py-0.5 rounded bg-slate-800 hover:bg-slate-700 text-slate-400">Clear</button>
                <span className="text-slate-500 ml-2 hidden sm:inline">Drag any page card to reorder • Ctrl+Click to multi-select</span>
              </div>
              <div className="flex items-center gap-2">
                <span className="text-slate-400">Grid:</span>
                <input type="range" min={3} max={7} value={thumbCols} onChange={(e) => setThumbCols(Number(e.target.value))} className="w-20 accent-blue-500" />
              </div>
            </div>

            <main className="flex-1 overflow-y-auto p-4 space-y-4">
              {compareResults && (
                <div className="bg-slate-900 border border-purple-500/40 rounded-xl p-3 space-y-2">
                  <div className="flex items-center justify-between text-xs font-semibold text-purple-200">
                    <span>PDF Comparison Results ({compareResults.length} pages)</span>
                    <button onClick={() => setCompareResults(null)}><X className="w-4 h-4" /></button>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2 max-h-48 overflow-y-auto">
                    {compareResults.map((d) => (
                      <div key={d.page} className="bg-slate-950 border border-slate-800 rounded-lg p-2 text-[11px]">
                        <div className="font-bold text-white">Page {d.page} — <span className={d.status === 'same' ? 'text-emerald-400' : 'text-amber-400'}>{d.status}</span></div>
                        <div className="text-slate-400">{d.summary}</div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              <div
                className="grid gap-4"
                style={{ gridTemplateColumns: `repeat(${thumbCols}, minmax(0, 1fr))` }}
              >
                {thumbs.map((t, idx) => {
                  const isSel = selectedPages.includes(t.page);
                  const isOver = dragOverIdx === idx && dragFromIdx !== idx;
                  return (
                    <div
                      key={t.page}
                      draggable
                      onDragStart={() => setDragFromIdx(idx)}
                      onDragOver={(e) => {
                        e.preventDefault();
                        if (dragOverIdx !== idx) setDragOverIdx(idx);
                      }}
                      onDragLeave={() => setDragOverIdx((cur) => (cur === idx ? null : cur))}
                      onDrop={async (e) => {
                        e.preventDefault();
                        const from = dragFromIdx;
                        setDragFromIdx(null);
                        setDragOverIdx(null);
                        if (from === null || from === idx) return;
                        setBusy('Reordering pages...');
                        try {
                          const next = await reorderPdfPage(content.pdfBase64, from, idx);
                          await commitPdfChange(next, 'Reordered', `Moved page ${from + 1} to position ${idx + 1}.`);
                          setSelectedPages([idx + 1]);
                        } finally {
                          setBusy(null);
                        }
                      }}
                      onDragEnd={() => {
                        setDragFromIdx(null);
                        setDragOverIdx(null);
                      }}
                      onClick={(e) => {
                        setPageNumber(t.page);
                        if (e.ctrlKey || e.metaKey) {
                          setSelectedPages((prev) =>
                            prev.includes(t.page) ? prev.filter((p) => p !== t.page) : [...prev, t.page].sort((a, b) => a - b)
                          );
                        } else {
                          setSelectedPages([t.page]);
                        }
                      }}
                      className={`relative bg-slate-900/85 border rounded-xl p-2 flex flex-col gap-2 cursor-grab active:cursor-grabbing transition ${
                        isOver
                          ? 'border-amber-400 ring-2 ring-amber-400/50 scale-[1.02]'
                          : isSel
                            ? 'border-blue-500 ring-1 ring-blue-500/40 bg-blue-950/25'
                            : 'border-slate-800 hover:border-slate-600'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={isSel}
                        onClick={(e) => e.stopPropagation()}
                        onChange={(e) => {
                          setSelectedPages((prev) =>
                            e.target.checked
                              ? Array.from(new Set([...prev, t.page])).sort((a, b) => a - b)
                              : prev.filter((p) => p !== t.page)
                          );
                        }}
                        className="w-3.5 h-3.5 absolute top-3 left-3 accent-blue-500 z-10 cursor-pointer"
                      />
                      <button
                        type="button"
                        onDoubleClick={(e) => {
                          e.stopPropagation();
                          setPageNumber(t.page);
                          setActiveTab('home');
                        }}
                        className="bg-white rounded-lg overflow-hidden aspect-[3/4] flex items-center justify-center"
                        title="Double-click to open in Home editor"
                      >
                        <img src={t.dataUrl} alt={`Page ${t.page}`} draggable={false} className="w-full h-full object-contain" />
                      </button>
                      <div className="flex items-center justify-between text-[11px] font-semibold text-slate-300">
                        <span>Page {t.page}</span>
                        <div className="flex items-center gap-0.5" onClick={(e) => e.stopPropagation()}>
                          <button onClick={() => reorderPdfPage(content.pdfBase64, idx, Math.max(0, idx - 1)).then((b) => commitPdfChange(b, 'Reordered', `Moved page ${idx + 1} up.`))} disabled={idx === 0} className="p-1 hover:bg-slate-800 rounded disabled:opacity-30" title="Move Up"><ArrowUp className="w-3 h-3" /></button>
                          <button onClick={() => reorderPdfPage(content.pdfBase64, idx, Math.min(thumbs.length - 1, idx + 1)).then((b) => commitPdfChange(b, 'Reordered', `Moved page ${idx + 1} down.`))} disabled={idx === thumbs.length - 1} className="p-1 hover:bg-slate-800 rounded disabled:opacity-30" title="Move Down"><ArrowDown className="w-3 h-3" /></button>
                          <button onClick={() => handleRotatePage(idx)} className="p-1 hover:bg-slate-800 rounded" title="Rotate 90°"><RotateCw className="w-3 h-3" /></button>
                          <button onClick={() => handleDuplicatePage(idx)} className="p-1 hover:bg-slate-800 rounded" title="Duplicate"><Copy className="w-3 h-3" /></button>
                          <button onClick={() => handleDeletePage(idx)} className="p-1 hover:bg-red-900/50 text-red-400 rounded" title="Delete"><Trash2 className="w-3 h-3" /></button>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </main>
          </div>
        )}

        {/* === OCR & EXTRACT TAB === */}
        {activeTab === 'ocr' && (
          <div className="flex-1 overflow-y-auto bg-[#090F1D] p-4 grid grid-cols-1 lg:grid-cols-2 gap-4">
            <div className="bg-slate-900/70 border border-slate-800 rounded-2xl p-4 flex flex-col gap-3">
              <div className="flex items-center justify-between flex-wrap gap-2">
                <h3 className="text-sm font-bold text-white flex items-center gap-2">
                  <ScanText className="w-4 h-4 text-blue-400" /> Multilingual OCR (Page {pageNumber})
                </h3>
                <select value={ocrLang} onChange={(e) => setOcrLang(e.target.value as typeof ocrLang)} className="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1 text-xs">
                  <option>Arabic + English + French</option>
                  <option>Arabic</option>
                  <option>English</option>
                  <option>French</option>
                </select>
              </div>
              <div className="flex flex-wrap gap-2">
                <button onClick={handleRunOcr} disabled={Boolean(busy)} className="px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 text-xs font-semibold text-white">
                  Run OCR on Page {pageNumber}
                </button>
                <button
                  onClick={async () => {
                    if (!ocrText.trim()) return;
                    const next = await embedTextBlockOnPage(content.pdfBase64, {
                      pageNumber,
                      text: ocrText.slice(0, 1000),
                      xRatio: 0.05,
                      yRatio: 0.05,
                      fontSize: 8,
                      color: '#0F172A',
                      opacity: 0.04, // Searchable faint layer overlay note
                    });
                    await commitPdfChange(next, 'OCR Embedded', `Attached OCR text from page ${pageNumber}.`, {
                      extractedText: `${content.extractedText}\n\n[OCR Page ${pageNumber}]\n${ocrText}`,
                    });
                  }}
                  disabled={!ocrText.trim()}
                  className="px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-xs text-slate-100"
                >
                  Save OCR to Document Index
                </button>
              </div>
              <textarea
                rows={12}
                value={ocrText}
                onChange={(e) => setOcrText(e.target.value)}
                placeholder="OCR extracted text will appear here (supports Arabic RTL, English, French)..."
                className="flex-1 bg-slate-950 border border-slate-700 rounded-xl p-3 text-xs text-slate-100"
                dir="auto"
              />
            </div>

            <div className="space-y-4">
              <div className="bg-slate-900/70 border border-slate-800 rounded-2xl p-4 space-y-2.5">
                <div className="flex items-center justify-between">
                  <h3 className="text-sm font-bold text-white flex items-center gap-2">
                    <Table2 className="w-4 h-4 text-emerald-400" /> Heuristic Table Extractor ({detectedTables.length} rows)
                  </h3>
                  <div className="flex flex-wrap gap-1.5">
                    <button onClick={handleExportTablesXlsx} className="px-2 py-1 rounded-lg bg-emerald-600/20 border border-emerald-500/40 text-[11px] text-emerald-200">XLSX</button>
                    <button
                      onClick={() => {
                        if (!detectedTables.length) return showNotice('err', 'No table rows detected.');
                        const csv = '\uFEFF' + detectedTables.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(',')).join('\r\n');
                        triggerBlobDownload(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `${(content.fileName || 'pdf').replace(/\.pdf$/i, '')}_tables.csv`);
                        showNotice('ok', `Exported ${detectedTables.length} row(s) to CSV.`);
                      }}
                      className="px-2 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-700 text-[11px] text-slate-200"
                    >
                      CSV
                    </button>
                    <button
                      onClick={() => {
                        if (!detectedTables.length) return showNotice('err', 'No table rows detected.');
                        triggerBlobDownload(new Blob([JSON.stringify({ rows: detectedTables }, null, 2)], { type: 'application/json' }), `${(content.fileName || 'pdf').replace(/\.pdf$/i, '')}_tables.json`);
                        showNotice('ok', `Exported ${detectedTables.length} row(s) to JSON.`);
                      }}
                      className="px-2 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-700 text-[11px] text-slate-200"
                    >
                      JSON
                    </button>
                    <button
                      onClick={async () => {
                        if (!detectedTables.length) return showNotice('err', 'No rows detected.');
                        const cols = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
                        const cells: Record<string, { raw: string; bold?: boolean }> = {};
                        detectedTables.slice(0, 120).forEach((row, r) => {
                          row.slice(0, 18).forEach((val, c) => {
                            cells[`${cols[c]}${r + 1}`] = { raw: val, bold: r === 0 };
                          });
                        });
                        await handleWorkspaceDocHandoff('xlsx', `${(content.fileName || 'PDF').replace(/\.pdf$/i, '')} Tables`, {
                          activeSheetIndex: 0,
                          sheets: [{ id: 's1', name: 'Tables', cells, charts: [] }],
                        });
                      }}
                      className="px-2.5 py-1 rounded-lg bg-blue-600/20 border border-blue-500/40 text-[11px] text-blue-200"
                    >
                      Smart Sheets
                    </button>
                  </div>
                </div>
                <div className="max-h-48 overflow-auto bg-slate-950 border border-slate-800 rounded-lg p-2 text-[11px]">
                  {detectedTables.length === 0 ? (
                    <span className="text-slate-500">No tab/pipe/multi-space table rows found yet. Try the PDF Tables AI Agent for unstructured tables.</span>
                  ) : (
                    <table className="w-full text-left">
                      <tbody>
                        {detectedTables.slice(0, 20).map((r, ri) => (
                          <tr key={ri} className="border-b border-slate-800">
                            {r.slice(0, 6).map((c, ci) => (
                              <td key={ci} className="px-1.5 py-1 text-slate-300">{c}</td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                </div>
              </div>

              <div className="bg-slate-900/70 border border-slate-800 rounded-2xl p-4 space-y-2 text-xs">
                <h3 className="text-sm font-bold text-white">Extracted Entities</h3>
                <div><strong className="text-blue-300">Emails:</strong> <span className="text-slate-300">{extractedEntities.emails.join(', ') || 'None'}</span></div>
                <div><strong className="text-emerald-300">Amounts / %:</strong> <span className="text-slate-300">{extractedEntities.amounts.join(', ') || 'None'}</span></div>
                <div><strong className="text-amber-300">Dates:</strong> <span className="text-slate-300">{extractedEntities.dates.join(', ') || 'None'}</span></div>
                <div><strong className="text-purple-300">URLs:</strong> <span className="text-slate-300 break-all">{extractedEntities.urls.join(', ') || 'None'}</span></div>
              </div>
            </div>
          </div>
        )}

        {/* === LIVE PDF CANVAS WORKSPACE (Home, View, Comment, Protect, Share, Review, Bookmarks, Help, Edit, Forms) === */}
        {isCanvasTab(activeTab) && (
          <div className="flex-1 flex flex-col overflow-hidden min-h-0">
            {/* Protect Ribbon */}
            {activeTab === 'protect' && (
              <PdfProtectRibbon
                activeTool={homeTool}
                onSelectTool={(t) => {
                  setHomeTool(t);
                  if (t === 'hand' || t === 'select-text') setSelectedObjectId(null);
                }}
                objectsCount={(content.pageObjects || []).length}
                onOpenSign={() => setSignModalOpen(true)}
                onOpenSecurityForm={() => setActiveTab('forms')}
                onOpenWatermark={() => {
                  setActiveTab('organize');
                  setOrgModal('watermark');
                }}
                onFlattenAll={handleFlattenObjects}
                onRunQcAudit={handleOpenQc}
                onOpenCompress={() => {
                  setActiveTab('organize');
                  setOrgModal('compress');
                }}
              />
            )}

            {/* Share Ribbon */}
            {activeTab === 'share' && (
              <PdfShareRibbon
                onDownloadPdf={handleExportPdf}
                onPrintPdf={() => window.print()}
                onCopyPagePng={handleCopyPageAsPng}
                onExportWord={async () => {
                  setBusy('Exporting Word (.docx)...');
                  try {
                    const res = await convertPdfToFormat(content.pdfBase64, content.fileName || title || 'document', 'docx');
                    triggerBlobDownload(res.blob, res.filename);
                    showNotice('ok', res.note || `Exported ${res.filename}`);
                  } finally {
                    setBusy(null);
                  }
                }}
                onExportExcel={async () => {
                  setBusy('Exporting Excel (.xlsx)...');
                  try {
                    const res = await convertPdfToFormat(content.pdfBase64, content.fileName || title || 'document', 'xlsx');
                    triggerBlobDownload(res.blob, res.filename);
                    showNotice('ok', res.note || `Exported ${res.filename}`);
                  } finally {
                    setBusy(null);
                  }
                }}
                onExportPowerPoint={async () => {
                  setBusy('Exporting Slides (.pptx)...');
                  try {
                    const res = await convertPdfToFormat(content.pdfBase64, content.fileName || title || 'document', 'pptx');
                    triggerBlobDownload(res.blob, res.filename);
                    showNotice('ok', res.note || `Exported ${res.filename}`);
                  } finally {
                    setBusy(null);
                  }
                }}
                onExportImages={() => {
                  setActiveTab('convert');
                  setConvertModal('export-images');
                }}
                onExportCommentsJson={() => {
                  const payload = {
                    fileName: content.fileName || title || 'document.pdf',
                    exportedAt: new Date().toISOString(),
                    pageObjects: pageObjects.filter((o) => o.kind !== 'image' && o.kind !== 'signature' && o.kind !== 'link'),
                    annotations: content.annotations || [],
                  };
                  triggerBlobDownload(
                    new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' }),
                    `${(content.fileName || title || 'document').replace(/\.pdf$/i, '')}_comments.json`
                  );
                  showNotice('ok', 'Exported comments JSON.');
                }}
                onOpenCommentsSummary={() => setSummaryModalOpen(true)}
              />
            )}

            {/* Review Ribbon */}
            {activeTab === 'review' && (
              <PdfReviewRibbon
                activeTool={homeTool}
                onSelectTool={(t) => setHomeTool(t)}
                onToggleCommentsList={() => {
                  setHomeFullscreen(false);
                  setHomeSidebar('comments');
                }}
                onOpenCommentsSummary={() => setSummaryModalOpen(true)}
                onComparePdfs={() => comparePdfInputRef.current?.click()}
                onRunQcAudit={handleOpenQc}
                onToggleSearchPane={() => setSearchPaneOpen((v) => !v)}
                onOpenFindReplace={() => setFindReplaceOpen(true)}
              />
            )}

            {/* Bookmarks Ribbon */}
            {activeTab === 'bookmarks' && (
              <PdfBookmarksRibbon
                pageNumber={pageNumber}
                bookmarksCount={(content.bookmarks || []).length}
                onAddBookmark={() => setBookmarkModalOpen(true)}
                onOpenBookmarksPane={() => {
                  setHomeFullscreen(false);
                  setHomeSidebar('bookmarks');
                }}
                onAutoBuildBookmarks={async () => {
                  setBusy('Scanning headings for bookmarks...');
                  try {
                    const extracted = await extractAllPagesText(content.pdfBase64);
                    const generated: PdfBookmark[] = extracted.pageTexts.map((txt, idx) => {
                      const firstLine = (txt || '')
                        .split(/\r?\n/)
                        .map((l) => l.trim())
                        .find((l) => l.length > 2);
                      return {
                        id: crypto.randomUUID(),
                        page: idx + 1,
                        title: firstLine ? firstLine.slice(0, 64) : `Page ${idx + 1}`,
                      };
                    });
                    onChange({ ...content, bookmarks: generated });
                    setHomeSidebar('bookmarks');
                    showNotice('ok', `Generated ${generated.length} bookmark(s) from page headings.`);
                  } finally {
                    setBusy(null);
                  }
                }}
                onExportBookmarks={() => {
                  triggerBlobDownload(
                    new Blob([JSON.stringify(content.bookmarks || [], null, 2)], { type: 'application/json' }),
                    `${(content.fileName || title || 'document').replace(/\.pdf$/i, '')}_bookmarks.json`
                  );
                  showNotice('ok', 'Exported bookmarks outline.');
                }}
                onClearBookmarks={() => {
                  onChange({ ...content, bookmarks: [] });
                  showNotice('ok', 'Cleared all bookmarks.');
                }}
              />
            )}

            {/* Help Ribbon */}
            {activeTab === 'help' && (
              <PdfHelpRibbon
                onOpenCustomizeToolbars={() => setCustomizeToolbarsOpen(true)}
                onShowShortcuts={() => setShortcutsModalOpen(true)}
                onOpenProperties={() => {
                  setHomeFullscreen(false);
                  setHomeSidebar('properties');
                }}
                onRunQcAudit={handleOpenQc}
              />
            )}

            {/* Comment PDF-XChange-Style Ribbon */}
            {activeTab === 'comment' && (
              <PdfCommentRibbon
                activeTool={homeTool}
                onSelectTool={(t) => {
                  setHomeTool(t);
                  if (t === 'hand' || t === 'select-text' || t === 'eraser') setSelectedObjectId(null);
                }}
                visibilityFilter={commentFilter}
                onChangeVisibilityFilter={setCommentFilter}
                commentsCount={
                  pageObjects.filter((o) => o.kind !== 'image' && o.kind !== 'signature' && o.kind !== 'link').length +
                  (content.annotations || []).length
                }
                onAttachFile={() => attachFileInputRef.current?.click()}
                onOpenSoundModal={() => setSoundModalOpen(true)}
                onOpen3dModal={() => setAdd3dModalOpen(true)}
                onPlaceStamp={(st) => {
                  const id = crypto.randomUUID();
                  handleCreateObject({
                    id,
                    page: pageNumber,
                    kind: 'stamp',
                    x: 0.62,
                    y: 0.08,
                    w: 0.24,
                    h: 0.065,
                    text: st.label,
                    fontSize: 16,
                    bold: true,
                    color: st.color,
                    bgColor: st.bg,
                    borderColor: st.color,
                    borderWidth: 2,
                    align: 'center',
                    opacity: commentStyle.opacity,
                    author: commentStyle.author,
                    zIndex: (content.pageObjects || []).length + 1,
                    createdAt: new Date().toISOString(),
                  });
                  setSelectedObjectId(id);
                  setHomeTool('select-comments');
                }}
                onOpenSummaryModal={() => setSummaryModalOpen(true)}
                onImportComments={() => importCommentsInputRef.current?.click()}
                onExportComments={() => {
                  const payload = {
                    fileName: content.fileName || title || 'document.pdf',
                    exportedAt: new Date().toISOString(),
                    pageObjects: pageObjects.filter((o) => o.kind !== 'image' && o.kind !== 'signature' && o.kind !== 'link'),
                    annotations: content.annotations || [],
                  };
                  triggerBlobDownload(
                    new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' }),
                    `${(content.fileName || title || 'document').replace(/\.pdf$/i, '')}_comments.json`
                  );
                  showNotice('ok', 'Exported comments as JSON.');
                }}
                onFlattenComments={handleFlattenObjects}
                onOpenCommentsList={() => {
                  setHomeFullscreen(false);
                  setHomeSidebar('comments');
                }}
                onOpenStylesModal={() => setStylesModalOpen(true)}
              />
            )}

            {/* View PDF-XChange-Style Ribbon */}
            {activeTab === 'view' && (
              <PdfViewRibbon
                pageNumber={pageNumber}
                pageCount={content.pageCount || 1}
                zoom={zoom}
                activeTool={
                  homeTool === 'select-text' ? 'select-text' :
                  homeTool === 'snapshot' ? 'snapshot' :
                  homeTool === 'edit-all' ? 'edit-all' :
                  'hand'
                }
                canGoBack={viewHistIdx > 0}
                canGoForward={viewHistIdx < viewHistory.length - 1}
                settings={viewSettings}
                activeSidebar={homeSidebar}
                onUpdateSettings={updateViewSettings}
                onJumpPage={(p) => navigateWithHistory(p, zoom)}
                onPrevView={handlePrevView}
                onNextView={handleNextView}
                onZoomChange={(z) => navigateWithHistory(pageNumber, z)}
                onFitPage={() => {
                  handleFitPage();
                  setViewSettings((s) => ({ ...s, zoomTool: 'none' }));
                }}
                onFitWidth={() => {
                  handleFitWidth();
                  setViewSettings((s) => ({ ...s, zoomTool: 'none' }));
                }}
                onFitVisible={handleFitVisible}
                onSelectTool={(t) => {
                  setHomeTool(t);
                  if (t === 'snapshot') setActiveTab('home');
                }}
                onToggleSidebar={(panel) => {
                  setHomeFullscreen(false);
                  setHomeSidebar((cur) => (cur === panel ? null : panel));
                }}
                onSwitchStudioTab={(tab) => setActiveTab(tab)}
                onOpenCompress={() => {
                  setActiveTab('organize');
                  setOrgModal('compress');
                }}
                onRepairPdf={async () => {
                  setBusy('Repairing PDF...');
                  try {
                    const res = await repairPdf(content.pdfBase64);
                    await commitPdfChange(res.pdfBase64, 'Repaired PDF', res.message);
                  } catch (e) {
                    showNotice('err', e instanceof Error ? e.message : 'Repair failed.');
                  } finally {
                    setBusy(null);
                  }
                }}
                onReversePages={async () => {
                  setBusy('Reversing pages...');
                  try {
                    const next = await reversePdfPages(content.pdfBase64);
                    await commitPdfChange(next, 'Reversed Pages', `Reversed all ${content.pageCount} page(s).`);
                  } finally {
                    setBusy(null);
                  }
                }}
                onComparePdf={() => comparePdfInputRef.current?.click()}
                onOpenQc={handleOpenQc}
              />
            )}

            {/* Home PDF-XChange-Style Ribbon */}
            {activeTab === 'home' && (
              <PdfHomeRibbon
                activeTool={homeTool}
                onSelectTool={(t) => {
                  setHomeTool(t);
                  if (t === 'hand' || t === 'select-text') setSelectedObjectId(null);
                }}
                zoom={zoom}
                onZoomChange={setZoom}
                onFitPage={handleFitPage}
                onFitWidth={handleFitWidth}
                onToggleFullscreen={() => setHomeFullscreen((v) => !v)}
                isFullscreen={homeFullscreen}
                onRotateLeft={async () => {
                  setBusy('Rotating page left...');
                  try {
                    const next = await rotateSinglePdfPage(content.pdfBase64, pageNumber, -90);
                    await commitPdfChange(next, 'Rotated -90°', `Page ${pageNumber} rotated left.`);
                  } finally {
                    setBusy(null);
                  }
                }}
                onRotateRight={async () => {
                  setBusy('Rotating page right...');
                  try {
                    const next = await rotateSinglePdfPage(content.pdfBase64, pageNumber, 90);
                    await commitPdfChange(next, 'Rotated +90°', `Page ${pageNumber} rotated right.`);
                  } finally {
                    setBusy(null);
                  }
                }}
                activeSidebar={homeSidebar}
                onToggleSidebar={(panel) => {
                  setHomeFullscreen(false);
                  setHomeSidebar((cur) => (cur === panel ? null : panel));
                }}
                onCopySelected={() => {
                  if (!selectedObject) return showNotice('err', 'Select an object first.');
                  setClipboardObj(selectedObject);
                  showNotice('ok', `Copied ${selectedObject.kind}.`);
                }}
                onCutSelected={() => {
                  if (!selectedObject) return showNotice('err', 'Select an object first.');
                  setClipboardObj(selectedObject);
                  handleDeleteObject(selectedObject.id);
                  showNotice('ok', `Cut ${selectedObject.kind}.`);
                }}
                onPaste={() => {
                  if (!clipboardObj) return showNotice('err', 'Clipboard is empty.');
                  const copy: PdfPageObject = {
                    ...clipboardObj,
                    id: crypto.randomUUID(),
                    page: pageNumber,
                    x: Math.min(0.88, clipboardObj.x + 0.03),
                    y: Math.min(0.88, clipboardObj.y + 0.03),
                    zIndex: (content.pageObjects || []).length + 1,
                    createdAt: new Date().toISOString(),
                  };
                  handleCreateObject(copy);
                  setSelectedObjectId(copy.id);
                }}
                onCopyPageAsPng={handleCopyPageAsPng}
                onOpenFind={() => {
                  searchInputRef.current?.focus();
                  searchInputRef.current?.select();
                }}
                onOpenFindReplace={() => setFindReplaceOpen(true)}
                onAddImageClick={() => {
                  setReplaceImageTargetId(null);
                  homeImgInputRef.current?.click();
                }}
                onPasteImageClipboard={handlePasteImageFromOs}
                onSelectAllObjects={(filter) => {
                  if (filter === 'text') setHomeTool('edit-text');
                  else if (filter === 'image') setHomeTool('edit-image');
                  else if (filter === 'comment') setHomeTool('select-comments');
                  else setHomeTool('edit-all');
                  setHomeSidebar('objects');
                  const first = (content.pageObjects || []).find((o) => {
                    if (o.page !== pageNumber) return false;
                    if (filter === 'text') return o.kind === 'text' || o.kind === 'typewriter' || o.kind === 'stamp';
                    if (filter === 'image') return o.kind === 'image' || o.kind === 'signature';
                    if (filter === 'comment') return o.kind === 'note' || o.kind === 'highlight' || o.kind === 'underline' || o.kind === 'arrow' || o.kind === 'rect';
                    return true;
                  });
                  setSelectedObjectId(first?.id || null);
                }}
                onDeselect={() => setSelectedObjectId(null)}
                onPlaceStamp={(st) => {
                  const id = crypto.randomUUID();
                  handleCreateObject({
                    id,
                    page: pageNumber,
                    kind: 'stamp',
                    x: 0.62,
                    y: 0.08,
                    w: 0.24,
                    h: 0.065,
                    text: st.label,
                    fontSize: 16,
                    bold: true,
                    color: st.color,
                    bgColor: st.bg,
                    borderColor: st.color,
                    borderWidth: 2,
                    align: 'center',
                    opacity: 0.95,
                    zIndex: (content.pageObjects || []).length + 1,
                    createdAt: new Date().toISOString(),
                  });
                  setSelectedObjectId(id);
                  setHomeTool('edit-all');
                }}
                onAutoDetectWebLinks={handleAutoDetectWebLinks}
                onClearPageLinks={() => {
                  setObjects((prev) => prev.filter((o) => !(o.page === pageNumber && o.kind === 'link')));
                  showNotice('ok', `Cleared links on page ${pageNumber}.`);
                }}
                onOpenAddBookmark={() => setBookmarkModalOpen(true)}
                onOpenSignModal={() => setSignModalOpen(true)}
                pageObjectsCount={(content.pageObjects || []).length}
                onFlattenObjects={handleFlattenObjects}
                selectedObject={selectedObject}
                onUpdateObject={handleUpdateObject}
                onDeleteObject={handleDeleteObject}
                onDuplicateObject={handleDuplicateObject}
                onShiftZ={handleShiftZ}
                onReplaceImage={(id) => {
                  setReplaceImageTargetId(id);
                  homeImgInputRef.current?.click();
                }}
                onDownloadImage={(obj) => {
                  if (!obj.imageDataUrl) return;
                  const a = document.createElement('a');
                  a.href = obj.imageDataUrl;
                  a.download = `${obj.kind}_p${obj.page}.png`;
                  a.click();
                }}
                onEditLink={(obj) => setLinkModalDraft(obj)}
              />
            )}

            <div className="flex-1 flex overflow-hidden min-h-0">
              {/* Left Rail: Home/View/Comment/Review/Bookmarks/etc Dynamic Sidebar OR Default Pages Rail */}
              {isInteractiveTab(activeTab) && !homeFullscreen && homeSidebar && (
                <aside className="hidden md:flex w-60 shrink-0 border-r border-slate-800 bg-[#0A101E] flex-col overflow-hidden text-xs">
                  <div className="px-2.5 py-2 border-b border-slate-800 flex items-center justify-between text-[11px] font-semibold text-slate-200 capitalize">
                    <span>{homeSidebar}</span>
                    <button
                      disabled={toolbarConfig.lockAllToolPanes}
                      title={toolbarConfig.lockAllToolPanes ? 'Tool-Panes are locked' : 'Collapse sidebar'}
                      onClick={() => setHomeSidebar(null)}
                      className="text-slate-500 hover:text-white disabled:opacity-35"
                    >
                      {toolbarConfig.lockAllToolPanes ? <Lock className="w-3 h-3 text-amber-300" /> : <X className="w-3.5 h-3.5" />}
                    </button>
                  </div>

                  {homeSidebar === 'pages' && (
                    <div className="flex-1 overflow-y-auto p-2 space-y-2">
                      {thumbs.map((t) => (
                        <button
                          key={t.page}
                          onClick={() => setPageNumber(t.page)}
                          className={`w-full rounded-lg p-1 border transition ${
                            pageNumber === t.page ? 'border-blue-500 bg-blue-600/15' : 'border-slate-800 hover:border-slate-600'
                          }`}
                        >
                          <img src={t.dataUrl} alt={`p${t.page}`} className="w-full rounded bg-white" />
                          <div className="text-[10px] text-slate-300 mt-0.5">{t.page}</div>
                        </button>
                      ))}
                    </div>
                  )}

                  {homeSidebar === 'bookmarks' && (
                    <div className="flex-1 overflow-y-auto p-2.5 space-y-2">
                      <button
                        onClick={() => setBookmarkModalOpen(true)}
                        className="w-full py-1.5 rounded-lg bg-sky-600/20 border border-sky-500/40 text-sky-200 font-semibold"
                      >
                        + Add Bookmark (p.{pageNumber})
                      </button>
                      {(content.bookmarks || []).length === 0 ? (
                        <div className="text-[11px] text-slate-500">No bookmarks yet.</div>
                      ) : (
                        (content.bookmarks || []).map((b) => (
                          <div key={b.id} className="flex items-center gap-1 bg-slate-900 border border-slate-800 rounded-lg px-2 py-1.5">
                            <button onClick={() => setPageNumber(b.page)} className="flex-1 text-left truncate hover:text-sky-300">
                              <Bookmark className="w-3 h-3 inline mr-1 text-amber-400" />
                              {b.title}
                            </button>
                            <span className="text-[10px] text-slate-400">p.{b.page}</span>
                            <button onClick={() => onChange({ ...content, bookmarks: (content.bookmarks || []).filter((x) => x.id !== b.id) })} className="text-red-400 hover:text-red-300 ml-1">×</button>
                          </div>
                        ))
                      )}
                    </div>
                  )}

                  {homeSidebar === 'comments' && (
                    <div className="flex-1 overflow-y-auto p-2.5 space-y-2">
                      <div className="flex gap-1">
                        <input value={noteInput} onChange={(e) => setNoteInput(e.target.value)} placeholder="Quick margin note..." className="flex-1 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-[11px]" />
                        <button
                          onClick={() => {
                            if (!noteInput.trim()) return;
                            const ann: PdfAnnotation = {
                              id: crypto.randomUUID(),
                              page: pageNumber,
                              text: noteInput.trim(),
                              kind: 'note',
                              color: 'amber',
                              createdAt: new Date().toISOString(),
                            };
                            onChange({ ...content, annotations: [ann, ...(content.annotations || [])] });
                            setNoteInput('');
                          }}
                          className="px-2 py-1 rounded bg-blue-600 text-white"
                        >+</button>
                      </div>
                      {pageObjects.filter((o) => o.kind !== 'image' && o.kind !== 'signature' && o.kind !== 'link').map((o) => (
                        <button key={o.id} onClick={() => { setPageNumber(o.page); setSelectedObjectId(o.id); }} className={`w-full text-left p-2 rounded-lg border ${selectedObjectId === o.id ? 'bg-blue-600/20 border-blue-500' : 'bg-slate-900 border-slate-800'}`}>
                          <div className="flex justify-between text-[10px] text-slate-400"><span className="uppercase">{o.kind}</span><span>p.{o.page}</span></div>
                          <div className="text-slate-200 truncate">{o.text || o.measureValue || o.attachmentName || o.audioName || o.model3dFileName || 'Visual markup'}</div>
                        </button>
                      ))}
                      {(content.annotations || []).map((a) => (
                        <div key={a.id} className="bg-slate-900 border border-slate-800 rounded-lg p-2">
                          <div className="flex justify-between text-[10px] text-slate-400">
                            <span>Note • p.{a.page}</span>
                            <button onClick={() => onChange({ ...content, annotations: content.annotations.filter((x) => x.id !== a.id) })} className="text-red-400">×</button>
                          </div>
                          <div className="text-slate-200 mt-0.5" dir="auto">{a.text}</div>
                        </div>
                      ))}
                    </div>
                  )}

                  {homeSidebar === 'objects' && (
                    <div className="flex-1 overflow-y-auto p-2.5 space-y-1.5">
                      <div className="flex items-center justify-between text-[10px] text-slate-400 mb-1">
                        <span>Page {pageNumber} Objects ({pageObjects.filter((o) => o.page === pageNumber).length})</span>
                        {pageObjects.length > 0 && (
                          <button onClick={handleFlattenObjects} className="text-emerald-300 font-semibold hover:underline">Apply All</button>
                        )}
                      </div>
                      {pageObjects.filter((o) => o.page === pageNumber).length === 0 ? (
                        <div className="text-[11px] text-slate-500">Use Edit Text, Add Image, Typewriter, Stamp, or Comment tools to place editable objects.</div>
                      ) : (
                        pageObjects
                          .filter((o) => o.page === pageNumber)
                          .sort((a, b) => (b.zIndex ?? 0) - (a.zIndex ?? 0))
                          .map((o) => (
                            <div
                              key={o.id}
                              onClick={() => setSelectedObjectId(o.id)}
                              className={`flex items-center gap-1.5 px-2 py-1.5 rounded-lg border cursor-pointer ${
                                selectedObjectId === o.id ? 'bg-blue-600/20 border-blue-500' : 'bg-slate-900 border-slate-800 hover:border-slate-600'
                              }`}
                            >
                              {o.kind === 'image' ? <ImageIcon className="w-3.5 h-3.5 text-emerald-400 shrink-0" /> :
                               o.kind === 'signature' ? <FileSignature className="w-3.5 h-3.5 text-rose-400 shrink-0" /> :
                               o.kind === 'link' ? <Link2 className="w-3.5 h-3.5 text-sky-400 shrink-0" /> :
                               o.kind === 'note' ? <StickyNote className="w-3.5 h-3.5 text-amber-300 shrink-0" /> :
                               o.kind === 'rect' ? <Square className="w-3.5 h-3.5 text-blue-300 shrink-0" /> :
                               o.kind === 'arrow' ? <ArrowUpRight className="w-3.5 h-3.5 text-rose-300 shrink-0" /> :
                               <TypeIcon className="w-3.5 h-3.5 text-sky-300 shrink-0" />}
                              <div className="flex-1 min-w-0">
                                <div className="text-[11px] font-medium text-slate-200 truncate">{o.text || o.linkTarget || o.kind}</div>
                                <div className="text-[9px] text-slate-500 uppercase">{o.kind}</div>
                              </div>
                              <button onClick={(e) => { e.stopPropagation(); handleDeleteObject(o.id); }} className="text-red-400 hover:text-red-300 p-0.5"><Trash2 className="w-3 h-3" /></button>
                            </div>
                          ))
                      )}
                    </div>
                  )}

                  {homeSidebar === 'links' && (
                    <div className="flex-1 overflow-y-auto p-2.5 space-y-2">
                      <button onClick={handleAutoDetectWebLinks} className="w-full py-1.5 rounded-lg bg-sky-600/20 border border-sky-500/40 text-sky-200 font-semibold">Auto-Detect URLs (p.{pageNumber})</button>
                      <button onClick={() => setLinkModalDraft({ page: pageNumber, x: 0.1, y: 0.2, w: 0.3, h: 0.05, linkType: 'url', linkTarget: 'https://', borderColor: '#0284C7' })} className="w-full py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700">+ Create Custom Link</button>
                      {pageObjects.filter((o) => o.kind === 'link').map((l) => (
                        <div key={l.id} className="bg-slate-900 border border-slate-800 rounded-lg p-2 space-y-0.5">
                          <div className="flex justify-between text-[10px] text-slate-400">
                            <span>{l.linkType === 'page' ? `Page Jump` : 'Web Link'} • p.{l.page}</span>
                            <button onClick={() => handleDeleteObject(l.id)} className="text-red-400">×</button>
                          </div>
                          <button onClick={() => { setPageNumber(l.page); setSelectedObjectId(l.id); }} className="text-sky-300 hover:underline truncate block w-full text-left text-[11px]">
                            {l.linkTarget}
                          </button>
                        </div>
                      ))}
                    </div>
                  )}

                  {homeSidebar === 'properties' && (
                    <div className="flex-1 overflow-y-auto p-2.5 space-y-2 text-[11px]">
                      <div className="bg-slate-900 border border-slate-800 rounded-lg p-2 space-y-1">
                        <div><span className="text-slate-400">File:</span> <span className="text-white break-all">{content.fileName || title}</span></div>
                        <div><span className="text-slate-400">Pages:</span> <span className="text-white">{content.pageCount || 1}</span></div>
                        <div><span className="text-slate-400">Size:</span> <span className="text-white">{Math.round(((content.pdfBase64?.length || 0) * 0.75) / 1024)} KB</span></div>
                        <div><span className="text-slate-400">Live Edits:</span> <span className="text-emerald-300">{pageObjects.length}</span></div>
                        <div><span className="text-slate-400">Bookmarks:</span> <span className="text-amber-300">{(content.bookmarks || []).length}</span></div>
                      </div>
                      <div className="space-y-1">
                        <div className="font-semibold text-slate-300">Recent History</div>
                        {(content.history || []).slice(0, 10).map((h) => (
                          <div key={h.id} className="bg-slate-950 border border-slate-800 rounded px-2 py-1 text-[10px]">
                            <div className="flex justify-between font-semibold text-slate-200"><span>{h.action}</span><span className="text-slate-500">{h.timestamp}</span></div>
                            <div className="text-slate-400 truncate">{h.detail}</div>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                </aside>
              )}

              {!isInteractiveTab(activeTab) && showThumbs && (
                <aside className="hidden md:flex w-44 shrink-0 border-r border-slate-800 bg-[#0A101E] flex-col overflow-hidden">
                  <div className="px-2.5 py-2 border-b border-slate-800 flex items-center justify-between text-[11px] font-semibold text-slate-300">
                    <span>Pages ({content.pageCount})</span>
                    <button
                      disabled={toolbarConfig.lockAllToolPanes}
                      onClick={() => setShowThumbs(false)}
                      className="text-slate-500 hover:text-white disabled:opacity-35"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                  <div className="flex-1 overflow-y-auto p-2 space-y-2">
                    {thumbs.map((t) => (
                      <button
                        key={t.page}
                        onClick={() => setPageNumber(t.page)}
                        className={`w-full rounded-lg p-1 border transition ${
                          pageNumber === t.page ? 'border-blue-500 bg-blue-600/15' : 'border-slate-800 hover:border-slate-600'
                        }`}
                      >
                        <img src={t.dataUrl} alt={`p${t.page}`} className="w-full rounded bg-white" />
                        <div className="text-[10px] text-slate-300 mt-0.5">{t.page}</div>
                      </button>
                    ))}
                  </div>
                </aside>
              )}

              {/* Center Canvas Viewport */}
              <main className="flex-1 flex flex-col bg-[#070B14] overflow-hidden min-w-0">
                {/* Document Sub-toolbar (controlled by Document Toolbars toggles) */}
                {(toolbarConfig.documentToolbars.pageNavigation ||
                  toolbarConfig.documentToolbars.pageZoom ||
                  toolbarConfig.documentToolbars.pageLayout ||
                  toolbarConfig.documentToolbars.documentOptions ||
                  toolbarConfig.documentToolbars.launchApplication) && (
                <div className="px-3 py-1.5 bg-[#0B1222]/80 border-b border-slate-800 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <div className="flex flex-wrap items-center gap-1.5">
                    {!isInteractiveTab(activeTab) && !showThumbs && (
                      <button onClick={() => setShowThumbs(true)} className="px-2 py-1 rounded bg-slate-800 hover:bg-slate-700 text-[11px]">Pages</button>
                    )}

                    {/* Page Navigation toolbar */}
                    {toolbarConfig.documentToolbars.pageNavigation && (
                      <div className="flex items-center gap-1 pr-1.5 border-r border-slate-800">
                        <button onClick={() => navigateWithHistory(1)} disabled={pageNumber <= 1} className="p-1 rounded bg-slate-800 hover:bg-slate-700 disabled:opacity-40" title="First Page"><ChevronsLeft className="w-3.5 h-3.5" /></button>
                        <button onClick={() => navigateWithHistory(Math.max(1, pageNumber - 1))} disabled={pageNumber <= 1} className="p-1 rounded bg-slate-800 hover:bg-slate-700 disabled:opacity-40" title="Previous Page"><ChevronLeft className="w-3.5 h-3.5" /></button>
                        <span className="px-1.5 text-slate-200 font-medium">{pageNumber} / {content.pageCount || 1}</span>
                        <button onClick={() => navigateWithHistory(Math.min(content.pageCount || 1, pageNumber + 1))} disabled={pageNumber >= (content.pageCount || 1)} className="p-1 rounded bg-slate-800 hover:bg-slate-700 disabled:opacity-40" title="Next Page"><ChevronRight className="w-3.5 h-3.5" /></button>
                        <button onClick={() => navigateWithHistory(content.pageCount || 1)} disabled={pageNumber >= (content.pageCount || 1)} className="p-1 rounded bg-slate-800 hover:bg-slate-700 disabled:opacity-40" title="Last Page"><ChevronsRight className="w-3.5 h-3.5" /></button>
                      </div>
                    )}

                    {/* Page Zoom toolbar */}
                    {toolbarConfig.documentToolbars.pageZoom && (
                      <div className="flex items-center gap-1 pr-1.5 border-r border-slate-800">
                        <button onClick={() => navigateWithHistory(pageNumber, zoom - 0.15)} className="p-1 rounded bg-slate-800 hover:bg-slate-700" title="Zoom Out"><ZoomOut className="w-3.5 h-3.5" /></button>
                        <span className="w-11 text-center text-[11px]">{Math.round(zoom * 100)}%</span>
                        <button onClick={() => navigateWithHistory(pageNumber, zoom + 0.15)} className="p-1 rounded bg-slate-800 hover:bg-slate-700" title="Zoom In"><ZoomIn className="w-3.5 h-3.5" /></button>
                        <button onClick={handleFitWidth} className="px-1.5 py-0.5 rounded bg-slate-800 hover:bg-slate-700 text-[10px] text-slate-200" title="Fit Width">Fit</button>
                      </div>
                    )}

                    {/* Page Layout toolbar */}
                    {toolbarConfig.documentToolbars.pageLayout && (
                      <div className="hidden lg:flex items-center gap-0.5 pr-1.5 border-r border-slate-800">
                        {([
                          ['single', '1P'],
                          ['continuous', 'Cont'],
                          ['two-page', '2P'],
                        ] as const).map(([ly, lbl]) => (
                          <button
                            key={ly}
                            onClick={() => {
                              updateViewSettings({ layout: ly });
                              if (ly !== 'single' && activeTab !== 'view') setActiveTab('view');
                            }}
                            className={`px-1.5 py-0.5 rounded text-[10px] ${
                              viewSettings.layout === ly ? 'bg-blue-600/35 text-blue-200 font-semibold' : 'bg-slate-800/70 text-slate-400 hover:text-white'
                            }`}
                          >
                            {lbl}
                          </button>
                        ))}
                      </div>
                    )}

                    {/* Document Options toolbar */}
                    {toolbarConfig.documentToolbars.documentOptions && (
                      <div className="flex items-center gap-1">
                        {isInteractiveTab(activeTab) && (
                          <span className="px-2 py-0.5 rounded bg-slate-900 border border-slate-700 text-[10px] text-amber-200 capitalize hidden sm:inline">
                            Mode: {viewSettings.zoomTool !== 'none' ? viewSettings.zoomTool.replace('-', ' ') : homeTool.replace('-', ' ')}
                          </span>
                        )}
                        <button
                          onClick={() => setHomeFullscreen((v) => !v)}
                          className="p-1 rounded bg-slate-800 hover:bg-slate-700 text-slate-300"
                          title="Toggle Fullscreen Reading"
                        >
                          <Maximize2 className="w-3 h-3" />
                        </button>
                      </div>
                    )}

                    {/* Launch Application toolbar */}
                    {toolbarConfig.documentToolbars.launchApplication && (
                      <div className="hidden xl:flex items-center gap-1 pl-1 border-l border-slate-800">
                        <button onClick={() => openPdfInputRef.current?.click()} className="px-1.5 py-0.5 rounded bg-slate-800 hover:bg-slate-700 text-[10px] text-slate-200">Open</button>
                        <button onClick={() => window.print()} className="p-1 rounded bg-slate-800 hover:bg-slate-700 text-slate-300" title="Print"><Printer className="w-3 h-3" /></button>
                      </div>
                    )}

                    {viewSettings.viewRotation !== 0 && (
                      <span className="px-1.5 py-0.5 rounded bg-emerald-600/20 border border-emerald-500/40 text-[10px] text-emerald-200">
                        View {viewSettings.viewRotation}°
                      </span>
                    )}
                  </div>

                  <div className="flex items-center gap-2">
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2" />
                      <input
                        ref={searchInputRef}
                        value={searchQuery}
                        onChange={(e) => setSearchQuery(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter' && searchQuery.trim()) handleFindJump(searchQuery.trim());
                        }}
                        placeholder="Search PDF text..."
                        className="pl-7 pr-2 py-1 rounded-lg bg-slate-950 border border-slate-700 text-xs w-44"
                      />
                    </div>
                    {searchQuery && <span className="text-[11px] text-blue-300">{searchMatches} hit(s)</span>}
                  </div>
                </div>
                )}

                {/* Split Container */}
                <div className={`flex-1 flex overflow-hidden min-h-0 ${viewSettings.split === 'horizontal' ? 'flex-col' : 'flex-row'}`}>
                  {/* Scrollable Canvas */}
                  <div
                    ref={viewportScrollRef}
                    onScroll={syncViewportRatio}
                    onMouseDown={(e) => {
                      if (viewSettings.zoomTool === 'continuous-zoom' && activeTab === 'view') {
                        e.preventDefault();
                        contZoomRef.current = { startY: e.clientY, startZoom: zoom };
                        return;
                      }
                      if (viewSettings.zoomTool === 'zoom-marquee' && activeTab === 'view') {
                        e.preventDefault();
                        zoomMarqueeRef.current = { startX: e.clientX, startY: e.clientY };
                        setZoomMarquee({ x: e.clientX, y: e.clientY, w: 0, h: 0 });
                        return;
                      }
                      if (isInteractiveTab(activeTab) && homeTool === 'hand' && viewportScrollRef.current) {
                        handPanRef.current = {
                          x: e.clientX,
                          y: e.clientY,
                          sl: viewportScrollRef.current.scrollLeft,
                          st: viewportScrollRef.current.scrollTop,
                        };
                      }
                    }}
                    onMouseMove={(e) => {
                      if (contZoomRef.current) {
                        const dy = contZoomRef.current.startY - e.clientY;
                        const nextZ = Math.max(0.25, Math.min(4, Number((contZoomRef.current.startZoom + dy * 0.008).toFixed(2))));
                        setZoom(nextZ);
                        return;
                      }
                      if (zoomMarqueeRef.current) {
                        const sx = zoomMarqueeRef.current.startX;
                        const sy = zoomMarqueeRef.current.startY;
                        setZoomMarquee({
                          x: Math.min(sx, e.clientX),
                          y: Math.min(sy, e.clientY),
                          w: Math.abs(e.clientX - sx),
                          h: Math.abs(e.clientY - sy),
                        });
                        return;
                      }
                      if (handPanRef.current && viewportScrollRef.current) {
                        viewportScrollRef.current.scrollLeft = handPanRef.current.sl - (e.clientX - handPanRef.current.x);
                        viewportScrollRef.current.scrollTop = handPanRef.current.st - (e.clientY - handPanRef.current.y);
                      }
                    }}
                    onMouseUp={(e) => {
                      if (contZoomRef.current) {
                        contZoomRef.current = null;
                        return;
                      }
                      if (zoomMarqueeRef.current) {
                        const box = zoomMarquee;
                        zoomMarqueeRef.current = null;
                        setZoomMarquee(null);
                        if (!box || (box.w < 12 && box.h < 12)) {
                          navigateWithHistory(pageNumber, e.shiftKey ? zoom - 0.25 : zoom + 0.25);
                        } else {
                          const el = viewportScrollRef.current;
                          const factor = el ? Math.min(el.clientWidth / Math.max(24, box.w), el.clientHeight / Math.max(24, box.h)) : 1.5;
                          navigateWithHistory(pageNumber, Math.max(0.25, Math.min(4, zoom * Math.min(2.8, factor))));
                        }
                        return;
                      }
                      handPanRef.current = null;
                    }}
                    onMouseLeave={() => {
                      handPanRef.current = null;
                      contZoomRef.current = null;
                      setLoupePos(null);
                    }}
                    className={`flex-1 overflow-auto flex items-start justify-center ${
                      viewSettings.rulers ? 'pt-9 pl-9 pr-6 pb-6' : 'p-6'
                    } ${
                      viewSettings.zoomTool === 'continuous-zoom'
                        ? 'cursor-ns-resize'
                        : viewSettings.zoomTool === 'zoom-marquee'
                          ? 'cursor-zoom-in'
                          : isInteractiveTab(activeTab) && homeTool === 'hand'
                            ? 'cursor-grab active:cursor-grabbing'
                            : ''
                    }`}
                  >
                    {activeTab === 'view' && viewSettings.layout !== 'single' ? (
                      <PdfMultiPageCanvas
                        pdfBase64={content.pdfBase64}
                        pageCount={content.pageCount || 1}
                        activePage={pageNumber}
                        layout={viewSettings.layout}
                        showCoverPage={viewSettings.showCoverPage}
                        showPageGaps={viewSettings.showPageGaps}
                        zoom={zoom}
                        viewRotation={viewSettings.viewRotation}
                        transparencyGrid={viewSettings.transparencyGrid}
                        thinLines={viewSettings.thinLines}
                        onSelectPage={(p) => navigateWithHistory(p, zoom)}
                      />
                    ) : (
                      <div
                        className={`relative shadow-2xl rounded-sm shrink-0 ${viewSettings.pageTransitions ? 'transition-all duration-200' : ''}`}
                        style={
                          viewSettings.transparencyGrid
                            ? {
                                backgroundImage:
                                  'linear-gradient(45deg, #cbd5e1 25%, transparent 25%), linear-gradient(-45deg, #cbd5e1 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #cbd5e1 75%), linear-gradient(-45deg, transparent 75%, #cbd5e1 75%)',
                                backgroundSize: '16px 16px',
                                backgroundPosition: '0 0, 0 8px, 8px -8px, -8px 0px',
                                backgroundColor: '#f8fafc',
                              }
                            : { backgroundColor: '#FFFFFF' }
                        }
                        onMouseMove={(e) => {
                          const r = e.currentTarget.getBoundingClientRect();
                          const x = Math.max(0, Math.min(r.width, e.clientX - r.left));
                          const y = Math.max(0, Math.min(r.height, e.clientY - r.top));
                          setCursorPt({ xPt: x / Math.max(0.1, zoom), yPt: y / Math.max(0.1, zoom) });
                          if (viewSettings.loupe) {
                            setLoupePos({ x, y, clientX: e.clientX, clientY: e.clientY });
                          }
                        }}
                        onMouseLeave={() => {
                          setCursorPt(null);
                          setLoupePos(null);
                        }}
                      >
                        {viewSettings.rulers && (
                          <PdfRulers
                            widthPx={canvasDim.w}
                            heightPx={canvasDim.h}
                            zoom={zoom}
                            cursorPt={cursorPt}
                            onAddGuide={(axis, ratio) => {
                              setGuides((prev) => [...prev, { id: crypto.randomUUID(), axis, ratio }]);
                              if (!viewSettings.guides) updateViewSettings({ guides: true });
                            }}
                          />
                        )}
                        <canvas
                          ref={pdfCanvasRef}
                          className="block"
                          style={viewSettings.thinLines ? { filter: 'contrast(1.12) saturate(0.95)' } : undefined}
                        />
                        <canvas
                          ref={overlayCanvasRef}
                          onMouseDown={startOverlayDraw}
                          onMouseMove={moveOverlayDraw}
                          onMouseUp={endOverlayDraw}
                          onMouseLeave={endOverlayDraw}
                          className={`absolute inset-0 ${activeTab === 'edit' && drawMode !== 'none' ? 'cursor-crosshair pointer-events-auto' : 'pointer-events-none'}`}
                        />
                        {(viewSettings.grid || viewSettings.guides) && (
                          <PdfGridAndGuides
                            showGrid={viewSettings.grid}
                            showGuides={viewSettings.guides}
                            guides={guides}
                            zoom={zoom}
                            onMoveGuide={(id, ratio) =>
                              setGuides((prev) => prev.map((g) => (g.id === id ? { ...g, ratio } : g)))
                            }
                            onRemoveGuide={(id) =>
                              setGuides((prev) => prev.filter((g) => g.id !== id))
                            }
                          />
                        )}
                        {(activeTab === 'home' || activeTab === 'comment' || activeTab === 'protect' || activeTab === 'share' || activeTab === 'review' || activeTab === 'bookmarks' || activeTab === 'help' || (activeTab === 'view' && homeTool === 'select-text' && viewSettings.zoomTool === 'none')) && (
                          <PdfInteractiveLayer
                            activeTool={homeTool}
                            pageNumber={pageNumber}
                            zoom={zoom}
                            objects={pageObjects}
                            textBoxes={pageTextBoxes}
                            searchQuery={searchQuery}
                            selectedId={selectedObjectId}
                            pageSizePt={pageSizePt}
                            commentStyle={commentStyle}
                            visibilityFilter={commentFilter}
                            onSelect={setSelectedObjectId}
                            onCreateObject={handleCreateObject}
                            onUpdateObject={handleUpdateObject}
                            onDeleteObject={handleDeleteObject}
                            onOpenLinkEditor={(draft) => setLinkModalDraft(draft)}
                            onJumpToPage={(p) => navigateWithHistory(p, zoom)}
                            onSnapshotRect={handleSnapshotRect}
                            onCropRect={handleCropRectOnCanvas}
                            onReplaceImage={(id) => {
                              setReplaceImageTargetId(id);
                              homeImgInputRef.current?.click();
                            }}
                          />
                        )}
                      </div>
                    )}
                  </div>

                  {/* Independent Split PDF Pane */}
                  {viewSettings.split !== 'none' && (
                    <div className={viewSettings.split === 'horizontal' ? 'flex-1 border-t-2 border-blue-500/40 flex min-h-0' : 'flex-1 border-l-2 border-blue-500/40 flex min-w-0'}>
                      <PdfSplitPane
                        pdfBase64={content.pdfBase64}
                        pageCount={content.pageCount || 1}
                        initialPage={Math.min(content.pageCount || 1, pageNumber + (pageNumber < (content.pageCount || 1) ? 1 : 0))}
                        viewRotation={viewSettings.viewRotation}
                        transparencyGrid={viewSettings.transparencyGrid}
                        thinLines={viewSettings.thinLines}
                        onClose={() => updateViewSettings({ split: 'none' })}
                      />
                    </div>
                  )}
                </div>

                {/* Zoom Marquee Box */}
                {zoomMarquee && zoomMarquee.w > 4 && zoomMarquee.h > 4 && (
                  <div
                    className="fixed z-50 border-2 border-sky-400 bg-sky-400/15 border-dashed pointer-events-none"
                    style={{ left: zoomMarquee.x, top: zoomMarquee.y, width: zoomMarquee.w, height: zoomMarquee.h }}
                  />
                )}

                {/* Floating View Overlays */}
                {viewSettings.loupe && (
                  <PdfLoupeLens sourceCanvas={pdfCanvasRef.current} pos={loupePos} magnification={2.5} />
                )}
                {viewSettings.panAndZoom && (
                  <PdfPanAndZoomWindow
                    thumbDataUrl={thumbs.find((t) => t.page === pageNumber)?.dataUrl || null}
                    pageNumber={pageNumber}
                    pageCount={content.pageCount || 1}
                    zoom={zoom}
                    viewportRatio={viewportRatio}
                    onZoomChange={(z) => navigateWithHistory(pageNumber, z)}
                    onJumpPage={(p) => navigateWithHistory(p, zoom)}
                    onScrollToRatio={(rx, ry) => {
                      const el = viewportScrollRef.current;
                      if (!el) return;
                      el.scrollLeft = Math.max(0, rx * el.scrollWidth - el.clientWidth / 2);
                      el.scrollTop = Math.max(0, ry * el.scrollHeight - el.clientHeight / 2);
                      syncViewportRatio();
                    }}
                    onClose={() => updateViewSettings({ panAndZoom: false })}
                  />
                )}
                {viewSettings.pageSizePos && (
                  <PdfPageSizeBadge
                    widthPt={pageSizePt.w}
                    heightPt={pageSizePt.h}
                    zoom={zoom}
                    viewRotation={viewSettings.viewRotation}
                    cursorPt={cursorPt}
                  />
                )}
                {viewSettings.autoscroll && (
                  <PdfAutoscrollBar
                    speed={viewSettings.autoscrollSpeed}
                    paused={autoscrollPaused}
                    onTogglePause={() => setAutoscrollPaused((v) => !v)}
                    onSpeedChange={(s) => updateViewSettings({ autoscrollSpeed: s })}
                    onStop={() => updateViewSettings({ autoscroll: false })}
                  />
                )}
              </main>

              {/* Search Tool-Pane (from Quick Find -> Search... / Ctrl+Shift+F) */}
              <PdfSearchPane
                open={searchPaneOpen}
                locked={toolbarConfig.lockAllToolPanes}
                fileName={content.fileName || title}
                pdfBase64={content.pdfBase64}
                activePage={pageNumber}
                pageObjects={pageObjects}
                annotations={content.annotations || []}
                bookmarks={content.bookmarks || []}
                query={searchQuery}
                onQueryChange={setSearchQuery}
                onJumpToHit={(p, objId) => {
                  navigateWithHistory(p, zoom);
                  if (objId) setSelectedObjectId(objId);
                }}
                onClose={() => setSearchPaneOpen(false)}
              />

              {/* Right Contextual Inspector (for Edit & Design / Forms tabs) */}
              {(activeTab === 'edit' || activeTab === 'forms') && (
                <aside className="w-full max-w-[330px] shrink-0 border-l border-slate-800 bg-[#0B1222] p-3.5 overflow-y-auto space-y-4 text-xs">
                  {activeTab === 'edit' && (
                <>
                  {/* Freehand & Markup */}
                  <div className="space-y-2">
                    <div className="font-bold text-slate-200 flex items-center gap-1.5"><Brush className="w-3.5 h-3.5 text-yellow-400" /> Canvas Markup Overlay</div>
                    <div className="grid grid-cols-4 gap-1">
                      {([
                        ['pen', Brush, 'Pen'],
                        ['highlight', Highlighter, 'Mark'],
                        ['underline', Underline, 'Under'],
                        ['strikeout', Strikethrough, 'Strike'],
                      ] as const).map(([id, Icon, lbl]) => (
                        <button
                          key={id}
                          onClick={() => setDrawMode(drawMode === id ? 'none' : id)}
                          className={`py-1.5 rounded-lg border text-[10px] flex flex-col items-center gap-0.5 ${
                            drawMode === id ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700 text-slate-300'
                          }`}
                        >
                          <Icon className="w-3.5 h-3.5" /> {lbl}
                        </button>
                      ))}
                    </div>
                    <div className="flex items-center gap-1.5">
                      <input type="color" value={drawColor} onChange={(e) => setDrawColor(e.target.value)} className="w-8 h-6 rounded bg-transparent border border-slate-700" />
                      <button onClick={handleBurnOverlay} className="flex-1 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-semibold">Burn onto Page</button>
                      <button onClick={clearOverlay} className="px-2 py-1 rounded-lg bg-slate-800 hover:bg-slate-700">Clear</button>
                    </div>
                  </div>

                  {/* Arabic/RTL Text Stamp */}
                  <div className="space-y-2 pt-2 border-t border-slate-800">
                    <div className="font-bold text-slate-200 flex items-center gap-1.5"><TypeIcon className="w-3.5 h-3.5 text-blue-400" /> Add Text (Arabic RTL / EN / FR)</div>
                    <textarea rows={2} value={stampText} onChange={(e) => setStampText(e.target.value)} placeholder="Type Arabic, English, or French text..." className="w-full bg-slate-950 border border-slate-700 rounded-lg p-2" dir="auto" />
                    <div className="grid grid-cols-3 gap-1.5">
                      <label className="text-[10px] text-slate-400">Size<input type="number" min={7} max={72} value={stampSize} onChange={(e) => setStampSize(Number(e.target.value) || 14)} className="w-full bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5 text-white" /></label>
                      <label className="text-[10px] text-slate-400">X %<input type="number" min={0} max={90} value={Math.round(stampX * 100)} onChange={(e) => setStampX(Number(e.target.value) / 100)} className="w-full bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5 text-white" /></label>
                      <label className="text-[10px] text-slate-400">Y %<input type="number" min={0} max={90} value={Math.round(stampY * 100)} onChange={(e) => setStampY(Number(e.target.value) / 100)} className="w-full bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5 text-white" /></label>
                    </div>
                    <div className="flex items-center gap-2">
                      <input type="color" value={stampColor} onChange={(e) => setStampColor(e.target.value)} className="w-8 h-6 rounded bg-transparent border border-slate-700" title="Text color" />
                      <input value={stampBg} onChange={(e) => setStampBg(e.target.value)} placeholder="Bg hex optional (#FEF3C7)" className="flex-1 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-[10px]" />
                    </div>
                    <div className="grid grid-cols-2 gap-1.5">
                      <button
                        onClick={async () => {
                          if (!stampText.trim()) return;
                          setBusy('Embedding text...');
                          try {
                            const next = await embedTextBlockOnPage(content.pdfBase64, {
                              pageNumber,
                              text: stampText,
                              xRatio: stampX,
                              yRatio: stampY,
                              fontSize: stampSize,
                              color: stampColor,
                              bgColor: stampBg.trim() || undefined,
                            });
                            await commitPdfChange(next, 'Text Added', `Embedded text on page ${pageNumber}.`);
                            setStampText('');
                          } finally {
                            setBusy(null);
                          }
                        }}
                        className="py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold"
                      >
                        Place Text
                      </button>
                      <button onClick={() => insertImgInputRef.current?.click()} className="py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 flex items-center justify-center gap-1">
                        <ImageIcon className="w-3.5 h-3.5" /> Image
                      </button>
                    </div>
                  </div>

                  {/* Watermark, Header/Footer, Numbers, Borders */}
                  <div className="space-y-2 pt-2 border-t border-slate-800">
                    <div className="font-bold text-slate-200 flex items-center gap-1.5"><Stamp className="w-3.5 h-3.5 text-purple-400" /> Page Design & Branding</div>
                    <div className="flex gap-1.5">
                      <input value={watermarkText} onChange={(e) => setWatermarkText(e.target.value)} className="flex-1 bg-slate-950 border border-slate-700 rounded px-2 py-1" dir="auto" />
                      <button onClick={() => handleAddWatermark({ text: watermarkText })} className="px-2.5 py-1 rounded bg-purple-600/25 border border-purple-500/40 text-purple-200">Stamp</button>
                    </div>
                    <div className="flex flex-wrap gap-1">
                      {[
                        { label: 'APPROVED', color: '#059669' },
                        { label: 'DRAFT', color: '#D97706' },
                        { label: 'URGENT', color: '#DC2626' },
                        { label: 'معتمد', color: '#059669' },
                        { label: 'سري', color: '#DC2626' },
                        { label: 'مسودة', color: '#D97706' },
                      ].map((st) => (
                        <button
                          key={st.label}
                          onClick={async () => {
                            setBusy(`Stamping ${st.label}...`);
                            try {
                              const next = await embedTextBlockOnPage(content.pdfBase64, {
                                pageNumber,
                                text: st.label,
                                xRatio: 0.68,
                                yRatio: 0.08,
                                fontSize: 16,
                                bold: true,
                                color: st.color,
                                borderColor: st.color,
                                bgColor: '#FFFFFF',
                                opacity: 0.9,
                              });
                              await commitPdfChange(next, 'Quick Stamp', `Stamped "${st.label}" on page ${pageNumber}.`);
                            } finally {
                              setBusy(null);
                            }
                          }}
                          className="px-2 py-0.5 rounded border border-slate-700 bg-slate-900 hover:bg-slate-800 text-[10px] font-bold"
                          style={{ color: st.color }}
                        >
                          {st.label}
                        </button>
                      ))}
                    </div>
                    <input value={headerText} onChange={(e) => setHeaderText(e.target.value)} placeholder="Header text (all pages, RTL OK)" className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1" dir="auto" />
                    <input value={footerText} onChange={(e) => setFooterText(e.target.value)} placeholder="Footer text (all pages, RTL OK)" className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1" dir="auto" />
                    <button onClick={async () => { setBusy('Applying H/F...'); try { await commitPdfChange(await applyHeaderFooterToAllPages(content.pdfBase64, { header: headerText, footer: footerText, showDivider: true }), 'Header/Footer', 'Applied to all pages.'); } finally { setBusy(null); } }} className="w-full py-1 rounded bg-slate-800 hover:bg-slate-700">Apply Header / Footer</button>
                    <div className="flex gap-1.5">
                      <select value={pageNumFormat} onChange={(e) => setPageNumFormat(e.target.value as 'short' | 'full' | 'ar')} className="flex-1 bg-slate-950 border border-slate-700 rounded px-2 py-1 text-[11px]">
                        <option value="full">Page X of Y</option>
                        <option value="short">X / Y</option>
                        <option value="ar">صفحة X من Y (Arabic)</option>
                      </select>
                      <button onClick={async () => { setBusy('Numbering...'); try { await commitPdfChange(await applyPageNumbers(content.pdfBase64, { format: pageNumFormat }), 'Page Numbers', `Format: ${pageNumFormat}`); } finally { setBusy(null); } }} className="px-3 py-1 rounded bg-slate-800 hover:bg-slate-700"># Pages</button>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <input type="color" value={borderColor} onChange={(e) => setBorderColor(e.target.value)} className="w-7 h-6 bg-transparent border border-slate-700 rounded" />
                      <input type="color" value={tintColor} onChange={(e) => setTintColor(e.target.value)} className="w-7 h-6 bg-transparent border border-slate-700 rounded" />
                      <button onClick={async () => { setBusy('Styling pages...'); try { await commitPdfChange(await applyPageBorderAndBackground(content.pdfBase64, { borderColor, tintColor, tintOpacity: 0.06 }), 'Page Style', 'Added border & tint.'); } finally { setBusy(null); } }} className="flex-1 py-1 rounded bg-slate-800 hover:bg-slate-700">Border + Tint</button>
                    </div>
                  </div>

                  {/* Signature Pad */}
                  <div className="space-y-1.5 pt-2 border-t border-slate-800">
                    <div className="font-bold text-slate-200">Hand-Drawn Signature</div>
                    <canvas
                      ref={sigCanvasRef}
                      width={280}
                      height={90}
                      onMouseDown={(e) => {
                        setSigDrawing(true);
                        const r = e.currentTarget.getBoundingClientRect();
                        const ctx = e.currentTarget.getContext('2d')!;
                        ctx.beginPath();
                        ctx.moveTo(e.clientX - r.left, e.clientY - r.top);
                      }}
                      onMouseMove={(e) => {
                        if (!sigDrawing) return;
                        const r = e.currentTarget.getBoundingClientRect();
                        const ctx = e.currentTarget.getContext('2d')!;
                        ctx.strokeStyle = '#0F172A';
                        ctx.lineWidth = 2.5;
                        ctx.lineCap = 'round';
                        ctx.lineTo(e.clientX - r.left, e.clientY - r.top);
                        ctx.stroke();
                      }}
                      onMouseUp={() => setSigDrawing(false)}
                      onMouseLeave={() => setSigDrawing(false)}
                      className="w-full h-[90px] bg-white rounded-lg border border-slate-600 cursor-crosshair"
                    />
                    <div className="flex gap-1.5">
                      <button onClick={handleSigBurn} className="flex-1 py-1 rounded bg-blue-600 hover:bg-blue-500 text-white font-semibold">Embed Signature</button>
                      <button onClick={() => sigCanvasRef.current?.getContext('2d')?.clearRect(0, 0, 280, 90)} className="px-2.5 py-1 rounded bg-slate-800">Clear</button>
                    </div>
                  </div>
                </>
              )}

              {activeTab === 'forms' && (
                <>
                  {/* Create AcroForm Field */}
                  <div className="space-y-2">
                    <div className="font-bold text-slate-200">Add Interactive AcroForm Field</div>
                    <input value={newFieldName} onChange={(e) => setNewFieldName(e.target.value)} placeholder="Field name (e.g. FullName)" className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1" />
                    <select value={newFieldType} onChange={(e) => setNewFieldType(e.target.value as typeof newFieldType)} className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1">
                      <option value="text">Text Input</option>
                      <option value="checkbox">Checkbox</option>
                      <option value="dropdown">Dropdown Select</option>
                      <option value="radio">Radio Group</option>
                    </select>
                    {(newFieldType === 'dropdown' || newFieldType === 'radio') && (
                      <input value={newFieldOptions} onChange={(e) => setNewFieldOptions(e.target.value)} placeholder="Opt1, Opt2, Opt3" className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1" />
                    )}
                    <button
                      onClick={async () => {
                        if (!newFieldName.trim()) return showNotice('err', 'Enter a field name.');
                        setBusy('Creating field...');
                        try {
                          const next = await createAcroFormField(content.pdfBase64, {
                            pageNumber,
                            fieldName: newFieldName,
                            fieldType: newFieldType,
                            options: newFieldOptions.split(',').map((s) => s.trim()).filter(Boolean),
                          });
                          await commitPdfChange(next, 'Form Field', `Added ${newFieldType} "${newFieldName}".`);
                          setNewFieldName('');
                          setFormFields(await readPdfFormFields(next));
                        } catch (e) {
                          showNotice('err', e instanceof Error ? e.message : 'Form field creation failed.');
                        } finally {
                          setBusy(null);
                        }
                      }}
                      className="w-full py-1.5 rounded bg-blue-600 hover:bg-blue-500 text-white font-semibold"
                    >
                      Add Field to Page {pageNumber}
                    </button>
                  </div>

                  {/* Fill / Flatten / Export Existing Fields */}
                  <div className="space-y-2 pt-2 border-t border-slate-800">
                    <div className="font-bold text-slate-200">Form Fields ({formFields.length})</div>
                    {formFields.length === 0 ? (
                      <div className="text-[11px] text-slate-500">No AcroForm fields in this PDF yet.</div>
                    ) : (
                      <>
                        <div className="space-y-1.5 max-h-40 overflow-y-auto">
                          {formFields.map((f) => (
                            <div key={f.name} className="space-y-0.5">
                              <label className="text-[10px] text-slate-400">{f.name} ({f.type})</label>
                              {f.type === 'checkbox' ? (
                                <input
                                  type="checkbox"
                                  checked={formValues[f.name] === 'true'}
                                  onChange={(e) => setFormValues({ ...formValues, [f.name]: e.target.checked ? 'true' : 'false' })}
                                  className="ml-2"
                                />
                              ) : f.type === 'dropdown' || f.type === 'radio' ? (
                                <select
                                  value={formValues[f.name] || ''}
                                  onChange={(e) => setFormValues({ ...formValues, [f.name]: e.target.value })}
                                  className="w-full bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5"
                                >
                                  {(f.options || []).map((o) => <option key={o} value={o}>{o}</option>)}
                                </select>
                              ) : (
                                <input
                                  value={formValues[f.name] || ''}
                                  onChange={(e) => setFormValues({ ...formValues, [f.name]: e.target.value })}
                                  className="w-full bg-slate-950 border border-slate-700 rounded px-1.5 py-0.5"
                                />
                              )}
                            </div>
                          ))}
                        </div>
                        <div className="grid grid-cols-2 gap-1.5">
                          <button onClick={async () => { await commitPdfChange(await fillPdfFormFields(content.pdfBase64, formValues, false), 'Filled Form', 'Updated interactive fields.'); }} className="py-1 rounded bg-emerald-600/30 border border-emerald-500/40 text-emerald-200">Save Values</button>
                          <button onClick={async () => { await commitPdfChange(await fillPdfFormFields(content.pdfBase64, formValues, true), 'Flattened Form', 'Locked fields permanently.'); setFormFields([]); }} className="py-1 rounded bg-amber-600/25 border border-amber-500/40 text-amber-200">Flatten</button>
                        </div>
                        <div className="grid grid-cols-3 gap-1">
                          <button onClick={() => triggerBlobDownload(new Blob([JSON.stringify(formFields.map((f) => ({ ...f, value: formValues[f.name] })), null, 2)], { type: 'application/json' }), 'form_data.json')} className="py-1 rounded bg-slate-800 hover:bg-slate-700">JSON</button>
                          <button onClick={() => triggerBlobDownload(exportFormFieldsToCsvBlob(formFields.map((f) => ({ ...f, value: formValues[f.name] }))), 'form_data.csv')} className="py-1 rounded bg-slate-800 hover:bg-slate-700">CSV</button>
                          <button onClick={() => triggerBlobDownload(exportFormFieldsToXlsxBlob(formFields.map((f) => ({ ...f, value: formValues[f.name] }))), 'form_data.xlsx')} className="py-1 rounded bg-slate-800 hover:bg-slate-700">XLSX</button>
                        </div>
                      </>
                    )}
                  </div>

                  {/* Flattened Redaction */}
                  <div className="space-y-2 pt-2 border-t border-slate-800">
                    <div className="font-bold text-slate-200">Permanent Flattened Redaction</div>
                    <div className="grid grid-cols-4 gap-1 text-[10px]">
                      {(['x', 'y', 'w', 'h'] as const).map((k) => (
                        <label key={k} className="text-slate-400">
                          {k.toUpperCase()}%
                          <input type="number" min={0} max={100} value={redactPct[k]} onChange={(e) => setRedactPct({ ...redactPct, [k]: Number(e.target.value) || 0 })} className="w-full bg-slate-950 border border-slate-700 rounded px-1 py-0.5 text-white" />
                        </label>
                      ))}
                    </div>
                    <button
                      onClick={async () => {
                        setBusy('Redacting region...');
                        try {
                          const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
                          const p = doc.getPage(Math.max(0, Math.min(doc.getPageCount() - 1, pageNumber - 1)));
                          const { width, height } = p.getSize();
                          const rx = (redactPct.x / 100) * width;
                          const rw = (redactPct.w / 100) * width;
                          const rh = (redactPct.h / 100) * height;
                          const ry = height - (redactPct.y / 100) * height - rh;
                          p.drawRectangle({ x: rx, y: ry, width: rw, height: rh, color: rgb(0, 0, 0) });
                          // Rasterize page so underlying text cannot be copied out
                          const tempB64 = uint8ArrayToBase64(await doc.save());
                          const rendered = await renderPageToDataUrl(tempB64, pageNumber, { scale: 1.8, format: 'jpeg', quality: 0.9 });
                          const out = await PDFDocument.load(base64ToUint8Array(tempB64), { ignoreEncryption: true });
                          const img = await out.embedJpg(base64ToUint8Array(rendered.dataUrl));
                          const newPage = out.insertPage(pageNumber - 1, [width, height]);
                          newPage.drawImage(img, { x: 0, y: 0, width, height });
                          out.removePage(pageNumber);
                          await commitPdfChange(uint8ArrayToBase64(await out.save()), 'Redacted', `Permanently flattened redaction on page ${pageNumber}.`);
                        } finally {
                          setBusy(null);
                        }
                      }}
                      className="w-full py-1.5 rounded bg-red-600/30 hover:bg-red-600/50 border border-red-500/40 text-red-200 font-semibold"
                    >
                      Apply Permanent Redaction
                    </button>
                  </div>

                  {/* Metadata */}
                  <div className="space-y-1.5 pt-2 border-t border-slate-800">
                    <div className="font-bold text-slate-200">Document Metadata</div>
                    <input value={metadata.title} onChange={(e) => setMetadata({ ...metadata, title: e.target.value })} placeholder="Title" className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1" />
                    <input value={metadata.author} onChange={(e) => setMetadata({ ...metadata, author: e.target.value })} placeholder="Author" className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1" />
                    <input value={metadata.subject} onChange={(e) => setMetadata({ ...metadata, subject: e.target.value })} placeholder="Subject" className="w-full bg-slate-950 border border-slate-700 rounded px-2 py-1" />
                    <button
                      onClick={async () => {
                        const doc = await PDFDocument.load(base64ToUint8Array(content.pdfBase64), { ignoreEncryption: true });
                        doc.setTitle(metadata.title);
                        doc.setAuthor(metadata.author);
                        doc.setSubject(metadata.subject);
                        doc.setKeywords(metadata.keywords.split(',').map((k) => k.trim()).filter(Boolean));
                        await commitPdfChange(uint8ArrayToBase64(await doc.save()), 'Metadata Saved', 'Updated title/author/subject.');
                      }}
                      className="w-full py-1 rounded bg-slate-800 hover:bg-slate-700"
                    >
                      Save Metadata
                    </button>
                  </div>

                  {/* Honest Security Notice */}
                  <div className="bg-amber-500/10 border border-amber-500/30 rounded-xl p-2.5 text-[10px] text-amber-200/90 leading-relaxed">
                    <strong>Security Status:</strong> Permanent flattened redaction & AcroForm locking are <strong>Implemented</strong>.
                    Cryptographic <strong>AES-256 password encryption / unlock</strong> and <strong>PKI digital signatures</strong> are{' '}
                    <strong>Planned</strong> (require the native Rust <code>lopdf</code> backend).
                  </div>
                </>
              )}
                </aside>
              )}
            </div>
          </div>
        )}
      </div>

      {/* Studio Status Bar */}
      <div className="h-6 px-3 border-t border-slate-800 bg-[#0B1222] flex items-center justify-between text-[11px] text-slate-400 shrink-0 select-none">
        <span className="truncate">
          Smart PDF · Page {pageNumber} of {content.pageCount || 1} · {Math.round(zoom * 100)}%
        </span>
        <span className="font-medium text-slate-300 shrink-0">Developed by Slimani Salim</span>
      </div>

      {/* Modals */}
      <PdfDocCreatorModal
        open={docCreatorOpen}
        initialPrompt={docCreatorPrompt}
        sourceText={content.extractedText}
        aiModel={aiModel}
        onClose={() => setDocCreatorOpen(false)}
        onCreatedPdf={async (b64, newTitle, pageCount, plainText) => {
          await commitPdfChange(b64, 'AI Created PDF', `${newTitle} (${pageCount} pages)`, {
            fileName: `${newTitle.replace(/[\\/:*?"<>|]/g, '_')}.pdf`,
            pageCount,
            extractedText: plainText,
          });
          setPageNumber(1);
          setActiveTab('home');
        }}
      />

      <PdfQualityModal
        open={qcOpen}
        report={qcReport}
        loading={qcLoading}
        onClose={() => setQcOpen(false)}
        onAutoFix={handleQcAutoFix}
      />

      <PdfSignModal
        open={signModalOpen}
        onClose={() => setSignModalOpen(false)}
        onInsertSignature={async (dataUrl, flattenNow) => {
          if (flattenNow) {
            setBusy('Embedding signature...');
            try {
              const next = await embedImageDataUrlOnPage(content.pdfBase64, {
                pageNumber,
                dataUrl,
                xRatio: 0.76,
                yRatio: 0.85,
                widthRatio: 0.26,
              });
              await commitPdfChange(next, 'Signed Document', `Embedded signature on page ${pageNumber}.`);
            } finally {
              setBusy(null);
            }
          } else {
            handleAddImageDataUrlAsObject(dataUrl, 'signature');
          }
        }}
      />

      <PdfLinkModal
        open={Boolean(linkModalDraft)}
        pageCount={content.pageCount || 1}
        initial={linkModalDraft}
        onClose={() => setLinkModalDraft(null)}
        onSave={({ linkType, linkTarget, label, visibleBorder }) => {
          if (!linkModalDraft) return;
          if (linkModalDraft.id) {
            handleUpdateObject(linkModalDraft.id, {
              linkType,
              linkTarget,
              text: label,
              borderColor: visibleBorder ? '#0284C7' : '',
            });
            showNotice('ok', 'Link updated.');
          } else {
            const id = crypto.randomUUID();
            handleCreateObject({
              id,
              page: linkModalDraft.page || pageNumber,
              kind: 'link',
              x: linkModalDraft.x ?? 0.1,
              y: linkModalDraft.y ?? 0.2,
              w: linkModalDraft.w ?? 0.28,
              h: linkModalDraft.h ?? 0.045,
              linkType,
              linkTarget,
              text: label || (linkType === 'page' ? `Page ${linkTarget}` : linkTarget.slice(0, 26)),
              borderColor: visibleBorder ? '#0284C7' : '',
              opacity: 1,
              zIndex: (content.pageObjects || []).length + 1,
              createdAt: new Date().toISOString(),
            });
            setSelectedObjectId(id);
            setHomeSidebar('links');
            showNotice('ok', 'Clickable PDF link added.');
          }
        }}
      />

      <PdfSnapshotModal
        dataUrl={snapshotDataUrl}
        onClose={() => setSnapshotDataUrl(null)}
        onCopyClipboard={async () => {
          if (!snapshotDataUrl) return;
          try {
            const res = await fetch(snapshotDataUrl);
            const blob = await res.blob();
            if (navigator.clipboard && 'ClipboardItem' in window) {
              await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
              showNotice('ok', 'Snapshot copied to clipboard.');
            } else {
              triggerBlobDownload(blob, `snapshot_p${pageNumber}.png`);
              showNotice('ok', 'Snapshot downloaded as PNG.');
            }
          } catch {
            showNotice('err', 'Clipboard write blocked — use Download PNG.');
          }
          setSnapshotDataUrl(null);
        }}
        onDownload={async () => {
          if (!snapshotDataUrl) return;
          const res = await fetch(snapshotDataUrl);
          triggerBlobDownload(await res.blob(), `snapshot_p${pageNumber}.png`);
          setSnapshotDataUrl(null);
        }}
        onInsertOntoPage={() => {
          if (!snapshotDataUrl) return;
          handleAddImageDataUrlAsObject(snapshotDataUrl, 'image');
          setSnapshotDataUrl(null);
        }}
      />

      <PdfFindReplaceModal
        open={findReplaceOpen}
        pageNumber={pageNumber}
        initialFind={searchQuery}
        onClose={() => setFindReplaceOpen(false)}
        onFindJump={handleFindJump}
        onReplaceOnPage={handleReplaceOnPage}
      />

      <PdfBookmarkModal
        open={bookmarkModalOpen}
        pageNumber={pageNumber}
        onClose={() => setBookmarkModalOpen(false)}
        onAdd={(bmTitle) => {
          const bm: PdfBookmark = { id: crypto.randomUUID(), title: bmTitle, page: pageNumber };
          onChange({ ...content, bookmarks: [...(content.bookmarks || []), bm] });
          setHomeSidebar('bookmarks');
          showNotice('ok', `Added bookmark "${bmTitle}" for page ${pageNumber}.`);
        }}
      />

      <PdfOrganizeModals
        modal={orgModal}
        pageCount={content.pageCount || 1}
        activePage={pageNumber}
        selectedPages={selectedPages}
        watermarks={content.watermarks || []}
        onClose={() => setOrgModal(null)}
        onInsertBlank={async ({ position, count, presetKey }) => {
          const total = content.pageCount || 1;
          const idx =
            position === 'start' ? 0 :
            position === 'end' ? total :
            position === 'before' ? pageNumber - 1 :
            pageNumber;
          const preset = presetKey !== 'match' ? PAGE_SIZE_PRESETS[presetKey] : undefined;
          setBusy('Inserting blank page(s)...');
          try {
            const next = await insertBlankPageAt(content.pdfBase64, idx, {
              widthPt: preset?.w,
              heightPt: preset?.h,
              count,
            });
            await commitPdfChange(next, 'Inserted Blank', `Added ${count} blank page(s) (${position}).`);
          } finally {
            setBusy(null);
          }
        }}
        onInsertText={async ({ title: txtTitle, text, fontSize, position }) => {
          const total = content.pageCount || 1;
          const idx =
            position === 'start' ? 0 :
            position === 'end' ? total :
            position === 'before' ? pageNumber - 1 :
            pageNumber;
          setBusy('Paginating text into PDF pages...');
          try {
            const res = await insertTextAsPdfPages(content.pdfBase64, text, idx, { fontSize, title: txtTitle });
            await commitPdfChange(res.pdfBase64, 'Inserted Text', `Added ${res.insertedPages} text page(s) (${position}).`);
          } catch (e) {
            showNotice('err', e instanceof Error ? e.message : 'Insert text failed.');
          } finally {
            setBusy(null);
          }
        }}
        onInsertRtf={async ({ title: rtfTitle, text, fontSize, position }) => {
          const total = content.pageCount || 1;
          const idx =
            position === 'start' ? 0 :
            position === 'end' ? total :
            position === 'before' ? pageNumber - 1 :
            pageNumber;
          setBusy('Converting RTF into PDF pages...');
          try {
            const res = await insertTextAsPdfPages(content.pdfBase64, text, idx, { fontSize, title: rtfTitle });
            await commitPdfChange(res.pdfBase64, 'Inserted RTF', `Added ${res.insertedPages} RTF page(s) (${position}).`);
          } catch (e) {
            showNotice('err', e instanceof Error ? e.message : 'Insert RTF failed.');
          } finally {
            setBusy(null);
          }
        }}
        onExtract={async (rangeStr, mode) => {
          const pages = parsePageRange(rangeStr, content.pageCount || 1);
          if (!pages.length) return showNotice('err', 'Invalid page range.');
          setBusy('Extracting pages...');
          try {
            const extracted = await extractPageIndices(content.pdfBase64, pages);
            if (mode === 'replace') {
              await commitPdfChange(extracted, 'Extracted Pages', `Kept page(s) ${pages.join(', ')}.`);
              setPageNumber(1);
              setSelectedPages([1]);
            } else {
              const extBytes = base64ToUint8Array(extracted);
              triggerBlobDownload(
                new Blob([extBytes.buffer.slice(extBytes.byteOffset, extBytes.byteOffset + extBytes.byteLength) as ArrayBuffer], { type: 'application/pdf' }),
                `extracted_${rangeStr.replace(/\s+/g, '')}.pdf`
              );
              showNotice('ok', `Downloaded extracted page(s) ${pages.join(', ')}.`);
            }
          } finally {
            setBusy(null);
          }
        }}
        onMove={async (rangeStr, target, destPage) => {
          const pages = parsePageRange(rangeStr, content.pageCount || 1);
          if (!pages.length) return showNotice('err', 'Invalid page range.');
          const total = content.pageCount || 1;
          const insertIdx =
            target === 'start' ? 0 :
            target === 'end' ? total :
            target === 'before' ? destPage - 1 :
            destPage;
          setBusy('Moving pages...');
          try {
            const next = await movePdfPages(content.pdfBase64, pages, insertIdx);
            await commitPdfChange(next, 'Moved Pages', `Moved page(s) ${pages.join(', ')}.`);
          } finally {
            setBusy(null);
          }
        }}
        onSplit={async (pagesPerChunk) => {
          setBusy('Splitting PDF...');
          try {
            const chunks = await splitPdfIntoChunks(content.pdfBase64, pagesPerChunk);
            const baseName = (content.fileName || 'document').replace(/\.pdf$/i, '');
            chunks.forEach((ch, idx) => {
              setTimeout(() => {
                const bytes = base64ToUint8Array(ch.pdfBase64);
                triggerBlobDownload(
                  new Blob([bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer], { type: 'application/pdf' }),
                  `${baseName}_${ch.label}.pdf`
                );
              }, idx * 180);
            });
            showNotice('ok', `Split into ${chunks.length} PDF file(s).`);
          } finally {
            setBusy(null);
          }
        }}
        onSwap={async (a, b) => {
          setBusy('Swapping pages...');
          try {
            const next = await swapPdfPages(content.pdfBase64, a, b);
            await commitPdfChange(next, 'Swapped Pages', `Swapped page ${a} ↔ page ${b}.`);
          } finally {
            setBusy(null);
          }
        }}
        onRotate={async (deg, scope) => {
          const total = content.pageCount || 1;
          const all = Array.from({ length: total }, (_, i) => i + 1);
          const targets =
            scope === 'all' ? all :
            scope === 'current' ? [pageNumber] :
            scope === 'odd' ? all.filter((p) => p % 2 === 1) :
            scope === 'even' ? all.filter((p) => p % 2 === 0) :
            selectedPages.length ? selectedPages : [pageNumber];
          setBusy('Rotating pages...');
          try {
            const next = await rotatePdfPages(content.pdfBase64, targets, deg);
            await commitPdfChange(next, 'Rotated Pages', `Rotated ${targets.length} page(s) by ${deg}°.`);
          } finally {
            setBusy(null);
          }
        }}
        onCrop={async (margins, scope) => {
          const total = content.pageCount || 1;
          const targets = scope === 'all'
            ? Array.from({ length: total }, (_, i) => i + 1)
            : selectedPages.length ? selectedPages : [pageNumber];
          setBusy('Cropping pages...');
          try {
            const next = await cropPdfPages(content.pdfBase64, targets, margins);
            await commitPdfChange(next, 'Cropped Pages', `Cropped ${targets.length} page(s).`);
          } finally {
            setBusy(null);
          }
        }}
        onResize={async (presetKey) => {
          setBusy('Resizing pages...');
          try {
            const next = await resizePdfPages(content.pdfBase64, presetKey);
            await commitPdfChange(next, 'Resized', PAGE_SIZE_PRESETS[presetKey].label);
          } finally {
            setBusy(null);
          }
        }}
        onWatermark={handleAddWatermark}
        onToggleWatermark={handleToggleWatermark}
        onDeleteWatermark={handleDeleteWatermark}
        onRemoveAllWatermarks={handleRemoveAllWatermarks}
        onOpenAddWatermark={() => setOrgModal('watermark')}
        onBackground={async (opts) => {
          setBusy('Styling pages...');
          try {
            const next = await applyPageBorderAndBackground(content.pdfBase64, opts);
            await commitPdfChange(next, 'Background & Border', 'Applied to all pages.');
          } finally {
            setBusy(null);
          }
        }}
        onHeaderFooter={async (opts) => {
          setBusy('Applying header/footer...');
          try {
            const next = await applyHeaderFooterToAllPages(content.pdfBase64, opts);
            await commitPdfChange(next, 'Header / Footer', 'Applied to all pages.');
          } finally {
            setBusy(null);
          }
        }}
        onBates={async (opts) => {
          setBusy('Applying Bates numbering...');
          try {
            const next = await applyBatesNumbering(content.pdfBase64, opts);
            const sample = `${opts.prefix}${String(opts.startNumber).padStart(opts.digits, '0')}${opts.suffix}`;
            await commitPdfChange(next, 'Bates Numbering', `Stamped starting at ${sample}.`);
          } finally {
            setBusy(null);
          }
        }}
        onPageNumbers={async (opts) => {
          setBusy('Numbering pages...');
          try {
            const next = await applyPageNumbers(content.pdfBase64, opts);
            await commitPdfChange(next, 'Page Numbers', `Format: ${opts.format}, start: ${opts.startNumber}.`);
          } finally {
            setBusy(null);
          }
        }}
        onCompress={async (preset) => {
          setBusy('Compressing PDF...');
          try {
            const res = await compressPdf(content.pdfBase64, preset);
            await commitPdfChange(res.pdfBase64, 'Compressed', `${res.method} • ${Math.round(res.beforeBytes / 1024)}KB → ${Math.round(res.afterBytes / 1024)}KB (${res.ratioPct}%)`);
          } catch (e) {
            showNotice('err', e instanceof Error ? e.message : 'Compression failed.');
          } finally {
            setBusy(null);
          }
        }}
      />

      {/* Comment Tab Modals */}
      <PdfSoundModal
        open={soundModalOpen}
        onClose={() => setSoundModalOpen(false)}
        onInsertSound={(audioDataUrl, name) => {
          const id = crypto.randomUUID();
          handleCreateObject({
            id,
            page: pageNumber,
            kind: 'sound',
            x: 0.14,
            y: 0.28,
            w: 0.34,
            h: 0.085,
            text: name,
            audioName: name,
            audioDataUrl,
            author: commentStyle.author,
            color: commentStyle.strokeColor,
            opacity: commentStyle.opacity,
            zIndex: (content.pageObjects || []).length + 1,
            createdAt: new Date().toISOString(),
          });
          setSelectedObjectId(id);
          showNotice('ok', `Added sound note "${name}".`);
        }}
      />

      <PdfAdd3dModal
        open={add3dModalOpen}
        onClose={() => setAdd3dModalOpen(false)}
        onInsert3d={(shape, label, fileName) => {
          const id = crypto.randomUUID();
          handleCreateObject({
            id,
            page: pageNumber,
            kind: 'model3d',
            x: 0.35,
            y: 0.32,
            w: 0.28,
            h: 0.18,
            text: label,
            model3dShape: shape,
            model3dFileName: fileName,
            author: commentStyle.author,
            color: '#0284C7',
            opacity: commentStyle.opacity,
            zIndex: (content.pageObjects || []).length + 1,
            createdAt: new Date().toISOString(),
          });
          setSelectedObjectId(id);
          showNotice('ok', `Inserted 3D preview object (${shape}).`);
        }}
      />

      <PdfCommentsSummaryModal
        open={summaryModalOpen}
        fileName={content.fileName || title || 'document.pdf'}
        objects={pageObjects.filter((o) => o.kind !== 'image' && o.kind !== 'signature' && o.kind !== 'link')}
        annotations={content.annotations || []}
        onClose={() => setSummaryModalOpen(false)}
        onJumpTo={(p, id) => {
          setPageNumber(p);
          if (id) setSelectedObjectId(id);
          setActiveTab('comment');
        }}
      />

      <PdfCommentStylesModal
        open={stylesModalOpen}
        styleConfig={commentStyle}
        onChange={setCommentStyle}
        onClose={() => setStylesModalOpen(false)}
      />

      {/* Convert Tab Modals */}
      <PdfConvertModals
        modal={convertModal}
        pdfBase64={content.pdfBase64}
        pageNumber={pageNumber}
        pageCount={content.pageCount || 1}
        aiModel={aiModel}
        onClose={() => setConvertModal(null)}
        onScanCaptured={async (dataUrls, mode) => {
          setBusy(`Saving ${dataUrls.length} scanned page(s)...`);
          try {
            if (mode === 'replace') {
              const blank = await createBlankPdfBase64();
              const withScans = await insertImagesAsPdfPages(blank, dataUrls, 1);
              const trimmed = await deletePdfPages(withScans, [1]);
              await commitPdfChange(trimmed, 'Scanned PDF Created', `Created ${dataUrls.length} scanned page(s).`);
              setPageNumber(1);
            } else {
              const next = await insertImagesAsPdfPages(content.pdfBase64, dataUrls, content.pageCount || 1);
              await commitPdfChange(next, 'Appended Scans', `Added ${dataUrls.length} scanned page(s).`);
            }
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Scan insert failed.');
          } finally {
            setBusy(null);
          }
        }}
        onCreateBlank={async (presetKey, landscape, pages, mode) => {
          setBusy('Creating blank page(s)...');
          try {
            const preset = PAGE_SIZE_PRESETS[presetKey] || PAGE_SIZE_PRESETS.A4;
            const w = landscape ? preset.h : preset.w;
            const h = landscape ? preset.w : preset.h;
            const blankB64 = await createBlankPdfBase64(w, h, pages);
            if (mode === 'replace') {
              await commitPdfChange(blankB64, 'New Blank PDF', `${pages} blank ${preset.label} page(s).`);
              setPageNumber(1);
            } else {
              const merged = await mergeMultiplePdfs([content.pdfBase64, blankB64]);
              await commitPdfChange(merged, 'Appended Blank', `Added ${pages} blank ${preset.label} page(s).`);
            }
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Blank page creation failed.');
          } finally {
            setBusy(null);
          }
        }}
        onRasterize={async (targets, scale, format, quality) => {
          setBusy(`Rasterizing ${targets.length} page(s)...`);
          try {
            const next = await rasterizePdfPages(content.pdfBase64, targets, { scale, format, quality });
            await commitPdfChange(next, 'Rasterized Pages', `Flattened ${targets.length} page(s) (${Math.round(scale * 72)} DPI ${format.toUpperCase()}).`);
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Rasterize failed.');
          } finally {
            setBusy(null);
          }
        }}
        onExportImages={async (targets, format, scale, quality) => {
          setBusy(`Exporting ${targets.length} page(s) as ${format.toUpperCase()}...`);
          try {
            const res = await exportPdfPagesToImagesBundle(
              content.pdfBase64,
              content.fileName || title || 'document',
              targets,
              { format, scale, quality }
            );
            triggerBlobDownload(res.blob, res.filename);
            showNotice('ok', res.isZip ? `Downloaded ZIP with ${res.count} image(s).` : `Exported ${res.filename}.`);
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Image export failed.');
          } finally {
            setBusy(null);
          }
        }}
        onSaveOcrText={async (text, pagesLabel) => {
          setBusy('Saving OCR text...');
          try {
            const next = await embedTextBlockOnPage(content.pdfBase64, {
              pageNumber,
              text: text.slice(0, 1200),
              xRatio: 0.04,
              yRatio: 0.04,
              fontSize: 8,
              color: '#0F172A',
              opacity: 0.04,
            });
            await commitPdfChange(next, 'OCR Embedded', `Saved OCR text (${pagesLabel}) to index.`, {
              extractedText: `${content.extractedText}\n\n[OCR ${pagesLabel}]\n${text}`,
            });
          } finally {
            setBusy(null);
          }
        }}
        onEnhanceScans={async (targets, opts) => {
          setBusy(`Enhancing ${targets.length} scanned page(s)...`);
          try {
            const next = await enhanceScannedPagesBatch(content.pdfBase64, targets, opts);
            await commitPdfChange(next, 'Enhanced Scans', `Cleaned ${targets.length} page(s) (${opts.preset}).`);
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Scan enhancement failed.');
          } finally {
            setBusy(null);
          }
        }}
        onDeskewPages={async (targets, angleDeg) => {
          setBusy(`Deskewing ${targets.length} page(s) by ${angleDeg}°...`);
          try {
            const next = await deskewPdfPages(content.pdfBase64, targets, angleDeg);
            await commitPdfChange(next, 'Deskewed Pages', `Straightened ${targets.length} page(s) by ${angleDeg}°.`);
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Deskew failed.');
          } finally {
            setBusy(null);
          }
        }}
        onConvertColors={async (targets, opts) => {
          setBusy(`Converting colors on ${targets.length} page(s)...`);
          try {
            const next = await convertPdfColors(content.pdfBase64, targets, opts);
            await commitPdfChange(next, 'Converted Colors', `Applied "${opts.mode}" to ${targets.length} page(s).`);
            setActiveTab('home');
          } catch (err) {
            showNotice('err', err instanceof Error ? err.message : 'Color conversion failed.');
          } finally {
            setBusy(null);
          }
        }}
      />

      <PdfCustomizeToolbarsModal
        open={customizeToolbarsOpen}
        config={toolbarConfig}
        onChange={updateToolbarConfig}
        onClose={() => setCustomizeToolbarsOpen(false)}
      />

      {shortcutsModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden text-xs">
            <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
              <h3 className="text-sm font-bold text-white flex items-center gap-2">
                <HelpCircle className="w-4 h-4 text-sky-400" /> Keyboard Shortcuts
              </h3>
              <button onClick={() => setShortcutsModalOpen(false)} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
            </div>
            <div className="p-4 space-y-2 text-slate-200">
              {[
                ['Ctrl / Cmd + F', 'Quick Find in active page'],
                ['Ctrl / Cmd + Shift + F', 'Full Document & Advanced Search Pane'],
                ['Alt + Left / Right', 'Previous / Next View History'],
                ['Ctrl / Cmd + Shift + T', 'Crop Pages dialog'],
                ['Ctrl / Cmd + Shift + I', 'Insert PDF Pages'],
                ['Ctrl / Cmd + D', 'Duplicate selected object'],
                ['Ctrl / Cmd + C / X / V', 'Copy / Cut / Paste object'],
                ['Delete / Backspace', 'Remove selected object'],
                ['Esc', 'Return to Hand tool & clear selection'],
              ].map(([k, desc]) => (
                <div key={k} className="flex items-center justify-between py-1 border-b border-slate-800/80 last:border-0">
                  <span className="text-slate-300">{desc}</span>
                  <kbd className="px-2 py-0.5 rounded bg-slate-900 border border-slate-700 font-mono text-[10px] text-amber-300">{k}</kbd>
                </div>
              ))}
            </div>
            <div className="px-4 py-3 border-t border-slate-800 flex justify-end">
              <button onClick={() => setShortcutsModalOpen(false)} className="px-4 py-1.5 rounded-lg bg-blue-600 text-white font-semibold">Close</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
