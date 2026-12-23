import React, { useEffect, useMemo, useRef, useState } from 'react';
import DOMPurify from 'dompurify';
import { marked } from 'marked';
import {
  Download,
  FileText,
  Sparkles,
  Languages,
  Printer,
  Lock,
  Unlock,
  MessageSquare,
  GitCompare,
  Sigma,
  PanelLeft,
  Maximize2,
  Minimize2,
  X,
  Check,
  Trash2,
  Plus,
  Ruler,
  Pilcrow,
  FileUp,
  GraduationCap,
  ShieldCheck,
  BarChart2,
  BookMarked,
  Eye,
  EyeOff,
  Pin,
  PinOff,
  ChevronUp,
  ChevronDown,
  Minus,
  Mouse,
} from 'lucide-react';
import type {
  DocxContent,
  DocxComment,
  DocxCitation,
  DocumentSummary,
  XlsxContent,
} from '../types/office';
import {
  exportDocxFile,
  exportTextPdfFile,
  exportHtmlDocumentFile,
  exportMarkdownFile,
  exportTxtFile,
  exportBibtexFile,
  exportRisFile,
  importDocxFile,
} from '../engines/officeExport';
import { evaluateCell, colIndexToLetter } from '../engines/formulaEngine';
import { WordStatsModal, CitationLibraryModal, CoverAndBlocksModal } from './writer/WordProDialogs';
import { InsertChartModal, InsertSmartArtModal } from './writer/WordChartAndSmartArtModals';
import { WordEquationRibbon, InkEquationModal } from './writer/WordShapesAndEquation';
import { AcademicAgentsDrawer } from './writer/AcademicAgentsDrawer';
import { WordHomeRibbon } from './writer/WordHomeRibbon';
import { WordInsertRibbon } from './writer/WordInsertRibbon';
import { WordDesignRibbon, DESIGN_PALETTES } from './writer/WordDesignRibbon';
import { WordLayoutRibbon } from './writer/WordLayoutRibbon';
import {
  WordViewRibbon,
  ImmersiveReaderModal,
  ZoomDialogModal,
  MacrosModal,
  DocumentPropertiesModal,
  type WordViewMode,
  type PageMovementMode,
  type SavedMacro,
} from './writer/WordViewRibbon';
import {
  WordRuler,
  WordVerticalRuler,
  WordParagraphDialog,
  DEFAULT_PARAGRAPH_SETTINGS,
  type ParagraphSettingsPayload,
  type RulerTabStop,
  type TabStopAlign,
} from './writer/WordRulerAndParagraphDialog';
import {
  WordReviewRibbon,
  SpellingGrammarModal,
  ThesaurusModal,
  AccessibilityCheckerModal,
  TrackChangesOptionsModal,
  ReviewingPane,
  type MarkupDisplayMode,
  type ReviewingPaneOrientation,
  type ShowMarkupFlags,
} from './writer/WordReviewRibbon';
import {
  WordReferencesRibbon,
  FootnoteOptionsModal,
  InsertCaptionModal,
  CrossReferenceModal,
  MarkIndexEntryModal,
  MarkAuthorityModal,
  MendeleyCiteModal,
  type CitationProviderName,
} from './writer/WordReferencesRibbon';
import {
  WordMailingsRibbon,
  EnvelopesModal,
  LabelsModal,
  RecipientListModal,
  MatchFieldsModal,
  MailMergeRuleModal,
  FindRecipientModal,
  DEFAULT_FIELD_MAPPING,
  SAMPLE_RECIPIENT_COLS,
  SAMPLE_RECIPIENTS,
  type MailMergeDocType,
  type RecipientRecord,
  type FieldMapping,
} from './writer/WordMailingsRibbon';
import { WordFileBackstage } from './writer/WordFileBackstage';

const PAGE_BREAK_TAG =
  '<hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" />';
const PAGE_BREAK_SPLIT_RE = /<hr\b[^>]*data-page-break=["']true["'][^>]*>/gi;

interface DocxEditorProps {
  title: string;
  content: DocxContent;
  onChange: (next: DocxContent) => void;
  documents: DocumentSummary[];
  docId: string;
  aiModel: string;
  onSaveSnapshot?: () => void;
  onTitleChange?: (nextTitle: string) => void;
  onCreateNewDoc?: (templateKey?: string, customTitle?: string) => Promise<void>;
  onSaveAsCopy?: (newTitle: string) => Promise<void>;
  onOpenDoc?: (id: string) => Promise<void>;
  onCloseDoc?: () => void;
}

type WordRibbonTab =
  | 'File'
  | 'Home'
  | 'Insert'
  | 'Design'
  | 'Layout'
  | 'References'
  | 'Mailings'
  | 'Review'
  | 'View'
  | 'Academic AI'
  | 'Help';

const RIBBON_TABS: WordRibbonTab[] = [
  'File',
  'Home',
  'Insert',
  'Design',
  'Layout',
  'References',
  'Mailings',
  'Review',
  'View',
  'Academic AI',
  'Help',
];

const MATH_SYMBOLS = [
  '∑', '∫', '√', 'π', 'Δ', '≤', '≥', '≠', '≈', '∞', '±', '×', '÷',
  'α', 'β', 'γ', 'λ', 'μ', 'σ', 'θ', 'χ²', 'R²', 'H₀', 'H₁', '→', '∀', '∃', '∈',
];

type CitationStyleType = 'APA' | 'MLA' | 'Chicago' | 'Harvard' | 'IEEE' | 'Vancouver' | 'Springer';

export const DocxEditor: React.FC<DocxEditorProps> = ({
  title,
  content,
  onChange,
  documents,
  docId,
  aiModel,
  onSaveSnapshot,
  onTitleChange,
  onCreateNewDoc,
  onSaveAsCopy,
  onOpenDoc,
  onCloseDoc,
}) => {
  const editorRef = useRef<HTMLDivElement | null>(null);
  const pageRefs = useRef<Array<HTMLDivElement | null>>([]);
  const sheetRefs = useRef<Array<HTMLDivElement | null>>([]);
  const lastEmittedHtmlRef = useRef<string>('');
  const pendingCaretRestoreRef = useRef<{ pageIdx: number; charOffset: number; atEnd: boolean } | null>(null);
  const isPaginatingRef = useRef(false);
  const isSwitchingPageRef = useRef(false);
  const autoPaginateDepthRef = useRef(0);
  const [activePageIdx, setActivePageIdx] = useState(0);
  const activePageIdxRef = useRef(0);
  activePageIdxRef.current = activePageIdx;
  const [showFileBackstage, setShowFileBackstage] = useState(false);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const importFileInputRef = useRef<HTMLInputElement>(null);
  const [ribbonTab, setRibbonTab] = useState<WordRibbonTab>('Home');
  const [autoSave, setAutoSave] = useState(true);
  const [dirtySinceSave, setDirtySinceSave] = useState(false);
  const [showFind, setShowFind] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [useRegex, setUseRegex] = useState(false);
  const [citationStyle, setCitationStyle] = useState<CitationStyleType>('APA');
  const [showNavPane, setShowNavPane] = useState(false);
  const [showComments, setShowComments] = useState(false);
  const [showHelp, setShowHelp] = useState(false);
  const [focusMode, setFocusMode] = useState(false);
  const [readMode, setReadMode] = useState(false);
  const [zoom, setZoom] = useState(100);
  const [wheelZoomMode, setWheelZoomMode] = useState(false);
  const [ribbonPinned, setRibbonPinned] = useState<boolean>(() => localStorage.getItem('smartwriter.ribbonPinned') !== 'false');
  const [ribbonCollapsed, setRibbonCollapsed] = useState<boolean>(() => localStorage.getItem('smartwriter.ribbonPinned') === 'false');
  const [navPanePinned, setNavPanePinned] = useState(false);
  const [commentsPinned, setCommentsPinned] = useState(false);
  const [selectionPanePinned, setSelectionPanePinned] = useState(false);
  const [reviewingPanePinned, setReviewingPanePinned] = useState(false);
  const [academicDrawerPinned, setAcademicDrawerPinned] = useState(false);

  // Word Pro Panels & Modals
  const [showStatsModal, setShowStatsModal] = useState(false);
  const [showCitationModal, setShowCitationModal] = useState(false);
  const [showCoverBlocksModal, setShowCoverBlocksModal] = useState(false);
  const [showChartModal, setShowChartModal] = useState(false);
  const [showSmartArtModal, setShowSmartArtModal] = useState(false);
  const [showEquationBar, setShowEquationBar] = useState(false);
  const [showInkModal, setShowInkModal] = useState(false);
  const [showSelectionPane, setShowSelectionPane] = useState(false);
  const [selectedObjIndex, setSelectedObjIndex] = useState<number | null>(null);
  const lastClickedObjectRef = useRef<HTMLElement | null>(null);
  const [indentLeftCm, setIndentLeftCm] = useState(0);
  const [indentRightCm, setIndentRightCm] = useState(0);
  const [firstLineIndentCm, setFirstLineIndentCm] = useState(0);
  const [hangingIndentCm, setHangingIndentCm] = useState(0);
  const [spacingBeforePt, setSpacingBeforePt] = useState(0);
  const [spacingAfterPt, setSpacingAfterPt] = useState(8);
  const [tabStops, setTabStops] = useState<RulerTabStop[]>([]);
  const [activeTabAlign, setActiveTabAlign] = useState<TabStopAlign>('left');
  const [showParagraphModal, setShowParagraphModal] = useState(false);
  const [activeParaSnippet, setActiveParaSnippet] = useState('');
  const [paragraphSettings, setParagraphSettings] = useState<ParagraphSettingsPayload>(() => {
    try {
      const saved = localStorage.getItem('smartwriter.paragraphDefaults');
      if (saved) return { ...DEFAULT_PARAGRAPH_SETTINGS, ...JSON.parse(saved) };
    } catch {
      // ignore storage failure
    }
    return { ...DEFAULT_PARAGRAPH_SETTINGS, direction: content.direction };
  });

  // Word View Tab states
  const [viewMode, setViewMode] = useState<WordViewMode>('print');
  const [pageMovement, setPageMovement] = useState<PageMovementMode>('vertical');
  const [showGridlines, setShowGridlines] = useState(false);
  const [showImmersiveReader, setShowImmersiveReader] = useState(false);
  const [showZoomDialog, setShowZoomDialog] = useState(false);
  const [isSplitView, setIsSplitView] = useState(false);
  const [sideBySideDocId, setSideBySideDocId] = useState<string | null>(null);
  const [sideBySideDocInfo, setSideBySideDocInfo] = useState<{ title: string; html: string } | null>(null);
  const [syncScroll, setSyncScroll] = useState(true);
  const [showMacrosModal, setShowMacrosModal] = useState(false);
  const [isRecordingMacro, setIsRecordingMacro] = useState(false);
  const [showPropertiesModal, setShowPropertiesModal] = useState(false);
  const [macros, setMacros] = useState<SavedMacro[]>([
    {
      id: 'macro-clean',
      name: 'Normalize_Whitespace_Lines',
      description: 'Collapses extra blank lines and normalizes paragraph spacing.',
      kind: 'builtin',
    },
    {
      id: 'macro-apa',
      name: 'Format_APA_Manuscript',
      description: 'Applies Times/Serif 1.5x double-balanced line spacing and clean headings.',
      kind: 'builtin',
    },
    {
      id: 'macro-stat-box',
      name: 'Insert_Statistical_Summary_Box',
      description: 'Inserts a formatted descriptive statistics summary table at cursor.',
      kind: 'builtin',
      snippetHtml: `<table><thead><tr><th>Variable</th><th>Mean</th><th>Std. Dev.</th><th>Min</th><th>Max</th></tr></thead><tbody><tr><td>Y (Dependent)</td><td>0.00</td><td>1.00</td><td>-2.40</td><td>2.85</td></tr><tr><td>X₁ (Regressor)</td><td>0.00</td><td>1.00</td><td>-1.95</td><td>2.31</td></tr></tbody></table><p></p>`,
    },
    {
      id: 'macro-checklist',
      name: 'Insert_PeerReview_Checklist',
      description: 'Inserts an academic peer-review compliance callout at cursor.',
      kind: 'builtin',
      snippetHtml: `<div class="callout-box" style="padding:12px 16px;border:1.5px solid #2563eb;border-radius:6px;background:#eff6ff;margin:10px 0;"><strong>Peer-Review Compliance Checklist:</strong> [✓] Research Gap Stated · [✓] Methodology Verified · [✓] Citations Audited</div><p></p>`,
    },
  ]);
  const pageViewportRef = useRef<HTMLDivElement>(null);
  const sideViewportRef = useRef<HTMLDivElement>(null);

  // Academic AI Drawer
  const [showAcademicDrawer, setShowAcademicDrawer] = useState(false);
  const [academicMode, setAcademicMode] = useState<'agents' | 'audit'>('agents');

  useEffect(() => {
    localStorage.setItem('smartwriter.ribbonPinned', ribbonPinned ? 'true' : 'false');
  }, [ribbonPinned]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.ctrlKey && e.key === 'F1') {
        e.preventDefault();
        setRibbonCollapsed((c) => !c);
      } else if (e.key === 'Escape' && !ribbonPinned && !ribbonCollapsed) {
        setRibbonCollapsed(true);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [ribbonPinned, ribbonCollapsed]);

  useEffect(() => {
    const el = pageViewportRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey || wheelZoomMode)) return;
      e.preventDefault();
      const mag = Math.abs(e.deltaY) < 25 ? 4 : 8;
      const step = e.deltaY < 0 ? mag : -mag;
      setZoom((prev) => Math.max(40, Math.min(250, prev + step)));
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, [wheelZoomMode]);

  // Format painter state
  const [copiedFormat, setCopiedFormat] = useState<{
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strikeThrough: boolean;
    foreColor: string;
    hiliteColor: string;
  } | null>(null);

  // Comments & Citations & Mailings state
  const [commentInput, setCommentInput] = useState('');
  const [activeCommentIndex, setActiveCommentIndex] = useState(0);
  const [showMathMenu, setShowMathMenu] = useState(false);
  const [footnoteText, setFootnoteText] = useState('');
  const [showFootnoteInput, setShowFootnoteInput] = useState(false);

  // Word Review Tab states
  const [showSpellingModal, setShowSpellingModal] = useState(false);
  const [showThesaurusModal, setShowThesaurusModal] = useState(false);
  const [thesaurusWord, setThesaurusWord] = useState('');
  const [showAccessibilityModal, setShowAccessibilityModal] = useState(false);
  const [showTrackOptionsModal, setShowTrackOptionsModal] = useState(false);
  const [isReadingAloud, setIsReadingAloud] = useState(false);
  const [markupDisplay, setMarkupDisplay] = useState<MarkupDisplayMode>('simple');
  const [showMarkup, setShowMarkup] = useState<ShowMarkupFlags>({
    comments: true,
    insertionsDeletions: true,
    formatting: true,
    ink: true,
  });
  const [reviewingPane, setReviewingPane] = useState<ReviewingPaneOrientation>('off');
  const [hideInk, setHideInk] = useState(false);
  const [proofingLanguage, setProofingLanguage] = useState('English (US)');

  // Word References Tab states
  const [citationProvider, setCitationProvider] = useState<CitationProviderName>('Word Built-in');
  const [showFootnoteOptionsModal, setShowFootnoteOptionsModal] = useState(false);
  const [showCaptionModal, setShowCaptionModal] = useState(false);
  const [showCrossRefModal, setShowCrossRefModal] = useState(false);
  const [showMarkIndexModal, setShowMarkIndexModal] = useState(false);
  const [selectedIndexSeed, setSelectedIndexSeed] = useState('');
  const [showMarkAuthorityModal, setShowMarkAuthorityModal] = useState(false);
  const [selectedAuthoritySeed, setSelectedAuthoritySeed] = useState('');
  const [showMendeleyModal, setShowMendeleyModal] = useState(false);
  const footnotesSectionRef = useRef<HTMLDivElement>(null);

  // Mail Merge & Compare & AI state
  const [mergeSheetId, setMergeSheetId] = useState('');
  const [mergePreview, setMergePreview] = useState<string | null>(null);
  const [mergeType, setMergeType] = useState<MailMergeDocType>('Letters');
  const [recipients, setRecipients] = useState<RecipientRecord[]>([]);
  const [recipientCols, setRecipientCols] = useState<string[]>(SAMPLE_RECIPIENT_COLS);
  const [highlightMergeFields, setHighlightMergeFields] = useState(true);
  const [previewMergeMode, setPreviewMergeMode] = useState(false);
  const [activeRecordIdx, setActiveRecordIdx] = useState(0);
  const [fieldMapping, setFieldMapping] = useState<FieldMapping>(DEFAULT_FIELD_MAPPING);
  const [showEnvelopesModal, setShowEnvelopesModal] = useState(false);
  const [showLabelsModal, setShowLabelsModal] = useState(false);
  const [showRecipientsModal, setShowRecipientsModal] = useState(false);
  const [showMatchFieldsModal, setShowMatchFieldsModal] = useState(false);
  const [ruleModalKind, setRuleModalKind] = useState<'if' | 'next' | 'ask' | 'bookmark' | null>(null);
  const [showFindRecipientModal, setShowFindRecipientModal] = useState(false);
  const [compareDocId, setCompareDocId] = useState('');
  const [compareResult, setCompareResult] = useState<{ summary: string; keyDifferences: string[] } | null>(null);
  const [aiBusy, setAiBusy] = useState<string | null>(null);
  const [aiPrompt, setAiPrompt] = useState('');
  const [showAiDraft, setShowAiDraft] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [statusNote, setStatusNote] = useState<string | null>(null);

  const pagesHtml = useMemo(() => {
    if (viewMode !== 'print') return [content.html || '<p><br/></p>'];
    const raw = (content.html || '<p><br/></p>').split(PAGE_BREAK_SPLIT_RE);
    return raw.length > 0
      ? raw.map((chunk) => (chunk.trim() ? chunk : '<p><br/></p>'))
      : ['<p><br/></p>'];
  }, [content.html, viewMode]);

  const safeActivePageIdx = Math.min(activePageIdx, Math.max(0, pagesHtml.length - 1));

  useEffect(() => {
    lastEmittedHtmlRef.current = '';
    setActivePageIdx(0);
  }, [docId]);

  useEffect(() => {
    const target = pageRefs.current[safeActivePageIdx] || pageRefs.current[0] || null;
    if (target) editorRef.current = target;
  }, [safeActivePageIdx, pagesHtml.length, viewMode]);

  const getCaretCharOffsetIn = (root: HTMLElement): { offset: number; atEnd: boolean; anchorNode: Node } | null => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return null;
    const range = sel.getRangeAt(0);
    if (!root.contains(range.startContainer)) return null;
    const pre = document.createRange();
    pre.selectNodeContents(root);
    pre.setEnd(range.startContainer, range.startOffset);
    const offset = pre.toString().length;
    const totalLen = (root.textContent || '').length;
    return { offset, atEnd: offset >= totalLen, anchorNode: range.startContainer };
  };

  const setCaretAtCharOffset = (root: HTMLElement, targetOffset: number, preferEnd = false) => {
    const sel = window.getSelection();
    if (!sel) return;
    const range = document.createRange();
    if (preferEnd) {
      range.selectNodeContents(root);
      range.collapse(false);
      sel.removeAllRanges();
      sel.addRange(range);
      return;
    }
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let remaining = Math.max(0, targetOffset);
    let node = walker.nextNode() as Text | null;
    while (node) {
      const len = node.textContent?.length || 0;
      if (remaining <= len) {
        range.setStart(node, remaining);
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        return;
      }
      remaining -= len;
      node = walker.nextNode() as Text | null;
    }
    const firstBlock = root.firstElementChild;
    if (firstBlock && targetOffset === 0) {
      range.setStart(firstBlock, 0);
      range.collapse(true);
    } else {
      range.selectNodeContents(root);
      range.collapse(false);
    }
    sel.removeAllRanges();
    sel.addRange(range);
  };

  useEffect(() => {
    if (content.html === lastEmittedHtmlRef.current) {
      if (pendingCaretRestoreRef.current) {
        const pending = pendingCaretRestoreRef.current;
        pendingCaretRestoreRef.current = null;
        const target = pageRefs.current[pending.pageIdx];
        if (target) {
          editorRef.current = target;
          target.focus({ preventScroll: true });
          setCaretAtCharOffset(target, pending.charOffset, pending.atEnd);
          target.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
        isSwitchingPageRef.current = false;
      }
      return;
    }
    const sanitizeOpts = {
      ADD_TAGS: ['svg', 'g', 'path', 'polygon', 'polyline', 'circle', 'rect', 'line', 'ellipse', 'text'],
      ADD_ATTR: ['viewBox', 'stroke-dasharray', 'stroke-dashoffset', 'stroke-linecap', 'stroke-linejoin', 'transform', 'text-anchor', 'fill-opacity', 'stroke-opacity', 'opacity', 'data-bookmark', 'data-page-break', 'data-drawing-canvas', 'data-grouped', 'data-hidden-obj', 'data-index-entry', 'data-index-sub', 'data-toa-entry', 'data-toa-cat', 'data-caption-label', 'data-endnote-id', 'data-footnote-id', 'data-merge-field', 'data-merge-rule', 'data-rule-field', 'data-rule-eq', 'data-rule-true', 'data-rule-false', 'data-merge-labels', 'data-merge-envelope', 'target', 'rel'],
    };
    pagesHtml.forEach((pHtml, idx) => {
      const el = pageRefs.current[idx];
      if (!el) return;
      const clean = DOMPurify.sanitize(pHtml, sanitizeOpts);
      if (el.innerHTML !== clean) {
        el.innerHTML = clean;
      }
    });
    lastEmittedHtmlRef.current = content.html;

    if (pendingCaretRestoreRef.current) {
      const pending = pendingCaretRestoreRef.current;
      pendingCaretRestoreRef.current = null;
      requestAnimationFrame(() => {
        const target = pageRefs.current[pending.pageIdx];
        if (target) {
          editorRef.current = target;
          target.focus({ preventScroll: true });
          setCaretAtCharOffset(target, pending.charOffset, pending.atEnd);
          target.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
        isSwitchingPageRef.current = false;
      });
    } else {
      isSwitchingPageRef.current = false;
    }
  }, [content.html, pagesHtml, viewMode]);

  const collectAllPagesHtml = () => {
    if (viewMode === 'print') {
      return pagesHtml
        .map((fallback, idx) => pageRefs.current[idx]?.innerHTML ?? fallback)
        .join(PAGE_BREAK_TAG);
    }
    return pageRefs.current[0]?.innerHTML || editorRef.current?.innerHTML || content.html;
  };

  const getMaxBodyHeightPx = (pageIdx: number): number => {
    const sheetEl = sheetRefs.current[pageIdx];
    const bodyEl = pageRefs.current[pageIdx];
    if (!sheetEl || !bodyEl) return Math.max(200, pageLayoutDims.h - 160);
    const scale = zoom / 100 || 1;
    const sheetRect = sheetEl.getBoundingClientRect();
    const bodyRect = bodyEl.getBoundingClientRect();
    const bodyTopInSheet = Math.max(0, (bodyRect.top - sheetRect.top) / scale);
    const cs = window.getComputedStyle(sheetEl);
    const padBottom = parseFloat(cs.paddingBottom) || 48;
    const footerEl = sheetEl.querySelector('[data-page-footer="true"]') as HTMLElement | null;
    const footerReserve = footerEl ? footerEl.offsetHeight + 20 : 0;
    const footnotesEl = sheetEl.querySelector('[data-page-footnotes="true"]') as HTMLElement | null;
    const footnotesReserve = footnotesEl ? footnotesEl.offsetHeight + 16 : 0;
    return Math.max(160, Math.floor(pageLayoutDims.h - bodyTopInSheet - padBottom - footerReserve - footnotesReserve));
  };

  const serializeNodesToHtml = (nodes: Node[]): string => {
    const tmp = document.createElement('div');
    nodes.forEach((n) => {
      if (n.nodeType === Node.TEXT_NODE) {
        const txt = n.textContent || '';
        if (txt.trim()) {
          const p = document.createElement('p');
          p.textContent = txt;
          tmp.appendChild(p);
        }
      } else {
        tmp.appendChild(n);
      }
    });
    return tmp.innerHTML.trim() || '<p><br/></p>';
  };

  const paginateOverflowFrom = (pageIdx: number, preserveFocus: boolean): boolean => {
    if (viewMode !== 'print' || isPaginatingRef.current) return false;
    const bodyEl = pageRefs.current[pageIdx];
    if (!bodyEl) return false;
    const maxBodyH = getMaxBodyHeightPx(pageIdx);
    if (bodyEl.scrollHeight <= maxBodyH + 2) return false;

    isPaginatingRef.current = true;
    try {
      const caretBefore = preserveFocus ? getCaretCharOffsetIn(bodyEl) : null;
      const overflowNodes: Node[] = [];

      while (bodyEl.scrollHeight > maxBodyH + 2 && bodyEl.childNodes.length > 1) {
        const last = bodyEl.lastChild;
        if (!last) break;
        bodyEl.removeChild(last);
        overflowNodes.unshift(last);
      }

      // Handle single oversized text-bearing block by splitting on word boundary
      if (overflowNodes.length === 0 && bodyEl.scrollHeight > maxBodyH + 2) {
        const firstEl = bodyEl.firstElementChild as HTMLElement | null;
        if (firstEl && !firstEl.querySelector('table, img, svg, hr')) {
          const tokens = (firstEl.textContent || '').match(/\S+\s*/g) || [];
          if (tokens.length >= 4) {
            const origHtml = firstEl.innerHTML;
            let lo = 1;
            let hi = tokens.length - 1;
            let best = 0;
            while (lo <= hi) {
              const mid = Math.floor((lo + hi) / 2);
              firstEl.textContent = tokens.slice(0, mid).join('');
              if (bodyEl.scrollHeight <= maxBodyH + 2) {
                best = mid;
                lo = mid + 1;
              } else {
                hi = mid - 1;
              }
            }
            if (best > 0 && best < tokens.length) {
              firstEl.textContent = tokens.slice(0, best).join('').trimEnd();
              const spillEl = firstEl.cloneNode(false) as HTMLElement;
              spillEl.textContent = tokens.slice(best).join('').trimStart();
              overflowNodes.push(spillEl);
            } else {
              firstEl.innerHTML = origHtml;
            }
          }
        }
      }

      if (overflowNodes.length === 0) return false;

      const keptTextLen = (bodyEl.textContent || '').length;
      const caretInOverflowNodes = Boolean(
        caretBefore && overflowNodes.some((n) => n === caretBefore.anchorNode || n.contains(caretBefore.anchorNode))
      );
      const movedCaretToNext = Boolean(
        caretBefore && (caretInOverflowNodes || caretBefore.offset > keptTextLen)
      );

      const overflowHtml = serializeNodesToHtml(overflowNodes);
      const currentChunks = pagesHtml.map((fallback, idx) => pageRefs.current[idx]?.innerHTML ?? fallback);
      currentChunks[pageIdx] = bodyEl.innerHTML.trim() ? bodyEl.innerHTML : '<p><br/></p>';

      const nextPageIdx = pageIdx + 1;
      if (nextPageIdx < currentChunks.length) {
        const existingNext = currentChunks[nextPageIdx] || '';
        const existingPlain = existingNext.replace(/<[^>]+>/g, '').replace(/\u00a0/g, '').trim();
        const existingHasMedia = /<(img|table|svg)/i.test(existingNext);
        currentChunks[nextPageIdx] = !existingPlain && !existingHasMedia ? overflowHtml : `${overflowHtml}${existingNext}`;
      } else {
        currentChunks.splice(nextPageIdx, 0, overflowHtml);
      }

      const nextHtml = currentChunks.join(PAGE_BREAK_TAG);
      if (caretBefore) {
        if (movedCaretToNext) {
          const nextOffset = Math.max(0, caretBefore.offset - keptTextLen);
          pendingCaretRestoreRef.current = {
            pageIdx: nextPageIdx,
            charOffset: nextOffset,
            atEnd: false,
          };
          setActivePageIdx(nextPageIdx);
        } else {
          pendingCaretRestoreRef.current = {
            pageIdx,
            charOffset: caretBefore.offset,
            atEnd: caretBefore.atEnd,
          };
        }
      }

      lastEmittedHtmlRef.current = '';
      setDirtySinceSave(true);
      onChange({ ...content, html: nextHtml });
      return true;
    } finally {
      isPaginatingRef.current = false;
    }
  };

  useEffect(() => {
    if (viewMode !== 'print' || previewMergeMode) return;
    const raf = requestAnimationFrame(() => {
      if (isPaginatingRef.current || isSwitchingPageRef.current) return;
      for (let i = 0; i < pagesHtml.length; i++) {
        const bodyEl = pageRefs.current[i];
        if (!bodyEl) continue;
        if (bodyEl.scrollHeight > getMaxBodyHeightPx(i) + 2) {
          if (autoPaginateDepthRef.current < 10) {
            autoPaginateDepthRef.current += 1;
            const activeInPage = document.activeElement === bodyEl;
            paginateOverflowFrom(i, activeInPage);
          }
          return;
        }
      }
      autoPaginateDepthRef.current = 0;
    });
    return () => cancelAnimationFrame(raf);
  }, [
    content.html,
    pagesHtml.length,
    viewMode,
    previewMergeMode,
    content.pageSize,
    content.orientation,
    content.margins,
    content.customMarginsCm,
    content.headerText,
    content.footerText,
    content.showPageNumbers,
    content.fontFamily,
    content.lineSpacing,
  ]);

  const emitHtml = () => {
    if (viewMode === 'print') {
      const idx = activePageIdxRef.current;
      if (paginateOverflowFrom(idx, true)) {
        return;
      }
    }
    const nextHtml = collectAllPagesHtml();
    lastEmittedHtmlRef.current = nextHtml;
    setDirtySinceSave(true);
    if (autoSave) {
      onChange({
        ...content,
        html: nextHtml,
      });
    }
  };

  const handleManualSave = () => {
    const full = collectAllPagesHtml();
    if (full !== content.html) {
      lastEmittedHtmlRef.current = full;
      onChange({ ...content, html: full });
    }
    onSaveSnapshot?.();
    setDirtySinceSave(false);
    setStatusNote('Saved document snapshot.');
  };

  const exec = (command: string, value?: string) => {
    if (content.isProtected || readMode) return;
    const activeEl = pageRefs.current[safeActivePageIdx] || editorRef.current;
    if (activeEl) {
      editorRef.current = activeEl;
      activeEl.focus();
    }
    document.execCommand(command, false, value);
    emitHtml();
  };

  const addBlankPageAfter = (pageIdx = pagesHtml.length - 1) => {
    if (content.isProtected || readMode) return;
    const currentChunks = pagesHtml.map((fallback, idx) => pageRefs.current[idx]?.innerHTML ?? fallback);
    const nextChunks = [...currentChunks];
    const insertAt = Math.min(Math.max(0, pageIdx + 1), nextChunks.length);
    nextChunks.splice(insertAt, 0, '<p><br/></p>');
    const nextHtml = nextChunks.join(PAGE_BREAK_TAG);
    lastEmittedHtmlRef.current = '';
    setDirtySinceSave(true);
    onChange({ ...content, html: nextHtml });
    setActivePageIdx(insertAt);
    setStatusNote(`Added Page ${insertAt + 1} (${content.pageSize || 'A4'} ${content.orientation || 'portrait'}).`);
    requestAnimationFrame(() => {
      const target = pageRefs.current[insertAt];
      if (target) {
        editorRef.current = target;
        target.focus();
        target.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    });
  };

  const insertHtmlAtCursor = (html: string) => {
    if (content.isProtected || readMode) return;
    const sanitized = DOMPurify.sanitize(html, {
      ADD_TAGS: ['svg', 'g', 'path', 'polygon', 'polyline', 'circle', 'rect', 'line', 'ellipse', 'text'],
      ADD_ATTR: ['viewBox', 'stroke-dasharray', 'stroke-dashoffset', 'stroke-linecap', 'stroke-linejoin', 'transform', 'text-anchor', 'fill-opacity', 'stroke-opacity', 'opacity', 'data-bookmark', 'data-page-break', 'data-drawing-canvas', 'data-grouped', 'data-hidden-obj', 'data-index-entry', 'data-index-sub', 'data-toa-entry', 'data-toa-cat', 'data-caption-label', 'data-endnote-id', 'data-footnote-id', 'data-merge-field', 'data-merge-rule', 'data-rule-field', 'data-rule-eq', 'data-rule-true', 'data-rule-false', 'data-merge-labels', 'data-merge-envelope', 'target', 'rel'],
    });
    const activeEl = pageRefs.current[safeActivePageIdx] || editorRef.current;
    if (activeEl) {
      editorRef.current = activeEl;
      activeEl.focus();
    }
    const ok = document.execCommand('insertHTML', false, sanitized);
    if (!ok && activeEl) {
      activeEl.innerHTML += sanitized;
    }

    if (/data-page-break=["']true["']/i.test(sanitized) && viewMode === 'print') {
      const rawChunks = collectAllPagesHtml().split(PAGE_BREAK_SPLIT_RE);
      // If user clicked Blank Page (2 breaks) at the end of a page, remove the extra trailing empty chunk
      const insertedBreaksCount = (sanitized.match(PAGE_BREAK_SPLIT_RE) || []).length;
      if (insertedBreaksCount >= 2 && rawChunks.length > 2) {
        const last = rawChunks[rawChunks.length - 1] || '';
        const lastText = last.replace(/<[^>]+>/g, '').trim();
        if (!lastText && !/<(img|table|svg)/i.test(last)) {
          rawChunks.pop();
        }
      }
      const normalized = rawChunks.map((c) => (c.trim() ? c : '<p><br/></p>')).join(PAGE_BREAK_TAG);
      lastEmittedHtmlRef.current = '';
      setDirtySinceSave(true);
      onChange({ ...content, html: normalized });
      const targetIdx = Math.min(safeActivePageIdx + 1, rawChunks.length - 1);
      setActivePageIdx(targetIdx);
      setStatusNote(`Added Page ${targetIdx + 1} (${content.pageSize || 'A4'} ${content.orientation || 'portrait'}).`);
      requestAnimationFrame(() => {
        const target = pageRefs.current[targetIdx];
        if (target) {
          editorRef.current = target;
          target.focus();
          target.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }
      });
      return;
    }
    emitHtml();
  };

  const wrapSelectionWithStyle = (styleCss: string, fallbackMessage: string) => {
    if (content.isProtected || readMode) return;
    const sel = window.getSelection();
    const selectedText = sel?.toString() || '';
    if (!selectedText) {
      setStatusNote(fallbackMessage);
      return;
    }
    insertHtmlAtCursor(`<span style="${styleCss}">${selectedText}</span>`);
  };

  const getActiveBlockElement = (): HTMLElement | null => {
    const sel = window.getSelection();
    let node: Node | null = sel?.anchorNode || null;
    const root = editorRef.current;
    if (!root) return null;
    while (node && node !== root) {
      if (
        node instanceof HTMLElement &&
        /^(P|H1|H2|H3|H4|LI|BLOCKQUOTE|DIV|PRE)$/i.test(node.tagName)
      ) {
        return node;
      }
      node = node.parentNode;
    }
    return root.firstElementChild as HTMLElement | null;
  };

  const handleClipboardCutCopy = async (kind: 'cut' | 'copy' | 'paste' | 'paste_plain') => {
    if (content.isProtected && kind !== 'copy') return;
    editorRef.current?.focus();
    if (kind === 'paste' || kind === 'paste_plain') {
      try {
        const text = await navigator.clipboard.readText();
        if (text) {
          exec('insertText', text);
        }
      } catch {
        setStatusNote('Use Ctrl+V / Cmd+V to paste from system clipboard.');
      }
      return;
    }
    const selected = window.getSelection()?.toString() || '';
    if (selected && navigator.clipboard?.writeText) {
      navigator.clipboard.writeText(selected).catch(() => undefined);
    }
    exec(kind);
  };

  const applyTextCase = (mode: 'upper' | 'lower' | 'title' | 'sentence' | 'toggle') => {
    if (content.isProtected || readMode) return;
    const sel = window.getSelection();
    const raw = sel?.toString() || '';
    if (!raw) {
      setStatusNote('Select text first to change character case.');
      return;
    }
    let transformed = raw;
    if (mode === 'upper') transformed = raw.toUpperCase();
    else if (mode === 'lower') transformed = raw.toLowerCase();
    else if (mode === 'title') {
      transformed = raw.replace(/\w\S*/g, (w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
    } else if (mode === 'sentence') {
      transformed = raw.toLowerCase().replace(/(^\s*\w|[.!?]\s+\w)/g, (c) => c.toUpperCase());
    } else if (mode === 'toggle') {
      transformed = raw
        .split('')
        .map((ch) => (ch === ch.toUpperCase() ? ch.toLowerCase() : ch.toUpperCase()))
        .join('');
    }
    exec('insertText', transformed);
  };

  const applyFontSizePt = (pt: number) => {
    const sel = window.getSelection();
    if (sel && sel.toString().length > 0) {
      wrapSelectionWithStyle(`font-size:${pt}pt;`, '');
    } else {
      const blk = getActiveBlockElement();
      if (blk) {
        blk.style.fontSize = `${pt}pt`;
        emitHtml();
      }
    }
  };

  const applyUnderlineStyle = (style: 'solid' | 'double' | 'dotted' | 'dashed' | 'wavy' | 'none') => {
    if (style === 'none') {
      wrapSelectionWithStyle('text-decoration:none;', 'Select text to clear underline.');
      return;
    }
    wrapSelectionWithStyle(
      `text-decoration:underline;text-decoration-style:${style};`,
      'Select text first to apply underline style.'
    );
  };

  const applyTextEffect = (effect: 'outline-blue' | 'shadow' | 'glow-gold' | 'small-caps' | 'gradient' | 'clear') => {
    const map: Record<string, string> = {
      'outline-blue': 'color:#1d4ed8;text-shadow:0 0 1px rgba(29,78,216,0.45);font-weight:600;',
      shadow: 'text-shadow:1px 2px 3px rgba(15,23,42,0.28);',
      'glow-gold': 'color:#b45309;text-shadow:0 0 8px rgba(245,158,11,0.55);',
      'small-caps': 'font-variant:small-caps;letter-spacing:0.04em;',
      gradient: 'color:#4338ca;font-weight:600;',
      clear: 'text-shadow:none;font-variant:normal;letter-spacing:normal;',
    };
    wrapSelectionWithStyle(map[effect] || map.clear, 'Select text first to apply typography effect.');
  };

  const applyListStyle = (kind: 'ul' | 'ol' | 'multilevel', variant: string) => {
    if (content.isProtected || readMode) return;
    if (kind === 'multilevel') {
      const html =
        variant === 'legal'
          ? `<ol style="list-style-type:upper-roman;"><li>Article I: Core Scope<ol style="list-style-type:lower-alpha;"><li>Section 1.a</li><li>Section 1.b</li></ol></li></ol><p></p>`
          : `<ol style="list-style-type:decimal;"><li>Section 1<ol style="list-style-type:decimal;"><li>Sub-section 1.1<ol style="list-style-type:lower-alpha;"><li>Detail a</li></ol></li></ol></li></ol><p></p>`;
      insertHtmlAtCursor(html);
      return;
    }
    exec(kind === 'ul' ? 'insertUnorderedList' : 'insertOrderedList');
    const blk = getActiveBlockElement();
    const listEl = blk?.closest('ul, ol') as HTMLElement | null;
    if (listEl) {
      listEl.style.listStyleType = variant;
      emitHtml();
    }
  };

  const applyParagraphShading = (color: string) => {
    const blk = getActiveBlockElement();
    if (!blk) return;
    blk.style.backgroundColor = color === 'transparent' ? '' : color;
    if (color !== 'transparent') {
      blk.style.padding = blk.style.padding || '6px 10px';
      blk.style.borderRadius = '4px';
    }
    emitHtml();
  };

  const applyParagraphBorder = (borderKind: 'bottom' | 'top' | 'left' | 'right' | 'box' | 'none' | 'hr') => {
    if (borderKind === 'hr') {
      insertHtmlAtCursor('<hr style="border:none;border-top:1px solid #94a3b8;margin:14px 0;" /><p></p>');
      return;
    }
    const blk = getActiveBlockElement();
    if (!blk) return;
    blk.style.border = '';
    blk.style.borderTop = '';
    blk.style.borderBottom = '';
    blk.style.borderLeft = '';
    blk.style.borderRight = '';
    if (borderKind === 'box') {
      blk.style.border = '1px solid #64748b';
      blk.style.padding = '8px 12px';
    } else if (borderKind === 'bottom') {
      blk.style.borderBottom = '1.5px solid #334155';
      blk.style.paddingBottom = '6px';
    } else if (borderKind === 'top') {
      blk.style.borderTop = '1.5px solid #334155';
      blk.style.paddingTop = '6px';
    } else if (borderKind === 'left') {
      blk.style.borderLeft = '3px solid #1e3a8a';
      blk.style.paddingLeft = '10px';
    } else if (borderKind === 'right') {
      blk.style.borderRight = '3px solid #1e3a8a';
      blk.style.paddingRight = '10px';
    }
    emitHtml();
  };

  const sortSelectionOrParagraphs = (dir: 'asc' | 'desc') => {
    const root = editorRef.current;
    if (!root || content.isProtected || readMode) return;
    const blk = getActiveBlockElement();
    const listEl = blk?.closest('ul, ol');
    if (listEl) {
      const items = Array.from(listEl.children);
      items.sort((a, b) => {
        const cmp = (a.textContent || '').trim().localeCompare((b.textContent || '').trim());
        return dir === 'asc' ? cmp : -cmp;
      });
      items.forEach((item) => listEl.appendChild(item));
      emitHtml();
      setStatusNote(`Sorted list items (${dir.toUpperCase()}).`);
      return;
    }
    const paragraphs = Array.from(root.children).filter((el) => el.tagName === 'P' && (el.textContent || '').trim());
    if (paragraphs.length < 2) {
      setStatusNote('Add at least 2 paragraphs or list items to sort.');
      return;
    }
    const sorted = [...paragraphs].sort((a, b) => {
      const cmp = (a.textContent || '').trim().localeCompare((b.textContent || '').trim());
      return dir === 'asc' ? cmp : -cmp;
    });
    const nextHtml = sorted.map((p) => p.outerHTML).join('') +
      Array.from(root.children)
        .filter((el) => el.tagName !== 'P' || !(el.textContent || '').trim())
        .map((el) => el.outerHTML)
        .join('');
    onChange({ ...content, html: nextHtml });
    setStatusNote(`Sorted ${paragraphs.length} paragraphs (${dir.toUpperCase()}).`);
  };

  const applyStylePreset = (preset: string) => {
    if (preset === 'callout') {
      insertHtmlAtCursor(
        '<div class="callout-box" style="padding:12px 16px;border-inline-start:4px solid #1e3a8a;background:#f8fafc;margin:12px 0;"><strong>Key Note / Abstract:</strong> Write callout content here...</div><p></p>'
      );
      return;
    }
    if (preset === 'subtitle') {
      wrapSelectionWithStyle('font-size:13pt;color:#64748b;font-style:italic;', 'Select text to apply Subtitle style.');
      return;
    }
    if (preset === 'clear') {
      exec('removeFormat');
      exec('formatBlock', 'p');
      return;
    }
    exec('formatBlock', preset);
  };

  const handlePainterClick = () => {
    if (!copiedFormat) {
      setCopiedFormat({
        bold: document.queryCommandState('bold'),
        italic: document.queryCommandState('italic'),
        underline: document.queryCommandState('underline'),
        strikeThrough: document.queryCommandState('strikeThrough'),
        foreColor: String(document.queryCommandValue('foreColor') || ''),
        hiliteColor: String(document.queryCommandValue('hiliteColor') || ''),
      });
      setStatusNote('Format Painter armed — select target text and click Format Painter again to apply.');
    } else {
      if (copiedFormat.bold !== document.queryCommandState('bold')) exec('bold');
      if (copiedFormat.italic !== document.queryCommandState('italic')) exec('italic');
      if (copiedFormat.underline !== document.queryCommandState('underline')) exec('underline');
      if (copiedFormat.strikeThrough !== document.queryCommandState('strikeThrough')) exec('strikeThrough');
      if (copiedFormat.foreColor) exec('foreColor', copiedFormat.foreColor);
      if (copiedFormat.hiliteColor && copiedFormat.hiliteColor !== 'rgba(0, 0, 0, 0)') {
        exec('hiliteColor', copiedFormat.hiliteColor);
      }
      setCopiedFormat(null);
      setStatusNote('Applied copied formatting.');
    }
  };

  const applyDropCap = (mode: 'dropped' | 'margin' | 'none') => {
    if (content.isProtected || readMode) return;
    const blk = getActiveBlockElement();
    if (!blk) {
      setStatusNote('Place cursor inside a paragraph to apply Drop Cap.');
      return;
    }
    const existing = blk.querySelector('span[data-drop-cap="true"]');
    if (existing) {
      existing.replaceWith(document.createTextNode(existing.textContent || ''));
    }
    if (mode === 'none') {
      emitHtml();
      return;
    }
    const text = (blk.textContent || '').trimStart();
    if (!text) return;
    const firstChar = text.charAt(0);
    const rest = text.slice(1);
    const marginStyle =
      mode === 'margin'
        ? 'float:inline-start;font-size:3.1em;line-height:0.82;margin-inline-start:-0.75em;padding-inline-end:8px;font-weight:700;color:#1e3a8a;font-family:Georgia,serif;'
        : 'float:inline-start;font-size:3.2em;line-height:0.84;padding-inline-end:8px;font-weight:700;color:#1e3a8a;font-family:Georgia,serif;';
    blk.innerHTML = `<span data-drop-cap="true" style="${marginStyle}">${firstChar}</span>${rest}`;
    emitHtml();
  };

  const scrollToBookmark = (id: string) => {
    const el = editorRef.current?.querySelector(`#${CSS.escape(id)}`);
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      setStatusNote(`Jumped to bookmark.`);
    }
  };

  const getArrangeTarget = (): HTMLElement | null => {
    if (lastClickedObjectRef.current && editorRef.current?.contains(lastClickedObjectRef.current)) {
      return lastClickedObjectRef.current;
    }
    if (selectedObjIndex !== null && editorRef.current) {
      const objs = editorRef.current.querySelectorAll('img, table, .callout-box, blockquote, figure, svg, div[data-grouped="true"]');
      const item = objs[selectedObjIndex];
      if (item instanceof HTMLElement) return item;
    }
    return getActiveBlockElement();
  };

  const handleEditorClick = (e: React.MouseEvent<HTMLDivElement>) => {
    const target = e.target;
    if (target instanceof HTMLElement && editorRef.current) {
      const obj = target.closest('img, table, .callout-box, blockquote, figure, div[data-grouped="true"]') as HTMLElement | null;
      lastClickedObjectRef.current = obj || getActiveBlockElement();
      const blk = getActiveBlockElement();
      if (blk) {
        const ml = parseFloat(blk.style.marginInlineStart || blk.style.marginLeft || '0') || 0;
        const mr = parseFloat(blk.style.marginInlineEnd || blk.style.marginRight || '0') || 0;
        const ti = parseFloat(blk.style.textIndent || '0') || 0;
        const mt = parseFloat(blk.style.marginTop || '0') || 0;
        const mb = parseFloat(blk.style.marginBottom || '8') || 8;
        setIndentLeftCm(Number(ml.toFixed(2)));
        setIndentRightCm(Number(mr.toFixed(2)));
        if (ti >= 0) {
          setFirstLineIndentCm(Number(ti.toFixed(2)));
          setHangingIndentCm(0);
        } else {
          setFirstLineIndentCm(0);
          setHangingIndentCm(Number(Math.abs(ti).toFixed(2)));
        }
        setSpacingBeforePt(Math.round(mt));
        setSpacingAfterPt(Math.round(mb));
      }
    }
  };

  const handleRulerIndentsChange = (next: {
    indentLeftCm: number;
    indentRightCm: number;
    firstLineCm: number;
    hangingCm: number;
  }) => {
    setIndentLeftCm(next.indentLeftCm);
    setIndentRightCm(next.indentRightCm);
    setFirstLineIndentCm(next.firstLineCm);
    setHangingIndentCm(next.hangingCm);
    const blk = getActiveBlockElement();
    if (!blk) return;
    blk.style.marginInlineStart = next.indentLeftCm ? `${next.indentLeftCm}cm` : '';
    blk.style.marginInlineEnd = next.indentRightCm ? `${next.indentRightCm}cm` : '';
    if (next.firstLineCm > 0) {
      blk.style.textIndent = `${next.firstLineCm}cm`;
    } else if (next.hangingCm > 0) {
      blk.style.textIndent = `-${next.hangingCm}cm`;
    } else {
      blk.style.textIndent = '';
    }
    emitHtml();
  };

  const openParagraphDialog = () => {
    const blk = getActiveBlockElement();
    const rawAlign = (blk?.style.textAlign || 'left') as ParagraphSettingsPayload['alignment'];
    const validAlign: ParagraphSettingsPayload['alignment'] = ['left', 'center', 'right', 'justify'].includes(rawAlign)
      ? rawAlign
      : 'left';
    const rawDir = (blk?.getAttribute('dir') || content.direction) === 'rtl' ? 'rtl' : 'ltr';
    const snippet = (blk?.textContent || '').trim().slice(0, 80);
    setActiveParaSnippet(snippet);
    setParagraphSettings((prev) => ({
      ...prev,
      alignment: validAlign,
      direction: rawDir,
      beforeTextCm: indentLeftCm,
      afterTextCm: indentRightCm,
      special: firstLineIndentCm > 0 ? 'first' : hangingIndentCm > 0 ? 'hanging' : 'none',
      specialByCm: firstLineIndentCm > 0 ? firstLineIndentCm : hangingIndentCm > 0 ? hangingIndentCm : 0,
      beforePt: spacingBeforePt,
      afterPt: spacingAfterPt,
    }));
    setShowParagraphModal(true);
  };

  const handleApplyParagraphSettings = (settings: ParagraphSettingsPayload, updatedTabs: RulerTabStop[]) => {
    setParagraphSettings(settings);
    setTabStops(updatedTabs);
    setIndentLeftCm(settings.beforeTextCm);
    setIndentRightCm(settings.afterTextCm);
    setSpacingBeforePt(settings.beforePt);
    setSpacingAfterPt(settings.afterPt);
    const nextFirst = settings.special === 'first' ? settings.specialByCm : 0;
    const nextHang = settings.special === 'hanging' ? settings.specialByCm : 0;
    setFirstLineIndentCm(nextFirst);
    setHangingIndentCm(nextHang);

    const blk = getActiveBlockElement();
    if (blk) {
      blk.style.textAlign = settings.alignment;
      blk.setAttribute('dir', settings.direction);
      blk.style.marginInlineStart = settings.beforeTextCm ? `${settings.beforeTextCm}cm` : '';
      blk.style.marginInlineEnd = settings.afterTextCm ? `${settings.afterTextCm}cm` : '';
      if (settings.special === 'first' && settings.specialByCm > 0) {
        blk.style.textIndent = `${settings.specialByCm}cm`;
      } else if (settings.special === 'hanging' && settings.specialByCm > 0) {
        blk.style.textIndent = `-${settings.specialByCm}cm`;
      } else {
        blk.style.textIndent = '';
      }
      blk.style.marginTop = settings.beforePt ? `${settings.beforePt}pt` : '';
      blk.style.marginBottom = `${settings.afterPt}pt`;
      if (settings.lineSpacingMode === 'Single') blk.style.lineHeight = '1.0';
      else if (settings.lineSpacingMode === '1.5 lines') blk.style.lineHeight = '1.5';
      else if (settings.lineSpacingMode === 'Double') blk.style.lineHeight = '2.0';
      else if (settings.lineSpacingMode === 'Multiple') blk.style.lineHeight = String(settings.lineSpacingAt || 1.16);
      else blk.style.lineHeight = `${settings.lineSpacingAt || 12}pt`;

      blk.style.breakInside = settings.keepLinesTogether ? 'avoid' : '';
      blk.style.breakAfter = settings.keepWithNext ? 'avoid' : '';
      blk.style.breakBefore = settings.pageBreakBefore ? 'page' : '';
      blk.style.hyphens = settings.dontHyphenate ? 'none' : '';
      blk.style.orphans = settings.widowOrphan ? '2' : '1';
      blk.style.widows = settings.widowOrphan ? '2' : '1';
      emitHtml();
    }

    const mappedLineSpacing: DocxContent['lineSpacing'] =
      settings.lineSpacingMode === 'Double'
        ? '2.0'
        : settings.lineSpacingMode === '1.5 lines'
        ? '1.5'
        : settings.lineSpacingMode === 'Single'
        ? '1.0'
        : '1.15';

    onChange({
      ...content,
      direction: settings.direction,
      lineSpacing: mappedLineSpacing,
      spacingAfter: Math.round(settings.afterPt * 17.5),
    });
    setStatusNote('Applied paragraph formatting & tab stops.');
  };

  const handleSetDefaultParagraphSettings = (settings: ParagraphSettingsPayload) => {
    try {
      localStorage.setItem('smartwriter.paragraphDefaults', JSON.stringify(settings));
    } catch {
      // ignore storage failure
    }
    setStatusNote('Saved paragraph formatting as default for new paragraphs.');
  };

  const handleEditorKeyDown = (e: React.KeyboardEvent<HTMLDivElement>, pageIdx = safeActivePageIdx) => {
    if (e.key === 'Tab' && !content.isProtected && !readMode) {
      const blk = getActiveBlockElement();
      if (blk?.closest('table')) return;
      e.preventDefault();
      const firstStop = tabStops[0];
      const tabWidthCm = firstStop ? Math.max(0.5, Math.min(8, firstStop.posCm)) : 1.25;
      const borderRule =
        firstStop?.leader === 'dots'
          ? 'border-bottom:1px dotted #94a3b8;'
          : firstStop?.leader === 'dashes'
          ? 'border-bottom:1px dashed #94a3b8;'
          : firstStop?.leader === 'underline'
          ? 'border-bottom:1px solid #94a3b8;'
          : '';
      insertHtmlAtCursor(`<span data-tab-stop="true" style="display:inline-block;min-width:${tabWidthCm}cm;${borderRule}">&nbsp;</span>`);
      return;
    }

    if (e.key === 'Enter' && !e.shiftKey && viewMode === 'print' && !content.isProtected && !readMode) {
      if (isSwitchingPageRef.current) {
        e.preventDefault();
        return;
      }
      const bodyEl = pageRefs.current[pageIdx];
      if (bodyEl) {
        const maxBodyH = getMaxBodyHeightPx(pageIdx);
        const scale = zoom / 100 || 1;
        const bodyRect = bodyEl.getBoundingClientRect();
        const sel = window.getSelection();
        let caretBottomInBody = bodyEl.scrollHeight;
        let inLastBlock = true;
        if (sel && sel.rangeCount > 0 && bodyEl.contains(sel.anchorNode)) {
          const range = sel.getRangeAt(0);
          const rects = range.getClientRects();
          const containerEl =
            range.startContainer instanceof Element ? range.startContainer : range.startContainer.parentElement;
          const caretRect =
            rects.length > 0
              ? rects[rects.length - 1]
              : range.getBoundingClientRect().height > 0
              ? range.getBoundingClientRect()
              : containerEl?.getBoundingClientRect() || bodyRect;
          caretBottomInBody = Math.max(0, (caretRect.bottom - bodyRect.top) / scale);
          const lastChild = bodyEl.lastElementChild;
          inLastBlock = !lastChild || lastChild === containerEl || lastChild.contains(range.startContainer);
        }

        const linePx = parseFloat(window.getComputedStyle(bodyEl).lineHeight) || 24;
        const nextLineCost = Math.max(24, Math.ceil(linePx + 6));
        const atPageLimit =
          caretBottomInBody + nextLineCost > maxBodyH ||
          (inLastBlock && bodyEl.scrollHeight + nextLineCost > maxBodyH);

        if (atPageLimit) {
          e.preventDefault();
          isSwitchingPageRef.current = true;
          window.setTimeout(() => {
            isSwitchingPageRef.current = false;
          }, 260);
          const currentChunks = pagesHtml.map((fallback, idx) => pageRefs.current[idx]?.innerHTML ?? fallback);
          const nextIdx = pageIdx + 1;
          if (nextIdx < currentChunks.length) {
            const nextChunk = currentChunks[nextIdx] || '';
            const nextPlain = nextChunk.replace(/<[^>]+>/g, '').replace(/\u00a0/g, '').trim();
            const nextHasMedia = /<(img|table|svg)/i.test(nextChunk);
            if (nextPlain || nextHasMedia) {
              currentChunks[nextIdx] = `<p><br/></p>${nextChunk}`;
            }
          } else {
            currentChunks.splice(nextIdx, 0, '<p><br/></p>');
          }
          const nextHtml = currentChunks.join(PAGE_BREAK_TAG);
          pendingCaretRestoreRef.current = { pageIdx: nextIdx, charOffset: 0, atEnd: false };
          lastEmittedHtmlRef.current = '';
          setDirtySinceSave(true);
          setActivePageIdx(nextIdx);
          onChange({ ...content, html: nextHtml });
          return;
        }
      }
    }

    if (e.key === 'Backspace' && viewMode === 'print' && pageIdx > 0 && !content.isProtected && !readMode) {
      const pageEl = pageRefs.current[pageIdx];
      if (!pageEl) return;
      const pageText = (pageEl.textContent || '').replace(/\u00a0/g, '').trim();
      const hasMedia = Boolean(pageEl.querySelector('img, table, svg, hr'));
      if (!pageText && !hasMedia) {
        e.preventDefault();
        const currentChunks = pagesHtml.map((fallback, idx) => pageRefs.current[idx]?.innerHTML ?? fallback);
        currentChunks.splice(pageIdx, 1);
        const nextHtml = currentChunks.join(PAGE_BREAK_TAG);
        const prevIdx = Math.max(0, pageIdx - 1);
        pendingCaretRestoreRef.current = { pageIdx: prevIdx, charOffset: 0, atEnd: true };
        lastEmittedHtmlRef.current = '';
        setDirtySinceSave(true);
        setActivePageIdx(prevIdx);
        onChange({ ...content, html: nextHtml });
      }
    }
  };

  const updateParagraphIndent = (side: 'left' | 'right', cm: number) => {
    if (side === 'left') setIndentLeftCm(cm);
    else setIndentRightCm(cm);
    const blk = getActiveBlockElement();
    if (!blk) return;
    if (side === 'left') {
      blk.style.marginInlineStart = cm ? `${cm}cm` : '';
    } else {
      blk.style.marginInlineEnd = cm ? `${cm}cm` : '';
    }
    emitHtml();
  };

  const updateParagraphSpacing = (edge: 'before' | 'after', pt: number) => {
    if (edge === 'before') setSpacingBeforePt(pt);
    else setSpacingAfterPt(pt);
    const blk = getActiveBlockElement();
    if (blk) {
      if (edge === 'before') blk.style.marginTop = pt ? `${pt}pt` : '';
      else blk.style.marginBottom = `${pt}pt`;
      emitHtml();
    }
    if (edge === 'after') {
      onChange({ ...content, spacingAfter: Math.round(pt * 17.5) });
    }
  };

  const arrangePosition = (preset: 'inline' | 'top-left' | 'top-center' | 'top-right' | 'center' | 'bottom-center') => {
    const el = getArrangeTarget();
    if (!el) return;
    el.style.float = '';
    el.style.margin = '12px 0';
    if (preset === 'top-left') {
      el.style.float = 'left';
      el.style.margin = '4px 16px 12px 0';
    } else if (preset === 'top-right') {
      el.style.float = 'right';
      el.style.margin = '4px 0 12px 16px';
    } else if (preset === 'top-center' || preset === 'center' || preset === 'bottom-center') {
      el.style.display = 'block';
      el.style.marginInline = 'auto';
    }
    emitHtml();
  };

  const arrangeWrap = (mode: 'inline' | 'square-left' | 'square-right' | 'tight' | 'top-bottom' | 'behind' | 'front') => {
    const el = getArrangeTarget();
    if (!el) return;
    el.style.float = '';
    el.style.position = 'relative';
    if (mode === 'square-left') {
      el.style.float = 'left';
      el.style.marginInlineEnd = '16px';
      el.style.marginBottom = '10px';
    } else if (mode === 'square-right') {
      el.style.float = 'right';
      el.style.marginInlineStart = '16px';
      el.style.marginBottom = '10px';
    } else if (mode === 'tight') {
      el.style.float = 'left';
      el.style.margin = '4px 10px';
    } else if (mode === 'top-bottom') {
      el.style.display = 'block';
      el.style.clear = 'both';
    } else if (mode === 'behind') {
      el.style.zIndex = '0';
      el.style.opacity = '0.88';
    } else if (mode === 'front') {
      el.style.zIndex = '25';
      el.style.opacity = '1';
    } else {
      el.style.display = '';
      el.style.zIndex = '';
      el.style.opacity = '';
    }
    emitHtml();
  };

  const arrangeLayer = (dir: 'forward' | 'front' | 'backward' | 'back') => {
    const el = getArrangeTarget();
    if (!el) return;
    el.style.position = 'relative';
    const cur = parseInt(el.style.zIndex || '1', 10) || 1;
    if (dir === 'forward') el.style.zIndex = String(cur + 1);
    else if (dir === 'front') el.style.zIndex = '30';
    else if (dir === 'backward') el.style.zIndex = String(Math.max(0, cur - 1));
    else el.style.zIndex = '0';
    emitHtml();
    setStatusNote(`Updated object layer order (${dir}).`);
  };

  const arrangeAlign = (align: 'left' | 'center' | 'right' | 'justify') => {
    const el = getArrangeTarget();
    if (!el) return;
    if (el.tagName === 'IMG' || el.tagName === 'TABLE' || el.classList.contains('callout-box')) {
      el.style.marginInlineStart = align === 'right' || align === 'center' ? 'auto' : '0';
      el.style.marginInlineEnd = align === 'left' || align === 'center' ? 'auto' : '0';
      el.style.display = 'block';
    } else {
      el.style.textAlign = align;
    }
    emitHtml();
  };

  const arrangeGroup = (action: 'group' | 'ungroup') => {
    const el = getArrangeTarget();
    if (!el || !editorRef.current) return;
    if (action === 'group') {
      if (el.getAttribute('data-grouped') === 'true') return;
      const wrapper = document.createElement('div');
      wrapper.setAttribute('data-grouped', 'true');
      wrapper.style.border = '1px dashed #94a3b8';
      wrapper.style.padding = '10px';
      wrapper.style.borderRadius = '6px';
      wrapper.style.margin = '10px 0';
      el.parentNode?.insertBefore(wrapper, el);
      wrapper.appendChild(el);
      lastClickedObjectRef.current = wrapper;
      emitHtml();
      setStatusNote('Grouped element into an arrangeable container.');
    } else {
      const grouped = el.closest('div[data-grouped="true"]');
      if (grouped && grouped.parentNode) {
        while (grouped.firstChild) {
          grouped.parentNode.insertBefore(grouped.firstChild, grouped);
        }
        grouped.parentNode.removeChild(grouped);
        emitHtml();
        setStatusNote('Ungrouped element.');
      }
    }
  };

  const arrangeRotate = (op: 'cw90' | 'ccw90' | 'flipH' | 'flipV' | 'reset') => {
    const el = getArrangeTarget();
    if (!el) return;
    if (op === 'reset') {
      el.style.transform = '';
      emitHtml();
      return;
    }
    const prev = el.style.transform || '';
    const angleMatch = prev.match(/rotate\((-?\d+)deg\)/);
    let deg = angleMatch ? parseInt(angleMatch[1], 10) : 0;
    let sx = prev.includes('scaleX(-1)') ? -1 : 1;
    let sy = prev.includes('scaleY(-1)') ? -1 : 1;
    if (op === 'cw90') deg = (deg + 90) % 360;
    else if (op === 'ccw90') deg = (deg - 90) % 360;
    else if (op === 'flipH') sx *= -1;
    else if (op === 'flipV') sy *= -1;
    el.style.transform = `rotate(${deg}deg) scaleX(${sx}) scaleY(${sy})`;
    emitHtml();
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const lower = file.name.toLowerCase();
      let importedHtml = '';
      if (lower.endsWith('.docx')) {
        const buf = await file.arrayBuffer();
        importedHtml = await importDocxFile(buf);
      } else if (lower.endsWith('.md') || lower.endsWith('.markdown')) {
        const text = await file.text();
        importedHtml = marked.parse(text, { async: false }) as string;
      } else if (lower.endsWith('.html') || lower.endsWith('.htm')) {
        importedHtml = await file.text();
      } else {
        const text = await file.text();
        importedHtml = text
          .split(/\n{2,}/)
          .map((p) => `<p>${p.replace(/\n/g, '<br/>')}</p>`)
          .join('');
      }
      const clean = DOMPurify.sanitize(importedHtml || '<p></p>');
      onChange({
        ...content,
        html: clean,
        direction: /[\u0600-\u06FF]/.test(clean) ? 'rtl' : content.direction,
      });
      setStatusNote(`Imported "${file.name}" into Smart Writer.`);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Failed to import file');
    } finally {
      e.target.value = '';
    }
  };

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        insertHtmlAtCursor(
          `<img src="${reader.result}" alt="${file.name}" style="max-width:100%;height:auto;margin:12px 0;border-radius:4px;" /><p></p>`
        );
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const insertTableFromExcel = async (sheetDocId: string) => {
    const res = await fetch(`/api/documents/${encodeURIComponent(sheetDocId)}`);
    if (!res.ok) return;
    const data = await res.json();
    const xlsx = data.document?.content as XlsxContent | undefined;
    const sheet = xlsx?.sheets?.[0];
    if (!sheet) return;
    let html = '<table><tbody>';
    for (let r = 1; r <= 12; r++) {
      const cells: string[] = [];
      let hasVal = false;
      for (let c = 0; c < 8; c++) {
        const ref = `${colIndexToLetter(c)}${r}`;
        const val = sheet.cells[ref] ? String(evaluateCell(ref, sheet.cells)) : '';
        if (val !== '') hasVal = true;
        cells.push(r === 1 ? `<th>${val}</th>` : `<td>${val}</td>`);
      }
      if (hasVal) html += `<tr>${cells.join('')}</tr>`;
    }
    html += '</tbody></table><p></p>';
    insertHtmlAtCursor(html);
    setStatusNote(`Inserted table from ${data.document.title}.`);
  };

  const headings = useMemo(() => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
    return Array.from(doc.querySelectorAll('h1, h2, h3, h4')).map((el, idx) => ({
      id: `heading-${idx}`,
      level: el.tagName.toLowerCase(),
      text: el.textContent?.trim() || `Section ${idx + 1}`,
    }));
  }, [content.html]);

  const scrollToHeading = (index: number) => {
    const allNodes: Element[] = [];
    pageRefs.current.forEach((el) => {
      if (el) allNodes.push(...Array.from(el.querySelectorAll('h1, h2, h3, h4')));
    });
    const target = allNodes[index];
    if (target) {
      target.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  };

  const buildTocMarkup = (preset: 'auto1' | 'auto2' | 'manual') => {
    const titleText = preset === 'auto2' ? 'Table of Contents' : 'Contents';
    if (preset === 'manual') {
      return `<div class="callout-box toc-block" style="padding:12px 16px;border:1px solid #cbd5e1;margin-bottom:16px;"><h3>Table of Contents</h3><ul style="list-style:none;padding-inline-start:0;"><li>1. Chapter One ................................. 1</li><li>2. Methodology ................................ 4</li><li>3. Findings &amp; Discussion ...................... 9</li></ul></div><p></p>`;
    }
    const items = headings
      .map(
        (h, i) =>
          `<li style="margin-inline-start:${
            h.level === 'h2' ? '16px' : h.level === 'h3' ? '32px' : h.level === 'h4' ? '44px' : '0'
          };display:flex;justify-content:space-between;gap:8px;"><span>${i + 1}. ${h.text}</span>${
            preset === 'auto2' ? '<span style="color:#94a3b8;">••••</span>' : ''
          }</li>`
      )
      .join('');
    return `<div class="callout-box toc-block" style="padding:12px 16px;border:1px solid #cbd5e1;margin-bottom:16px;"><h3>${titleText}</h3><ul style="list-style:none;padding-inline-start:0;">${items}</ul></div><p></p>`;
  };

  const insertTableOfContents = (preset: 'auto1' | 'auto2' | 'manual' = 'auto1') => {
    if (preset !== 'manual' && !headings.length) {
      setStatusNote('Add Heading 1–4 elements before generating a Table of Contents.');
      return;
    }
    const tocHtml = buildTocMarkup(preset);
    onChange({ ...content, html: tocHtml + content.html });
    setStatusNote('Inserted dynamic Table of Contents.');
  };

  const updateTableOfContents = () => {
    if (!headings.length) {
      setStatusNote('Add headings before updating the Table of Contents.');
      return;
    }
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div id="toc-root">${content.html}</div>`, 'text/html');
    const existing = doc.querySelector('.toc-block');
    if (!existing) {
      insertTableOfContents('auto1');
      return;
    }
    const temp = parser.parseFromString(buildTocMarkup('auto2'), 'text/html');
    const replacement = temp.querySelector('.toc-block');
    if (replacement) existing.replaceWith(replacement);
    const root = doc.getElementById('toc-root');
    if (root) {
      onChange({ ...content, html: root.innerHTML });
      setStatusNote('Updated Table of Contents.');
    }
  };

  const removeTableOfContents = () => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div id="toc-root">${content.html}</div>`, 'text/html');
    doc.querySelectorAll('.toc-block').forEach((n) => n.remove());
    const root = doc.getElementById('toc-root');
    if (root) {
      onChange({ ...content, html: root.innerHTML });
      setStatusNote('Removed Table of Contents.');
    }
  };

  const insertListOfTablesAndFigures = (replaceExisting = false) => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div id="tof-root">${content.html}</div>`, 'text/html');
    const tablesCount = doc.querySelectorAll('table').length;
    const imgsCount = doc.querySelectorAll('img').length;
    const captions = Array.from(doc.querySelectorAll('.doc-caption, figcaption, p'))
      .map((n) => n.textContent?.trim() || '')
      .filter((t) => /^(Table|Figure|Equation|الجدول|الشكل)\s+\d+/i.test(t));
    const listHtml =
      captions.length > 0
        ? captions.map((c) => `<li>${c}</li>`).join('')
        : `<li>Detected ${tablesCount} Table(s) and ${imgsCount} Figure(s) — add captions via References → Insert Caption.</li>`;
    const blockHtml = `<div class="callout-box tof-block" style="padding:12px 16px;border:1px solid #cbd5e1;margin:12px 0;"><h3>List of Tables &amp; Figures</h3><ul>${listHtml}</ul></div>`;
    if (replaceExisting) {
      const existing = doc.querySelector('.tof-block');
      if (existing) {
        const tmp = parser.parseFromString(blockHtml, 'text/html').body.firstElementChild;
        if (tmp) existing.replaceWith(tmp);
        onChange({ ...content, html: doc.getElementById('tof-root')?.innerHTML || content.html });
        setStatusNote('Updated Table of Figures.');
        return;
      }
    }
    insertHtmlAtCursor(`${blockHtml}<p></p>`);
  };

  const addFootnote = () => {
    if (!footnoteText.trim()) return;
    const existing = content.footnotes || [];
    const num = existing.length + 1;
    insertHtmlAtCursor(`<sup data-footnote-id="fn-${num}">[${num}]</sup>`);
    onChange({
      ...content,
      footnotes: [...existing, { id: `fn-${Date.now()}`, number: num, text: footnoteText.trim() }],
    });
    setFootnoteText('');
    setShowFootnoteInput(false);
  };

  const formatRoman = (n: number) => {
    const romans = ['i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x', 'xi', 'xii'];
    return romans[n - 1] || String(n);
  };

  const insertFormattedNote = (kind: 'footnote' | 'endnote', format: '1,2,3' | 'i,ii,iii' | 'a,b,c', noteBody: string) => {
    const existing = content.footnotes || [];
    const num = existing.length + 1;
    const label =
      format === 'i,ii,iii'
        ? formatRoman(num)
        : format === 'a,b,c'
        ? String.fromCharCode(96 + ((num - 1) % 26) + 1)
        : String(num);
    if (kind === 'footnote') {
      insertHtmlAtCursor(`<sup data-footnote-id="fn-${num}">[${label}]</sup>`);
      onChange({
        ...content,
        footnotes: [...existing, { id: `fn-${Date.now()}`, number: num, text: noteBody }],
      });
      setStatusNote(`Inserted Footnote [${label}].`);
    } else {
      const marker = `<sup data-endnote-id="en-${num}">[${label}]</sup>`;
      insertHtmlAtCursor(marker);
      const endnoteLine = `<li><strong>[${label}]</strong> ${noteBody}</li>`;
      const curHtml = editorRef.current?.innerHTML || content.html;
      const parser = new DOMParser();
      const doc = parser.parseFromString(`<div id="en-root">${curHtml}</div>`, 'text/html');
      let endBlock = doc.querySelector('.doc-endnotes-block');
      if (!endBlock) {
        const div = doc.createElement('div');
        div.className = 'callout-box doc-endnotes-block';
        div.style.cssText = 'margin-top:24px;padding:12px 16px;border-top:2px solid #94a3b8;font-size:0.88em;';
        div.innerHTML = `<h3>Endnotes</h3><ol style="padding-inline-start:1.25rem;">${endnoteLine}</ol>`;
        doc.getElementById('en-root')?.appendChild(div);
      } else {
        const ol = endBlock.querySelector('ol');
        if (ol) ol.insertAdjacentHTML('beforeend', endnoteLine);
      }
      onChange({ ...content, html: doc.getElementById('en-root')?.innerHTML || curHtml });
      setStatusNote(`Inserted Endnote [${label}].`);
    }
  };

  const insertInlineCitation = (cit: DocxCitation) => {
    const surname = cit.authors.split(/[,;&]/)[0]?.trim() || cit.authors;
    const idx = (content.citations || []).findIndex((c) => c.id === cit.id) + 1 || 1;
    const inline =
      citationStyle === 'IEEE' || citationStyle === 'Vancouver'
        ? ` [${idx}]`
        : ` (${surname}, ${cit.year})`;
    insertHtmlAtCursor(inline);
    setStatusNote(`Inserted inline citation ${inline.trim()}.`);
  };

  const buildIndexHtml = () => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
    const marked = Array.from(doc.querySelectorAll('[data-index-entry]')).map((el) => ({
      main: el.getAttribute('data-index-entry') || '',
      sub: el.getAttribute('data-index-sub') || '',
    }));
    const entries = marked.length
      ? marked
      : headings.map((h) => ({ main: h.text, sub: '' }));
    const sorted = [...entries].filter((e) => e.main).sort((a, b) => a.main.localeCompare(b.main));
    const list = sorted.length
      ? sorted
          .map((e, i) => `<div><strong>${e.main}</strong>${e.sub ? ` — <em>${e.sub}</em>` : ''} · p.${i + 1}</div>`)
          .join('')
      : '<div style="color:#64748b;">No index entries marked yet. Use Mark Entry first.</div>';
    return `<div class="callout-box doc-index-block" style="padding:14px 16px;border:1px solid #cbd5e1;margin:16px 0;"><h3>Index</h3><div style="column-count:2;column-gap:24px;font-size:0.9em;">${list}</div></div>`;
  };

  const buildToaHtml = () => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
    const marked = Array.from(doc.querySelectorAll('[data-toa-entry]')).map((el) => ({
      text: el.getAttribute('data-toa-entry') || '',
      cat: el.getAttribute('data-toa-cat') || 'Other Authorities',
    }));
    const grouped: Record<string, string[]> = {};
    marked.forEach((m) => {
      grouped[m.cat] = grouped[m.cat] || [];
      if (!grouped[m.cat].includes(m.text)) grouped[m.cat].push(m.text);
    });
    const sections = Object.keys(grouped).length
      ? Object.entries(grouped)
          .map(([cat, list]) => `<h4>${cat}</h4><ul>${list.map((t) => `<li>${t}</li>`).join('')}</ul>`)
          .join('')
      : '<div style="color:#64748b;">No authorities marked yet. Use Mark Citation first.</div>';
    return `<div class="callout-box doc-toa-block" style="padding:14px 16px;border:1px solid #cbd5e1;margin:16px 0;"><h3>Table of Authorities</h3>${sections}</div>`;
  };

  const insertBibliography = (headingTitle: 'Bibliography' | 'References' | 'Works Cited' = 'References') => {
    const cits = content.citations || [];
    if (!cits.length) {
      setStatusNote('Add citations first using References → Manage Sources.');
      return;
    }
    const list = cits
      .map((c, idx) => {
        const doiPart = c.doi ? ` https://doi.org/${c.doi.replace(/^https?:\/\/doi\.org\//i, '')}` : '';
        const volPart = c.volume ? `, ${c.volume}${c.issue ? `(${c.issue})` : ''}${c.pages ? `, ${c.pages}` : ''}` : '';
        if (citationStyle === 'IEEE') {
          return `<li>[${idx + 1}] ${c.authors}, "${c.title}," <em>${c.source}</em>${volPart}, ${c.year}.${doiPart}</li>`;
        }
        if (citationStyle === 'Vancouver') {
          return `<li>${idx + 1}. ${c.authors}. ${c.title}. <em>${c.source}</em>. ${c.year}${volPart ? `;${volPart.slice(2)}` : ''}.${doiPart}</li>`;
        }
        if (citationStyle === 'Springer') {
          return `<li>${idx + 1}. ${c.authors}: ${c.title}. <em>${c.source}</em>${volPart} (${c.year}).${doiPart}</li>`;
        }
        if (citationStyle === 'MLA') {
          return `<li>${c.authors}. "${c.title}." <em>${c.source}</em>${volPart}, ${c.year}.${doiPart}</li>`;
        }
        if (citationStyle === 'Chicago') {
          return `<li>${c.authors}. "${c.title}." <em>${c.source}</em>${volPart} (${c.year}).${doiPart}</li>`;
        }
        if (citationStyle === 'Harvard') {
          return `<li>${c.authors} (${c.year}) '${c.title}', <em>${c.source}</em>${volPart}.${doiPart}</li>`;
        }
        return `<li>${c.authors} (${c.year}). ${c.title}. <em>${c.source}</em>${volPart}.${doiPart}</li>`;
      })
      .join('');
    insertHtmlAtCursor(`<h2>${headingTitle} (${citationStyle})</h2><ol>${list}</ol><p></p>`);
  };

  const addComment = () => {
    if (!commentInput.trim()) return;
    const sel = window.getSelection()?.toString().trim() || 'Document note';
    const next: DocxComment = {
      id: `cmt-${Date.now()}`,
      author: content.author || 'Editor',
      quote: sel.slice(0, 80),
      text: commentInput.trim(),
      resolved: false,
      createdAt: new Date().toISOString(),
    };
    onChange({ ...content, comments: [...(content.comments || []), next] });
    setCommentInput('');
  };

  const wrapSelectionAsTracked = (kind: 'ins' | 'del') => {
    const sel = window.getSelection()?.toString().trim();
    if (!sel) {
      setStatusNote(`Select text first to mark as tracked ${kind === 'ins' ? 'insertion' : 'deletion'}.`);
      return;
    }
    insertHtmlAtCursor(`<${kind}>${sel}</${kind}>`);
    if (!content.trackChanges) {
      onChange({ ...content, trackChanges: true });
    }
  };

  const acceptAllChanges = () => {
    const cleaned = content.html
      .replace(/<del[^>]*>.*?<\/del>/gi, '')
      .replace(/<\/?ins[^>]*>/gi, '');
    onChange({ ...content, html: cleaned, trackChanges: false });
    setStatusNote('Accepted all tracked changes.');
  };

  const rejectAllChanges = () => {
    const cleaned = content.html
      .replace(/<ins[^>]*>.*?<\/ins>/gi, '')
      .replace(/<\/?del[^>]*>/gi, '');
    onChange({ ...content, html: cleaned, trackChanges: false });
    setStatusNote('Rejected all tracked changes.');
  };

  const includedRecipients = useMemo(
    () => recipients.filter((r) => r.included),
    [recipients]
  );

  const escapeHtmlVal = (val: string) =>
    val
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

  const loadExcelIntoRecipients = async (sheetDocId: string) => {
    setMergeSheetId(sheetDocId);
    if (!sheetDocId) return;
    try {
      const res = await fetch(`/api/documents/${encodeURIComponent(sheetDocId)}`);
      if (!res.ok) throw new Error('Failed to load Excel spreadsheet');
      const data = await res.json();
      const sheet = (data.document?.content as XlsxContent)?.sheets?.[0];
      if (!sheet) {
        setStatusNote('Selected spreadsheet has no sheets.');
        return;
      }
      const headers: string[] = [];
      for (let c = 0; c < 16; c++) {
        const val = String(evaluateCell(`${colIndexToLetter(c)}1`, sheet.cells) || '').trim();
        if (val) headers[c] = val;
      }
      const cleanCols = headers.filter(Boolean);
      const loadedRows: RecipientRecord[] = [];
      for (let r = 2; r <= 100; r++) {
        let hasData = false;
        const values: Record<string, string> = {};
        headers.forEach((h, c) => {
          if (!h) return;
          const cellVal = String(evaluateCell(`${colIndexToLetter(c)}${r}`, sheet.cells) || '').trim();
          if (cellVal) hasData = true;
          values[h] = cellVal;
        });
        if (hasData) {
          loadedRows.push({ id: `xlsx-row-${r}`, included: true, values });
        }
      }
      if (cleanCols.length === 0 || loadedRows.length === 0) {
        setStatusNote('Spreadsheet has headers or rows missing. Expected headers on Row 1 and recipients starting on Row 2.');
        return;
      }
      setRecipientCols(cleanCols);
      setRecipients(loadedRows);
      setActiveRecordIdx(0);
      setStatusNote(`Loaded ${loadedRows.length} recipients from "${data.document?.title || 'Excel sheet'}".`);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Failed to load spreadsheet');
    }
  };

  const renderMergedForRecord = (htmlTemplate: string, rec: RecipientRecord): string => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div id="mm-root">${htmlTemplate}</div>`, 'text/html');
    const root = doc.getElementById('mm-root');
    if (!root) return htmlTemplate;

    const lookupValue = (key: string) => {
      const exact = rec.values[key];
      if (exact !== undefined) return exact;
      const lower = key.toLowerCase();
      const matchedKey = Object.keys(rec.values).find((k) => k.toLowerCase() === lower);
      return matchedKey ? rec.values[matchedKey] : '';
    };

    root.querySelectorAll('[data-merge-rule]').forEach((el) => {
      const kind = el.getAttribute('data-merge-rule');
      if (kind === 'if') {
        const fld = el.getAttribute('data-rule-field') || '';
        const eq = el.getAttribute('data-rule-eq') || '';
        const tTxt = el.getAttribute('data-rule-true') || '';
        const fTxt = el.getAttribute('data-rule-false') || '';
        const actual = lookupValue(fld);
        el.replaceWith(doc.createTextNode(actual.toLowerCase() === eq.toLowerCase() ? tTxt : fTxt));
      } else if (kind === 'next') {
        el.replaceWith(doc.createTextNode(''));
      } else if (kind === 'bookmark') {
        el.replaceWith(doc.createTextNode(''));
      }
    });

    root.querySelectorAll('[data-merge-field]').forEach((el) => {
      const fld = el.getAttribute('data-merge-field') || '';
      const val = lookupValue(fld);
      el.replaceWith(doc.createTextNode(val));
    });

    let resultHtml = root.innerHTML;
    Object.entries(rec.values).forEach(([k, v]) => {
      const escapedCol = k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      resultHtml = resultHtml.replace(new RegExp(`\\{\\{\\s*${escapedCol}\\s*\\}\\}`, 'gi'), escapeHtmlVal(v));
    });
    return resultHtml;
  };

  const mergedPreviewHtml = useMemo(() => {
    if (!previewMergeMode || includedRecipients.length === 0) return null;
    const rec = includedRecipients[Math.min(activeRecordIdx, includedRecipients.length - 1)];
    if (!rec) return null;
    return renderMergedForRecord(content.html, rec);
  }, [previewMergeMode, includedRecipients, activeRecordIdx, content.html]);

  const buildMailMergeHtml = async (): Promise<{ previews: string[]; combinedHtml: string; count: number } | null> => {
    if (includedRecipients.length > 0) {
      const previews: string[] = [];
      const htmlBlocks: string[] = [];
      includedRecipients.forEach((rec, idx) => {
        const copy = renderMergedForRecord(content.html, rec);
        previews.push(`Record #${idx + 1}: ${copy.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 140)}...`);
        htmlBlocks.push(copy);
      });
      return {
        previews,
        combinedHtml: htmlBlocks.join('<hr data-page-break="true" style="border:none;border-top:2px dashed #cbd5e1;margin:24px 0;" />'),
        count: includedRecipients.length,
      };
    }
    if (!mergeSheetId) return null;
    const res = await fetch(`/api/documents/${encodeURIComponent(mergeSheetId)}`);
    if (!res.ok) return null;
    const data = await res.json();
    const sheet = (data.document?.content as XlsxContent)?.sheets?.[0];
    if (!sheet) return null;
    const headers: string[] = [];
    for (let c = 0; c < 12; c++) {
      const val = String(evaluateCell(`${colIndexToLetter(c)}1`, sheet.cells) || '').trim();
      if (val) headers[c] = val;
    }
    const previews: string[] = [];
    const htmlBlocks: string[] = [];
    for (let r = 2; r <= 25; r++) {
      let rowHas = false;
      let copy = content.html;
      headers.forEach((h, c) => {
        const val = String(evaluateCell(`${colIndexToLetter(c)}${r}`, sheet.cells) || '');
        if (val) rowHas = true;
        copy = copy.replace(new RegExp(`\\{\\{\\s*${h}\\s*\\}\\}`, 'gi'), val);
      });
      if (rowHas) {
        previews.push(`Record #${r - 1}: ${copy.replace(/<[^>]+>/g, ' ').slice(0, 140)}...`);
        htmlBlocks.push(copy);
      }
    }
    return {
      previews,
      combinedHtml: htmlBlocks.join('<hr data-page-break="true" style="border:none;border-top:2px dashed #cbd5e1;margin:24px 0;" />'),
      count: htmlBlocks.length,
    };
  };

  const runMailMerge = async () => {
    const merged = await buildMailMergeHtml();
    if (!merged) {
      setStatusNote('Select or create a recipient list first.');
      return;
    }
    setMergePreview(
      merged.previews.join('\n') ||
        'No active records found. Use {{FieldName}} placeholders in your document.'
    );
  };

  const exportMergedDocx = async () => {
    const merged = await buildMailMergeHtml();
    if (!merged || !merged.combinedHtml) {
      setStatusNote('Select or create recipients with at least 1 active record first.');
      return;
    }
    await exportDocxFile(`${title}-MailMerged`, { ...content, html: merged.combinedHtml });
    setStatusNote(`Exported ${merged.previews.length} merged records into DOCX.`);
  };

  const finishEditIndividualDocs = async () => {
    const merged = await buildMailMergeHtml();
    if (!merged || !merged.combinedHtml) {
      setStatusNote('No active recipients to merge.');
      return;
    }
    setPreviewMergeMode(false);
    onChange({ ...content, html: merged.combinedHtml });
    setStatusNote(`Generated ${merged.count} merged document section(s) into editor.`);
  };

  const checkMailMergeErrors = () => {
    const usedFields = new Set<string>();
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
    doc.querySelectorAll('[data-merge-field]').forEach((el) => {
      const f = el.getAttribute('data-merge-field');
      if (f && f !== 'NEXT' && !f.startsWith('IF_')) usedFields.add(f);
    });
    const matches = content.html.matchAll(/\{\{\s*([A-Za-z0-9_]+)\s*\}\}/g);
    for (const m of matches) {
      if (m[1]) usedFields.add(m[1]);
    }
    if (includedRecipients.length === 0) {
      setStatusNote('Check for Errors: No active recipient records loaded yet.');
      return;
    }
    const colLower = new Set(recipientCols.map((c) => c.toLowerCase()));
    const missing = Array.from(usedFields).filter((f) => !colLower.has(f.toLowerCase()));
    if (usedFields.size === 0) {
      setStatusNote(`Checked ${includedRecipients.length} record(s): No merge fields found in document yet.`);
    } else if (missing.length > 0) {
      setStatusNote(`Merge check warning: Unmatched field(s) ${missing.map((m) => `{{${m}}}`).join(', ')}.`);
    } else {
      setStatusNote(`No errors found: ${usedFields.size} merge field(s) validated across ${includedRecipients.length} active record(s).`);
    }
  };

  const handleUpdateLabels = () => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div id="lbl-root">${content.html}</div>`, 'text/html');
    const lblTable = doc.querySelector('table[data-merge-labels="true"]') || doc.querySelector('table');
    if (!lblTable) {
      setStatusNote('No label sheet table found. Insert one via Mailings → Labels first.');
      return;
    }
    const cells = Array.from(lblTable.querySelectorAll('td'));
    if (cells.length < 2) return;
    const templateCellHtml = cells[0].innerHTML;
    cells.slice(1).forEach((cell) => {
      cell.innerHTML = templateCellHtml;
    });
    const nextHtml = doc.getElementById('lbl-root')?.innerHTML || content.html;
    onChange({ ...content, html: nextHtml });
    setStatusNote(`Updated ${cells.length} label cells from first label layout.`);
  };

  const runCompareDocs = async () => {
    if (!compareDocId) return;
    setAiBusy('compare');
    setAiError(null);
    try {
      const res = await fetch('/api/ai/docx/compare', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ docAId: docId, docBId: compareDocId, model: aiModel }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Comparison failed');
      setCompareResult(data);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Comparison failed');
    } finally {
      setAiBusy(null);
    }
  };

  const handleFindReplaceAll = () => {
    if (!findQuery.trim()) return;
    try {
      const pattern = useRegex ? findQuery : findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(pattern, 'g');
      onChange({ ...content, html: content.html.replace(regex, replaceText) });
      setStatusNote(`Replaced occurrences matching "${findQuery}".`);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Invalid regular expression');
    }
  };

  const applyAcademicTemplate = (tpl: 'research' | 'thesis' | 'syllabus' | 'prisma' | 'contract') => {
    const map: Record<string, string> = {
      research: `<h1>Research Manuscript Title (IMRAD Peer-Reviewed Format)</h1><div class="callout-box" style="padding:12px 16px;border-inline-start:4px solid #1e3a8a;background:#f8fafc;margin:12px 0;"><strong>Structured Abstract:</strong> <em>Purpose:</em> Summarize scope. <em>Methodology:</em> Detail analytical/econometric design. <em>Findings:</em> Key quantitative results. <em>Originality:</em> Contribution to indexed literature.</div><p><strong>Keywords:</strong> Keyword 1; Keyword 2; Keyword 3; Keyword 4; Keyword 5</p><h2>1. Introduction &amp; Research Gap</h2><p>Establish theoretical context and explicit research questions.</p><h2>2. Literature Synthesis</h2><table><thead><tr><th>Author (Year)</th><th>Sample</th><th>Method</th><th>Finding</th></tr></thead><tbody><tr><td>Author (2025)</td><td>Panel</td><td>GMM</td><td>Positive impact</td></tr></tbody></table><h2>3. Data &amp; Empirical Methodology</h2><p>Specify sample period, variables, and identification strategy.</p><h2>4. Results &amp; Discussion</h2><p>Present estimated parameters and policy implications.</p><h2>5. Declarations (CRediT, COI &amp; Ethics)</h2><p>State funding, conflict of interest, and data availability.</p>`,
      prisma: `<h1>Systematic Review &amp; Meta-Analysis (PRISMA 2020)</h1><p><strong>Protocol Registration:</strong> [PROSPERO / OSF Placeholder]</p><h2>1. Rationale &amp; PICO Objectives</h2><p>Define Population, Intervention, Comparator, Outcome.</p><h2>2. Information Sources &amp; Boolean Search Strings</h2><table><thead><tr><th>Database</th><th>Boolean Query</th><th>Records</th></tr></thead><tbody><tr><td>Scopus</td><td>TITLE-ABS-KEY(...)</td><td>0</td></tr><tr><td>Web of Science</td><td>TS=(...)</td><td>0</td></tr><tr><td>PubMed</td><td>("..."[MeSH])</td><td>0</td></tr></tbody></table><h2>3. Eligibility Criteria &amp; Screening Summary</h2><p>Detail inclusion/exclusion criteria and Risk-of-Bias protocol.</p><h2>4. Synthesis &amp; Conclusions</h2><p>Summarize cross-study convergence and gaps.</p>`,
      syllabus: `<h1>University Course Syllabus (LMD / Bologna / ABET Standard)</h1><table><tbody><tr><th>Course Code &amp; Title</th><td>ECON-604 · Advanced Applied Econometrics</td><th>ECTS / Credits</th><td>6 ECTS (Coef. 3)</td></tr><tr><th>Semester &amp; Level</th><td>Master 1 · Semester 2</td><th>Contact Hours</th><td>42h (Lectures + TD/Lab)</td></tr></tbody></table><h2>1. Course Description &amp; Prerequisites</h2><p>Define foundational statistical prerequisites and analytical scope.</p><h2>2. Course Learning Outcomes (Bloom's Taxonomy)</h2><ul><li>CLO1 (Understand): Explain identification assumptions in panel regressions.</li><li>CLO2 (Apply &amp; Analyze): Estimate and diagnose econometric models.</li></ul><h2>3. Weekly Syllabus (14 Weeks)</h2><table><thead><tr><th>Week</th><th>Lecture Topic</th><th>Lab / TD Activity</th><th>Reading</th></tr></thead><tbody><tr><td>Week 1</td><td>Foundations &amp; Research Design</td><td>Data Cleaning Setup</td><td>Ch. 1</td></tr><tr><td>Week 2</td><td>Cross-Sectional OLS &amp; Diagnostics</td><td>Regression Diagnostics Lab</td><td>Ch. 2</td></tr></tbody></table><h2>4. Assessment &amp; Grading Rubric</h2><p>Continuous Assessment (40%) + Final Exam (60%).</p>`,
      thesis: `<h1>Chapter 1: Theoretical Framework &amp; Literature Synthesis</h1><h2>1.1 Background &amp; Problem Statement</h2><p>Define scope, core research questions, and falsifiable hypotheses.</p><h2>1.2 Review of Empirical Literature</h2><p>Insert grounded citations via References → Citation Manager.</p><h2>1.3 Conceptual Model</h2><p>Document dependent, independent, mediating, and control variables.</p>`,
      contract: `<h1>Master Services &amp; Enterprise Licensing Agreement</h1><p><strong>Effective Date:</strong> December 2026</p><h2>1. Scope of Services</h2><p>Provider agrees to deliver software licensing, data processing, and support milestones.</p><h2>2. Confidentiality &amp; Data Governance</h2><p>All workspace documents remain encrypted and locally governed under client authority.</p><h2>3. Signatures</h2><p>Client Representative: ______________________ &nbsp;&nbsp; Provider: ______________________</p>`,
    };
    onChange({ ...content, html: map[tpl] });
    setStatusNote(`Applied ${tpl} publishing template.`);
  };

  const handleAiTransform = async (
    operation:
      | 'proofread'
      | 'translate_en'
      | 'translate_fr'
      | 'translate_ar'
      | 'executive_polish'
      | 'academic_rewrite'
      | 'expand_text'
      | 'shorten_text'
      | 'executive_summary'
  ) => {
    setAiBusy(operation);
    setAiError(null);
    try {
      const res = await fetch('/api/ai/docx/transform', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ html: content.html, operation, model: aiModel }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'AI transform failed');
      onChange({
        ...content,
        html: data.html,
        direction: data.direction === 'rtl' ? 'rtl' : content.direction,
      });
      setStatusNote(data.notes || 'Document updated.');
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Failed to process document');
    } finally {
      setAiBusy(null);
    }
  };

  const handleAiGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!aiPrompt.trim()) return;
    setAiBusy('generate');
    setAiError(null);
    try {
      const res = await fetch('/api/ai/docx/generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ prompt: aiPrompt, model: aiModel }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'AI generation failed');
      onChange({
        ...content,
        html: data.html,
        direction: data.direction === 'rtl' ? 'rtl' : 'ltr',
      });
      setShowAiDraft(false);
      setAiPrompt('');
      setStatusNote(`Drafted "${data.title}".`);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Failed to generate document');
    } finally {
      setAiBusy(null);
    }
  };

  const handleApplyAcademicFix = async (fixPrompt: string) => {
    setAiBusy('academic_fix');
    setAiError(null);
    try {
      const plain = content.html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
      const res = await fetch('/api/ai/writer/academic-run', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          agentId: 'imrad-article',
          databaseId: content.targetDatabase || 'scopus',
          prompt: `Apply ONLY this targeted improvement and return the complete improved manuscript:\n${fixPrompt}`,
          activeDocId: docId,
          activeDocTitle: title,
          activeDocText: plain,
          groundWithLibrary: true,
          model: aiModel,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to apply fix');
      onChange({
        ...content,
        html: data.html,
        direction: data.direction === 'rtl' ? 'rtl' : content.direction,
      });
      setStatusNote(`Applied Reviewer #2 remediation fix (${data.modelUsed}).`);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Failed to apply fix');
    } finally {
      setAiBusy(null);
    }
  };

  const plainText = content.html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  const wordsArr = plainText ? plainText.split(/\s+/) : [];
  const wordCount = wordsArr.length;
  const sentenceCount = Math.max(1, (plainText.match(/[.!?؟]+/g) || []).length);
  const readingMinutes = Math.max(1, Math.ceil(wordCount / 220));
  const avgWordsPerSentence = (wordCount / sentenceCount).toFixed(1);
  const syllableApprox = wordsArr.reduce(
    (acc, w) => acc + Math.max(1, (w.toLowerCase().match(/[aeiouy]{1,2}/g) || []).length),
    0
  );
  const fleschScore =
    wordCount > 0
      ? Math.max(0, Math.min(100, Math.round(206.835 - 1.015 * (wordCount / sentenceCount) - 84.6 * (syllableApprox / wordCount))))
      : 100;

  const documentObjects = useMemo(() => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
    return Array.from(
      doc.querySelectorAll('img, table, .callout-box, blockquote, figure, div[data-grouped="true"]')
    ).map((el, idx) => {
      const tag = el.tagName.toLowerCase();
      const label =
        tag === 'img'
          ? `Image: ${el.getAttribute('alt') || idx + 1}`
          : tag === 'table'
          ? `Table #${idx + 1}`
          : el.getAttribute('data-grouped') === 'true'
          ? `Grouped Frame #${idx + 1}`
          : `${el.classList.contains('callout-box') ? 'Callout' : tag === 'figure' ? 'Figure' : 'Quote'}: ${(el.textContent || '').trim().slice(0, 26) || idx + 1}`;
      return {
        index: idx,
        label,
        hidden: (el as HTMLElement).style.display === 'none',
      };
    });
  }, [content.html]);

  const effectiveMarginsCm = content.customMarginsCm || (
    content.margins === 'narrow'
      ? { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 }
      : content.margins === 'moderate'
      ? { top: 2.54, bottom: 2.54, left: 1.91, right: 1.91 }
      : content.margins === 'wide'
      ? { top: 2.54, bottom: 2.54, left: 3.81, right: 3.81 }
      : content.margins === 'mirrored'
      ? { top: 2.54, bottom: 2.54, left: 3.18, right: 2.54 }
      : { top: 2.54, bottom: 2.54, left: 2.54, right: 2.54 }
  );

  const marginPaddingClass =
    content.margins === 'narrow'
      ? 'px-8 py-8'
      : content.margins === 'moderate'
      ? 'px-12 py-12'
      : content.margins === 'wide'
      ? 'px-20 py-16'
      : content.margins === 'mirrored'
      ? 'ps-16 pe-12 py-12'
      : 'px-14 py-12';
  const maxPageWidth =
    viewMode === 'web'
      ? 'max-w-none'
      : pageMovement === 'side-to-side'
      ? 'max-w-[1180px]'
      : content.orientation === 'landscape'
      ? 'max-w-[1080px]'
      : content.pageSize === 'A3'
      ? 'max-w-[980px]'
      : content.pageSize === 'A5'
      ? 'max-w-[620px]'
      : content.pageSize === 'B5'
      ? 'max-w-[720px]'
      : 'max-w-[820px]';
  const fontClass =
    content.fontFamily === 'sans'
      ? 'font-sans'
      : content.fontFamily === 'mono'
      ? 'font-mono-tabular'
      : 'font-serif-doc';
  const themeClass =
    content.pageTheme && content.pageTheme !== 'classic' ? `doc-theme-${content.pageTheme}` : '';
  const styleSetClass = content.styleSet ? `doc-styleset-${content.styleSet}` : '';
  const effectsClass =
    content.visualEffects && content.visualEffects !== 'classic' ? `doc-effects-${content.visualEffects}` : '';
  const activePalette = DESIGN_PALETTES.find((p) => p.id === content.colorPalette);
  const paraMbRem = `${((content.spacingAfter ?? 140) / 185).toFixed(2)}rem`;
  const effectiveBorderStyle = content.pageBorderStyle || (content.pageBorder ? 'thin' : 'none');
  const effectiveBorderColor = content.pageBorderColor || '#64748b';
  const pageBaseDims =
    content.pageSize === 'A3'
      ? { w: 980, h: 1386 }
      : content.pageSize === 'A5'
      ? { w: 560, h: 794 }
      : content.pageSize === 'B5'
      ? { w: 665, h: 945 }
      : content.pageSize === 'Letter'
      ? { w: 816, h: 1056 }
      : content.pageSize === 'Legal'
      ? { w: 816, h: 1344 }
      : { w: 794, h: 1123 };

  const pageLayoutDims =
    content.orientation === 'landscape'
      ? { w: pageBaseDims.h, h: pageBaseDims.w }
      : pageBaseDims;

  const pageContainerStyle: React.CSSProperties = {
    ...(viewMode === 'print'
      ? previewMergeMode
        ? { minHeight: `${pageLayoutDims.h}px` }
        : { height: `${pageLayoutDims.h}px`, minHeight: `${pageLayoutDims.h}px`, overflow: 'hidden' }
      : {}),
    ...(content.customMarginsCm
      ? {
          paddingTop: `${Math.round(content.customMarginsCm.top * 18)}px`,
          paddingBottom: `${Math.round(content.customMarginsCm.bottom * 18)}px`,
          paddingLeft: `${Math.round(content.customMarginsCm.left * 18)}px`,
          paddingRight: `${Math.round(content.customMarginsCm.right * 18)}px`,
        }
      : {}),
    ...(content.pageColor ? { backgroundColor: content.pageColor, color: content.pageColor === '#1e293b' ? '#f8fafc' : '#0f172a' } : {}),
    ...(effectiveBorderStyle === 'thin'
      ? { border: `2px solid ${effectiveBorderColor}` }
      : effectiveBorderStyle === 'double'
      ? { border: `4px double ${effectiveBorderColor}` }
      : effectiveBorderStyle === 'shadow'
      ? { border: `2px solid ${effectiveBorderColor}`, boxShadow: '0 10px 30px rgba(15,23,42,0.16)' }
      : effectiveBorderStyle === 'accent'
      ? { border: `4px solid ${effectiveBorderColor}` }
      : {}),
  };

  const xlsxDocs = documents.filter((d) => d.type === 'xlsx');
  const otherDocs = documents.filter((d) => d.id !== docId);

  return (
    <div className={`flex flex-col h-full bg-slate-200/70 dark:bg-slate-950 ${focusMode ? 'fixed inset-0 z-40' : ''}`}>
      <input
        ref={importFileInputRef}
        type="file"
        accept=".docx,.md,.markdown,.txt,.html,.htm"
        onChange={handleImportFile}
        className="hidden"
      />
      {/* Microsoft Word Style Ribbon Header Tabs */}
      {!readMode && (
        <div className="relative z-30 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800">
          <div className="flex items-center justify-between px-3 pt-1 pb-0.5 border-b border-slate-100 dark:border-slate-800 overflow-x-auto gap-2">
            <div className="flex items-center gap-0.5">
              {RIBBON_TABS.map((tab) => {
                const isAcademic = tab === 'Academic AI';
                return (
                  <button
                    key={tab}
                    type="button"
                    onClick={() => {
                      if (tab === 'File') {
                        setShowFileBackstage(true);
                        return;
                      }
                      if (ribbonTab === tab && !ribbonPinned) {
                        setRibbonCollapsed((c) => !c);
                      } else {
                        setRibbonTab(tab);
                        setRibbonCollapsed(false);
                      }
                      if (isAcademic) {
                        setAcademicMode('agents');
                        setShowAcademicDrawer(true);
                      }
                    }}
                    onDoubleClick={() => {
                      if (tab === 'File') return;
                      const nextPinned = !ribbonPinned;
                      setRibbonPinned(nextPinned);
                      setRibbonCollapsed(!nextPinned);
                    }}
                    className={`px-2.5 py-1 text-[11.5px] font-medium rounded-t transition-colors whitespace-nowrap shrink-0 flex items-center gap-1 ${
                      tab === 'File'
                        ? 'bg-blue-700 text-white hover:bg-blue-600'
                        : ribbonTab === tab && !ribbonCollapsed
                        ? isAcademic
                          ? 'bg-blue-600 text-white border-b-2 border-blue-700'
                          : 'bg-slate-100 dark:bg-slate-800 text-blue-600 dark:text-blue-400 border-b-2 border-blue-600'
                        : isAcademic
                        ? 'text-blue-700 dark:text-blue-400 hover:bg-blue-50 dark:hover:bg-blue-950/40'
                        : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                    }`}
                  >
                    {isAcademic && <GraduationCap className="w-3.5 h-3.5" />}
                    {tab}
                  </button>
                );
              })}
            </div>
            <div className="flex items-center gap-2 text-[11px] text-slate-500 dark:text-slate-400 pb-0.5 tabular-nums shrink-0">
              <span>
                Page {safeActivePageIdx + 1}/{pagesHtml.length}
              </span>
              <span className="hidden sm:inline">·</span>
              <button type="button" onClick={() => setShowStatsModal(true)} className="hover:text-blue-600 underline-offset-2 hover:underline">
                {wordCount} words
              </button>
              <span className="hidden sm:inline">·</span>
              <span className="hidden sm:inline">{readingMinutes} min</span>
              <span className="hidden md:inline">·</span>
              <span className="hidden md:inline">{content.pageSize || 'A4'}</span>
              <button
                type="button"
                onClick={() => {
                  setAcademicMode('agents');
                  setShowAcademicDrawer((v) => !v);
                }}
                className="px-2 py-0.5 rounded bg-blue-50 dark:bg-blue-950/50 text-blue-700 dark:text-blue-300 font-medium flex items-center gap-1"
              >
                <Sparkles className="w-3 h-3" />
                Academic Agents
              </button>
              <div className="flex items-center gap-0.5 ps-1 border-s border-slate-200 dark:border-slate-700">
                <button
                  type="button"
                  onClick={() => {
                    const nextPinned = !ribbonPinned;
                    setRibbonPinned(nextPinned);
                    if (nextPinned) setRibbonCollapsed(false);
                  }}
                  className={`p-1 rounded transition-colors ${
                    ribbonPinned
                      ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-600 dark:text-blue-400'
                      : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200'
                  }`}
                  title={ribbonPinned ? 'Unpin ribbon (auto-hide overlay for more paper space)' : 'Pin ribbon docked'}
                >
                  {ribbonPinned ? <Pin className="w-3.5 h-3.5" /> : <PinOff className="w-3.5 h-3.5" />}
                </button>
                <button
                  type="button"
                  onClick={() => setRibbonCollapsed((c) => !c)}
                  className="p-1 rounded text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-800 dark:hover:text-slate-100"
                  title={ribbonCollapsed ? 'Show Ribbon (Ctrl+F1)' : 'Hide Ribbon — Tabs Only (Ctrl+F1)'}
                >
                  {ribbonCollapsed ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
                </button>
                <button
                  type="button"
                  onClick={() => setFocusMode((f) => !f)}
                  className={`p-1 rounded transition-colors ${
                    focusMode
                      ? 'bg-blue-600 text-white'
                      : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200'
                  }`}
                  title={focusMode ? 'Exit Full-Screen Focus Mode' : 'Maximize Paper (Focus Mode)'}
                >
                  {focusMode ? <Minimize2 className="w-3.5 h-3.5" /> : <Maximize2 className="w-3.5 h-3.5" />}
                </button>
              </div>
            </div>
          </div>

          {/* Active Ribbon Tab Controls */}
          {!ribbonCollapsed && (
          <div
            className={`px-3 py-1.5 flex flex-wrap items-center gap-1.5 text-xs ${
              ribbonPinned
                ? ''
                : 'absolute left-0 right-0 top-full z-40 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-700 shadow-2xl'
            }`}
          >
            {ribbonTab === 'File' && (
              <>
                <button
                  type="button"
                  onClick={() => setShowFileBackstage(true)}
                  className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-blue-700 text-white font-medium whitespace-nowrap"
                >
                  Open File Menu
                </button>
                <button
                  type="button"
                  onClick={() => exportDocxFile(title, content)}
                  className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5" />
                  Export DOCX
                </button>
                <button
                  type="button"
                  onClick={() => exportTextPdfFile(title, plainText)}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <FileText className="w-3.5 h-3.5" />
                  PDF
                </button>
                <button
                  type="button"
                  onClick={() => exportHtmlDocumentFile(title, content)}
                  className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  HTML
                </button>
                <button
                  type="button"
                  onClick={() => exportMarkdownFile(title, content.html)}
                  className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  Markdown
                </button>
                <button
                  type="button"
                  onClick={() => exportTxtFile(title, plainText)}
                  className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  TXT
                </button>
                <button
                  type="button"
                  onClick={() => importFileInputRef.current?.click()}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 rounded border border-blue-200 dark:border-blue-800 text-blue-700 dark:text-blue-300 hover:bg-blue-50 dark:hover:bg-blue-950/40 whitespace-nowrap"
                >
                  <FileUp className="w-3.5 h-3.5" />
                  Import DOCX/MD/TXT
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <Printer className="w-3.5 h-3.5" />
                  Print
                </button>
                <button
                  type="button"
                  onClick={() => onChange({ ...content, isProtected: !content.isProtected })}
                  className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded border whitespace-nowrap ${
                    content.isProtected
                      ? 'border-amber-500 bg-amber-50 text-amber-800 dark:bg-amber-950/40 dark:text-amber-300'
                      : 'border-slate-200 dark:border-slate-700'
                  }`}
                >
                  {content.isProtected ? <Lock className="w-3.5 h-3.5" /> : <Unlock className="w-3.5 h-3.5" />}
                  {content.isProtected ? 'Protected' : 'Protect'}
                </button>
                <input
                  type="text"
                  value={content.author || ''}
                  onChange={(e) => onChange({ ...content, author: e.target.value })}
                  placeholder="Author metadata..."
                  className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 w-32"
                />
                <input
                  type="text"
                  value={content.subject || ''}
                  onChange={(e) => onChange({ ...content, subject: e.target.value })}
                  placeholder="Subject / Keywords..."
                  className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 w-36"
                />
                <select
                  aria-label="Apply Publishing Template"
                  defaultValue=""
                  onChange={(e) => {
                    if (e.target.value) applyAcademicTemplate(e.target.value as Parameters<typeof applyAcademicTemplate>[0]);
                    e.target.value = '';
                  }}
                  className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="">Templates...</option>
                  <option value="research">IMRAD Peer-Reviewed Paper</option>
                  <option value="prisma">PRISMA 2020 Systematic Review</option>
                  <option value="syllabus">University Syllabus (LMD/ABET)</option>
                  <option value="thesis">Thesis Chapter</option>
                  <option value="contract">Business Contract</option>
                </select>
              </>
            )}

            {ribbonTab === 'Home' && (
              <WordHomeRibbon
                content={content}
                copiedFormatActive={Boolean(copiedFormat)}
                onChange={(next) => {
                  setDirtySinceSave(true);
                  onChange(next);
                }}
                onExec={exec}
                onInsertHtml={insertHtmlAtCursor}
                onClipboard={handleClipboardCutCopy}
                onFormatPainter={handlePainterClick}
                onApplyFontSizePt={applyFontSizePt}
                onApplyCase={applyTextCase}
                onApplyUnderlineStyle={applyUnderlineStyle}
                onApplyTextEffect={applyTextEffect}
                onApplyListStyle={applyListStyle}
                onApplyParagraphShading={applyParagraphShading}
                onApplyParagraphBorder={applyParagraphBorder}
                onSortSelectionOrParagraphs={sortSelectionOrParagraphs}
                onApplyStylePreset={applyStylePreset}
                onOpenFind={() => setShowFind(true)}
                onSelectAll={() => exec('selectAll')}
                onOpenStats={() => setShowStatsModal(true)}
                onOpenAcademicAgents={(m) => {
                  setAcademicMode(m);
                  setShowAcademicDrawer(true);
                }}
                onOpenCitations={() => setShowCitationModal(true)}
                onOpenBlocks={() => setShowCoverBlocksModal(true)}
                onToggleMathMenu={() => setShowMathMenu((v) => !v)}
                onSwitchToInsertTab={() => setRibbonTab('Insert')}
                onOpenParagraphDialog={openParagraphDialog}
                autoSave={autoSave}
                onToggleAutoSave={() => {
                  const next = !autoSave;
                  setAutoSave(next);
                  if (next && editorRef.current) {
                    onChange({ ...content, html: editorRef.current.innerHTML });
                    setDirtySinceSave(false);
                  }
                }}
                onManualSave={handleManualSave}
                dirtySinceSave={dirtySinceSave}
              />
            )}

            {ribbonTab === 'Insert' && (
              <>
                <input ref={imageInputRef} type="file" accept="image/*" onChange={handleImageUpload} className="hidden" />
                <WordInsertRibbon
                  content={content}
                  xlsxDocs={xlsxDocs}
                  onChange={(next) => {
                    setDirtySinceSave(true);
                    onChange(next);
                  }}
                  onExec={exec}
                  onInsertHtml={insertHtmlAtCursor}
                  onOpenCoverBlocks={() => setShowCoverBlocksModal(true)}
                  onOpenSmartArtDialog={() => setShowSmartArtModal(true)}
                  onOpenChartDialog={() => setShowChartModal(true)}
                  onOpenEquationBar={() => setShowEquationBar((v) => !v)}
                  onOpenInkEquation={() => setShowInkModal(true)}
                  onTriggerImageUpload={() => imageInputRef.current?.click()}
                  onInsertExcelTable={insertTableFromExcel}
                  onOpenComments={() => setShowComments(true)}
                  onToggleMathMenu={() => setShowMathMenu((v) => !v)}
                  onApplyDropCap={applyDropCap}
                  onScrollToBookmark={scrollToBookmark}
                  onStatusNote={setStatusNote}
                />
              </>
            )}

            {ribbonTab === 'Design' && (
              <WordDesignRibbon
                content={content}
                onChange={(next) => {
                  setDirtySinceSave(true);
                  onChange(next);
                }}
                onStatusNote={setStatusNote}
              />
            )}

            {ribbonTab === 'Layout' && (
              <WordLayoutRibbon
                content={content}
                showSelectionPane={showSelectionPane}
                hasSelectedObject={Boolean(lastClickedObjectRef.current || selectedObjIndex !== null)}
                indentLeftCm={indentLeftCm}
                indentRightCm={indentRightCm}
                spacingBeforePt={spacingBeforePt}
                spacingAfterPt={spacingAfterPt}
                onChange={(next) => {
                  setDirtySinceSave(true);
                  onChange(next);
                }}
                onInsertHtml={insertHtmlAtCursor}
                onExec={exec}
                onUpdateParagraphIndent={updateParagraphIndent}
                onUpdateParagraphSpacing={updateParagraphSpacing}
                onToggleSelectionPane={() => setShowSelectionPane((v) => !v)}
                onArrangePosition={arrangePosition}
                onArrangeWrap={arrangeWrap}
                onArrangeLayer={arrangeLayer}
                onArrangeAlign={arrangeAlign}
                onArrangeGroup={arrangeGroup}
                onArrangeRotate={arrangeRotate}
                onOpenParagraphDialog={openParagraphDialog}
                onStatusNote={setStatusNote}
              />
            )}

            {ribbonTab === 'References' && (
              <WordReferencesRibbon
                title={title}
                content={content}
                citationStyle={citationStyle}
                citationProvider={citationProvider}
                onChangeCitationStyle={setCitationStyle}
                onChangeCitationProvider={setCitationProvider}
                onInsertToc={(preset) => insertTableOfContents(preset)}
                onUpdateToc={updateTableOfContents}
                onRemoveToc={removeTableOfContents}
                onSetOutlineLevel={(level) => {
                  exec('formatBlock', level === 'p' ? 'P' : level.toUpperCase());
                  setStatusNote(level === 'p' ? 'Excluded paragraph from Table of Contents.' : `Set outline level to ${level.toUpperCase()}.`);
                }}
                onInsertFootnoteQuick={() => setShowFootnoteInput((v) => !v)}
                onInsertEndnoteQuick={() => setShowFootnoteOptionsModal(true)}
                onNavigateFootnote={(dir) => {
                  const sel = dir.includes('en') ? '[data-endnote-id]' : '[data-footnote-id], sup';
                  const nodes = editorRef.current?.querySelectorAll(sel);
                  if (!nodes || nodes.length === 0) {
                    setStatusNote('No footnotes or endnotes placed in document yet.');
                    return;
                  }
                  const target = dir.startsWith('prev') ? nodes[0] : nodes[nodes.length - 1];
                  target.scrollIntoView({ behavior: 'smooth', block: 'center' });
                }}
                onShowNotes={() => footnotesSectionRef.current?.scrollIntoView({ behavior: 'smooth', block: 'center' })}
                onOpenFootnoteDialog={() => setShowFootnoteOptionsModal(true)}
                onInsertInlineCitation={insertInlineCitation}
                onOpenManageSources={() => setShowCitationModal(true)}
                onInsertBibliographySection={(label) => insertBibliography(label)}
                onOpenCaptionDialog={() => setShowCaptionModal(true)}
                onInsertTableOfFigures={() => insertListOfTablesAndFigures(false)}
                onUpdateTableOfFigures={() => insertListOfTablesAndFigures(true)}
                onOpenCrossReference={() => setShowCrossRefModal(true)}
                onOpenMarkIndexEntry={() => {
                  const sel = window.getSelection()?.toString().trim() || '';
                  setSelectedIndexSeed(sel);
                  setShowMarkIndexModal(true);
                }}
                onInsertIndex={() => insertHtmlAtCursor(`${buildIndexHtml()}<p></p>`)}
                onUpdateIndex={() => {
                  const parser = new DOMParser();
                  const doc = parser.parseFromString(`<div id="idx-root">${content.html}</div>`, 'text/html');
                  const existing = doc.querySelector('.doc-index-block');
                  if (!existing) {
                    insertHtmlAtCursor(`${buildIndexHtml()}<p></p>`);
                    return;
                  }
                  const nextNode = parser.parseFromString(buildIndexHtml(), 'text/html').body.firstElementChild;
                  if (nextNode) existing.replaceWith(nextNode);
                  onChange({ ...content, html: doc.getElementById('idx-root')?.innerHTML || content.html });
                  setStatusNote('Updated document Index.');
                }}
                onOpenMarkAuthority={() => {
                  const sel = window.getSelection()?.toString().trim() || '';
                  setSelectedAuthoritySeed(sel);
                  setShowMarkAuthorityModal(true);
                }}
                onInsertTableOfAuthorities={() => insertHtmlAtCursor(`${buildToaHtml()}<p></p>`)}
                onUpdateTableOfAuthorities={() => {
                  const parser = new DOMParser();
                  const doc = parser.parseFromString(`<div id="toa-root">${content.html}</div>`, 'text/html');
                  const existing = doc.querySelector('.doc-toa-block');
                  if (!existing) {
                    insertHtmlAtCursor(`${buildToaHtml()}<p></p>`);
                    return;
                  }
                  const nextNode = parser.parseFromString(buildToaHtml(), 'text/html').body.firstElementChild;
                  if (nextNode) existing.replaceWith(nextNode);
                  onChange({ ...content, html: doc.getElementById('toa-root')?.innerHTML || content.html });
                  setStatusNote('Updated Table of Authorities.');
                }}
                onOpenMendeleyCite={() => setShowMendeleyModal(true)}
                onStatusNote={setStatusNote}
              />
            )}

            {ribbonTab === 'Mailings' && (
              <WordMailingsRibbon
                mergeType={mergeType}
                xlsxDocs={xlsxDocs}
                mergeSheetId={mergeSheetId}
                recipients={recipients}
                recipientCols={recipientCols}
                highlightMergeFields={highlightMergeFields}
                previewMergeMode={previewMergeMode}
                activeRecordIdx={activeRecordIdx}
                onChangeMergeType={(t) => {
                  setMergeType(t);
                  setStatusNote(`Mail Merge document type set to ${t}.`);
                }}
                onSelectExcelSource={loadExcelIntoRecipients}
                onOpenEnvelopes={() => setShowEnvelopesModal(true)}
                onOpenLabels={() => setShowLabelsModal(true)}
                onNewRecipientList={() => {
                  setMergeSheetId('');
                  if (recipients.length === 0) {
                    setRecipientCols(SAMPLE_RECIPIENT_COLS);
                    setRecipients([
                      {
                        id: `rec-${Date.now()}`,
                        included: true,
                        values: {
                          Title: '',
                          First_Name: '',
                          Last_Name: '',
                          Organization: '',
                          Address: '',
                          City: '',
                          Country: '',
                          Email: '',
                        },
                      },
                    ]);
                  }
                  setShowRecipientsModal(true);
                }}
                onLoadSampleRecipients={() => {
                  setMergeSheetId('');
                  setRecipientCols(SAMPLE_RECIPIENT_COLS);
                  setRecipients(SAMPLE_RECIPIENTS);
                  setActiveRecordIdx(0);
                  setStatusNote(`Loaded ${SAMPLE_RECIPIENTS.length} sample contact recipients.`);
                }}
                onOpenEditRecipients={() => setShowRecipientsModal(true)}
                onOpenWizard={() => {
                  if (recipients.length === 0) {
                    setShowRecipientsModal(true);
                    setStatusNote('Step 1–3: Choose or enter your recipient list, then insert merge fields.');
                  } else {
                    setPreviewMergeMode(true);
                    setStatusNote('Mail Merge Wizard: Previewing merged results. Use Finish & Merge when ready.');
                  }
                }}
                onToggleHighlightFields={() => setHighlightMergeFields((v) => !v)}
                onInsertAddressBlock={() => {
                  const f = fieldMapping;
                  const block = `<div data-merge-envelope="block" style="margin:6px 0;"><span data-merge-field="${f.title}">{{${f.title}}}</span> <span data-merge-field="${f.firstName}">{{${f.firstName}}}</span> <span data-merge-field="${f.lastName}">{{${f.lastName}}}</span><br/><span data-merge-field="${f.organization}">{{${f.organization}}}</span><br/><span data-merge-field="${f.address}">{{${f.address}}}</span><br/><span data-merge-field="${f.city}">{{${f.city}}}</span>, <span data-merge-field="${f.country}">{{${f.country}}}</span></div><p></p>`;
                  insertHtmlAtCursor(block);
                  setStatusNote('Inserted Address Block merge fields.');
                }}
                onInsertGreetingLine={() => {
                  const f = fieldMapping;
                  insertHtmlAtCursor(
                    `<p>Dear <span data-merge-field="${f.title}">{{${f.title}}}</span> <span data-merge-field="${f.lastName}">{{${f.lastName}}}</span>,</p>`
                  );
                  setStatusNote('Inserted Greeting Line merge fields.');
                }}
                onInsertMergeField={(col) => {
                  insertHtmlAtCursor(`<span data-merge-field="${col}">{{${col}}}</span> `);
                  setStatusNote(`Inserted merge field {{${col}}}.`);
                }}
                onOpenRuleModal={(kind) => setRuleModalKind(kind)}
                onOpenMatchFields={() => setShowMatchFieldsModal(true)}
                onUpdateLabels={handleUpdateLabels}
                onTogglePreviewResults={() => setPreviewMergeMode((v) => !v)}
                onChangeRecordIdx={(idx) => setActiveRecordIdx(idx)}
                onOpenFindRecipient={() => setShowFindRecipientModal(true)}
                onCheckForErrors={checkMailMergeErrors}
                onFinishEditIndividual={finishEditIndividualDocs}
                onFinishPrint={() => {
                  setPreviewMergeMode(true);
                  setTimeout(() => window.print(), 120);
                }}
                onFinishExportDocx={exportMergedDocx}
                onFinishPreviewAll={runMailMerge}
                onStatusNote={setStatusNote}
              />
            )}

            {ribbonTab === 'Review' && (
              <WordReviewRibbon
                content={content}
                otherDocs={otherDocs}
                compareDocId={compareDocId}
                aiBusy={aiBusy}
                readMode={readMode}
                showComments={showComments}
                activeCommentIndex={activeCommentIndex}
                isReadingAloud={isReadingAloud}
                markupDisplay={markupDisplay}
                showMarkup={showMarkup}
                reviewingPane={reviewingPane}
                hideInk={hideInk}
                proofingLanguage={proofingLanguage}
                onChange={(next) => {
                  setDirtySinceSave(true);
                  onChange(next);
                }}
                onOpenSpellingGrammar={() => setShowSpellingModal(true)}
                onOpenThesaurus={() => {
                  const sel = window.getSelection()?.toString().trim() || '';
                  setThesaurusWord(sel.split(/\s+/)[0] || '');
                  setShowThesaurusModal(true);
                }}
                onOpenWordCount={() => setShowStatsModal(true)}
                onToggleReadAloud={() => {
                  if (typeof window === 'undefined' || !('speechSynthesis' in window)) {
                    setStatusNote('Speech synthesis is unavailable in this browser.');
                    return;
                  }
                  if (isReadingAloud) {
                    window.speechSynthesis.cancel();
                    setIsReadingAloud(false);
                    return;
                  }
                  const sel = window.getSelection()?.toString().trim();
                  const speechText = sel || plainText;
                  if (!speechText) {
                    setStatusNote('Add some text before reading aloud.');
                    return;
                  }
                  window.speechSynthesis.cancel();
                  const utter = new SpeechSynthesisUtterance(speechText.slice(0, 6000));
                  utter.lang =
                    proofingLanguage === 'العربية'
                      ? 'ar-SA'
                      : proofingLanguage === 'Français'
                      ? 'fr-FR'
                      : 'en-US';
                  utter.onend = () => setIsReadingAloud(false);
                  utter.onerror = () => setIsReadingAloud(false);
                  setIsReadingAloud(true);
                  window.speechSynthesis.speak(utter);
                }}
                onOpenAccessibilityChecker={() => setShowAccessibilityModal(true)}
                onAiTransform={handleAiTransform}
                onChangeProofingLanguage={(lang) => {
                  setProofingLanguage(lang);
                  setStatusNote(`Proofing language set to ${lang}.`);
                }}
                onNewComment={() => {
                  setShowComments(true);
                  const sel = window.getSelection()?.toString().trim();
                  if (sel) {
                    setCommentInput(`Note on "${sel.slice(0, 32)}"`);
                  }
                }}
                onDeleteSelectedComment={() => {
                  const list = content.comments || [];
                  if (!list.length) return;
                  const targetIdx = Math.min(activeCommentIndex, list.length - 1);
                  const next = list.filter((_, i) => i !== targetIdx);
                  onChange({ ...content, comments: next });
                  setActiveCommentIndex(Math.max(0, targetIdx - 1));
                  setStatusNote('Deleted selected comment.');
                }}
                onDeleteAllComments={() => {
                  onChange({ ...content, comments: [] });
                  setActiveCommentIndex(0);
                  setStatusNote('Deleted all comments in document.');
                }}
                onNavigateComment={(dir) => {
                  const len = content.comments?.length || 0;
                  if (!len) return;
                  setShowComments(true);
                  setActiveCommentIndex((prev) =>
                    dir === 'next' ? (prev + 1) % len : (prev - 1 + len) % len
                  );
                }}
                onToggleShowComments={() => setShowComments((v) => !v)}
                onResolveActiveComment={() => {
                  const list = content.comments || [];
                  if (!list.length) return;
                  const idx = Math.min(activeCommentIndex, list.length - 1);
                  const targetId = list[idx].id;
                  onChange({
                    ...content,
                    comments: list.map((c) => (c.id === targetId ? { ...c, resolved: !c.resolved } : c)),
                  });
                }}
                onChangeMarkupDisplay={(mode) => {
                  setMarkupDisplay(mode);
                  setStatusNote(`Review display switched to ${mode.toUpperCase()} markup.`);
                }}
                onToggleShowMarkupFlag={(key) => {
                  setShowMarkup((prev) => {
                    const next = { ...prev, [key]: !prev[key] };
                    if (key === 'comments') setShowComments(next.comments);
                    if (key === 'ink') setHideInk(!next.ink);
                    return next;
                  });
                }}
                onChangeReviewingPane={setReviewingPane}
                onOpenTrackOptions={() => setShowTrackOptionsModal(true)}
                onWrapTracked={wrapSelectionAsTracked}
                onAcceptAll={acceptAllChanges}
                onRejectAll={rejectAllChanges}
                onSelectCompareDoc={setCompareDocId}
                onRunCompare={runCompareDocs}
                onToggleReadMode={() => setReadMode((v) => !v)}
                onToggleHideInk={() => setHideInk((v) => !v)}
                onDeleteAllInk={() => {
                  const nextHtml = content.html
                    .replace(/<svg[^>]*data-ink-stroke="true"[^>]*>[\s\S]*?<\/svg>/gi, '')
                    .replace(/<div[^>]*data-ink-annotation="true"[^>]*>[\s\S]*?<\/div>/gi, '');
                  onChange({ ...content, html: nextHtml });
                  setStatusNote('Cleared ink annotations from document.');
                }}
                onOpenInkModal={() => setShowInkModal(true)}
                onStatusNote={setStatusNote}
              />
            )}

            {ribbonTab === 'View' && (
              <WordViewRibbon
                content={content}
                viewMode={viewMode}
                readMode={readMode}
                focusMode={focusMode}
                pageMovement={pageMovement}
                showGridlines={showGridlines}
                showNavPane={showNavPane}
                zoom={zoom}
                isSplitView={isSplitView}
                sideBySideDocId={sideBySideDocId}
                syncScroll={syncScroll}
                isRecordingMacro={isRecordingMacro}
                otherDocs={otherDocs}
                onChange={(next) => {
                  setDirtySinceSave(true);
                  onChange(next);
                }}
                onSetViewMode={(mode) => {
                  setReadMode(false);
                  setViewMode(mode);
                  setStatusNote(`Switched view to ${mode.toUpperCase()} layout.`);
                }}
                onToggleReadMode={() => setReadMode((v) => !v)}
                onToggleFocusMode={() => setFocusMode((v) => !v)}
                onOpenImmersiveReader={() => setShowImmersiveReader(true)}
                onSetPageMovement={(m) => {
                  setPageMovement(m);
                  if (m === 'side-to-side' && zoom === 100) setZoom(85);
                  if (m === 'vertical' && zoom === 85) setZoom(100);
                }}
                onToggleGridlines={() => setShowGridlines((v) => !v)}
                onToggleNavPane={() => setShowNavPane((v) => !v)}
                onSetZoom={setZoom}
                onOpenZoomDialog={() => setShowZoomDialog(true)}
                onOpenNewWindow={async () => {
                  setSideBySideDocId(docId);
                  setSideBySideDocInfo({ title: `${title} (Window 2)`, html: content.html });
                  setStatusNote('Opened secondary reference window side by side.');
                }}
                onArrangeAll={() => {
                  setIsSplitView(true);
                  setShowNavPane(true);
                  setStatusNote('Arranged active document windows cleanly.');
                }}
                onToggleSplit={() => setIsSplitView((v) => !v)}
                onToggleSideBySide={async (targetId) => {
                  const chosenId = targetId === undefined && sideBySideDocId ? null : targetId || otherDocs[0]?.id || docId;
                  if (!chosenId) {
                    setSideBySideDocId(null);
                    setSideBySideDocInfo(null);
                    return;
                  }
                  if (chosenId === docId) {
                    setSideBySideDocId(docId);
                    setSideBySideDocInfo({ title: `${title} (Reference)`, html: content.html });
                    return;
                  }
                  setSideBySideDocId(chosenId);
                  try {
                    const res = await fetch(`/api/documents/${encodeURIComponent(chosenId)}`);
                    if (res.ok) {
                      const data = await res.json();
                      const d = data.document;
                      const rawHtml =
                        d?.type === 'docx'
                          ? (d.content as DocxContent).html
                          : `<pre style="white-space:pre-wrap;font-size:12px;">${JSON.stringify(d?.content || {}, null, 2).slice(0, 4000)}</pre>`;
                      setSideBySideDocInfo({ title: d?.title || 'Reference Document', html: rawHtml });
                    }
                  } catch {
                    setStatusNote('Unable to load reference document for side-by-side view.');
                  }
                }}
                onToggleSyncScroll={() => setSyncScroll((v) => !v)}
                onResetWindowPosition={() => {
                  setIsSplitView(false);
                  setSideBySideDocId(null);
                  setSideBySideDocInfo(null);
                  setZoom(100);
                  setPageMovement('vertical');
                  setStatusNote('Reset window split, zoom, and layout positions.');
                }}
                onOpenMacrosDialog={() => setShowMacrosModal(true)}
                onToggleRecordMacro={() => {
                  const next = !isRecordingMacro;
                  setIsRecordingMacro(next);
                  if (!next) {
                    setShowMacrosModal(true);
                  } else {
                    setStatusNote('Recording macro... Perform edits or open Macros when done.');
                  }
                }}
                onOpenPropertiesDialog={() => setShowPropertiesModal(true)}
                onStatusNote={setStatusNote}
              />
            )}

            {ribbonTab === 'Academic AI' && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    setAcademicMode('agents');
                    setShowAcademicDrawer(true);
                  }}
                  className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-blue-600 text-white font-medium whitespace-nowrap"
                >
                  <GraduationCap className="w-3.5 h-3.5" />
                  {showAcademicDrawer ? 'Academic Agents Studio (Open)' : 'Open 12 Academic Agents'}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setAcademicMode('audit');
                    setShowAcademicDrawer(true);
                  }}
                  className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-emerald-600 text-white font-medium whitespace-nowrap"
                >
                  <ShieldCheck className="w-3.5 h-3.5" />
                  Reviewer #2 Indexed Audit (Scopus / WoS / PubMed / IEEE)
                </button>
                <button
                  type="button"
                  onClick={() => setShowCitationModal(true)}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <BookMarked className="w-3.5 h-3.5" />
                  Citations &amp; BibTeX/RIS
                </button>
                <span className="text-[11px] text-slate-500">
                  Target DB: <strong>{(content.targetDatabase || 'scopus').toUpperCase()}</strong>
                </span>
              </>
            )}

            {ribbonTab === 'Help' && (
              <div className="flex items-center gap-4 text-xs text-slate-600 dark:text-slate-300">
                <button type="button" onClick={() => setShowHelp((v) => !v)} className="underline">
                  Shortcuts, OOXML &amp; Indexing Notes
                </button>
                <span>Ctrl+B Bold · Ctrl+I Italic · Ctrl+U Underline · Ctrl+Z Undo · Ctrl+F1 Collapse Ribbon</span>
              </div>
            )}
          </div>
          )}
        </div>
      )}

      {readMode && (
        <div className="px-4 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between text-xs">
          <span className="font-medium">Read Mode — {title}</span>
          <button type="button" onClick={() => setReadMode(false)} className="px-3 py-1 rounded bg-slate-900 text-white">
            Exit Read Mode
          </button>
        </div>
      )}

      {/* Academic & Indexed-Database AI Agents Drawer (Docked when pinned) */}
      {academicDrawerPinned && (
        <AcademicAgentsDrawer
          open={showAcademicDrawer}
          initialMode={academicMode}
          onClose={() => setShowAcademicDrawer(false)}
          pinned={academicDrawerPinned}
          onTogglePin={() => setAcademicDrawerPinned((p) => !p)}
          docId={docId}
          title={title}
          content={content}
          aiModel={aiModel}
          onReplaceDocument={(html, direction, targetDatabase, extraCitations) => {
            const existing = content.citations || [];
            const merged = extraCitations?.length
              ? [
                  ...existing,
                  ...extraCitations.filter((nc) => !existing.some((ec) => ec.title.toLowerCase() === nc.title.toLowerCase())),
                ]
              : existing;
            onChange({
              ...content,
              html,
              direction,
              targetDatabase: targetDatabase || content.targetDatabase,
              citations: merged,
            });
            setStatusNote('Replaced active manuscript with Academic AI Agent output.');
          }}
          onInsertAtCursor={(html) => {
            insertHtmlAtCursor(html);
            setStatusNote('Inserted generated academic content at cursor.');
          }}
          onAppendHtml={(html, direction) => {
            onChange({
              ...content,
              html: `${content.html}<hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" />${html}`,
              direction: direction || content.direction,
            });
            setStatusNote('Appended academic section to document.');
          }}
          onMergeCitations={(newCits) => {
            const existing = content.citations || [];
            const merged = [
              ...existing,
              ...newCits.filter((nc) => !existing.some((ec) => ec.title.toLowerCase() === nc.title.toLowerCase())),
            ];
            onChange({ ...content, citations: merged });
            setStatusNote(`Attached ${merged.length - existing.length} new reference template(s) to Citations.`);
          }}
          onApplyAiFix={handleApplyAcademicFix}
        />
      )}

      {/* Contextual Sub-Drawers */}
      {showAiDraft && (
        <form onSubmit={handleAiGenerate} className="flex items-center gap-2 px-4 py-2 bg-blue-50/70 dark:bg-blue-950/30 border-b border-blue-200 dark:border-blue-900 text-xs">
          <input
            type="text"
            value={aiPrompt}
            onChange={(e) => setAiPrompt(e.target.value)}
            placeholder="Describe the report, thesis chapter, or contract to generate..."
            className="flex-1 h-8 px-3 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
          />
          <button type="submit" disabled={aiBusy === 'generate'} className="h-8 px-4 rounded bg-blue-600 text-white font-medium whitespace-nowrap">
            {aiBusy === 'generate' ? 'Generating...' : 'Generate Draft'}
          </button>
          <button type="button" onClick={() => setShowAiDraft(false)}><X className="w-4 h-4 text-slate-400" /></button>
        </form>
      )}

      {showFind && (
        <div className="flex flex-wrap items-center gap-2 px-4 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs">
          <input type="text" value={findQuery} onChange={(e) => setFindQuery(e.target.value)} placeholder={useRegex ? 'Regex pattern (e.g. \\d{4})' : 'Find...'} className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
          <input type="text" value={replaceText} onChange={(e) => setReplaceText(e.target.value)} placeholder="Replace with..." className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
          <label className="flex items-center gap-1 cursor-pointer">
            <input type="checkbox" checked={useRegex} onChange={(e) => setUseRegex(e.target.checked)} />
            <span>Regex</span>
          </label>
          <button type="button" onClick={handleFindReplaceAll} className="h-7 px-3 rounded bg-slate-900 dark:bg-blue-600 text-white">Replace All</button>
          <button type="button" onClick={() => setShowFind(false)}><X className="w-4 h-4 text-slate-400" /></button>
        </div>
      )}

      {showEquationBar && (
        <div className="px-4 py-2 bg-white dark:bg-slate-900 border-b border-blue-200 dark:border-slate-800 shadow-xs">
          <WordEquationRibbon
            onInsertHtml={insertHtmlAtCursor}
            onExec={exec}
            onOpenInkModal={() => setShowInkModal(true)}
            onClose={() => setShowEquationBar(false)}
          />
        </div>
      )}

      {showMathMenu && (
        <div className="px-4 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-1.5 text-sm">
          <span className="text-xs text-slate-500 mr-2">Insert Math / Statistical Symbol:</span>
          {MATH_SYMBOLS.map((sym) => (
            <button
              key={sym}
              type="button"
              onClick={() => exec('insertText', sym)}
              className="min-w-7 h-7 px-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
            >
              {sym}
            </button>
          ))}
          <button
            type="button"
            onClick={() => {
              setShowMathMenu(false);
              setShowEquationBar(true);
            }}
            className="px-2.5 h-7 rounded bg-blue-600 text-white text-xs font-medium"
          >
            Open Full Equation Ribbon
          </button>
          <button type="button" onClick={() => setShowMathMenu(false)} className="ml-auto"><X className="w-4 h-4 text-slate-400" /></button>
        </div>
      )}

      {showFootnoteInput && (
        <div className="px-4 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2 text-xs">
          <input type="text" value={footnoteText} onChange={(e) => setFootnoteText(e.target.value)} placeholder="Footnote citation or explanation..." className="flex-1 h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
          <button type="button" onClick={addFootnote} className="h-7 px-3 rounded bg-blue-600 text-white">Insert Footnote</button>
          <button type="button" onClick={() => setShowFootnoteInput(false)}><X className="w-4 h-4 text-slate-400" /></button>
        </div>
      )}

      {mergePreview && (
        <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs space-y-1">
          <div className="flex justify-between font-semibold">
            <span>Mail Merge Preview</span>
            <button type="button" onClick={() => setMergePreview(null)}><X className="w-3.5 h-3.5" /></button>
          </div>
          <pre className="whitespace-pre-wrap font-mono-tabular text-[11px] text-slate-600 dark:text-slate-300">{mergePreview}</pre>
        </div>
      )}

      {compareResult && (
        <div className="px-4 py-2.5 bg-blue-50/70 dark:bg-blue-950/30 border-b border-blue-200 dark:border-blue-900 text-xs space-y-1">
          <div className="flex justify-between font-semibold">
            <span>Document Comparison Summary</span>
            <button type="button" onClick={() => setCompareResult(null)}><X className="w-3.5 h-3.5" /></button>
          </div>
          <p>{compareResult.summary}</p>
          <ul className="list-disc ps-5 space-y-0.5 text-[11px]">
            {compareResult.keyDifferences.map((d, i) => <li key={i}>{d}</li>)}
          </ul>
        </div>
      )}

      {showHelp && (
        <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs flex justify-between">
          <span>Exported DOCX files preserve headings, bold/italic/underline runs, page breaks, callout boxes, tables, headers, footers, page sizes (A4/A3/Letter/Legal), RTL Arabic direction, and footnotes. Use Citation Manager to export BibTeX (.bib) and RIS (.ris).</span>
          <button type="button" onClick={() => setShowHelp(false)}><X className="w-3.5 h-3.5" /></button>
        </div>
      )}

      {(aiError || statusNote) && (
        <div className={`px-4 py-1.5 text-xs border-b flex items-center justify-between ${aiError ? 'bg-red-50 text-red-700 border-red-200' : 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/40 dark:text-emerald-300 dark:border-emerald-900'}`}>
          <span>{aiError || statusNote}</span>
          <button type="button" onClick={() => { setAiError(null); setStatusNote(null); }}><X className="w-3.5 h-3.5" /></button>
        </div>
      )}

      {/* Main Editor Body + Optional Navigation Pane + Optional Comments Pane */}
      <div className="flex-1 flex min-h-0 overflow-hidden relative">
        {showAcademicDrawer && !academicDrawerPinned && (
          <div className="absolute top-0 inset-x-0 z-35 shadow-2xl max-h-[75vh] overflow-y-auto">
            <AcademicAgentsDrawer
              open={showAcademicDrawer}
              initialMode={academicMode}
              onClose={() => setShowAcademicDrawer(false)}
              pinned={academicDrawerPinned}
              onTogglePin={() => setAcademicDrawerPinned((p) => !p)}
              docId={docId}
              title={title}
              content={content}
              aiModel={aiModel}
              onReplaceDocument={(html, direction, targetDatabase, extraCitations) => {
                const existing = content.citations || [];
                const merged = extraCitations?.length
                  ? [
                      ...existing,
                      ...extraCitations.filter((nc) => !existing.some((ec) => ec.title.toLowerCase() === nc.title.toLowerCase())),
                    ]
                  : existing;
                onChange({
                  ...content,
                  html,
                  direction,
                  targetDatabase: targetDatabase || content.targetDatabase,
                  citations: merged,
                });
                setStatusNote('Replaced active manuscript with Academic AI Agent output.');
              }}
              onInsertAtCursor={(html) => {
                insertHtmlAtCursor(html);
                setStatusNote('Inserted generated academic content at cursor.');
              }}
              onAppendHtml={(html, direction) => {
                onChange({
                  ...content,
                  html: `${content.html}<hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" />${html}`,
                  direction: direction || content.direction,
                });
                setStatusNote('Appended academic section to document.');
              }}
              onMergeCitations={(newCits) => {
                const existing = content.citations || [];
                const merged = [
                  ...existing,
                  ...newCits.filter((nc) => !existing.some((ec) => ec.title.toLowerCase() === nc.title.toLowerCase())),
                ];
                onChange({ ...content, citations: merged });
                setStatusNote(`Attached ${merged.length - existing.length} new reference template(s) to Citations.`);
              }}
              onApplyAiFix={handleApplyAcademicFix}
            />
          </div>
        )}

        {showNavPane && (
          <div
            className={`w-52 border-e border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 overflow-y-auto shrink-0 ${
              navPanePinned ? '' : 'absolute inset-y-0 start-0 z-30 shadow-2xl'
            }`}
          >
            <div className="flex items-center justify-between gap-1 mb-2.5 pb-1.5 border-b border-slate-100 dark:border-slate-800">
              <span className="text-xs font-semibold text-slate-700 dark:text-slate-200 truncate">
                Outline ({headings.length})
              </span>
              <div className="flex items-center gap-0.5 shrink-0">
                <button
                  type="button"
                  onClick={() => setNavPanePinned((p) => !p)}
                  className={`p-1 rounded ${
                    navPanePinned
                      ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-600 dark:text-blue-400'
                      : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                  title={navPanePinned ? 'Unpin Outline (float over paper)' : 'Pin Outline docked'}
                >
                  {navPanePinned ? <Pin className="w-3 h-3" /> : <PinOff className="w-3 h-3" />}
                </button>
                <button
                  type="button"
                  onClick={() => setShowNavPane(false)}
                  className="p-1 rounded text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
                  title="Hide Navigation Pane"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
            {headings.length === 0 ? (
              <p className="text-xs text-slate-400">No headings yet.</p>
            ) : (
              <div className="space-y-1">
                {headings.map((h, idx) => (
                  <button
                    key={h.id}
                    type="button"
                    onClick={() => scrollToHeading(idx)}
                    className={`w-full text-start py-1 px-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-xs truncate text-slate-600 dark:text-slate-300 ${
                      h.level === 'h2' ? 'ps-3' : h.level === 'h3' ? 'ps-5 text-slate-500' : h.level === 'h4' ? 'ps-7 text-slate-400' : 'font-semibold'
                    }`}
                  >
                    {h.text}
                  </button>
                ))}
              </div>
            )}
          </div>
        )}

        {reviewingPane === 'vertical' && (
          <div className={reviewingPanePinned ? 'flex shrink-0' : 'absolute inset-y-0 start-0 z-30 flex shadow-2xl'}>
            <ReviewingPane
              orientation="vertical"
              content={content}
              pinned={reviewingPanePinned}
              onTogglePin={() => setReviewingPanePinned((p) => !p)}
              onAcceptAll={acceptAllChanges}
              onRejectAll={rejectAllChanges}
              onDeleteComment={(id) =>
                onChange({ ...content, comments: (content.comments || []).filter((c) => c.id !== id) })
              }
              onClose={() => setReviewingPane('off')}
            />
          </div>
        )}

        {/* Page Viewport (+ Optional Split Pane & Side-by-Side Reference Pane) */}
        <div className="flex-1 flex flex-col min-w-0 overflow-hidden relative">
          {reviewingPane === 'horizontal' && (
            <div className={reviewingPanePinned ? 'shrink-0' : 'absolute top-0 inset-x-0 z-30 shadow-2xl'}>
              <ReviewingPane
                orientation="horizontal"
                content={content}
                pinned={reviewingPanePinned}
                onTogglePin={() => setReviewingPanePinned((p) => !p)}
                onAcceptAll={acceptAllChanges}
                onRejectAll={rejectAllChanges}
                onDeleteComment={(id) =>
                  onChange({ ...content, comments: (content.comments || []).filter((c) => c.id !== id) })
                }
                onClose={() => setReviewingPane('off')}
              />
            </div>
          )}
          {isSplitView && (
            <div className="h-52 border-b-4 border-slate-300 dark:border-slate-700 bg-slate-50/90 dark:bg-slate-900 overflow-y-auto px-8 py-4 shrink-0">
              <div className="flex items-center justify-between text-[11px] font-semibold text-slate-500 mb-2">
                <span>Split Reference Pane — {title}</span>
                <button type="button" onClick={() => setIsSplitView(false)} className="text-blue-600 hover:underline">
                  Remove Split
                </button>
              </div>
              <div
                dir={content.direction}
                className="doc-editor-prose text-sm max-w-[820px] mx-auto bg-white text-slate-950 p-5 rounded border border-slate-200 dark:border-slate-700"
                dangerouslySetInnerHTML={{
                  __html: DOMPurify.sanitize(content.html, {
                    ADD_TAGS: ['svg', 'g', 'path', 'polygon', 'polyline', 'circle', 'rect', 'line', 'ellipse', 'text'],
                  }),
                }}
              />
            </div>
          )}

          <div className="flex-1 flex min-h-0 overflow-hidden">
            <div
              ref={pageViewportRef}
              onMouseDown={() => {
                if (!ribbonPinned && !ribbonCollapsed) setRibbonCollapsed(true);
              }}
              onScroll={(e) => {
                if (syncScroll && sideViewportRef.current) {
                  sideViewportRef.current.scrollTop = e.currentTarget.scrollTop;
                }
              }}
              className={`flex-1 overflow-auto ${viewMode === 'web' || viewMode === 'draft' ? 'pt-0 pb-3 px-2 md:px-4' : 'pt-0 pb-6 px-2 md:px-5'}`}
            >
              {content.showRuler !== false && (
                <WordRuler
                  maxPageWidthClass={maxPageWidth}
                  leftMarginCm={effectiveMarginsCm.left}
                  rightMarginCm={effectiveMarginsCm.right}
                  printableWidthCm={content.orientation === 'landscape' ? 21.5 : 14.5}
                  indentLeftCm={indentLeftCm}
                  indentRightCm={indentRightCm}
                  firstLineCm={firstLineIndentCm}
                  hangingCm={hangingIndentCm}
                  tabStops={tabStops}
                  activeTabAlign={activeTabAlign}
                  onChangeActiveTabAlign={setActiveTabAlign}
                  onChangeIndents={handleRulerIndentsChange}
                  onChangeTabStops={setTabStops}
                  onOpenParagraphDialog={openParagraphDialog}
                  zoom={zoom}
                />
              )}

              <div
                style={zoom !== 100 ? { zoom: zoom / 100 } : undefined}
                className={`mx-auto ${maxPageWidth} flex items-start ${content.showRuler !== false ? 'mt-1.5' : 'mt-2'}`}
              >
                {content.showRuler !== false && viewMode === 'print' && (
                  <WordVerticalRuler
                    topMarginCm={effectiveMarginsCm.top}
                    bottomMarginCm={effectiveMarginsCm.bottom}
                    pageHeightPx={pageLayoutDims.h}
                    onOpenParagraphDialog={openParagraphDialog}
                  />
                )}

                {previewMergeMode && mergedPreviewHtml !== null ? (
                  <div className="flex-1 flex flex-col gap-5">
                    <div className="px-3 py-1.5 rounded bg-blue-50 border border-blue-200 text-blue-800 text-xs flex items-center justify-between">
                      <span>
                        <strong>Live Mail Merge Preview</strong> — Record{' '}
                        {Math.min(activeRecordIdx + 1, includedRecipients.length)} of {includedRecipients.length}
                      </span>
                      <button
                        type="button"
                        onClick={() => setPreviewMergeMode(false)}
                        className="px-2 py-0.5 rounded bg-blue-600 text-white text-[11px] font-medium"
                      >
                        Exit Preview
                      </button>
                    </div>
                    {mergedPreviewHtml.split(PAGE_BREAK_SPLIT_RE).map((chunk, pIdx, arr) => (
                      <div
                        key={`preview-page-${pIdx}`}
                        dir={content.direction}
                        style={pageContainerStyle}
                        className={`relative w-full bg-white text-slate-950 ${
                          viewMode === 'web' || viewMode === 'draft'
                            ? 'border-0 shadow-none px-6 py-4'
                            : `${effectiveBorderStyle === 'none' ? 'border border-slate-300/90 dark:border-slate-700 shadow-sm' : ''} ${marginPaddingClass}`
                        } rounded-sm flex flex-col justify-between ${themeClass} ${styleSetClass} ${effectsClass} ${
                          activePalette ? 'doc-palette-applied' : ''
                        } ${showGridlines ? 'doc-gridlines-overlay' : ''}`}
                      >
                        <div>
                          {content.headerText && viewMode === 'print' && (
                            <div className={`pb-4 mb-6 border-b ${content.pageColor === '#1e293b' ? 'border-slate-700 text-slate-400' : 'border-slate-200 text-slate-500'} text-xs flex justify-between`}>
                              <span>{content.headerText}</span>
                              <span>{title}</span>
                            </div>
                          )}
                          <div
                            style={{
                              lineHeight: content.lineSpacing || '1.5',
                              columnCount: pageMovement === 'side-to-side' ? 2 : content.columns || 1,
                              columnGap: '2rem',
                              fontFamily: content.fontVariant || undefined,
                              ['--doc-para-mb' as string]: paraMbRem,
                            }}
                            className={`doc-editor-prose ${fontClass} text-[15.5px] ${
                              content.pageColor === '#1e293b' ? 'text-slate-100' : 'text-slate-950'
                            } min-h-[780px]`}
                            dangerouslySetInnerHTML={{
                              __html: DOMPurify.sanitize(chunk, {
                                ADD_TAGS: ['svg', 'g', 'path', 'polygon', 'polyline', 'circle', 'rect', 'line', 'ellipse', 'text'],
                              }),
                            }}
                          />
                        </div>
                        {(content.footerText || content.showPageNumbers) && viewMode === 'print' && (
                          <div className={`pt-4 mt-10 border-t ${content.pageColor === '#1e293b' ? 'border-slate-700 text-slate-400' : 'border-slate-200 text-slate-500'} text-xs flex items-center justify-between tabular-nums`}>
                            <span>{content.footerText}</span>
                            {content.showPageNumbers && (
                              <span>
                                Page {pIdx + 1} of {arr.length}
                              </span>
                            )}
                          </div>
                        )}
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="flex-1 flex flex-col gap-5">
                    {pagesHtml.map((_, pageIdx) => {
                      const isLastPage = pageIdx === pagesHtml.length - 1;
                      return (
                        <div
                          key={`doc-page-${pageIdx}`}
                          ref={(el) => {
                            sheetRefs.current[pageIdx] = el;
                          }}
                          dir={content.direction}
                          style={pageContainerStyle}
                          onMouseDown={(e) => {
                            setActivePageIdx(pageIdx);
                            const bodyEl = pageRefs.current[pageIdx];
                            if (bodyEl && e.target !== bodyEl && !bodyEl.contains(e.target as Node)) {
                              editorRef.current = bodyEl;
                              requestAnimationFrame(() => {
                                bodyEl.focus();
                                setCaretAtCharOffset(bodyEl, 0, true);
                              });
                            }
                          }}
                          className={`relative w-full bg-white text-slate-950 ${
                            viewMode === 'web' || viewMode === 'draft'
                              ? 'border-0 shadow-none px-6 py-4'
                              : `${effectiveBorderStyle === 'none' ? 'border border-slate-300/90 dark:border-slate-700 shadow-sm' : ''} ${marginPaddingClass}`
                          } rounded-sm flex flex-col justify-between ${themeClass} ${styleSetClass} ${effectsClass} ${
                            activePalette ? 'doc-palette-applied' : ''
                          } ${showGridlines ? 'doc-gridlines-overlay' : ''}`}
                        >
                          {content.watermark && viewMode === 'print' && (
                            <div className="pointer-events-none absolute inset-0 flex items-center justify-center overflow-hidden">
                              <span
                                style={{ opacity: content.watermarkOpacity ?? 0.14 }}
                                className="text-5xl font-bold uppercase tracking-widest text-slate-500 -rotate-30 select-none"
                              >
                                {content.watermark}
                              </span>
                            </div>
                          )}

                          <div>
                            {content.headerText && viewMode === 'print' && (
                              <div className={`pb-4 mb-6 border-b ${content.pageColor === '#1e293b' ? 'border-slate-700 text-slate-400' : 'border-slate-200 text-slate-500'} text-xs flex justify-between`}>
                                <span>{content.headerText}</span>
                                <span>{title}</span>
                              </div>
                            )}

                            <div
                              ref={(el) => {
                                pageRefs.current[pageIdx] = el;
                                if (pageIdx === safeActivePageIdx) {
                                  editorRef.current = el;
                                }
                              }}
                              contentEditable={!content.isProtected && !readMode}
                              suppressContentEditableWarning
                              onFocus={() => {
                                setActivePageIdx(pageIdx);
                                editorRef.current = pageRefs.current[pageIdx];
                              }}
                              onInput={emitHtml}
                              onClick={(e) => {
                                setActivePageIdx(pageIdx);
                                editorRef.current = pageRefs.current[pageIdx];
                                handleEditorClick(e);
                              }}
                              onKeyDown={(e) => handleEditorKeyDown(e, pageIdx)}
                              style={{
                                lineHeight: content.lineSpacing || '1.5',
                                columnCount: pageMovement === 'side-to-side' ? 2 : content.columns || 1,
                                columnGap: '2rem',
                                fontFamily: content.fontVariant || undefined,
                                ['--doc-para-mb' as string]: paraMbRem,
                                ...(activePalette
                                  ? {
                                      ['--doc-accent' as string]: activePalette.accent,
                                      ['--doc-accent-soft' as string]: activePalette.soft,
                                    }
                                  : {}),
                              }}
                              className={`doc-editor-prose ${fontClass} ${
                                content.showFormattingMarks ? 'show-formatting-marks' : ''
                              } ${highlightMergeFields ? 'doc-highlight-merge-fields' : ''} ${
                                content.lineNumbers && content.lineNumbers !== 'none' ? 'doc-line-numbers' : ''
                              } ${
                                content.hyphenation === 'auto' ? 'doc-hyphenate-auto' : ''
                              } ${viewMode === 'outline' ? 'doc-outline-view' : ''} ${
                                pageMovement === 'side-to-side' ? 'doc-side-by-side-pages' : ''
                              } doc-markup-${markupDisplay} ${
                                !showMarkup.insertionsDeletions ? 'doc-hide-markup-insdel' : ''
                              } ${hideInk || !showMarkup.ink ? 'doc-hide-ink' : ''} text-[15.5px] ${
                                content.pageColor === '#1e293b' ? 'text-slate-100' : 'text-slate-950'
                              } outline-none ${viewMode === 'print' ? 'min-h-[160px]' : 'min-h-[780px]'}`}
                            />

                            {isLastPage && (content.footnotes?.length || 0) > 0 && (
                              <div data-page-footnotes="true" ref={footnotesSectionRef} className={`mt-8 pt-4 border-t ${content.pageColor === '#1e293b' ? 'border-slate-700 text-slate-400' : 'border-slate-200 text-slate-600'} space-y-1 text-xs`}>
                                {content.footnotes!.map((fn) => (
                                  <div key={fn.id}>
                                    <sup>[{fn.number}]</sup> {fn.text}
                                  </div>
                                ))}
                              </div>
                            )}
                          </div>

                          {(content.footerText || content.showPageNumbers) && viewMode === 'print' && (
                            <div data-page-footer="true" className={`pt-4 mt-6 border-t ${content.pageColor === '#1e293b' ? 'border-slate-700 text-slate-400' : 'border-slate-200 text-slate-500'} text-xs flex items-center justify-between tabular-nums`}>
                              <span>{content.footerText}</span>
                              {content.showPageNumbers && (
                                <span>
                                  Page {pageIdx + 1} of {pagesHtml.length}
                                </span>
                              )}
                            </div>
                          )}
                        </div>
                      );
                    })}

                    {viewMode === 'print' && !content.isProtected && !readMode && (
                      <div className="flex justify-center pt-1 pb-2">
                        <button
                          type="button"
                          onClick={() => addBlankPageAfter(pagesHtml.length - 1)}
                          className="px-3 py-1 rounded-md border border-slate-300 dark:border-slate-700 bg-white/80 dark:bg-slate-900/80 hover:border-blue-500 text-[11px] font-medium text-slate-600 dark:text-slate-300 shadow-xs transition-colors"
                        >
                          + Add Page ({content.pageSize || 'A4'} · {content.orientation === 'landscape' ? 'Landscape' : 'Portrait'})
                        </button>
                      </div>
                    )}
                  </div>
                )}
              </div>
            </div>

            {/* Optional Side-by-Side Comparison Window */}
            {sideBySideDocId && sideBySideDocInfo && (
              <div
                ref={sideViewportRef}
                className="w-1/2 border-s border-slate-300 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-950 overflow-y-auto p-6"
              >
                <div className="flex items-center justify-between text-xs font-semibold text-slate-600 dark:text-slate-300 mb-3 pb-2 border-b border-slate-200 dark:border-slate-800">
                  <span className="truncate">Side-by-Side: {sideBySideDocInfo.title}</span>
                  <button
                    type="button"
                    onClick={() => {
                      setSideBySideDocId(null);
                      setSideBySideDocInfo(null);
                    }}
                    className="text-slate-400 hover:text-red-600"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
                <div
                  className="doc-editor-prose bg-white text-slate-950 p-6 rounded border border-slate-200 dark:border-slate-700 text-sm"
                  dangerouslySetInnerHTML={{
                    __html: DOMPurify.sanitize(sideBySideDocInfo.html, {
                      ADD_TAGS: ['svg', 'g', 'path', 'polygon', 'polyline', 'circle', 'rect', 'line', 'ellipse', 'text'],
                    }),
                  }}
                />
              </div>
            )}
          </div>
        </div>

        {/* Comments Sidebar */}
        {showComments && (
          <div
            className={`w-60 border-s border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 flex flex-col gap-2.5 overflow-y-auto shrink-0 ${
              commentsPinned ? '' : 'absolute inset-y-0 end-0 z-30 shadow-2xl'
            }`}
          >
            <div className="flex items-center justify-between gap-1 pb-1.5 border-b border-slate-100 dark:border-slate-800">
              <span className="text-xs font-semibold truncate">
                Review Comments ({content.comments?.length || 0})
              </span>
              <div className="flex items-center gap-0.5 shrink-0">
                <button
                  type="button"
                  onClick={() => setCommentsPinned((p) => !p)}
                  className={`p-1 rounded ${
                    commentsPinned
                      ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-600 dark:text-blue-400'
                      : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                  title={commentsPinned ? 'Unpin Comments (float over paper)' : 'Pin Comments docked'}
                >
                  {commentsPinned ? <Pin className="w-3 h-3" /> : <PinOff className="w-3 h-3" />}
                </button>
                <button
                  type="button"
                  onClick={() => setShowComments(false)}
                  className="p-1 rounded text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
                  title="Hide Comments"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
            <div className="flex gap-1.5">
              <input
                type="text"
                value={commentInput}
                onChange={(e) => setCommentInput(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && addComment()}
                placeholder="Add comment..."
                className="flex-1 h-7 px-2 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              />
              <button type="button" onClick={addComment} className="h-7 px-2.5 text-xs rounded bg-blue-600 text-white">
                <Plus className="w-3.5 h-3.5" />
              </button>
            </div>
            <div className="space-y-2">
              {(content.comments || []).map((c, idx) => (
                <div
                  key={c.id}
                  onClick={() => setActiveCommentIndex(idx)}
                  className={`p-2.5 rounded border text-xs space-y-1 cursor-pointer ${
                    idx === activeCommentIndex ? 'ring-2 ring-blue-500/70 ' : ''
                  }${c.resolved ? 'opacity-55 border-slate-200 dark:border-slate-800' : 'border-amber-200 bg-amber-50/50 dark:bg-amber-950/20 dark:border-amber-900'}`}
                >
                  <div className="flex items-center justify-between font-medium">
                    <span>{c.author}</span>
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() =>
                          onChange({
                            ...content,
                            comments: (content.comments || []).map((x) =>
                              x.id === c.id ? { ...x, resolved: !x.resolved } : x
                            ),
                          })
                        }
                        title="Resolve"
                      >
                        <Check className="w-3.5 h-3.5 text-emerald-600" />
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          onChange({
                            ...content,
                            comments: (content.comments || []).filter((x) => x.id !== c.id),
                          })
                        }
                        title="Delete"
                      >
                        <Trash2 className="w-3.5 h-3.5 text-slate-400 hover:text-red-600" />
                      </button>
                    </div>
                  </div>
                  <div className="text-[11px] italic text-slate-500 truncate">&ldquo;{c.quote}&rdquo;</div>
                  <p>{c.text}</p>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Selection & Arrange Objects Pane */}
        {showSelectionPane && (
          <div
            className={`w-56 border-s border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 flex flex-col gap-2.5 overflow-y-auto shrink-0 ${
              selectionPanePinned ? '' : 'absolute inset-y-0 end-0 z-30 shadow-2xl'
            }`}
          >
            <div className="flex items-center justify-between gap-1 text-xs font-semibold pb-1.5 border-b border-slate-100 dark:border-slate-800">
              <span className="truncate">Selection Pane ({documentObjects.length})</span>
              <div className="flex items-center gap-0.5 shrink-0">
                <button
                  type="button"
                  onClick={() => setSelectionPanePinned((p) => !p)}
                  className={`p-1 rounded ${
                    selectionPanePinned
                      ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-600 dark:text-blue-400'
                      : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                  title={selectionPanePinned ? 'Unpin Selection Pane (float over paper)' : 'Pin Selection Pane docked'}
                >
                  {selectionPanePinned ? <Pin className="w-3 h-3" /> : <PinOff className="w-3 h-3" />}
                </button>
                <button
                  type="button"
                  onClick={() => setShowSelectionPane(false)}
                  className="p-1 rounded text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
                  title="Hide Selection Pane"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
            {documentObjects.length === 0 ? (
              <p className="text-xs text-slate-400">Insert images, tables, shapes, or callout boxes to manage layer order and visibility here.</p>
            ) : (
              <div className="space-y-1.5">
                {documentObjects.map((obj) => (
                  <div
                    key={obj.index}
                    className={`p-2 rounded border text-xs flex items-center justify-between gap-2 ${
                      selectedObjIndex === obj.index
                        ? 'border-blue-500 bg-blue-50/50 dark:bg-blue-950/30'
                        : 'border-slate-200 dark:border-slate-800'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedObjIndex(obj.index);
                        const nodes = editorRef.current?.querySelectorAll('img, table, .callout-box, blockquote, figure, div[data-grouped="true"]');
                        const target = nodes?.[obj.index];
                        if (target instanceof HTMLElement) {
                          lastClickedObjectRef.current = target;
                          target.scrollIntoView({ behavior: 'smooth', block: 'center' });
                        }
                      }}
                      className="text-start truncate flex-1 font-medium"
                    >
                      {obj.label}
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        const nodes = editorRef.current?.querySelectorAll('img, table, .callout-box, blockquote, figure, div[data-grouped="true"]');
                        const target = nodes?.[obj.index];
                        if (target instanceof HTMLElement) {
                          target.style.display = target.style.display === 'none' ? '' : 'none';
                          emitHtml();
                        }
                      }}
                      title={obj.hidden ? 'Show Object' : 'Hide Object'}
                      className="text-slate-400 hover:text-blue-600"
                    >
                      {obj.hidden ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}
      </div>

      {/* Bottom Status & Zoom Bar */}
      <div className="h-7 px-3 border-t border-slate-200 dark:border-slate-800 bg-[#f3f4f6] dark:bg-slate-900 flex items-center justify-between gap-2 text-[11px] text-slate-600 dark:text-slate-300 shrink-0 select-none">
        <div className="flex items-center gap-3 truncate tabular-nums">
          <span>
            Page {safeActivePageIdx + 1} of {pagesHtml.length}
          </span>
          <span className="text-slate-300 dark:text-slate-700">|</span>
          <span>{wordCount} words</span>
          <span className="hidden sm:inline text-slate-300 dark:text-slate-700">|</span>
          <span className="hidden sm:inline">
            {content.pageSize || 'A4'} · {content.orientation === 'landscape' ? 'Landscape' : 'Portrait'}
          </span>
          <span className="hidden lg:inline text-slate-300 dark:text-slate-700">|</span>
          <span className="hidden lg:inline text-slate-500 dark:text-slate-400">Developed by Slimani Salim</span>
        </div>

        <div className="flex items-center gap-1.5 shrink-0">
          <button
            type="button"
            onClick={() => setWheelZoomMode((v) => !v)}
            title={
              wheelZoomMode
                ? 'Wheel Zoom active: Mouse wheel zooms directly (click to restore normal scroll; Ctrl+Wheel always zooms)'
                : 'Ctrl + Mouse Wheel zooms anytime · Click to zoom directly with mouse wheel'
            }
            className={`px-1.5 py-0.5 rounded flex items-center gap-1 transition-colors ${
              wheelZoomMode
                ? 'bg-blue-600 text-white'
                : 'hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300'
            }`}
          >
            <Mouse className="w-3 h-3" />
            <span className="hidden sm:inline">Wheel Zoom</span>
          </button>

          <button
            type="button"
            onClick={() => {
              const vp = pageViewportRef.current;
              if (!vp) {
                setZoom(100);
                return;
              }
              const fit = Math.round(((vp.clientWidth - 72) / pageLayoutDims.w) * 100);
              setZoom(Math.max(40, Math.min(200, fit)));
            }}
            title="Fit Page Width to Window"
            className="px-1.5 py-0.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800"
          >
            Fit
          </button>

          <button
            type="button"
            onClick={() => setZoom((z) => Math.max(40, z - 10))}
            title="Zoom Out (Ctrl + Wheel Down)"
            className="p-0.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800"
          >
            <Minus className="w-3.5 h-3.5" />
          </button>

          <input
            type="range"
            min={40}
            max={250}
            step={5}
            value={zoom}
            onChange={(e) => setZoom(Number(e.target.value))}
            aria-label="Document Zoom"
            className="w-20 sm:w-24 accent-blue-600 cursor-pointer"
          />

          <button
            type="button"
            onClick={() => setZoom((z) => Math.min(250, z + 10))}
            title="Zoom In (Ctrl + Wheel Up)"
            className="p-0.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>

          <button
            type="button"
            onClick={() => setShowZoomDialog(true)}
            onDoubleClick={() => setZoom(100)}
            title="Click to open Zoom dialog · Double-click to reset to 100%"
            className="min-w-[42px] text-end px-1 py-0.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 font-medium tabular-nums"
          >
            {zoom}%
          </button>
        </div>
      </div>

      {/* Pro Dialogs */}
      <WordStatsModal
        open={showStatsModal}
        onClose={() => setShowStatsModal(false)}
        title={title}
        content={content}
        fleschScore={fleschScore}
      />

      <CitationLibraryModal
        open={showCitationModal}
        onClose={() => setShowCitationModal(false)}
        title={title}
        citations={content.citations || []}
        citationStyle={citationStyle}
        onChangeCitations={(next) => onChange({ ...content, citations: next })}
        onInsertInline={(txt) => insertHtmlAtCursor(txt)}
        onInsertBibliography={insertBibliography}
      />

      <CoverAndBlocksModal
        open={showCoverBlocksModal}
        onClose={() => setShowCoverBlocksModal(false)}
        direction={content.direction}
        onInsertHtml={insertHtmlAtCursor}
      />

      <InsertChartModal
        open={showChartModal}
        onClose={() => setShowChartModal(false)}
        onInsertHtml={insertHtmlAtCursor}
      />

      <InsertSmartArtModal
        open={showSmartArtModal}
        onClose={() => setShowSmartArtModal(false)}
        onInsertHtml={insertHtmlAtCursor}
      />

      <InkEquationModal
        open={showInkModal}
        onClose={() => setShowInkModal(false)}
        onInsertEquation={(expr) =>
          insertHtmlAtCursor(
            `<div style="text-align:center;font-family:'Cambria Math',Georgia,serif;font-size:16px;font-style:italic;padding:8px 14px;margin:10px 0;background:#f8fafc;border:1px solid #e2e8f0;border-radius:4px;">${expr}</div><p></p>`
          )
        }
      />

      <ImmersiveReaderModal
        open={showImmersiveReader}
        title={title}
        plainText={plainText}
        direction={content.direction}
        onClose={() => setShowImmersiveReader(false)}
      />

      <ZoomDialogModal
        open={showZoomDialog}
        zoom={zoom}
        onApplyZoom={setZoom}
        onClose={() => setShowZoomDialog(false)}
      />

      <MacrosModal
        open={showMacrosModal}
        macros={macros}
        onRunMacro={(macro) => {
          if (macro.id === 'macro-clean') {
            onChange({
              ...content,
              html: content.html.replace(/(<p><br><\/p>){2,}/gi, '<p><br></p>').replace(/\s{2,}/g, ' '),
            });
            setStatusNote(`Executed macro: ${macro.name}`);
          } else if (macro.id === 'macro-apa') {
            onChange({ ...content, fontFamily: 'serif', lineSpacing: '2.0', styleSet: 'centered' });
            setStatusNote(`Executed macro: ${macro.name}`);
          } else if (macro.snippetHtml) {
            insertHtmlAtCursor(macro.snippetHtml);
            setStatusNote(`Executed macro: ${macro.name}`);
          }
        }}
        onAddCustomMacro={(name, snippetHtml) => {
          setMacros((prev) => [
            ...prev,
            { id: `macro-${Date.now()}`, name, description: 'Custom user insertion macro', kind: 'custom', snippetHtml },
          ]);
          setStatusNote(`Saved macro: ${name}`);
        }}
        onClose={() => setShowMacrosModal(false)}
      />

      <DocumentPropertiesModal
        open={showPropertiesModal}
        title={title}
        content={content}
        wordCount={wordCount}
        charCount={plainText.length}
        onChange={(next) => {
          setDirtySinceSave(true);
          onChange(next);
          setStatusNote('Updated document & SharePoint properties.');
        }}
        onClose={() => setShowPropertiesModal(false)}
      />

      <WordParagraphDialog
        open={showParagraphModal}
        initialSettings={paragraphSettings}
        tabStops={tabStops}
        previewSampleText={activeParaSnippet}
        onSaveSettings={handleApplyParagraphSettings}
        onSetDefault={handleSetDefaultParagraphSettings}
        onClose={() => setShowParagraphModal(false)}
      />

      <SpellingGrammarModal
        open={showSpellingModal}
        html={content.html}
        aiBusy={Boolean(aiBusy)}
        onFixHtml={(nextHtml) => {
          onChange({ ...content, html: nextHtml });
          setStatusNote('Applied spelling & spacing fix.');
        }}
        onRunAiProofread={() => handleAiTransform('proofread')}
        onClose={() => setShowSpellingModal(false)}
      />

      <ThesaurusModal
        open={showThesaurusModal}
        initialWord={thesaurusWord}
        onReplaceWord={(replacement) => {
          exec('insertText', replacement);
          setStatusNote(`Inserted synonym "${replacement}".`);
        }}
        onClose={() => setShowThesaurusModal(false)}
      />

      <AccessibilityCheckerModal
        open={showAccessibilityModal}
        html={content.html}
        onApplyAutoFix={(nextHtml) => {
          onChange({ ...content, html: nextHtml });
          setStatusNote('Added descriptive alt text to document images.');
        }}
        onClose={() => setShowAccessibilityModal(false)}
      />

      <TrackChangesOptionsModal
        open={showTrackOptionsModal}
        markupDisplay={markupDisplay}
        showMarkup={showMarkup}
        onChangeMarkupDisplay={setMarkupDisplay}
        onToggleFlag={(key) => {
          setShowMarkup((prev) => ({ ...prev, [key]: !prev[key] }));
        }}
        onClose={() => setShowTrackOptionsModal(false)}
      />

      <FootnoteOptionsModal
        open={showFootnoteOptionsModal}
        onInsertNote={insertFormattedNote}
        onClose={() => setShowFootnoteOptionsModal(false)}
      />

      <InsertCaptionModal
        open={showCaptionModal}
        html={content.html}
        onInsertCaption={(captionHtml) => {
          insertHtmlAtCursor(captionHtml);
          setStatusNote('Inserted numbered caption.');
        }}
        onClose={() => setShowCaptionModal(false)}
      />

      <CrossReferenceModal
        open={showCrossRefModal}
        html={content.html}
        footnotesCount={content.footnotes?.length || 0}
        onInsertReference={(refHtml) => {
          insertHtmlAtCursor(refHtml);
          setStatusNote('Inserted cross-reference.');
        }}
        onClose={() => setShowCrossRefModal(false)}
      />

      <MarkIndexEntryModal
        open={showMarkIndexModal}
        initialEntry={selectedIndexSeed}
        onMarkEntry={(main, sub) => {
          insertHtmlAtCursor(
            `<span data-index-entry="${main}" data-index-sub="${sub}" style="border-bottom:1px dotted #10b981;">${main}</span> `
          );
          setStatusNote(`Marked Index entry "${main}".`);
        }}
        onClose={() => setShowMarkIndexModal(false)}
      />

      <MarkAuthorityModal
        open={showMarkAuthorityModal}
        initialText={selectedAuthoritySeed}
        onMarkAuthority={(text, cat) => {
          insertHtmlAtCursor(
            `<span data-toa-entry="${text}" data-toa-cat="${cat}" style="border-bottom:1px dotted #2563eb;">${text}</span> `
          );
          setStatusNote(`Marked Table of Authorities entry (${cat}).`);
        }}
        onClose={() => setShowMarkAuthorityModal(false)}
      />

      <MendeleyCiteModal
        open={showMendeleyModal}
        citations={content.citations || []}
        citationStyle={citationStyle}
        onInsertCitation={insertInlineCitation}
        onOpenManageSources={() => setShowCitationModal(true)}
        onInsertBibliography={() => insertBibliography('References')}
        onClose={() => setShowMendeleyModal(false)}
      />

      {/* Word Mailings Dialogs */}
      <EnvelopesModal
        open={showEnvelopesModal}
        onInsertEnvelopeHtml={(html) => {
          insertHtmlAtCursor(html);
          setStatusNote('Inserted formatted Envelope block.');
        }}
        onClose={() => setShowEnvelopesModal(false)}
      />

      <LabelsModal
        open={showLabelsModal}
        onInsertLabelsHtml={(html) => {
          insertHtmlAtCursor(html);
          setStatusNote('Inserted Mailing Labels grid.');
        }}
        onClose={() => setShowLabelsModal(false)}
      />

      <RecipientListModal
        open={showRecipientsModal}
        recipients={recipients}
        columns={recipientCols}
        xlsxDocs={xlsxDocs}
        mergeSheetId={mergeSheetId}
        onSelectExcelSource={loadExcelIntoRecipients}
        onSaveRecipients={(nextCols, nextRows) => {
          setRecipientCols(nextCols);
          setRecipients(nextRows);
          setActiveRecordIdx(0);
          setStatusNote(`Saved ${nextRows.filter((r) => r.included).length} active recipient(s).`);
        }}
        onClose={() => setShowRecipientsModal(false)}
      />

      <MatchFieldsModal
        open={showMatchFieldsModal}
        mapping={fieldMapping}
        columns={recipientCols}
        onSaveMapping={(next) => {
          setFieldMapping(next);
          setStatusNote('Updated Mail Merge field mappings.');
        }}
        onClose={() => setShowMatchFieldsModal(false)}
      />

      <MailMergeRuleModal
        open={ruleModalKind !== null}
        ruleKind={ruleModalKind || 'if'}
        columns={recipientCols}
        onInsertRuleHtml={(html, desc) => {
          insertHtmlAtCursor(html);
          setStatusNote(desc);
        }}
        onClose={() => setRuleModalKind(null)}
      />

      <FindRecipientModal
        open={showFindRecipientModal}
        recipients={recipients}
        columns={recipientCols}
        onJumpToRecord={(idx) => {
          setActiveRecordIdx(idx);
          setPreviewMergeMode(true);
          setStatusNote(`Jumped to recipient #${idx + 1}.`);
        }}
        onClose={() => setShowFindRecipientModal(false)}
      />

      <WordFileBackstage
        open={showFileBackstage}
        docId={docId}
        title={title}
        content={content}
        plainText={plainText}
        wordCount={wordCount}
        pageCount={pagesHtml.length}
        documents={documents}
        autoSave={autoSave}
        dirtySinceSave={dirtySinceSave}
        highlightMergeFields={highlightMergeFields}
        onCloseBackstage={() => setShowFileBackstage(false)}
        onChangeContent={(next) => {
          lastEmittedHtmlRef.current = '';
          setDirtySinceSave(true);
          onChange(next);
        }}
        onChangeTitle={onTitleChange}
        onToggleAutoSave={(next) => setAutoSave(next)}
        onToggleHighlightMergeFields={(next) => setHighlightMergeFields(next)}
        onSaveNow={handleManualSave}
        onSaveAsCopy={onSaveAsCopy}
        onCreateNewDoc={onCreateNewDoc}
        onOpenDocument={onOpenDoc}
        onCloseDocument={onCloseDoc}
        onTriggerImportFile={() => importFileInputRef.current?.click()}
        onApplyAcademicTemplate={applyAcademicTemplate}
        onRestoreVersionContent={(next) => {
          lastEmittedHtmlRef.current = '';
          onChange(next);
        }}
        onOpenAccessibility={() => setShowAccessibilityModal(true)}
        onStatusNote={setStatusNote}
      />
    </div>
  );
};
