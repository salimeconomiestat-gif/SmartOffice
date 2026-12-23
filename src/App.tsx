import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  Home,
  FileText,
  Table2,
  Presentation,
  FileType2,
  Code2,
  Terminal,
  Sparkles,
  Sun,
  Moon,
  History,
  Save,
  X,
  PanelLeft,
  Star,
  ClipboardCheck,
  Database,
  BookOpen,
  BarChart3,
  Workflow,
  Zap,
  Network,
  Command,
  ShieldCheck,
  Globe2,
  Contrast,
  Pin,
  PinOff,
  PanelLeftClose,
  PanelTopClose,
  PanelTopOpen,
} from 'lucide-react';
import { PDFDocument } from 'pdf-lib';
import type {
  AiProposedAction,
  DocModuleType,
  DocumentContent,
  DocumentSummary,
  DocumentVersion,
  DocxContent,
  MdContent,
  PptxContent,
  UiLocale,
  WorkspaceDocument,
  XlsxContent,
} from './types/office';
import { LOCALE_META, TRANSLATIONS } from './i18n/translations';
import { importDocxFile, importPptxFile, importSpreadsheetFile } from './engines/officeExport';
import { WorkspaceDashboard } from './components/WorkspaceDashboard';
import { DocxEditor } from './components/DocxEditor';
import { SheetsEditor } from './components/SheetsEditor';
import { SlidesEditor } from './components/SlidesEditor';
import { PdfStudio } from './components/PdfStudio';
import { MarkdownStudio } from './components/MarkdownStudio';
import { AiAssistantPanel } from './components/AiAssistantPanel';
import { McpBridgeView } from './components/McpBridgeView';
import { FeatureMatrixView } from './components/FeatureMatrixView';
import { DatabaseStudio } from './components/DatabaseStudio';
import { ResearchStudio } from './components/ResearchStudio';
import { BiDashboardStudio } from './components/BiDashboardStudio';
import { DiagramStudio } from './components/DiagramStudio';
import { EnterpriseOpsView } from './components/EnterpriseOpsView';
import { IntelligenceGraphStudio } from './components/IntelligenceGraphStudio';
import { NationalDevLabStudio } from './components/NationalDevLabStudio';
import { BrandStudioView } from './components/BrandStudioView';
import { StartupSplash } from './components/StartupSplash';
import { AboutModal } from './components/AboutModal';
import { SmartIcon, SmartOfficeSymbol } from './components/SmartIcons';
import { CommandPalette } from './components/CommandPalette';

type ActiveRoute =
  | 'home'
  | 'mcp'
  | 'matrix'
  | 'db'
  | 'research'
  | 'bi'
  | 'diagram'
  | 'ops'
  | 'innovation'
  | 'devlab'
  | 'brand'
  | 'editor';

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

export default function App() {
  const [darkMode, setDarkMode] = useState<boolean>(() => localStorage.getItem('ro-theme') === 'dark');
  const [highContrast, setHighContrast] = useState<boolean>(() => localStorage.getItem('ro-contrast') === 'true');
  const [fontScale, setFontScale] = useState<'100' | '110' | '120'>(() => {
    const saved = localStorage.getItem('ro-font-scale');
    return saved === '110' || saved === '120' ? saved : '100';
  });
  const [locale, setLocale] = useState<UiLocale>(() => (localStorage.getItem('ro-locale') as UiLocale) || 'en');
  const [offlineAi, setOfflineAi] = useState<boolean>(() => localStorage.getItem('ro-offline-ai') === 'true');
  const [showSplash, setShowSplash] = useState<boolean>(() => {
    const seen = sessionStorage.getItem('so-splash-seen');
    if (seen) return false;
    sessionStorage.setItem('so-splash-seen', '1');
    return true;
  });
  const [aboutOpen, setAboutOpen] = useState(false);
  const [commandOpen, setCommandOpen] = useState(false);
  const [sidebarOpen, setSidebarOpen] = useState<boolean>(() => localStorage.getItem('ro-sidebar-open') !== 'false');
  const [sidebarPinned, setSidebarPinned] = useState<boolean>(() => localStorage.getItem('ro-sidebar-pinned') === 'true');
  const [aiOpen, setAiOpen] = useState<boolean>(() => localStorage.getItem('ro-ai-open') === 'true');
  const [aiPinned, setAiPinned] = useState<boolean>(() => localStorage.getItem('ro-ai-pinned') === 'true');
  const [topBarHidden, setTopBarHidden] = useState<boolean>(() => localStorage.getItem('ro-topbar-hidden') === 'true');
  const [aiModel, setAiModel] = useState('auto');

  const [documents, setDocuments] = useState<DocumentSummary[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [route, setRoute] = useState<ActiveRoute>('home');
  const [openTabs, setOpenTabs] = useState<Array<{ id: string; title: string; type: DocModuleType }>>([]);
  const [activeDoc, setActiveDoc] = useState<WorkspaceDocument | null>(null);

  const [saveState, setSaveState] = useState<'idle' | 'saving' | 'saved'>('saved');
  const [showVersions, setShowVersions] = useState(false);
  const [versions, setVersions] = useState<DocumentVersion[]>([]);
  const [aiUndoStack, setAiUndoStack] = useState<Array<{ docId: string; content: DocumentContent }>>([]);

  const saveTimerRef = useRef<number | null>(null);
  const t = TRANSLATIONS[locale] || TRANSLATIONS.en;

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
    localStorage.setItem('ro-theme', darkMode ? 'dark' : 'light');
  }, [darkMode]);

  useEffect(() => {
    document.documentElement.classList.toggle('high-contrast', highContrast);
    localStorage.setItem('ro-contrast', highContrast ? 'true' : 'false');
  }, [highContrast]);

  useEffect(() => {
    document.documentElement.style.fontSize = `${fontScale}%`;
    localStorage.setItem('ro-font-scale', fontScale);
  }, [fontScale]);

  useEffect(() => {
    document.documentElement.dir = locale === 'ar' ? 'rtl' : 'ltr';
    document.documentElement.lang = locale;
    localStorage.setItem('ro-locale', locale);
  }, [locale]);

  useEffect(() => {
    localStorage.setItem('ro-offline-ai', offlineAi ? 'true' : 'false');
  }, [offlineAi]);

  useEffect(() => {
    localStorage.setItem('ro-sidebar-open', sidebarOpen ? 'true' : 'false');
  }, [sidebarOpen]);

  useEffect(() => {
    localStorage.setItem('ro-sidebar-pinned', sidebarPinned ? 'true' : 'false');
  }, [sidebarPinned]);

  useEffect(() => {
    localStorage.setItem('ro-ai-open', aiOpen ? 'true' : 'false');
  }, [aiOpen]);

  useEffect(() => {
    localStorage.setItem('ro-ai-pinned', aiPinned ? 'true' : 'false');
  }, [aiPinned]);

  useEffect(() => {
    localStorage.setItem('ro-topbar-hidden', topBarHidden ? 'true' : 'false');
  }, [topBarHidden]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setCommandOpen((v) => !v);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const fetchDocuments = useCallback(async (q = '') => {
    const url = q.trim() ? `/api/documents?q=${encodeURIComponent(q.trim())}` : '/api/documents';
    const res = await fetch(url);
    if (res.ok) {
      const data = await res.json();
      setDocuments(data.documents || []);
    }
  }, []);

  useEffect(() => {
    fetchDocuments(searchQuery);
  }, [fetchDocuments, searchQuery]);

  const openDocument = async (id: string) => {
    const res = await fetch(`/api/documents/${encodeURIComponent(id)}`);
    if (!res.ok) return;
    const data = await res.json();
    const doc = data.document as WorkspaceDocument;
    setActiveDoc(doc);
    setRoute('editor');
    setSaveState('saved');
    if (!sidebarPinned) setSidebarOpen(false);
    setOpenTabs((prev) =>
      prev.some((tab) => tab.id === doc.id) ? prev : [...prev, { id: doc.id, title: doc.title, type: doc.type }]
    );
  };

  const persistDocument = async (
    doc: WorkspaceDocument,
    saveVersionSummary?: string
  ): Promise<void> => {
    setSaveState('saving');
    const res = await fetch(`/api/documents/${encodeURIComponent(doc.id)}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        title: doc.title,
        content: doc.content,
        saveVersionSummary,
      }),
    });
    if (res.ok) {
      setSaveState('saved');
      setOpenTabs((prev) =>
        prev.map((tab) => (tab.id === doc.id ? { ...tab, title: doc.title } : tab))
      );
      fetchDocuments(searchQuery);
    }
  };

  const handleContentChange = (nextContent: DocumentContent) => {
    if (!activeDoc) return;
    const updated: WorkspaceDocument = { ...activeDoc, content: nextContent };
    setActiveDoc(updated);
    setSaveState('saving');
    if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    saveTimerRef.current = window.setTimeout(() => {
      persistDocument(updated);
    }, 650);
  };

  const handleTitleChange = (nextTitle: string) => {
    if (!activeDoc) return;
    const updated: WorkspaceDocument = { ...activeDoc, title: nextTitle };
    setActiveDoc(updated);
    setSaveState('saving');
    if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    saveTimerRef.current = window.setTimeout(() => {
      persistDocument(updated);
    }, 650);
  };

  const createNewDocument = async (type: DocModuleType, customTitle?: string, templateKey?: string) => {
    let title = customTitle || '';
    let content: DocumentContent;

    if (type === 'docx') {
      title = title || 'Untitled Document';
      content =
        templateKey === 'exec-memo'
          ? {
              headerText: 'Executive Memorandum',
              footerText: 'Internal Briefing',
              showPageNumbers: true,
              margins: 'normal',
              direction: locale === 'ar' ? 'rtl' : 'ltr',
              html: `<h1>Executive Strategy Memorandum</h1><p>Prepared for leadership review. Outline core objectives, key risks, and measurable quarterly milestones below.</p><h2>1. Key Metrics</h2><table><thead><tr><th>Initiative</th><th>Owner</th><th>Target Date</th></tr></thead><tbody><tr><td>Platform Rollout</td><td>Engineering</td><td>Q3 2026</td></tr><tr><td>Localization Audit</td><td>Operations</td><td>Q4 2026</td></tr></tbody></table>`,
            }
          : {
              headerText: 'SmartOffice+',
              footerText: '',
              showPageNumbers: true,
              margins: 'normal',
              direction: locale === 'ar' ? 'rtl' : 'ltr',
              html: `<h1>${title}</h1><p>Start writing or open Smart AI to draft structured content.</p>`,
            };
    } else if (type === 'xlsx') {
      title = title || 'Untitled Spreadsheet';
      content =
        templateKey === 'budget-ledger'
          ? {
              activeSheetId: 'sheet-1',
              sheets: [
                {
                  id: 'sheet-1',
                  name: 'Budget',
                  conditionalRules: [],
                  chart: {
                    type: 'bar',
                    title: 'Planned vs Actual Spend',
                    labelCol: 0,
                    valueCols: [1, 2],
                    startRow: 2,
                    endRow: 4,
                  },
                  cells: {
                    A1: { raw: 'Department', bold: true },
                    B1: { raw: 'Planned ($)', bold: true, align: 'right' },
                    C1: { raw: 'Actual ($)', bold: true, align: 'right' },
                    D1: { raw: 'Variance', bold: true, align: 'right' },
                    A2: { raw: 'Infrastructure' },
                    B2: { raw: '24000', format: 'currency', align: 'right' },
                    C2: { raw: '21800', format: 'currency', align: 'right' },
                    D2: { raw: '=B2-C2', format: 'currency', align: 'right' },
                    A3: { raw: 'Research & AI' },
                    B3: { raw: '38000', format: 'currency', align: 'right' },
                    C3: { raw: '41200', format: 'currency', align: 'right' },
                    D3: { raw: '=B3-C3', format: 'currency', align: 'right' },
                    A4: { raw: 'Operations' },
                    B4: { raw: '19500', format: 'currency', align: 'right' },
                    C4: { raw: '18900', format: 'currency', align: 'right' },
                    D4: { raw: '=B4-C4', format: 'currency', align: 'right' },
                    A5: { raw: 'Total', bold: true },
                    B5: { raw: '=SUM(B2:B4)', format: 'currency', bold: true, align: 'right' },
                    C5: { raw: '=SUM(C2:C4)', format: 'currency', bold: true, align: 'right' },
                    D5: { raw: '=SUM(D2:D4)', format: 'currency', bold: true, align: 'right' },
                  },
                },
              ],
            }
          : {
              activeSheetId: 'sheet-1',
              sheets: [
                {
                  id: 'sheet-1',
                  name: 'Sheet 1',
                  conditionalRules: [],
                  cells: {
                    A1: { raw: 'Category', bold: true },
                    B1: { raw: 'Value', bold: true, align: 'right' },
                  },
                },
              ],
            };
    } else if (type === 'pptx') {
      title = title || 'Untitled Presentation';
      content = {
        theme: 'slate',
        direction: locale === 'ar' ? 'rtl' : 'ltr',
        slides: [
          {
            id: `s-${Date.now()}-1`,
            layout: 'title',
            title,
            subtitle: 'Created with SmartOffice+ Smart Slides',
            notes: '',
          },
          {
            id: `s-${Date.now()}-2`,
            layout: 'bullets',
            title: 'Key Agenda',
            bullets: ['Strategic context', 'Quantitative highlights', 'Recommended next steps'],
            notes: '',
          },
        ],
      };
    } else if (type === 'pdf') {
      title = title || 'Blank PDF.pdf';
      const pdfDoc = await PDFDocument.create();
      const page = pdfDoc.addPage([595.28, 841.89]);
      page.drawText(title, { x: 50, y: 760, size: 18 });
      const bytes = await pdfDoc.save();
      content = {
        pdfBase64: uint8ToBase64(bytes),
        fileName: title,
        pageCount: 1,
        extractedText: title,
        annotations: [],
      };
    } else {
      title = title || 'Untitled Note.md';
      content = {
        mode: 'markdown',
        source: `# ${title}\n\nWrite Markdown or switch to HTML mode for live preview and export.\n\n- Supports GitHub-flavored tables\n- Converts cleanly to PDF and DOCX\n`,
      };
    }

    await createDocumentFromPayload(title, type, content);
  };

  const createDocumentFromPayload = async (
    title: string,
    type: DocModuleType,
    content: DocumentContent
  ) => {
    const res = await fetch('/api/documents', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ title, type, content }),
    });
    if (!res.ok) return;
    const data = await res.json();
    const created = data.document as WorkspaceDocument;
    await fetchDocuments(searchQuery);
    setActiveDoc(created);
    setRoute('editor');
    if (!sidebarPinned) setSidebarOpen(false);
    setOpenTabs((prev) => [...prev, { id: created.id, title: created.title, type: created.type }]);
  };

  const handleImportFiles = async (fileList: FileList) => {
    for (const file of Array.from(fileList)) {
      const lower = file.name.toLowerCase();
      if (lower.endsWith('.docx')) {
        const html = await importDocxFile(await file.arrayBuffer());
        await createDocumentFromPayload(file.name.replace(/\.docx$/i, ''), 'docx', {
          html,
          headerText: '',
          footerText: file.name,
          showPageNumbers: true,
          margins: 'normal',
          direction: 'ltr',
        });
      } else if (lower.endsWith('.xlsx') || lower.endsWith('.csv')) {
        const sheetContent = await importSpreadsheetFile(file);
        await createDocumentFromPayload(file.name.replace(/\.(xlsx|csv)$/i, ''), 'xlsx', sheetContent);
      } else if (lower.endsWith('.pptx')) {
        const deck = await importPptxFile(await file.arrayBuffer());
        await createDocumentFromPayload(file.name.replace(/\.pptx$/i, ''), 'pptx', deck);
      } else if (lower.endsWith('.pdf')) {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const pdfDoc = await PDFDocument.load(bytes);
        await createDocumentFromPayload(file.name, 'pdf', {
          pdfBase64: uint8ToBase64(bytes),
          fileName: file.name,
          pageCount: pdfDoc.getPageCount(),
          extractedText: '',
          annotations: [],
        });
      } else {
        const text = await file.text();
        const isHtml = lower.endsWith('.html') || lower.endsWith('.htm');
        await createDocumentFromPayload(file.name, 'md', {
          mode: isHtml ? 'html' : 'markdown',
          source: text,
        });
      }
    }
  };

  const handleToggleFavorite = async (doc: DocumentSummary) => {
    await fetch(`/api/documents/${encodeURIComponent(doc.id)}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ isFavorite: !doc.isFavorite }),
    });
    fetchDocuments(searchQuery);
  };

  const handleDeleteDoc = async (id: string) => {
    await fetch(`/api/documents/${encodeURIComponent(id)}`, { method: 'DELETE' });
    setOpenTabs((prev) => prev.filter((tab) => tab.id !== id));
    if (activeDoc?.id === id) {
      setActiveDoc(null);
      setRoute('home');
    }
    fetchDocuments(searchQuery);
  };

  const openVersionsDrawer = async () => {
    if (!activeDoc) return;
    setShowVersions((v) => !v);
    const res = await fetch(`/api/documents/${encodeURIComponent(activeDoc.id)}/versions`);
    if (res.ok) {
      const data = await res.json();
      setVersions(data.versions || []);
    }
  };

  const applyAiProposedAction = async (action: AiProposedAction) => {
    if (action.type === 'create_docx') {
      const p = action.payload as { title?: string; html?: string };
      await createDocumentFromPayload(p.title || 'AI Generated Report', 'docx', {
        headerText: 'SmartOffice+ Smart AI',
        footerText: 'Generated Report',
        showPageNumbers: true,
        margins: 'normal',
        direction: locale === 'ar' ? 'rtl' : 'ltr',
        html: p.html || '<p></p>',
      });
      return;
    }

    if (action.type === 'create_pptx') {
      const p = action.payload as { title?: string; slides?: PptxContent['slides'] };
      await createDocumentFromPayload(p.title || 'AI Generated Deck', 'pptx', {
        theme: 'slate',
        direction: locale === 'ar' ? 'rtl' : 'ltr',
        slides: p.slides || [],
      });
      return;
    }

    if (action.type === 'create_tasks') {
      const tasks = Array.isArray(action.payload)
        ? (action.payload as Array<{ title: string; description?: string; priority?: string }>)
        : [];
      for (const task of tasks) {
        await fetch('/api/tasks', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            title: task.title,
            description: task.description || '',
            priority: task.priority === 'high' || task.priority === 'low' ? task.priority : 'medium',
            linkedDocId: activeDoc?.id || '',
          }),
        });
      }
      setRoute('ops');
      return;
    }

    if (!activeDoc) return;
    setAiUndoStack((prev) => [...prev, { docId: activeDoc.id, content: structuredClone(activeDoc.content) }]);

    let nextContent: DocumentContent = activeDoc.content;
    if (action.type === 'replace_docx' && activeDoc.type === 'docx') {
      nextContent = { ...(activeDoc.content as DocxContent), html: String(action.payload) };
    } else if (action.type === 'append_docx' && activeDoc.type === 'docx') {
      const curr = activeDoc.content as DocxContent;
      nextContent = { ...curr, html: `${curr.html}\n${String(action.payload)}` };
    } else if (action.type === 'update_cells' && activeDoc.type === 'xlsx') {
      const curr = activeDoc.content as XlsxContent;
      const updates = action.payload as Array<{ cellRef: string; raw: string }>;
      nextContent = {
        ...curr,
        sheets: curr.sheets.map((s) => {
          if (s.id !== curr.activeSheetId) return s;
          const nextCells = { ...s.cells };
          for (const u of updates) {
            const ref = u.cellRef.toUpperCase();
            nextCells[ref] = { ...(nextCells[ref] || {}), raw: u.raw };
          }
          return { ...s, cells: nextCells };
        }),
      };
    } else if (action.type === 'replace_slides' && activeDoc.type === 'pptx') {
      const curr = activeDoc.content as PptxContent;
      nextContent = { ...curr, slides: action.payload as PptxContent['slides'] };
    } else if (action.type === 'update_markdown' && activeDoc.type === 'md') {
      const curr = activeDoc.content as MdContent;
      nextContent = { ...curr, source: String(action.payload) };
    }

    const updated = { ...activeDoc, content: nextContent };
    setActiveDoc(updated);
    persistDocument(updated, `AI Edit: ${action.summary}`);
  };

  const undoLastAiAction = () => {
    if (!activeDoc || aiUndoStack.length === 0) return;
    const last = aiUndoStack[aiUndoStack.length - 1];
    if (last.docId !== activeDoc.id) return;
    setAiUndoStack((prev) => prev.slice(0, -1));
    const restored = { ...activeDoc, content: last.content };
    setActiveDoc(restored);
    persistDocument(restored, 'Undo AI Edit');
  };

  const openModuleOrCreate = (type: DocModuleType) => {
    const existing = documents.find((d) => d.type === type);
    if (existing) {
      openDocument(existing.id);
    } else {
      createNewDocument(type);
    }
  };

  const coreNavItems: Array<{
    key: string;
    label: string;
    icon: React.ReactNode;
    active: boolean;
    onClick: () => void;
  }> = [
    {
      key: 'home',
      label: t.dashboard,
      icon: <Home className="w-4 h-4" />,
      active: route === 'home',
      onClick: () => setRoute('home'),
    },
    {
      key: 'docx',
      label: t.documents,
      icon: <SmartIcon name="writer" className="w-4 h-4" />,
      active: route === 'editor' && activeDoc?.type === 'docx',
      onClick: () => openModuleOrCreate('docx'),
    },
    {
      key: 'xlsx',
      label: t.spreadsheets,
      icon: <SmartIcon name="sheets" className="w-4 h-4" />,
      active: route === 'editor' && activeDoc?.type === 'xlsx',
      onClick: () => openModuleOrCreate('xlsx'),
    },
    {
      key: 'pptx',
      label: t.presentations,
      icon: <SmartIcon name="slides" className="w-4 h-4" />,
      active: route === 'editor' && activeDoc?.type === 'pptx',
      onClick: () => openModuleOrCreate('pptx'),
    },
    {
      key: 'pdf',
      label: t.pdfStudio,
      icon: <SmartIcon name="pdf" className="w-4 h-4" />,
      active: route === 'editor' && activeDoc?.type === 'pdf',
      onClick: () => openModuleOrCreate('pdf'),
    },
    {
      key: 'md',
      label: t.markdownStudio,
      icon: <Code2 className="w-4 h-4" />,
      active: route === 'editor' && activeDoc?.type === 'md',
      onClick: () => openModuleOrCreate('md'),
    },
  ];

  const enterpriseNavItems: Array<{
    key: string;
    label: string;
    icon: React.ReactNode;
    active: boolean;
    onClick: () => void;
  }> = [
    {
      key: 'db',
      label: t.databaseStudio,
      icon: <SmartIcon name="database" className="w-4 h-4" />,
      active: route === 'db',
      onClick: () => setRoute('db'),
    },
    {
      key: 'research',
      label: t.researchStudio,
      icon: <SmartIcon name="research" className="w-4 h-4" />,
      active: route === 'research',
      onClick: () => setRoute('research'),
    },
    {
      key: 'bi',
      label: t.biStudio,
      icon: <SmartIcon name="analytics" className="w-4 h-4" />,
      active: route === 'bi',
      onClick: () => setRoute('bi'),
    },
    {
      key: 'diagram',
      label: t.diagramStudio,
      icon: <SmartIcon name="presentationDesign" className="w-4 h-4" />,
      active: route === 'diagram',
      onClick: () => setRoute('diagram'),
    },
    {
      key: 'innovation',
      label: t.innovationHub,
      icon: <SmartIcon name="fileIntelligence" className="w-4 h-4" />,
      active: route === 'innovation',
      onClick: () => setRoute('innovation'),
    },
    {
      key: 'devlab',
      label: t.devLab,
      icon: <SmartIcon name="gis" className="w-4 h-4" />,
      active: route === 'devlab',
      onClick: () => setRoute('devlab'),
    },
    {
      key: 'ops',
      label: t.opsWorkspace,
      icon: <SmartIcon name="automation" className="w-4 h-4" />,
      active: route === 'ops',
      onClick: () => setRoute('ops'),
    },
    {
      key: 'brand',
      label: t.brandStudio,
      icon: <SmartIcon name="settings" className="w-4 h-4" />,
      active: route === 'brand',
      onClick: () => setRoute('brand'),
    },
    {
      key: 'mcp',
      label: t.mcpBridge,
      icon: <SmartIcon name="plugins" className="w-4 h-4" />,
      active: route === 'mcp',
      onClick: () => setRoute('mcp'),
    },
    {
      key: 'matrix',
      label: t.featureMatrix,
      icon: <SmartIcon name="review" className="w-4 h-4" />,
      active: route === 'matrix',
      onClick: () => setRoute('matrix'),
    },
  ];

  return (
    <div className="h-screen w-screen flex overflow-hidden bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 relative">
      {/* Backdrop when Left Sidebar is open as unpinned floating overlay */}
      {sidebarOpen && !sidebarPinned && (
        <div
          className="fixed inset-0 z-30 bg-slate-950/20"
          onClick={() => setSidebarOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Left Navigation Sidebar */}
      {sidebarOpen && (
        <aside
          className={`w-56 border-e border-slate-200 dark:border-slate-800 bg-white dark:bg-[#07152F] flex flex-col justify-between shrink-0 ${
            sidebarPinned ? '' : 'fixed inset-y-0 start-0 z-40 shadow-2xl'
          }`}
        >
          <div className="flex flex-col min-h-0 flex-1">
            {/* Brand Zone */}
            <div className="h-10 px-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-1.5">
              <button
                type="button"
                onClick={() => setAboutOpen(true)}
                className="flex items-center gap-1.5 min-w-0 text-start hover:opacity-90 transition-opacity"
                title="About SmartOffice+"
              >
                <SmartOfficeSymbol className="w-5 h-5 shrink-0" uid="nav-logo" />
                <span className="text-xs font-bold tracking-tight whitespace-nowrap">
                  <span className="text-[#07152F] dark:text-white">Smart</span>
                  <span className="text-[#E59A1A] dark:text-[#F5B942]">Office+</span>
                </span>
              </button>
              <div className="flex items-center gap-0.5 shrink-0">
                <button
                  type="button"
                  onClick={() => setSidebarPinned((p) => !p)}
                  className={`p-1 rounded transition-colors ${
                    sidebarPinned
                      ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-600 dark:text-blue-400'
                      : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200'
                  }`}
                  title={sidebarPinned ? 'Unpin sidebar (auto-hide overlay)' : 'Pin sidebar docked'}
                >
                  {sidebarPinned ? <Pin className="w-3.5 h-3.5" /> : <PinOff className="w-3.5 h-3.5" />}
                </button>
                <button
                  type="button"
                  onClick={() => setSidebarOpen(false)}
                  className="p-1 rounded text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200"
                  title="Hide Sidebar"
                >
                  <PanelLeftClose className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>

            {/* Module Nav */}
            <nav className="p-2.5 space-y-3 overflow-y-auto">
              <div className="space-y-0.5">
                <div className="px-3 pb-1 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
                  Core Office
                </div>
                {coreNavItems.map((item) => (
                  <button
                    key={item.key}
                    type="button"
                    onClick={item.onClick}
                    className={`w-full flex items-center gap-2.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      item.active
                        ? 'bg-slate-900 dark:bg-blue-600 text-white'
                        : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    {item.icon}
                    <span className="truncate">{item.label}</span>
                  </button>
                ))}
              </div>

              <div className="space-y-0.5 pt-2 border-t border-slate-100 dark:border-slate-800">
                <div className="px-3 pb-1 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
                  Enterprise Studios
                </div>
                {enterpriseNavItems.map((item) => (
                  <button
                    key={item.key}
                    type="button"
                    onClick={item.onClick}
                    className={`w-full flex items-center gap-2.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      item.active
                        ? 'bg-slate-900 dark:bg-blue-600 text-white'
                        : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    {item.icon}
                    <span className="truncate">{item.label}</span>
                  </button>
                ))}
              </div>
            </nav>

            {/* Quick Recent & Starred Docs */}
            <div className="px-3 pt-4 pb-2 border-t border-slate-100 dark:border-slate-800 flex-1 overflow-y-auto">
              <div className="px-1 pb-2 text-[11px] font-medium text-slate-400">{t.recentFiles}</div>
              <div className="space-y-0.5">
                {documents.slice(0, 10).map((d) => (
                  <button
                    key={d.id}
                    type="button"
                    onClick={() => openDocument(d.id)}
                    className={`w-full flex items-center justify-between gap-2 px-2 py-1.5 text-xs rounded transition-colors text-start ${
                      route === 'editor' && activeDoc?.id === d.id
                        ? 'bg-blue-50 dark:bg-blue-950/40 text-blue-700 dark:text-blue-300 font-medium'
                        : 'text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    <span className="truncate">{d.title}</span>
                    {d.isFavorite && <Star className="w-3 h-3 text-amber-500 shrink-0" fill="currentColor" />}
                  </button>
                ))}
              </div>
            </div>
          </div>

          {/* Locale, Offline AI & Theme Controls */}
          <div className="p-3 border-t border-slate-200 dark:border-slate-800 space-y-2">
            <button
              type="button"
              onClick={() => setOfflineAi((v) => !v)}
              className={`w-full px-2.5 py-1.5 text-[11px] font-medium rounded border flex items-center justify-between transition-colors ${
                offlineAi
                  ? 'bg-emerald-50 dark:bg-emerald-950/40 border-emerald-200 dark:border-emerald-800 text-emerald-700 dark:text-emerald-300'
                  : 'bg-slate-50 dark:bg-slate-800/60 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
              }`}
            >
              <span className="flex items-center gap-1.5 truncate">
                <ShieldCheck className="w-3.5 h-3.5 shrink-0" />
                <span className="truncate">{offlineAi ? t.offlineAiLabel : t.cloudAiLabel}</span>
              </span>
              <span className="font-mono-tabular text-[10px] shrink-0">{offlineAi ? 'LOCAL' : 'HYBRID'}</span>
            </button>

            <div className="flex items-center justify-between gap-2">
              <select
                aria-label="Interface language"
                value={locale}
                onChange={(e) => setLocale(e.target.value as UiLocale)}
                className="flex-1 h-7 px-2 text-[11px] font-medium rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-800 dark:text-slate-100"
              >
                {LOCALE_META.map((loc) => (
                  <option key={loc.code} value={loc.code}>
                    {loc.label} · {loc.nativeName}
                  </option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => setDarkMode((d) => !d)}
                className="p-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300 shrink-0"
                title={darkMode ? t.lightMode : t.darkMode}
                aria-label={darkMode ? t.lightMode : t.darkMode}
              >
                {darkMode ? <Sun className="w-3.5 h-3.5" /> : <Moon className="w-3.5 h-3.5" />}
              </button>
            </div>

            <div className="flex items-center justify-between gap-2 pt-0.5">
              <div className="flex items-center rounded border border-slate-200 dark:border-slate-700 overflow-hidden" role="group" aria-label="Text size scale">
                {(['100', '110', '120'] as const).map((scale) => (
                  <button
                    key={scale}
                    type="button"
                    onClick={() => setFontScale(scale)}
                    className={`px-2 py-1 text-[10px] font-mono-tabular transition-colors ${
                      fontScale === scale
                        ? 'bg-slate-900 dark:bg-blue-600 text-white font-semibold'
                        : 'text-slate-500 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                    title={`Text scale ${scale}%`}
                  >
                    {scale}%
                  </button>
                ))}
              </div>
              <button
                type="button"
                onClick={() => setHighContrast((c) => !c)}
                className={`flex-1 px-2 py-1 text-[10px] font-medium rounded border flex items-center justify-center gap-1 transition-colors whitespace-nowrap ${
                  highContrast
                    ? 'bg-slate-900 dark:bg-blue-600 border-slate-900 dark:border-blue-500 text-white'
                    : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
                title="Toggle High-Contrast Accessibility Mode"
              >
                <Contrast className="w-3 h-3 shrink-0" />
                <span>Contrast</span>
              </button>
            </div>
            <div className="pt-1.5 border-t border-slate-100 dark:border-slate-800/80 text-center text-[10px] font-medium text-slate-400 dark:text-slate-500">
              Developed by Slimani Salim
            </div>
          </div>
        </aside>
      )}

      {/* Main Content + Right AI Panel */}
      <div className="flex-1 flex flex-col min-w-0 h-full relative">
        {/* Compact Restore Controls when Top Workspace Bar is hidden */}
        {topBarHidden && (
          <div className="fixed top-1.5 end-2 z-50 flex items-center gap-1 bg-white/95 dark:bg-slate-900/95 border border-slate-200 dark:border-slate-700 rounded shadow-md px-1.5 py-0.5">
            <button
              type="button"
              onClick={() => setSidebarOpen((s) => !s)}
              className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
              title="Toggle Navigation Sidebar"
            >
              <PanelLeft className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => setAiOpen((v) => !v)}
              className={`p-1 rounded ${aiOpen ? 'text-blue-600' : 'text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800'}`}
              title={t.aiAssistant}
            >
              <Sparkles className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => setTopBarHidden(false)}
              className="flex items-center gap-1 px-1.5 py-0.5 text-[11px] font-medium rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
              title="Show Workspace Bar"
            >
              <PanelTopOpen className="w-3.5 h-3.5" />
            </button>
          </div>
        )}

        {/* Top Workspace Bar */}
        {!topBarHidden && (
          <header className="h-10 px-3 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex items-center justify-between gap-4 shrink-0">
            {/* Zone 1: Sidebar toggle + Open Document Tabs */}
            <div className="flex items-center gap-1.5 min-w-0 flex-1 overflow-x-auto">
              <button
                type="button"
                onClick={() => setSidebarOpen((s) => !s)}
                className={`p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0 ${
                  sidebarOpen ? 'text-blue-600 dark:text-blue-400' : 'text-slate-500'
                }`}
                title="Toggle Sidebar"
              >
                <PanelLeft className="w-4 h-4" />
              </button>

            <button
              type="button"
              onClick={() => setRoute('home')}
              className={`px-2.5 py-1 text-xs font-medium rounded whitespace-nowrap shrink-0 ${
                route === 'home'
                  ? 'bg-slate-100 dark:bg-slate-800 text-slate-900 dark:text-white'
                  : 'text-slate-500 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              {t.dashboard}
            </button>

            {openTabs.map((tab) => {
              const isActive = route === 'editor' && activeDoc?.id === tab.id;
              return (
                <div
                  key={tab.id}
                  onClick={() => openDocument(tab.id)}
                  className={`group flex items-center gap-2 px-2.5 py-1 text-xs rounded cursor-pointer border whitespace-nowrap shrink-0 max-w-[190px] ${
                    isActive
                      ? 'bg-blue-50/70 dark:bg-blue-950/40 border-blue-200 dark:border-blue-900 text-blue-700 dark:text-blue-300 font-medium'
                      : 'border-transparent text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                >
                  <span className="truncate">{tab.title}</span>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      const nextTabs = openTabs.filter((x) => x.id !== tab.id);
                      setOpenTabs(nextTabs);
                      if (activeDoc?.id === tab.id) {
                        if (nextTabs.length) openDocument(nextTabs[nextTabs.length - 1].id);
                        else {
                          setActiveDoc(null);
                          setRoute('home');
                        }
                      }
                    }}
                    className="opacity-60 hover:opacity-100"
                  >
                    <X className="w-3 h-3" />
                  </button>
                </div>
              );
            })}
          </div>

          {/* Zone 2: Active Document Title & Save/History */}
          {route === 'editor' && activeDoc && (
            <div className="hidden lg:flex items-center gap-2 shrink-0">
              <input
                type="text"
                value={activeDoc.title}
                onChange={(e) => handleTitleChange(e.target.value)}
                className="h-7 px-2 text-xs font-medium rounded border border-transparent hover:border-slate-200 dark:hover:border-slate-700 focus:border-blue-500 bg-transparent outline-none w-48 truncate"
              />
              <span className="text-[11px] text-slate-400 whitespace-nowrap">
                {saveState === 'saving' ? t.saving : t.saved}
              </span>
              <button
                type="button"
                onClick={() => persistDocument(activeDoc, 'Manual Checkpoint')}
                className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1 whitespace-nowrap"
              >
                <Save className="w-3.5 h-3.5" />
                {t.save}
              </button>
              <button
                type="button"
                onClick={openVersionsDrawer}
                className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1 whitespace-nowrap"
              >
                <History className="w-3.5 h-3.5" />
                {t.versionHistory}
              </button>
            </div>
          )}

          {/* Zone 3: Command Palette & Primary AI Assistant Toggle */}
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setCommandOpen(true)}
              className="hidden sm:flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300 whitespace-nowrap shrink-0"
              title={t.commandPaletteHint}
            >
              <Command className="w-3.5 h-3.5" />
              <span className="font-mono-tabular text-[11px]">Ctrl+K</span>
            </button>

            <button
              type="button"
              onClick={() => setAiOpen((v) => !v)}
              className={`px-2.5 py-1 text-xs font-medium rounded-md flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors ${
                aiOpen
                  ? 'bg-blue-600 text-white hover:bg-blue-500'
                  : 'bg-slate-900 dark:bg-slate-800 text-white hover:bg-slate-800'
              }`}
            >
              <Sparkles className="w-3.5 h-3.5" />
              {t.aiAssistant}
            </button>

            <button
              type="button"
              onClick={() => setTopBarHidden(true)}
              className="p-1 rounded text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200 shrink-0"
              title="Hide Top Workspace Bar for more paper space"
            >
              <PanelTopClose className="w-3.5 h-3.5" />
            </button>
          </div>
        </header>
        )}

        {/* Version History Bar */}
        {showVersions && route === 'editor' && activeDoc && (
          <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900 flex items-center justify-between gap-4 text-xs">
            <div className="flex items-center gap-3 overflow-x-auto">
              <span className="font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                Saved Snapshots:
              </span>
              {versions.length === 0 ? (
                <span className="text-slate-400">No checkpoints yet. Click Save to record a snapshot.</span>
              ) : (
                versions.map((v) => (
                  <button
                    key={v.id}
                    type="button"
                    onClick={() => {
                      const restored = { ...activeDoc, content: v.content };
                      setActiveDoc(restored);
                      persistDocument(restored);
                      setShowVersions(false);
                    }}
                    className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 hover:border-blue-500 whitespace-nowrap"
                  >
                    {v.summary} · {new Date(v.createdAt).toLocaleTimeString()}
                  </button>
                ))
              )}
            </div>
            <button type="button" onClick={() => setShowVersions(false)} className="text-slate-400">
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* Workspace Body + AI Panel */}
        <div className="flex-1 flex min-h-0 overflow-hidden">
          <main className="flex-1 flex flex-col min-w-0 overflow-hidden">
            {route === 'home' && (
              <WorkspaceDashboard
                documents={documents}
                searchQuery={searchQuery}
                onSearchChange={setSearchQuery}
                onOpenDoc={openDocument}
                onCreateDoc={createNewDocument}
                onToggleFavorite={handleToggleFavorite}
                onDeleteDoc={handleDeleteDoc}
                onImportFiles={handleImportFiles}
                t={t}
              />
            )}

            {route === 'mcp' && <McpBridgeView />}

            {route === 'matrix' && <FeatureMatrixView />}

            {route === 'db' && (
              <DatabaseStudio aiModel={aiModel} onCreateDoc={createDocumentFromPayload} />
            )}

            {route === 'research' && (
              <ResearchStudio aiModel={aiModel} onCreateDoc={createDocumentFromPayload} />
            )}

            {route === 'bi' && (
              <BiDashboardStudio
                documents={documents}
                aiModel={aiModel}
                onCreateDoc={createDocumentFromPayload}
              />
            )}

            {route === 'diagram' && <DiagramStudio onCreateDoc={createDocumentFromPayload} />}

            {route === 'innovation' && (
              <IntelligenceGraphStudio
                documents={documents}
                offlineAi={offlineAi}
                onToggleOfflineAi={() => setOfflineAi((v) => !v)}
                onOpenDoc={openDocument}
                onRefreshDocuments={() => void fetchDocuments(searchQuery)}
              />
            )}

            {route === 'devlab' && (
              <NationalDevLabStudio
                onOpenDoc={openDocument}
                onRefreshDocuments={() => void fetchDocuments(searchQuery)}
              />
            )}

            {route === 'brand' && (
              <BrandStudioView onReplaySplash={() => setShowSplash(true)} />
            )}

            {route === 'ops' && (
              <EnterpriseOpsView
                documents={documents}
                aiModel={aiModel}
                offlineAi={offlineAi}
                onOpenDocument={openDocument}
                onRefreshDocuments={() => fetchDocuments(searchQuery)}
              />
            )}

            {route === 'editor' && activeDoc && activeDoc.type === 'docx' && (
              <DocxEditor
                title={activeDoc.title}
                content={activeDoc.content as DocxContent}
                onChange={handleContentChange}
                documents={documents}
                docId={activeDoc.id}
                aiModel={aiModel}
                onSaveSnapshot={() => {
                  void persistDocument(activeDoc, 'Word Ribbon Save');
                }}
                onTitleChange={handleTitleChange}
                onCreateNewDoc={async (templateKey, customTitle) => {
                  await createNewDocument('docx', customTitle, templateKey);
                }}
                onSaveAsCopy={async (newTitle) => {
                  await createDocumentFromPayload(newTitle, 'docx', activeDoc.content);
                }}
                onOpenDoc={openDocument}
                onCloseDoc={() => {
                  const nextTabs = openTabs.filter((x) => x.id !== activeDoc.id);
                  setOpenTabs(nextTabs);
                  if (nextTabs.length) {
                    void openDocument(nextTabs[nextTabs.length - 1].id);
                  } else {
                    setActiveDoc(null);
                    setRoute('home');
                  }
                }}
              />
            )}

            {route === 'editor' && activeDoc && activeDoc.type === 'xlsx' && (
              <SheetsEditor
                title={activeDoc.title}
                content={activeDoc.content as XlsxContent}
                onChange={handleContentChange}
                aiModel={aiModel}
                onCreateReportDoc={createDocumentFromPayload}
                onCreateDocument={createDocumentFromPayload}
              />
            )}

            {route === 'editor' && activeDoc && activeDoc.type === 'pptx' && (
              <SlidesEditor
                title={activeDoc.title}
                content={activeDoc.content as PptxContent}
                onChange={handleContentChange}
                documents={documents}
                aiModel={aiModel}
              />
            )}

            {route === 'editor' && activeDoc && activeDoc.type === 'pdf' && (
              <PdfStudio
                title={activeDoc.title}
                content={activeDoc.content as never}
                onChange={handleContentChange}
                onCreateConvertedDoc={createDocumentFromPayload}
                aiModel={aiModel}
              />
            )}

            {route === 'editor' && activeDoc && activeDoc.type === 'md' && (
              <MarkdownStudio
                title={activeDoc.title}
                content={activeDoc.content as MdContent}
                onChange={handleContentChange}
                onConvertToDocx={createDocumentFromPayload}
              />
            )}
          </main>

          {aiOpen && !aiPinned && (
            <div
              className="fixed inset-0 z-30 bg-slate-950/15"
              onClick={() => setAiOpen(false)}
              aria-hidden="true"
            />
          )}

          {aiOpen && (
            <div className={aiPinned ? 'h-full shrink-0 flex' : `fixed ${topBarHidden ? 'top-0' : 'top-10'} bottom-0 end-0 z-40 flex`}>
              <AiAssistantPanel
                activeDoc={route === 'editor' ? activeDoc : null}
                documents={documents}
                model={aiModel}
                onModelChange={setAiModel}
                offlineAi={offlineAi}
                onToggleOfflineAi={() => setOfflineAi((v) => !v)}
                onApplyProposedAction={applyAiProposedAction}
                onUndoLastAiAction={undoLastAiAction}
                canUndoAi={Boolean(
                  activeDoc && aiUndoStack.length > 0 && aiUndoStack[aiUndoStack.length - 1].docId === activeDoc.id
                )}
                t={t}
                pinned={aiPinned}
                floating={!aiPinned}
                onTogglePin={() => setAiPinned((p) => !p)}
                onClose={() => setAiOpen(false)}
              />
            </div>
          )}
        </div>
      </div>

      <CommandPalette
        open={commandOpen}
        onClose={() => setCommandOpen(false)}
        documents={documents}
        onOpenDoc={openDocument}
        onNavigate={(r) => setRoute(r)}
        onCreateDoc={(type) => void createNewDocument(type)}
        onOpenAbout={() => setAboutOpen(true)}
        offlineAi={offlineAi}
        onToggleOfflineAi={() => setOfflineAi((v) => !v)}
        darkMode={darkMode}
        onToggleDarkMode={() => setDarkMode((d) => !d)}
        highContrast={highContrast}
        onToggleHighContrast={() => setHighContrast((c) => !c)}
        locale={locale}
        onChangeLocale={(loc) => setLocale(loc)}
      />

      <AboutModal
        open={aboutOpen}
        onClose={() => setAboutOpen(false)}
        onOpenBrandStudio={() => setRoute('brand')}
        onReplaySplash={() => setShowSplash(true)}
      />

      <StartupSplash visible={showSplash} onFinish={() => setShowSplash(false)} />
    </div>
  );
}
