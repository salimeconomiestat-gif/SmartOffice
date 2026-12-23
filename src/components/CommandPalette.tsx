import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Search,
  FileText,
  Table2,
  Presentation,
  FileType2,
  Code2,
  Compass,
  Plus,
  ShieldCheck,
  Globe,
  Sun,
  Moon,
  X,
  Globe2,
  Contrast,
} from 'lucide-react';
import type { DocModuleType, DocumentSummary, UiLocale } from '../types/office';
import { LOCALE_META } from '../i18n/translations';
import { SmartIcon, SmartOfficeSymbol } from './SmartIcons';

interface CommandItem {
  id: string;
  group: 'Documents' | 'Studios' | 'Create' | 'System & Languages';
  title: string;
  subtitle: string;
  icon: React.ReactNode;
  run: () => void;
}

interface CommandPaletteProps {
  open: boolean;
  onClose: () => void;
  documents: DocumentSummary[];
  onOpenDoc: (id: string) => void;
  onNavigate: (
    route: 'home' | 'db' | 'research' | 'bi' | 'diagram' | 'ops' | 'innovation' | 'devlab' | 'brand' | 'mcp' | 'matrix'
  ) => void;
  onCreateDoc: (type: DocModuleType) => void;
  onOpenAbout?: () => void;
  offlineAi: boolean;
  onToggleOfflineAi: () => void;
  darkMode: boolean;
  onToggleDarkMode: () => void;
  highContrast?: boolean;
  onToggleHighContrast?: () => void;
  locale: UiLocale;
  onChangeLocale: (loc: UiLocale) => void;
}

export const CommandPalette: React.FC<CommandPaletteProps> = ({
  open,
  onClose,
  documents,
  onOpenDoc,
  onNavigate,
  onCreateDoc,
  onOpenAbout,
  offlineAi,
  onToggleOfflineAi,
  darkMode,
  onToggleDarkMode,
  highContrast,
  onToggleHighContrast,
  locale,
  onChangeLocale,
}) => {
  const [query, setQuery] = useState('');
  const [selectedIndex, setSelectedIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (open) {
      setQuery('');
      setSelectedIndex(0);
      setTimeout(() => inputRef.current?.focus(), 20);
    }
  }, [open]);

  const docIcon = (type: DocModuleType) => {
    if (type === 'xlsx') return <SmartIcon name="sheets" className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />;
    if (type === 'pptx') return <SmartIcon name="slides" className="w-4 h-4 text-orange-600 dark:text-orange-400" />;
    if (type === 'pdf') return <SmartIcon name="pdf" className="w-4 h-4 text-rose-600 dark:text-rose-400" />;
    if (type === 'md') return <Code2 className="w-4 h-4 text-indigo-600 dark:text-indigo-400" />;
    return <SmartIcon name="writer" className="w-4 h-4 text-[#1677FF] dark:text-[#16C8F4]" />;
  };

  const allItems = useMemo<CommandItem[]>(() => {
    const docItems: CommandItem[] = documents.map((d) => ({
      id: `doc-${d.id}`,
      group: 'Documents',
      title: d.title,
      subtitle: `${d.type.toUpperCase()} · ${d.folder} · ${d.wordCount} words`,
      icon: docIcon(d.type),
      run: () => {
        onOpenDoc(d.id);
        onClose();
      },
    }));

    const studioItems: CommandItem[] = [
      {
        id: 'nav-innovation',
        group: 'Studios',
        title: 'Intelligence Graph, Flagship Pipeline & Lab',
        subtitle: 'Cross-document knowledge graph, provenance ledger & measured benchmarks',
        icon: <Compass className="w-4 h-4 text-blue-600 dark:text-blue-400" />,
        run: () => {
          onNavigate('innovation');
          onClose();
        },
      },
      {
        id: 'nav-devlab',
        group: 'Studios',
        title: 'National Development Intelligence Lab & GIS',
        subtitle: '3-scenario economic simulator, regional disparities, GeoJSON choropleth & policy decks',
        icon: <Globe2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
        run: () => {
          onNavigate('devlab');
          onClose();
        },
      },
      {
        id: 'nav-brand',
        group: 'Studios',
        title: 'SmartOffice+ Brand & Design System Studio',
        subtitle: 'Download official SVG, PNG & ICO brand packs, palette tokens & 23 custom icons',
        icon: <SmartOfficeSymbol className="w-4 h-4" uid="cmd-brand" />,
        run: () => {
          onNavigate('brand');
          onClose();
        },
      },
      {
        id: 'nav-home',
        group: 'Studios',
        title: 'Workspace Home',
        subtitle: 'Search files, templates & quick imports',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('home');
          onClose();
        },
      },
      {
        id: 'nav-db',
        group: 'Studios',
        title: 'Database Studio (SQLite)',
        subtitle: 'Query sandbox_rw or read-only workspace_ro metadata',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('db');
          onClose();
        },
      },
      {
        id: 'nav-research',
        group: 'Studios',
        title: 'Research & Citation Studio',
        subtitle: 'Manage academic references, BibTeX/RIS & literature synthesis',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('research');
          onClose();
        },
      },
      {
        id: 'nav-bi',
        group: 'Studios',
        title: 'Business Intelligence Dashboards',
        subtitle: 'Live workbook KPIs, variance analysis & anomaly detection',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('bi');
          onClose();
        },
      },
      {
        id: 'nav-diagram',
        group: 'Studios',
        title: 'Diagram & Architecture Studio',
        subtitle: 'Interactive SVG node/edge architecture & ERD canvas',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('diagram');
          onClose();
        },
      },
      {
        id: 'nav-ops',
        group: 'Studios',
        title: 'Automation Workflows, Kanban & Knowledge RAG',
        subtitle: 'Sandboxed JS macros, task extraction & cited chunk search',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('ops');
          onClose();
        },
      },
      {
        id: 'nav-mcp',
        group: 'Studios',
        title: 'MCP & CLI Bridge',
        subtitle: 'JSON-RPC 2.0 tool server for external AI agents',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('mcp');
          onClose();
        },
      },
      {
        id: 'nav-matrix',
        group: 'Studios',
        title: 'Feature Control Center & Verification Suite',
        subtitle: 'Run automated live verification tests across all engines',
        icon: <Compass className="w-4 h-4 text-slate-500" />,
        run: () => {
          onNavigate('matrix');
          onClose();
        },
      },
    ];

    const createItems: CommandItem[] = [
      {
        id: 'new-docx',
        group: 'Create',
        title: 'Create New Word Document (.docx)',
        subtitle: 'Open blank rich-text academic & executive editor',
        icon: <Plus className="w-4 h-4 text-blue-600" />,
        run: () => {
          onCreateDoc('docx');
          onClose();
        },
      },
      {
        id: 'new-xlsx',
        group: 'Create',
        title: 'Create New Spreadsheet (.xlsx)',
        subtitle: 'Open multi-sheet workbook with 60+ formulas & econometrics',
        icon: <Plus className="w-4 h-4 text-emerald-600" />,
        run: () => {
          onCreateDoc('xlsx');
          onClose();
        },
      },
      {
        id: 'new-pptx',
        group: 'Create',
        title: 'Create New Presentation (.pptx)',
        subtitle: 'Open editable slide deck with presenter view',
        icon: <Plus className="w-4 h-4 text-orange-600" />,
        run: () => {
          onCreateDoc('pptx');
          onClose();
        },
      },
      {
        id: 'new-md',
        group: 'Create',
        title: 'Create New Markdown / HTML Note (.md)',
        subtitle: 'Open split live-preview studio',
        icon: <Plus className="w-4 h-4 text-indigo-600" />,
        run: () => {
          onCreateDoc('md');
          onClose();
        },
      },
    ];

    const sysItems: CommandItem[] = [
      {
        id: 'sys-offline',
        group: 'System & Languages',
        title: offlineAi ? 'Switch to Cloud Gemini Hybrid AI' : 'Enable Local-First Offline Private AI Mode',
        subtitle: offlineAi
          ? 'Currently running 100% locally with zero outbound LLM requests'
          : 'Restrict AI Agent, RAG & Pipelines to deterministic local SQLite engines',
        icon: <ShieldCheck className="w-4 h-4 text-emerald-600" />,
        run: () => {
          onToggleOfflineAi();
          onClose();
        },
      },
      {
        id: 'sys-theme',
        group: 'System & Languages',
        title: darkMode ? 'Switch to Light Theme' : 'Switch to Dark Theme',
        subtitle: 'Toggle workstation color scheme',
        icon: darkMode ? <Sun className="w-4 h-4 text-amber-500" /> : <Moon className="w-4 h-4 text-slate-600" />,
        run: () => {
          onToggleDarkMode();
          onClose();
        },
      },
      ...(onToggleHighContrast
        ? [
            {
              id: 'sys-contrast',
              group: 'System & Languages' as const,
              title: highContrast ? 'Disable High-Contrast Accessibility Mode' : 'Enable High-Contrast Accessibility Mode',
              subtitle: 'Enhance border separation and typographic luminance across studios',
              icon: <Contrast className="w-4 h-4 text-indigo-600 dark:text-indigo-400" />,
              run: () => {
                onToggleHighContrast();
                onClose();
              },
            },
          ]
        : []),
      ...(onOpenAbout
        ? [
            {
              id: 'sys-about',
              group: 'System & Languages' as const,
              title: 'About SmartOffice+',
              subtitle: 'Work Smarter. Create More. Achieve Greater. · Brand & Version Info',
              icon: <SmartOfficeSymbol className="w-4 h-4" uid="cmd-about" />,
              run: () => {
                onOpenAbout();
                onClose();
              },
            },
          ]
        : []),
      ...LOCALE_META.map((loc) => ({
        id: `lang-${loc.code}`,
        group: 'System & Languages' as const,
        title: `Language: ${loc.nativeName} (${loc.label})`,
        subtitle: `${loc.dir.toUpperCase()} layout direction${locale === loc.code ? ' · Active' : ''}`,
        icon: <Globe className="w-4 h-4 text-blue-600" />,
        run: () => {
          onChangeLocale(loc.code);
          onClose();
        },
      })),
    ];

    return [...studioItems, ...docItems, ...createItems, ...sysItems];
  }, [documents, offlineAi, darkMode, highContrast, locale, onOpenDoc, onNavigate, onCreateDoc, onOpenAbout, onToggleOfflineAi, onToggleDarkMode, onToggleHighContrast, onChangeLocale, onClose]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return allItems.slice(0, 18);
    return allItems.filter(
      (item) =>
        item.title.toLowerCase().includes(q) ||
        item.subtitle.toLowerCase().includes(q) ||
        item.group.toLowerCase().includes(q)
    );
  }, [allItems, query]);

  useEffect(() => {
    setSelectedIndex(0);
  }, [query]);

  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-950/50 backdrop-blur-[1px] flex items-start justify-center pt-[10vh] px-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Universal Command Palette"
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-2xl rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xl overflow-hidden"
      >
        <div className="flex items-center gap-3 px-4 py-3 border-b border-slate-200 dark:border-slate-800">
          <Search className="w-4 h-4 text-slate-400 shrink-0" />
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Escape') {
                e.preventDefault();
                onClose();
              } else if (e.key === 'ArrowDown') {
                e.preventDefault();
                setSelectedIndex((i) => Math.min(filtered.length - 1, i + 1));
              } else if (e.key === 'ArrowUp') {
                e.preventDefault();
                setSelectedIndex((i) => Math.max(0, i - 1));
              } else if (e.key === 'Enter' && filtered[selectedIndex]) {
                e.preventDefault();
                filtered[selectedIndex].run();
              }
            }}
            placeholder="Jump to document, Enterprise Studio, create action, language, or offline AI..."
            className="flex-1 bg-transparent text-sm text-slate-900 dark:text-slate-100 outline-none placeholder:text-slate-400"
          />
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
            aria-label="Close command palette"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="max-h-[58vh] overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
          {filtered.length === 0 ? (
            <div className="px-4 py-8 text-center text-xs text-slate-400">
              No matching workspace documents, studios, or commands.
            </div>
          ) : (
            filtered.map((item, idx) => {
              const active = idx === selectedIndex;
              return (
                <button
                  key={item.id}
                  type="button"
                  onMouseEnter={() => setSelectedIndex(idx)}
                  onClick={item.run}
                  className={`w-full px-4 py-2.5 flex items-center justify-between gap-3 text-start transition-colors ${
                    active ? 'bg-blue-50 dark:bg-blue-950/40' : 'hover:bg-slate-50 dark:hover:bg-slate-800/40'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    <div className="shrink-0">{item.icon}</div>
                    <div className="min-w-0">
                      <div className="text-xs font-semibold text-slate-900 dark:text-slate-100 truncate">
                        {item.title}
                      </div>
                      <div className="text-[11px] text-slate-500 dark:text-slate-400 truncate">
                        {item.subtitle}
                      </div>
                    </div>
                  </div>
                  <span className="text-[11px] text-slate-400 whitespace-nowrap shrink-0">{item.group}</span>
                </button>
              );
            })
          )}
        </div>

        <div className="px-4 py-2 border-t border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 flex items-center justify-between text-[11px] text-slate-500">
          <span>Arrows to navigate · Enter to execute · Esc to close</span>
          <span className="font-mono-tabular">
            Mode: {offlineAi ? 'Offline Private' : 'Cloud Hybrid'} · Locale: {locale.toUpperCase()}
          </span>
        </div>
      </div>
    </div>
  );
};
