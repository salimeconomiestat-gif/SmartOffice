import React, { useRef, useState } from 'react';
import {
  FileText,
  Table2,
  Presentation,
  FileType2,
  Code2,
  Star,
  Trash2,
  Upload,
  Search,
  Plus,
} from 'lucide-react';
import type { DocModuleType, DocumentSummary } from '../types/office';
import type { TranslationStrings } from '../i18n/translations';
import { SmartIcon, SmartModuleBadge, SmartOfficeSymbol } from './SmartIcons';

interface WorkspaceDashboardProps {
  documents: DocumentSummary[];
  searchQuery: string;
  onSearchChange: (q: string) => void;
  onOpenDoc: (id: string) => void;
  onCreateDoc: (type: DocModuleType, title?: string, templateKey?: string) => void;
  onToggleFavorite: (doc: DocumentSummary) => void;
  onDeleteDoc: (id: string) => void;
  onImportFiles: (files: FileList) => void;
  t: TranslationStrings;
}

const TYPE_LABEL: Record<DocModuleType, string> = {
  docx: 'Smart Writer (.docx)',
  xlsx: 'Smart Sheets (.xlsx)',
  pptx: 'Smart Slides (.pptx)',
  pdf: 'Smart PDF (.pdf)',
  md: 'Markdown / HTML',
};

function TypeIcon({ type }: { type: DocModuleType }) {
  if (type === 'docx') return <SmartIcon name="writer" className="w-4 h-4 text-[#1677FF] dark:text-[#16C8F4]" />;
  if (type === 'xlsx') return <SmartIcon name="sheets" className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />;
  if (type === 'pptx') return <SmartIcon name="slides" className="w-4 h-4 text-orange-600 dark:text-orange-400" />;
  if (type === 'pdf') return <SmartIcon name="pdf" className="w-4 h-4 text-red-600 dark:text-red-400" />;
  return <Code2 className="w-4 h-4 text-slate-600 dark:text-slate-300" />;
}

export const WorkspaceDashboard: React.FC<WorkspaceDashboardProps> = ({
  documents,
  searchQuery,
  onSearchChange,
  onOpenDoc,
  onCreateDoc,
  onToggleFavorite,
  onDeleteDoc,
  onImportFiles,
  t,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [filterType, setFilterType] = useState<'all' | DocModuleType>('all');
  const [isDragging, setIsDragging] = useState(false);

  const visibleDocs = documents.filter((d) => (filterType === 'all' ? true : d.type === filterType));

  const templates: Array<{ title: string; subtitle: string; type: DocModuleType; key: string }> = [
    {
      title: 'Executive Strategy Memo',
      subtitle: 'Structured DOCX with metrics table',
      type: 'docx',
      key: 'exec-memo',
    },
    {
      title: 'Financial Budget Ledger',
      subtitle: 'XLSX with SUM, IF & variance formulas',
      type: 'xlsx',
      key: 'budget-ledger',
    },
    {
      title: 'Board Pitch Presentation',
      subtitle: '16:9 PPTX with chart & roadmap slides',
      type: 'pptx',
      key: 'board-pitch',
    },
    {
      title: 'Technical RFC Specification',
      subtitle: 'Markdown doc with live HTML preview',
      type: 'md',
      key: 'tech-rfc',
    },
  ];

  return (
    <div
      className="flex-1 overflow-y-auto p-6 md:p-10 bg-slate-50/70 dark:bg-slate-950"
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={() => setIsDragging(false)}
      onDrop={(e) => {
        e.preventDefault();
        setIsDragging(false);
        if (e.dataTransfer.files?.length) onImportFiles(e.dataTransfer.files);
      }}
    >
      <div className="max-w-6xl mx-auto space-y-10">
        {/* Hero Action Row */}
        <div className="flex flex-col md:flex-row md:items-end justify-between gap-6 border-b border-slate-200 dark:border-slate-800 pb-8">
          <div className="flex items-start gap-4 max-w-2xl">
            <SmartOfficeSymbol className="w-12 h-12 shrink-0 mt-0.5" uid="dash-hero" />
            <div className="space-y-1.5">
              <h1 className="text-2xl md:text-3xl font-bold tracking-tight text-[#07152F] dark:text-white text-balance">
                <span>Smart</span>
                <span className="text-[#E59A1A] dark:text-[#F5B942]">Office+</span>{' '}
                <span className="font-semibold text-slate-600 dark:text-slate-300 text-xl md:text-2xl">Workspace</span>
              </h1>
              <p className="text-xs font-semibold text-[#1677FF] dark:text-[#16C8F4]">
                Work Smarter. Create More. Achieve Greater. — The Next-Generation Intelligent Office Suite.
              </p>
              <p className="text-sm text-slate-600 dark:text-slate-400 leading-relaxed">
                Local-first SQLite workspace with FTS5 full-text search across Smart Writer, Smart Sheets, Smart Slides, Smart PDF, Econometrics, and GIS Lab.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".docx,.xlsx,.csv,.pptx,.pdf,.md,.html,.txt"
              onChange={(e) => {
                if (e.target.files?.length) onImportFiles(e.target.files);
                e.target.value = '';
              }}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="px-4 py-2 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1.5 whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              {t.importFile}
            </button>
            <button
              type="button"
              onClick={() => onCreateDoc('docx')}
              className="px-4 py-2 text-xs font-medium rounded-md bg-slate-900 dark:bg-blue-600 text-white hover:bg-slate-800 dark:hover:bg-blue-500 flex items-center gap-1.5 whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              {t.newDocument}
            </button>
          </div>
        </div>

        {/* Drag & Drop Banner */}
        {isDragging && (
          <div className="p-6 rounded-lg border-2 border-dashed border-blue-500 bg-blue-50/70 dark:bg-blue-950/30 text-center text-sm font-medium text-blue-700 dark:text-blue-300">
            Drop DOCX, XLSX, CSV, PPTX, PDF, Markdown, or HTML files to import into your local workspace.
          </div>
        )}

        {/* Quick Create & Templates */}
        <section className="space-y-4">
          <div className="flex items-center justify-between">
            <h2 className="text-sm font-semibold text-slate-900 dark:text-white">Create &amp; Templates</h2>
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <button
                type="button"
                onClick={() => onCreateDoc('xlsx')}
                className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                + {t.newSpreadsheet}
              </button>
              <button
                type="button"
                onClick={() => onCreateDoc('pptx')}
                className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                + {t.newPresentation}
              </button>
              <button
                type="button"
                onClick={() => onCreateDoc('md')}
                className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                + {t.newMarkdown}
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            {templates.map((tpl) => {
              const badgeName =
                tpl.type === 'docx'
                  ? 'writer'
                  : tpl.type === 'xlsx'
                  ? 'sheets'
                  : tpl.type === 'pptx'
                  ? 'slides'
                  : 'fileIntelligence';
              return (
                <button
                  key={tpl.key}
                  type="button"
                  onClick={() => onCreateDoc(tpl.type, tpl.title, tpl.key)}
                  className="text-start p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-[#1677FF] transition-colors flex flex-col justify-between gap-3"
                >
                  <div className="flex items-center justify-between">
                    <SmartModuleBadge name={badgeName} size="sm" />
                    <span className="text-[11px] text-slate-400">{TYPE_LABEL[tpl.type]}</span>
                  </div>
                  <div>
                    <div className="text-sm font-semibold text-slate-900 dark:text-white">{tpl.title}</div>
                    <div className="text-xs text-slate-500 dark:text-slate-400 mt-1">{tpl.subtitle}</div>
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {/* Workspace Files Table & FTS5 Search */}
        <section className="space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-center gap-1 p-1 bg-slate-200/70 dark:bg-slate-900 rounded-md overflow-x-auto">
              {(['all', 'docx', 'xlsx', 'pptx', 'pdf', 'md'] as const).map((tab) => (
                <button
                  key={tab}
                  type="button"
                  onClick={() => setFilterType(tab)}
                  className={`px-3 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                    filterType === tab
                      ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-xs'
                      : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                  }`}
                >
                  {tab === 'all' ? t.allFiles : tab.toUpperCase()}
                </button>
              ))}
            </div>

            <div className="relative w-full sm:w-72">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => onSearchChange(e.target.value)}
                placeholder={t.searchPlaceholder}
                className="w-full h-8 pl-8 pr-3 text-xs rounded-md border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 outline-none focus:border-blue-500"
              />
            </div>
          </div>

          <div className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
            {visibleDocs.length === 0 ? (
              <div className="p-10 text-center text-xs text-slate-500 dark:text-slate-400">
                No matching documents found. Create a new file or drop an Office document here to import.
              </div>
            ) : (
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="border-b border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/40 text-slate-500 dark:text-slate-400">
                    <th className="py-2.5 px-4 font-medium">Name</th>
                    <th className="py-2.5 px-4 font-medium hidden sm:table-cell">Format</th>
                    <th className="py-2.5 px-4 font-medium hidden md:table-cell">Folder</th>
                    <th className="py-2.5 px-4 font-medium text-right hidden md:table-cell">Words</th>
                    <th className="py-2.5 px-4 font-medium text-right">Updated</th>
                    <th className="py-2.5 px-4 font-medium text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {visibleDocs.map((doc) => (
                    <tr
                      key={doc.id}
                      onClick={() => onOpenDoc(doc.id)}
                      className="hover:bg-slate-50 dark:hover:bg-slate-800/60 cursor-pointer transition-colors"
                    >
                      <td className="py-3 px-4">
                        <div className="flex items-center gap-2.5">
                          <TypeIcon type={doc.type} />
                          <div>
                            <div className="font-medium text-slate-900 dark:text-white">{doc.title}</div>
                            {doc.snippet && (
                              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5 line-clamp-1">
                                {doc.snippet}
                              </div>
                            )}
                          </div>
                        </div>
                      </td>
                      <td className="py-3 px-4 text-slate-500 dark:text-slate-400 hidden sm:table-cell">
                        {TYPE_LABEL[doc.type]}
                      </td>
                      <td className="py-3 px-4 text-slate-500 dark:text-slate-400 hidden md:table-cell">
                        {doc.folder}
                      </td>
                      <td className="py-3 px-4 text-right font-mono-tabular text-slate-500 dark:text-slate-400 hidden md:table-cell">
                        {doc.wordCount.toLocaleString()}
                      </td>
                      <td className="py-3 px-4 text-right font-mono-tabular text-slate-500 dark:text-slate-400">
                        {new Date(doc.updatedAt).toLocaleDateString()}
                      </td>
                      <td className="py-3 px-4 text-right">
                        <div className="inline-flex items-center gap-1" onClick={(e) => e.stopPropagation()}>
                          <button
                            type="button"
                            onClick={() => onToggleFavorite(doc)}
                            className={`p-1.5 rounded hover:bg-slate-200/70 dark:hover:bg-slate-700 ${
                              doc.isFavorite ? 'text-amber-500' : 'text-slate-400'
                            }`}
                            title="Toggle favorite"
                          >
                            <Star className="w-3.5 h-3.5" fill={doc.isFavorite ? 'currentColor' : 'none'} />
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteDoc(doc.id)}
                            className="p-1.5 rounded text-slate-400 hover:text-red-600 hover:bg-slate-200/70 dark:hover:bg-slate-700"
                            title="Delete"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </section>

        <footer className="pt-4 border-t border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500 dark:text-slate-400">
          <span>SmartOffice+ — Work Smarter. Create More. Achieve Greater.</span>
          <span className="font-semibold text-slate-700 dark:text-slate-300">Developed by Slimani Salim</span>
        </footer>
      </div>
    </div>
  );
};
