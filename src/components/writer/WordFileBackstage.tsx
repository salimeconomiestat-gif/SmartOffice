import React, { useEffect, useState } from 'react';
import {
  ArrowLeft,
  Home,
  FilePlus2,
  FolderOpen,
  Info,
  Save,
  FileDown,
  History,
  Printer,
  Share2,
  Download,
  XCircle,
  UserCircle2,
  Settings,
  FileText,
  FileUp,
  Lock,
  Unlock,
  Check,
  Copy,
  ShieldCheck,
  Sparkles,
  Clock,
} from 'lucide-react';
import type { DocumentSummary, DocumentVersion, DocxContent } from '../../types/office';
import {
  exportDocxFile,
  exportTextPdfFile,
  exportHtmlDocumentFile,
  exportMarkdownFile,
  exportTxtFile,
  exportBibtexFile,
  exportRisFile,
} from '../../engines/officeExport';

export type FileBackstageSection =
  | 'home'
  | 'new'
  | 'open'
  | 'info'
  | 'save'
  | 'save-as'
  | 'history'
  | 'print'
  | 'share'
  | 'export'
  | 'close'
  | 'account'
  | 'options';

interface WordFileBackstageProps {
  open: boolean;
  docId: string;
  title: string;
  content: DocxContent;
  plainText: string;
  wordCount: number;
  pageCount: number;
  documents: DocumentSummary[];
  autoSave: boolean;
  dirtySinceSave: boolean;
  highlightMergeFields: boolean;
  onCloseBackstage: () => void;
  onChangeContent: (next: DocxContent) => void;
  onChangeTitle?: (nextTitle: string) => void;
  onToggleAutoSave: (next: boolean) => void;
  onToggleHighlightMergeFields: (next: boolean) => void;
  onSaveNow: () => void;
  onSaveAsCopy?: (newTitle: string) => Promise<void>;
  onCreateNewDoc?: (templateKey?: string, customTitle?: string) => Promise<void>;
  onOpenDocument?: (id: string) => Promise<void>;
  onCloseDocument?: () => void;
  onTriggerImportFile: () => void;
  onApplyAcademicTemplate: (tpl: 'research' | 'thesis' | 'syllabus' | 'prisma' | 'contract') => void;
  onRestoreVersionContent: (next: DocxContent) => void;
  onOpenAccessibility: () => void;
  onStatusNote: (msg: string) => void;
}

export const WordFileBackstage: React.FC<WordFileBackstageProps> = ({
  open,
  docId,
  title,
  content,
  plainText,
  wordCount,
  pageCount,
  documents,
  autoSave,
  dirtySinceSave,
  highlightMergeFields,
  onCloseBackstage,
  onChangeContent,
  onChangeTitle,
  onToggleAutoSave,
  onToggleHighlightMergeFields,
  onSaveNow,
  onSaveAsCopy,
  onCreateNewDoc,
  onOpenDocument,
  onCloseDocument,
  onTriggerImportFile,
  onApplyAcademicTemplate,
  onRestoreVersionContent,
  onOpenAccessibility,
  onStatusNote,
}) => {
  const [section, setSection] = useState<FileBackstageSection>('home');
  const [newTitleDraft, setNewTitleDraft] = useState('');
  const [saveAsTitle, setSaveAsTitle] = useState(`${title} (Copy)`);
  const [openSearch, setOpenSearch] = useState('');
  const [versions, setVersions] = useState<DocumentVersion[]>([]);
  const [loadingVersions, setLoadingVersions] = useState(false);
  const [copiedShare, setCopiedShare] = useState(false);
  const [busyAction, setBusyAction] = useState(false);

  useEffect(() => {
    if (open) {
      setSaveAsTitle(`${title} (Copy)`);
    }
  }, [open, title]);

  useEffect(() => {
    if (!open || section !== 'history' || !docId) return;
    let active = true;
    setLoadingVersions(true);
    fetch(`/api/documents/${encodeURIComponent(docId)}/versions`)
      .then((res) => (res.ok ? res.json() : { versions: [] }))
      .then((data) => {
        if (active) setVersions(data.versions || []);
      })
      .catch(() => {
        if (active) setVersions([]);
      })
      .finally(() => {
        if (active) setLoadingVersions(false);
      });
    return () => {
      active = false;
    };
  }, [open, section, docId]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onCloseBackstage();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onCloseBackstage]);

  if (!open) return null;

  const filteredDocs = documents.filter((d) =>
    d.title.toLowerCase().includes(openSearch.trim().toLowerCase())
  );
  const recentWordDocs = documents.filter((d) => d.type === 'docx').slice(0, 8);

  const navButtonClass = (active: boolean) =>
    `w-full flex items-center gap-3 px-4 py-2 text-[12.5px] text-start transition-colors relative ${
      active
        ? 'bg-white dark:bg-slate-800 text-blue-700 dark:text-blue-300 font-semibold'
        : 'text-slate-700 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800/70'
    }`;

  const renderActiveBar = (id: FileBackstageSection) =>
    section === id ? (
      <span className="absolute start-0 top-1.5 bottom-1.5 w-1 rounded-e bg-blue-600" />
    ) : null;

  const handleSaveAsSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const target = saveAsTitle.trim();
    if (!target) return;
    setBusyAction(true);
    try {
      if (onSaveAsCopy) {
        await onSaveAsCopy(target);
        onStatusNote(`Saved copy as "${target}".`);
        onCloseBackstage();
      } else {
        await exportDocxFile(target, content);
        onStatusNote(`Exported "${target}.docx".`);
      }
    } finally {
      setBusyAction(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex bg-white dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      {/* Left Word Backstage Rail */}
      <aside className="w-48 shrink-0 bg-[#f3f3f3] dark:bg-slate-900 border-e border-slate-200 dark:border-slate-800 flex flex-col justify-between py-3 overflow-y-auto select-none">
        <div>
          <div className="px-4 pb-3">
            <button
              type="button"
              onClick={onCloseBackstage}
              className="w-8 h-8 rounded-full border border-slate-400/70 dark:border-slate-600 flex items-center justify-center text-slate-700 dark:text-slate-200 hover:bg-slate-200 dark:hover:bg-slate-800 transition-colors"
              title="Back to Document (Esc)"
            >
              <ArrowLeft className="w-4 h-4" />
            </button>
          </div>

          <button type="button" onClick={() => setSection('home')} className={navButtonClass(section === 'home')}>
            {renderActiveBar('home')}
            <Home className="w-4 h-4 shrink-0" />
            <span>Home</span>
          </button>

          <button type="button" onClick={() => setSection('new')} className={navButtonClass(section === 'new')}>
            {renderActiveBar('new')}
            <FilePlus2 className="w-4 h-4 shrink-0" />
            <span>New</span>
          </button>

          <button type="button" onClick={() => setSection('open')} className={navButtonClass(section === 'open')}>
            {renderActiveBar('open')}
            <FolderOpen className="w-4 h-4 shrink-0" />
            <span>Open</span>
          </button>

          <div className="my-2 mx-4 border-t border-slate-300 dark:border-slate-700" />

          <button type="button" onClick={() => setSection('info')} className={navButtonClass(section === 'info')}>
            {renderActiveBar('info')}
            <span className="ps-7">Info</span>
          </button>

          <button
            type="button"
            onClick={() => {
              setSection('save');
              onSaveNow();
            }}
            className={navButtonClass(section === 'save')}
          >
            {renderActiveBar('save')}
            <span className="ps-7">Save</span>
          </button>

          <button type="button" onClick={() => setSection('save-as')} className={navButtonClass(section === 'save-as')}>
            {renderActiveBar('save-as')}
            <span className="ps-7">Save As</span>
          </button>

          <button type="button" onClick={() => setSection('history')} className={navButtonClass(section === 'history')}>
            {renderActiveBar('history')}
            <span className="ps-7">History</span>
          </button>

          <button type="button" onClick={() => setSection('print')} className={navButtonClass(section === 'print')}>
            {renderActiveBar('print')}
            <span className="ps-7">Print</span>
          </button>

          <button type="button" onClick={() => setSection('share')} className={navButtonClass(section === 'share')}>
            {renderActiveBar('share')}
            <span className="ps-7">Share</span>
          </button>

          <button type="button" onClick={() => setSection('export')} className={navButtonClass(section === 'export')}>
            {renderActiveBar('export')}
            <span className="ps-7">Export</span>
          </button>

          <button
            type="button"
            onClick={() => {
              if (onCloseDocument) {
                onSaveNow();
                onCloseBackstage();
                onCloseDocument();
              } else {
                setSection('close');
              }
            }}
            className={navButtonClass(section === 'close')}
          >
            {renderActiveBar('close')}
            <span className="ps-7">Close</span>
          </button>

          <div className="my-2 mx-4 border-t border-slate-300 dark:border-slate-700" />

          <button type="button" onClick={() => setSection('account')} className={navButtonClass(section === 'account')}>
            {renderActiveBar('account')}
            <span className="ps-7">Account</span>
          </button>

          <button type="button" onClick={() => setSection('options')} className={navButtonClass(section === 'options')}>
            {renderActiveBar('options')}
            <span className="ps-7">Options</span>
          </button>
        </div>

        <div className="px-4 pt-3 text-[10.5px] text-slate-400 truncate" title={title}>
          {title}
        </div>
      </aside>

      {/* Main Content Area */}
      <main className="flex-1 overflow-y-auto p-6 md:p-10 bg-white dark:bg-slate-950">
        {section === 'home' && (
          <div className="max-w-4xl space-y-6">
            <div>
              <h2 className="text-xl font-semibold">Home</h2>
              <p className="text-xs text-slate-500 mt-1">Start a new document or open a recent file from your workspace.</p>
            </div>

            <div>
              <div className="text-xs font-semibold uppercase tracking-wide text-slate-500 mb-2.5">New</div>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <button
                  type="button"
                  onClick={async () => {
                    if (onCreateNewDoc) {
                      await onCreateNewDoc(undefined, 'Untitled Document');
                      onCloseBackstage();
                    } else {
                      onChangeContent({ ...content, html: '<p><br/></p>' });
                      onCloseBackstage();
                    }
                  }}
                  className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start space-y-2 bg-slate-50/60 dark:bg-slate-900"
                >
                  <div className="h-20 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-700 flex items-center justify-center">
                    <FilePlus2 className="w-6 h-6 text-blue-600" />
                  </div>
                  <div className="text-xs font-semibold">Blank Document</div>
                </button>

                <button
                  type="button"
                  onClick={async () => {
                    if (onCreateNewDoc) {
                      await onCreateNewDoc('exec-memo', 'Executive Memorandum');
                      onCloseBackstage();
                    } else {
                      onApplyAcademicTemplate('contract');
                      onCloseBackstage();
                    }
                  }}
                  className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start space-y-2 bg-slate-50/60 dark:bg-slate-900"
                >
                  <div className="h-20 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-700 flex items-center justify-center">
                    <FileText className="w-6 h-6 text-indigo-600" />
                  </div>
                  <div className="text-xs font-semibold">Executive Memo</div>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    onApplyAcademicTemplate('research');
                    onCloseBackstage();
                  }}
                  className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start space-y-2 bg-slate-50/60 dark:bg-slate-900"
                >
                  <div className="h-20 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-700 flex items-center justify-center">
                    <Sparkles className="w-6 h-6 text-emerald-600" />
                  </div>
                  <div className="text-xs font-semibold">IMRAD Manuscript</div>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    onTriggerImportFile();
                    onCloseBackstage();
                  }}
                  className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start space-y-2 bg-slate-50/60 dark:bg-slate-900"
                >
                  <div className="h-20 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-700 flex items-center justify-center">
                    <FileUp className="w-6 h-6 text-amber-600" />
                  </div>
                  <div className="text-xs font-semibold">Import DOCX / MD</div>
                </button>
              </div>
            </div>

            <div>
              <div className="text-xs font-semibold uppercase tracking-wide text-slate-500 mb-2">Recent Documents</div>
              <div className="border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
                {recentWordDocs.map((d) => (
                  <button
                    key={d.id}
                    type="button"
                    onClick={async () => {
                      if (onOpenDocument) {
                        await onOpenDocument(d.id);
                        onCloseBackstage();
                      }
                    }}
                    className="w-full px-4 py-2.5 flex items-center justify-between text-xs hover:bg-slate-50 dark:hover:bg-slate-900 text-start"
                  >
                    <span className="flex items-center gap-2.5 font-medium">
                      <FileText className="w-4 h-4 text-blue-600" />
                      <span>{d.title}</span>
                      {d.id === docId && (
                        <span className="px-1.5 py-0.5 rounded bg-blue-50 text-blue-700 text-[10px]">Active</span>
                      )}
                    </span>
                    <span className="text-slate-400">{new Date(d.updatedAt).toLocaleDateString()}</span>
                  </button>
                ))}
              </div>
            </div>
          </div>
        )}

        {section === 'new' && (
          <div className="max-w-4xl space-y-5">
            <div>
              <h2 className="text-xl font-semibold">New Document</h2>
              <p className="text-xs text-slate-500 mt-1">Create a brand new document or apply a structured publishing template.</p>
            </div>
            <div className="flex items-center gap-2 max-w-md">
              <input
                type="text"
                value={newTitleDraft}
                onChange={(e) => setNewTitleDraft(e.target.value)}
                placeholder="Optional document title..."
                className="flex-1 h-8 px-3 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900"
              />
              <button
                type="button"
                onClick={async () => {
                  if (onCreateNewDoc) {
                    await onCreateNewDoc(undefined, newTitleDraft.trim() || undefined);
                    onCloseBackstage();
                  }
                }}
                className="h-8 px-4 rounded bg-blue-600 text-white text-xs font-medium"
              >
                Create Blank
              </button>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
              {(
                [
                  { key: 'research', label: 'IMRAD Research Paper', desc: 'Structured abstract, literature table, methodology & declarations.' },
                  { key: 'prisma', label: 'PRISMA 2020 Review', desc: 'Systematic review protocol, Boolean queries & eligibility criteria.' },
                  { key: 'syllabus', label: 'Course Syllabus', desc: 'Academic LMD/ABET weekly schedule, CLOs & grading rubric.' },
                  { key: 'thesis', label: 'Thesis Chapter', desc: 'Chapter layout with empirical review and conceptual model.' },
                  { key: 'contract', label: 'Enterprise Agreement', desc: 'Formal services scope, governance & signature lines.' },
                ] as const
              ).map((item) => (
                <button
                  key={item.key}
                  type="button"
                  onClick={() => {
                    onApplyAcademicTemplate(item.key);
                    onCloseBackstage();
                  }}
                  className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start space-y-1.5 bg-slate-50/50 dark:bg-slate-900"
                >
                  <div className="font-semibold text-sm">{item.label}</div>
                  <p className="text-slate-500 text-[11px]">{item.desc}</p>
                </button>
              ))}
            </div>
          </div>
        )}

        {section === 'open' && (
          <div className="max-w-3xl space-y-4">
            <div className="flex items-center justify-between gap-3">
              <h2 className="text-xl font-semibold">Open</h2>
              <button
                type="button"
                onClick={() => {
                  onTriggerImportFile();
                  onCloseBackstage();
                }}
                className="px-3 py-1.5 rounded bg-blue-600 text-white text-xs font-medium flex items-center gap-1.5"
              >
                <FileUp className="w-3.5 h-3.5" />
                Browse Local File (.docx, .md, .txt, .html)
              </button>
            </div>
            <input
              type="text"
              value={openSearch}
              onChange={(e) => setOpenSearch(e.target.value)}
              placeholder="Search workspace documents..."
              className="w-full h-9 px-3 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900"
            />
            <div className="border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
              {filteredDocs.map((d) => (
                <button
                  key={d.id}
                  type="button"
                  onClick={async () => {
                    if (onOpenDocument) {
                      await onOpenDocument(d.id);
                      onCloseBackstage();
                    }
                  }}
                  className="w-full px-4 py-2.5 flex items-center justify-between text-xs hover:bg-slate-50 dark:hover:bg-slate-900 text-start"
                >
                  <span className="flex items-center gap-2.5 font-medium">
                    <FileText className="w-4 h-4 text-blue-600" />
                    <span>{d.title}</span>
                    <span className="px-1.5 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-[10px] uppercase text-slate-500">
                      {d.type}
                    </span>
                  </span>
                  <span className="text-slate-400">{new Date(d.updatedAt).toLocaleString()}</span>
                </button>
              ))}
            </div>
          </div>
        )}

        {section === 'info' && (
          <div className="max-w-3xl space-y-5 text-xs">
            <h2 className="text-xl font-semibold">Info — {title}</h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-3">
                <div className="flex items-center justify-between">
                  <div className="font-semibold text-sm flex items-center gap-2">
                    {content.isProtected ? <Lock className="w-4 h-4 text-amber-600" /> : <Unlock className="w-4 h-4 text-emerald-600" />}
                    Protect Document
                  </div>
                  <button
                    type="button"
                    onClick={() => onChangeContent({ ...content, isProtected: !content.isProtected })}
                    className={`px-3 py-1 rounded font-medium ${
                      content.isProtected
                        ? 'bg-amber-600 text-white'
                        : 'border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    {content.isProtected ? 'Unlock Editing' : 'Mark Read-Only'}
                  </button>
                </div>
                <p className="text-slate-500">
                  Control whether others can edit text, track changes, or insert merge fields.
                </p>

                <div className="pt-2 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between">
                  <div className="font-semibold text-sm flex items-center gap-2">
                    <ShieldCheck className="w-4 h-4 text-blue-600" />
                    Inspect Document
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onCloseBackstage();
                      onOpenAccessibility();
                    }}
                    className="px-3 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium"
                  >
                    Check Accessibility
                  </button>
                </div>
              </div>

              <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-2.5">
                <div className="font-semibold text-sm">Properties</div>
                <div className="flex justify-between py-1 border-b border-slate-100 dark:border-slate-800">
                  <span className="text-slate-500">Pages</span>
                  <span className="font-medium">{pageCount}</span>
                </div>
                <div className="flex justify-between py-1 border-b border-slate-100 dark:border-slate-800">
                  <span className="text-slate-500">Words</span>
                  <span className="font-medium">{wordCount}</span>
                </div>
                <div className="flex justify-between py-1 border-b border-slate-100 dark:border-slate-800">
                  <span className="text-slate-500">Page Layout</span>
                  <span className="font-medium">
                    {content.pageSize || 'A4'} · {content.orientation === 'landscape' ? 'Landscape' : 'Portrait'} · {content.margins}
                  </span>
                </div>
                <div className="pt-1 space-y-2">
                  <div>
                    <label className="block text-slate-500 mb-1">Author</label>
                    <input
                      type="text"
                      value={content.author || ''}
                      onChange={(e) => onChangeContent({ ...content, author: e.target.value })}
                      placeholder="Author name..."
                      className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900"
                    />
                  </div>
                  <div>
                    <label className="block text-slate-500 mb-1">Subject</label>
                    <input
                      type="text"
                      value={content.subject || ''}
                      onChange={(e) => onChangeContent({ ...content, subject: e.target.value })}
                      placeholder="Document subject..."
                      className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900"
                    />
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}

        {section === 'save' && (
          <div className="max-w-lg space-y-4 text-xs">
            <h2 className="text-xl font-semibold">Save</h2>
            <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-3">
              <div className="flex items-center gap-2 text-emerald-600 font-medium">
                <Check className="w-4 h-4" />
                <span>{dirtySinceSave ? 'Changes queued — snapshot saved to workspace.' : 'All changes are saved in workspace storage.'}</span>
              </div>
              <button
                type="button"
                onClick={() => {
                  onSaveNow();
                  onCloseBackstage();
                }}
                className="px-4 py-2 rounded bg-blue-600 text-white font-medium flex items-center gap-2"
              >
                <Save className="w-4 h-4" />
                Save Checkpoint Now &amp; Return
              </button>
            </div>
          </div>
        )}

        {section === 'save-as' && (
          <div className="max-w-lg space-y-4 text-xs">
            <h2 className="text-xl font-semibold">Save As</h2>
            <form onSubmit={handleSaveAsSubmit} className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-3">
              <div>
                <label className="block font-medium mb-1">Document name</label>
                <input
                  type="text"
                  value={saveAsTitle}
                  onChange={(e) => setSaveAsTitle(e.target.value)}
                  className="w-full h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900"
                />
              </div>
              {onChangeTitle && (
                <button
                  type="button"
                  onClick={() => {
                    if (saveAsTitle.trim()) {
                      onChangeTitle(saveAsTitle.trim());
                      onStatusNote(`Renamed current document to "${saveAsTitle.trim()}".`);
                      onCloseBackstage();
                    }
                  }}
                  className="me-2 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium"
                >
                  Rename Current Document
                </button>
              )}
              <button
                type="submit"
                disabled={busyAction}
                className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium"
              >
                {busyAction ? 'Saving...' : 'Save as New Copy'}
              </button>
            </form>
          </div>
        )}

        {section === 'history' && (
          <div className="max-w-3xl space-y-4 text-xs">
            <div className="flex items-center justify-between">
              <div>
                <h2 className="text-xl font-semibold">Version History</h2>
                <p className="text-slate-500 mt-1">Inspect or restore saved checkpoints of this document.</p>
              </div>
              <button
                type="button"
                onClick={onSaveNow}
                className="px-3 py-1.5 rounded bg-blue-600 text-white font-medium flex items-center gap-1.5"
              >
                <History className="w-3.5 h-3.5" />
                Save Checkpoint
              </button>
            </div>
            {loadingVersions ? (
              <div className="text-slate-400 py-8">Loading version history...</div>
            ) : versions.length === 0 ? (
              <div className="p-6 rounded-lg border border-slate-200 dark:border-slate-800 text-slate-500 text-center">
                No saved version checkpoints yet. Click <strong>Save Checkpoint</strong> to create one.
              </div>
            ) : (
              <div className="border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
                {versions.map((v) => (
                  <div key={v.id} className="px-4 py-3 flex items-center justify-between gap-3">
                    <div>
                      <div className="font-semibold flex items-center gap-2">
                        <Clock className="w-3.5 h-3.5 text-blue-600" />
                        <span>{v.summary}</span>
                      </div>
                      <div className="text-[11px] text-slate-400 mt-0.5">
                        {new Date(v.createdAt).toLocaleString()}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        onRestoreVersionContent(v.content as DocxContent);
                        onStatusNote(`Restored checkpoint: ${v.summary}`);
                        onCloseBackstage();
                      }}
                      className="px-3 py-1 rounded border border-slate-200 dark:border-slate-700 hover:border-blue-500 font-medium"
                    >
                      Restore
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {section === 'print' && (
          <div className="max-w-lg space-y-4 text-xs">
            <h2 className="text-xl font-semibold">Print</h2>
            <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-3">
              <div className="flex justify-between">
                <span className="text-slate-500">Paper Size</span>
                <span className="font-semibold">{content.pageSize || 'A4'}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-500">Orientation</span>
                <span className="font-semibold capitalize">{content.orientation || 'portrait'}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-500">Margins</span>
                <span className="font-semibold capitalize">{content.margins}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-500">Total Pages</span>
                <span className="font-semibold">{pageCount}</span>
              </div>
              <div className="pt-2 flex gap-2">
                <button
                  type="button"
                  onClick={() => {
                    onCloseBackstage();
                    setTimeout(() => window.print(), 120);
                  }}
                  className="px-4 py-2 rounded bg-blue-600 text-white font-medium flex items-center gap-2"
                >
                  <Printer className="w-4 h-4" />
                  Print Now
                </button>
                <button
                  type="button"
                  onClick={() => exportTextPdfFile(title, plainText)}
                  className="px-4 py-2 rounded border border-slate-200 dark:border-slate-700 font-medium"
                >
                  Save as PDF
                </button>
              </div>
            </div>
          </div>
        )}

        {section === 'share' && (
          <div className="max-w-lg space-y-4 text-xs">
            <h2 className="text-xl font-semibold">Share</h2>
            <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-3">
              <p className="text-slate-500">
                Copy formatted document text to clipboard or export a clean standalone file to send via email.
              </p>
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => {
                    navigator.clipboard?.writeText(`${title}\n\n${plainText}`).catch(() => undefined);
                    setCopiedShare(true);
                    setTimeout(() => setCopiedShare(false), 2000);
                  }}
                  className="px-3.5 py-2 rounded bg-blue-600 text-white font-medium flex items-center gap-1.5"
                >
                  {copiedShare ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
                  {copiedShare ? 'Copied Document Text' : 'Copy Document Text'}
                </button>
                <button
                  type="button"
                  onClick={() => exportDocxFile(title, content)}
                  className="px-3.5 py-2 rounded border border-slate-200 dark:border-slate-700 font-medium flex items-center gap-1.5"
                >
                  <Share2 className="w-4 h-4" />
                  Attach as Word (.docx)
                </button>
              </div>
            </div>
          </div>
        )}

        {section === 'export' && (
          <div className="max-w-2xl space-y-4 text-xs">
            <h2 className="text-xl font-semibold">Export</h2>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <button
                type="button"
                onClick={() => exportDocxFile(title, content)}
                className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start flex items-center gap-3"
              >
                <Download className="w-5 h-5 text-blue-600 shrink-0" />
                <div>
                  <div className="font-semibold text-sm">Word Document (.docx)</div>
                  <div className="text-slate-500">Preserves OOXML styles, headers, tables &amp; page breaks</div>
                </div>
              </button>
              <button
                type="button"
                onClick={() => exportTextPdfFile(title, plainText)}
                className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start flex items-center gap-3"
              >
                <FileDown className="w-5 h-5 text-red-600 shrink-0" />
                <div>
                  <div className="font-semibold text-sm">Create PDF Document</div>
                  <div className="text-slate-500">Standard portable document format</div>
                </div>
              </button>
              <button
                type="button"
                onClick={() => exportHtmlDocumentFile(title, content)}
                className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start flex items-center gap-3"
              >
                <FileText className="w-5 h-5 text-emerald-600 shrink-0" />
                <div>
                  <div className="font-semibold text-sm">Web Page (.html)</div>
                  <div className="text-slate-500">Single standalone styled HTML file</div>
                </div>
              </button>
              <button
                type="button"
                onClick={() => exportMarkdownFile(title, content.html)}
                className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start flex items-center gap-3"
              >
                <FileText className="w-5 h-5 text-indigo-600 shrink-0" />
                <div>
                  <div className="font-semibold text-sm">Markdown (.md)</div>
                  <div className="text-slate-500">Clean Markdown structure</div>
                </div>
              </button>
              <button
                type="button"
                onClick={() => exportTxtFile(title, plainText)}
                className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start flex items-center gap-3"
              >
                <FileText className="w-5 h-5 text-slate-600 shrink-0" />
                <div>
                  <div className="font-semibold text-sm">Plain Text (.txt)</div>
                  <div className="text-slate-500">Unformatted UTF-8 plain text</div>
                </div>
              </button>
              <button
                type="button"
                onClick={() => {
                  const cits = content.citations || [];
                  if (cits.length) exportBibtexFile(title, cits);
                  else onStatusNote('Add citations first before exporting BibTeX.');
                }}
                className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start flex items-center gap-3"
              >
                <FileText className="w-5 h-5 text-amber-600 shrink-0" />
                <div>
                  <div className="font-semibold text-sm">BibTeX / RIS Citations</div>
                  <div className="text-slate-500">Export {content.citations?.length || 0} references</div>
                </div>
              </button>
              {(content.citations?.length || 0) > 0 && (
                <button
                  type="button"
                  onClick={() => exportRisFile(title, content.citations || [])}
                  className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 text-start flex items-center gap-3"
                >
                  <FileText className="w-5 h-5 text-purple-600 shrink-0" />
                  <div>
                    <div className="font-semibold text-sm">Export RIS (.ris)</div>
                    <div className="text-slate-500">Zotero / Mendeley / EndNote format</div>
                  </div>
                </button>
              )}
            </div>
          </div>
        )}

        {section === 'close' && (
          <div className="max-w-md space-y-4 text-xs">
            <h2 className="text-xl font-semibold">Close Document</h2>
            <p className="text-slate-500">Return to the workspace dashboard or close the active tab.</p>
            <button
              type="button"
              onClick={() => {
                onSaveNow();
                onCloseBackstage();
                onCloseDocument?.();
              }}
              className="px-4 py-2 rounded bg-red-600 text-white font-medium flex items-center gap-2"
            >
              <XCircle className="w-4 h-4" />
              Save &amp; Close Document
            </button>
          </div>
        )}

        {section === 'account' && (
          <div className="max-w-lg space-y-4 text-xs">
            <h2 className="text-xl font-semibold">Account</h2>
            <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 flex items-center gap-4">
              <UserCircle2 className="w-12 h-12 text-blue-600 shrink-0" />
              <div>
                <div className="font-semibold text-sm">{content.author || 'Workspace Author'}</div>
                <div className="text-slate-500">SmartOffice+ Local &amp; Cloud Publishing Suite</div>
                <div className="text-[11px] text-slate-600 dark:text-slate-400 font-medium mt-0.5">
                  Developed by Slimani Salim
                </div>
                <div className="text-[11px] text-emerald-600 mt-1">Status: Active Workspace Session</div>
              </div>
            </div>
          </div>
        )}

        {section === 'options' && (
          <div className="max-w-xl space-y-4 text-xs">
            <h2 className="text-xl font-semibold flex items-center gap-2">
              <Settings className="w-5 h-5 text-blue-600" />
              Word Options
            </h2>
            <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-3">
              <label className="flex items-center justify-between cursor-pointer">
                <span>AutoSave changes continuously</span>
                <input type="checkbox" checked={autoSave} onChange={(e) => onToggleAutoSave(e.target.checked)} />
              </label>
              <label className="flex items-center justify-between cursor-pointer">
                <span>Show Horizontal &amp; Vertical Rulers by default</span>
                <input
                  type="checkbox"
                  checked={content.showRuler !== false}
                  onChange={(e) => onChangeContent({ ...content, showRuler: e.target.checked })}
                />
              </label>
              <label className="flex items-center justify-between cursor-pointer">
                <span>Show Paragraph Marks (¶)</span>
                <input
                  type="checkbox"
                  checked={Boolean(content.showFormattingMarks)}
                  onChange={(e) => onChangeContent({ ...content, showFormattingMarks: e.target.checked })}
                />
              </label>
              <label className="flex items-center justify-between cursor-pointer">
                <span>Highlight Mail Merge Fields</span>
                <input
                  type="checkbox"
                  checked={highlightMergeFields}
                  onChange={(e) => onToggleHighlightMergeFields(e.target.checked)}
                />
              </label>
              <div className="flex items-center justify-between pt-2 border-t border-slate-100 dark:border-slate-800">
                <span>Text Direction</span>
                <select
                  value={content.direction}
                  onChange={(e) => onChangeContent({ ...content, direction: e.target.value as 'ltr' | 'rtl' })}
                  className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900"
                >
                  <option value="ltr">Left-to-Right (LTR)</option>
                  <option value="rtl">Right-to-Left (Arabic / RTL)</option>
                </select>
              </div>
              <div className="flex items-center justify-between">
                <span>Default Font Family</span>
                <select
                  value={content.fontFamily || 'serif'}
                  onChange={(e) => onChangeContent({ ...content, fontFamily: e.target.value as 'serif' | 'sans' | 'mono' })}
                  className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900"
                >
                  <option value="serif">Serif (Academic)</option>
                  <option value="sans">Sans-Serif (Modern)</option>
                  <option value="mono">Monospace (Technical)</option>
                </select>
              </div>
            </div>
          </div>
        )}
      </main>
    </div>
  );
};
