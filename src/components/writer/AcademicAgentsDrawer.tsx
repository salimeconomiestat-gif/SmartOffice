import React, { useEffect, useState } from 'react';
import DOMPurify from 'dompurify';
import {
  Sparkles,
  BookOpen,
  GraduationCap,
  ShieldCheck,
  X,
  Play,
  CheckCircle2,
  AlertTriangle,
  FilePlus2,
  Replace,
  ArrowDownToLine,
  Download,
  Award,
  Loader2,
  BookmarkPlus,
  Pin,
  PinOff,
} from 'lucide-react';
import type { DocxCitation, DocxContent } from '../../types/office';
import { exportBibtexFile, exportRisFile } from '../../engines/officeExport';

interface IndexedDatabaseProfile {
  id: string;
  name: string;
  arabicName: string;
  indexingTier: string;
  standards: string[];
  recommendedCitationStyle: 'APA' | 'IEEE' | 'Vancouver' | 'Chicago' | 'Harvard' | 'Springer';
  wordTargetRange: string;
  abstractStructure: string;
  description: string;
}

interface AcademicAgentDef {
  id: string;
  name: string;
  arabicName: string;
  category: 'Scientific Articles' | 'Courses & Textbooks' | 'Compliance & Review';
  badge: string;
  description: string;
  arabicDescription: string;
  outputProduct: string;
  defaultStructure: string[];
  samplePrompt: string;
}

interface AcademicRunResult {
  agentId: string;
  agentName: string;
  databaseId: string;
  databaseName: string;
  title: string;
  summary: string;
  direction: 'ltr' | 'rtl';
  html: string;
  keywords: string[];
  complianceChecklist: Array<{
    rule: string;
    status: 'met' | 'template_placeholder' | 'requires_author_input';
    note: string;
  }>;
  citations: Array<{
    key: string;
    authors: string;
    title: string;
    year: string;
    source: string;
    doi?: string;
    indexedIn?: string;
  }>;
  warnings: string[];
  agentSteps: string[];
  modelUsed: string;
  generatedAt: string;
}

interface AcademicAuditResult {
  databaseId: string;
  databaseName: string;
  overallScore: number;
  imradScore: number;
  methodologyScore: number;
  abstractScore: number;
  citationScore: number;
  verdict: 'Ready for Submission' | 'Minor Revision' | 'Major Revision' | 'High Desk-Reject Risk';
  summary: string;
  strengths: string[];
  findings: Array<{
    severity: 'critical' | 'major' | 'minor';
    section: string;
    issue: string;
    recommendation: string;
    fixPrompt: string;
  }>;
  modelUsed: string;
  auditedAt: string;
}

interface AcademicAgentsDrawerProps {
  open: boolean;
  initialMode?: 'agents' | 'audit';
  onClose: () => void;
  docId: string;
  title: string;
  content: DocxContent;
  aiModel: string;
  onReplaceDocument: (html: string, direction: 'ltr' | 'rtl', targetDatabase?: string, extraCitations?: DocxCitation[]) => void;
  onInsertAtCursor: (html: string) => void;
  onAppendHtml: (html: string, direction?: 'ltr' | 'rtl') => void;
  onMergeCitations: (citations: DocxCitation[]) => void;
  onApplyAiFix: (fixPrompt: string) => Promise<void>;
  pinned?: boolean;
  onTogglePin?: () => void;
}

export const AcademicAgentsDrawer: React.FC<AcademicAgentsDrawerProps> = ({
  open,
  initialMode = 'agents',
  onClose,
  docId,
  title,
  content,
  aiModel,
  onReplaceDocument,
  onInsertAtCursor,
  onAppendHtml,
  onMergeCitations,
  onApplyAiFix,
  pinned = false,
  onTogglePin,
}) => {
  const [mode, setMode] = useState<'agents' | 'audit'>(initialMode);
  const [agents, setAgents] = useState<AcademicAgentDef[]>([]);
  const [databases, setDatabases] = useState<IndexedDatabaseProfile[]>([]);
  const [categoryFilter, setCategoryFilter] = useState<'All' | 'Scientific Articles' | 'Courses & Textbooks' | 'Compliance & Review'>('All');

  const [selectedAgentId, setSelectedAgentId] = useState('imrad-article');
  const [databaseId, setDatabaseId] = useState(content.targetDatabase || 'scopus');
  const [language, setLanguage] = useState<'Auto' | 'Arabic' | 'English' | 'French'>('Auto');
  const [citationStyle, setCitationStyle] = useState<'APA' | 'IEEE' | 'Vancouver' | 'Chicago' | 'Harvard' | 'Springer'>('APA');
  const [depth, setDepth] = useState<'concise' | 'standard' | 'comprehensive'>('standard');
  const [discipline, setDiscipline] = useState('');
  const [prompt, setPrompt] = useState('');
  const [groundWithLibrary, setGroundWithLibrary] = useState(true);

  const [running, setRunning] = useState(false);
  const [auditing, setAuditing] = useState(false);
  const [fixingIdx, setFixingIdx] = useState<number | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [runResult, setRunResult] = useState<AcademicRunResult | null>(null);
  const [auditResult, setAuditResult] = useState<AcademicAuditResult | null>(null);

  useEffect(() => {
    setMode(initialMode);
  }, [initialMode]);

  useEffect(() => {
    if (!open || agents.length > 0) return;
    fetch('/api/ai/writer/academic-agents')
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (data?.agents) setAgents(data.agents);
        if (data?.databases) setDatabases(data.databases);
      })
      .catch(() => undefined);
  }, [open, agents.length]);

  if (!open) return null;

  const selectedAgent = agents.find((a) => a.id === selectedAgentId) || agents[0];
  const selectedDb = databases.find((d) => d.id === databaseId) || databases[0];
  const filteredAgents =
    categoryFilter === 'All' ? agents : agents.filter((a) => a.category === categoryFilter);

  const handleSelectDb = (nextId: string) => {
    setDatabaseId(nextId);
    const db = databases.find((d) => d.id === nextId);
    if (db) setCitationStyle(db.recommendedCitationStyle);
  };

  const handleRunAgent = async (e: React.FormEvent) => {
    e.preventDefault();
    setRunning(true);
    setError(null);
    try {
      const plain = content.html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
      const res = await fetch('/api/ai/writer/academic-run', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          agentId: selectedAgentId,
          databaseId,
          prompt: prompt.trim() || selectedAgent?.samplePrompt || '',
          language,
          citationStyle,
          depth,
          discipline,
          activeDocId: docId,
          activeDocTitle: title,
          activeDocText: plain,
          groundWithLibrary,
          model: aiModel,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Academic agent failed.');
      setRunResult(data as AcademicRunResult);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Academic agent failed.');
    } finally {
      setRunning(false);
    }
  };

  const handleRunAudit = async () => {
    setAuditing(true);
    setError(null);
    try {
      const res = await fetch('/api/ai/writer/academic-audit', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          title,
          html: content.html,
          databaseId,
          language,
          model: aiModel,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Audit failed.');
      setAuditResult(data as AcademicAuditResult);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Audit failed.');
    } finally {
      setAuditing(false);
    }
  };

  const mapToDocxCitations = (cits: AcademicRunResult['citations']): DocxCitation[] =>
    cits.map((c, idx) => ({
      id: `cit-acad-${Date.now()}-${idx}`,
      key: c.key || `Ref${idx + 1}`,
      authors: c.authors,
      title: c.title,
      year: c.year,
      source: c.source,
      doi: c.doi,
      indexedIn: c.indexedIn,
    }));

  return (
    <div className="border-b border-slate-200 dark:border-slate-800 bg-slate-50/95 dark:bg-slate-900/95 text-xs">
      {/* Studio Top Bar */}
      <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 bg-white dark:bg-slate-900">
        <div className="flex items-center gap-2.5">
          <div className="w-7 h-7 rounded-md bg-blue-600 text-white flex items-center justify-center">
            <GraduationCap className="w-4 h-4" />
          </div>
          <div>
            <div className="font-semibold text-slate-900 dark:text-slate-100 text-[13px]">
              Academic &amp; Indexed-Database AI Agents Studio (وكلاء النشر المحكم والمقررات العلمية)
            </div>
            <div className="text-[11px] text-slate-500">
              Scopus · Web of Science · PubMed/MEDLINE · IEEE Xplore · Springer · DOAJ · LMD/ABET · ARCIF
            </div>
          </div>
        </div>
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => setMode('agents')}
            className={`px-3 py-1.5 rounded font-medium flex items-center gap-1.5 ${
              mode === 'agents'
                ? 'bg-blue-600 text-white'
                : 'border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
            }`}
          >
            <Sparkles className="w-3.5 h-3.5" />
            12 Academic Agents
          </button>
          <button
            type="button"
            onClick={() => setMode('audit')}
            className={`px-3 py-1.5 rounded font-medium flex items-center gap-1.5 ${
              mode === 'audit'
                ? 'bg-slate-900 dark:bg-emerald-600 text-white'
                : 'border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
            }`}
          >
            <ShieldCheck className="w-3.5 h-3.5" />
            Reviewer #2 Audit
          </button>
          {onTogglePin && (
            <button
              type="button"
              onClick={onTogglePin}
              className={`p-1.5 rounded transition-colors ${
                pinned
                  ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-600 dark:text-blue-400'
                  : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200'
              }`}
              title={pinned ? 'Unpin drawer (float over paper)' : 'Pin drawer docked'}
            >
              {pinned ? <Pin className="w-3.5 h-3.5" /> : <PinOff className="w-3.5 h-3.5" />}
            </button>
          )}
          <button type="button" onClick={onClose} className="p-1.5 rounded text-slate-400 hover:text-slate-700" title="Hide Studio">
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {error && (
        <div className="px-4 py-2 bg-red-50 dark:bg-red-950/40 border-b border-red-200 dark:border-red-900 text-red-700 dark:text-red-300 flex items-center justify-between">
          <span>{error}</span>
          <button type="button" onClick={() => setError(null)}><X className="w-3.5 h-3.5" /></button>
        </div>
      )}

      {mode === 'agents' ? (
        <div className="p-4 grid grid-cols-1 lg:grid-cols-12 gap-4 max-h-[540px] overflow-y-auto">
          {/* Left: Agent Directory */}
          <div className="lg:col-span-5 space-y-2.5">
            <div className="flex flex-wrap items-center gap-1.5">
              {(['All', 'Scientific Articles', 'Courses & Textbooks', 'Compliance & Review'] as const).map((cat) => (
                <button
                  key={cat}
                  type="button"
                  onClick={() => setCategoryFilter(cat)}
                  className={`px-2.5 py-1 rounded text-[11px] font-medium ${
                    categoryFilter === cat
                      ? 'bg-slate-900 dark:bg-blue-600 text-white'
                      : 'bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
                  }`}
                >
                  {cat}
                </button>
              ))}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-1 gap-2 max-h-[430px] overflow-y-auto pe-1">
              {filteredAgents.map((a) => {
                const active = a.id === selectedAgentId;
                return (
                  <button
                    key={a.id}
                    type="button"
                    onClick={() => {
                      setSelectedAgentId(a.id);
                      if (!prompt.trim()) setPrompt(a.samplePrompt);
                    }}
                    className={`text-start p-2.5 rounded-md border transition-colors ${
                      active
                        ? 'border-blue-600 bg-blue-50/70 dark:bg-blue-950/35'
                        : 'border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-slate-300'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-semibold text-slate-900 dark:text-slate-100">{a.name}</span>
                      <span className="px-1.5 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-[10px] font-medium text-blue-700 dark:text-blue-300 shrink-0">
                        {a.badge}
                      </span>
                    </div>
                    <div className="text-[11px] text-blue-700 dark:text-blue-300 font-medium mt-0.5" dir="rtl">
                      {a.arabicName}
                    </div>
                    <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-1 line-clamp-2">
                      {a.description}
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Right: Configuration, Run & Preview */}
          <div className="lg:col-span-7 space-y-3">
            <form onSubmit={handleRunAgent} className="p-3.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 space-y-3">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                <div>
                  <label className="block text-[11px] font-medium text-slate-500 mb-1">
                    Target Indexed Database / Standard (قاعدة الفهرسة)
                  </label>
                  <select
                    value={databaseId}
                    onChange={(e) => handleSelectDb(e.target.value)}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    {databases.map((db) => (
                      <option key={db.id} value={db.id}>
                        {db.name}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block text-[11px] font-medium text-slate-500 mb-1">
                    Field / Discipline (التخصص العلمي)
                  </label>
                  <input
                    type="text"
                    value={discipline}
                    onChange={(e) => setDiscipline(e.target.value)}
                    placeholder="e.g., Applied Economics, AI/ML, Medicine, Law..."
                    className="w-full h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                </div>
              </div>

              {selectedDb && (
                <div className="p-2 rounded bg-slate-50 dark:bg-slate-950/50 border border-slate-200/80 dark:border-slate-800 flex flex-wrap items-center gap-1.5 text-[10.5px]">
                  <span className="font-semibold text-slate-700 dark:text-slate-200">
                    {selectedDb.wordTargetRange}:
                  </span>
                  {selectedDb.standards.slice(0, 5).map((st) => (
                    <span key={st} className="px-1.5 py-0.5 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300">
                      {st}
                    </span>
                  ))}
                </div>
              )}

              <div className="grid grid-cols-3 gap-2">
                <div>
                  <label className="block text-[11px] text-slate-500 mb-1">Language</label>
                  <select
                    value={language}
                    onChange={(e) => setLanguage(e.target.value as typeof language)}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    <option value="Auto">Auto (Match Prompt)</option>
                    <option value="Arabic">Arabic (العربية RTL)</option>
                    <option value="English">English</option>
                    <option value="French">French (Français)</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] text-slate-500 mb-1">Citation Style</label>
                  <select
                    value={citationStyle}
                    onChange={(e) => setCitationStyle(e.target.value as typeof citationStyle)}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    <option value="APA">APA 7th</option>
                    <option value="IEEE">IEEE</option>
                    <option value="Vancouver">Vancouver (Med)</option>
                    <option value="Springer">Springer LNCS</option>
                    <option value="Chicago">Chicago</option>
                    <option value="Harvard">Harvard</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] text-slate-500 mb-1">Depth</label>
                  <select
                    value={depth}
                    onChange={(e) => setDepth(e.target.value as typeof depth)}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    <option value="concise">Concise (~1,100w)</option>
                    <option value="standard">Standard (~2,000w)</option>
                    <option value="comprehensive">Deep (~3,500w+)</option>
                  </select>
                </div>
              </div>

              <div>
                <div className="flex items-center justify-between mb-1">
                  <label className="text-[11px] font-medium text-slate-500">
                    Research Topic, Course Brief, or Product Scope
                  </label>
                  {selectedAgent && (
                    <button
                      type="button"
                      onClick={() => setPrompt(selectedAgent.samplePrompt)}
                      className="text-[11px] text-blue-600 hover:underline"
                    >
                      Load Sample Brief
                    </button>
                  )}
                </div>
                <textarea
                  rows={2}
                  value={prompt}
                  onChange={(e) => setPrompt(e.target.value)}
                  placeholder={selectedAgent?.samplePrompt || 'أدخل موضوع المقال العلمي المحكم أو المقرر الجامعي أو المنتج العلمي...'}
                  className="w-full p-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs"
                />
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2">
                <label className="flex items-center gap-1.5 text-[11px] text-slate-600 dark:text-slate-300 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={groundWithLibrary}
                    onChange={(e) => setGroundWithLibrary(e.target.checked)}
                  />
                  <span>Ground in Workspace Reference Library &amp; Current Manuscript</span>
                </label>
                <button
                  type="submit"
                  disabled={running}
                  className="h-8 px-4 rounded bg-blue-600 hover:bg-blue-500 disabled:opacity-50 text-white font-medium flex items-center gap-1.5"
                >
                  {running ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Play className="w-3.5 h-3.5" />}
                  {running ? 'Generating Scholarly Product...' : `Run ${selectedAgent?.outputProduct || 'Agent'}`}
                </button>
              </div>
            </form>

            {/* Generated Output Inspector */}
            {runResult && (
              <div className="p-3.5 rounded-md bg-white dark:bg-slate-900 border border-blue-200 dark:border-blue-900 space-y-3">
                <div className="flex flex-wrap items-start justify-between gap-2">
                  <div>
                    <div className="font-semibold text-sm text-slate-900 dark:text-slate-100">{runResult.title}</div>
                    <div className="text-[11px] text-slate-500 mt-0.5">
                      {runResult.agentName} · {runResult.databaseName} · Model: <span className="font-mono-tabular">{runResult.modelUsed}</span>
                    </div>
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() =>
                        onReplaceDocument(
                          runResult.html,
                          runResult.direction,
                          runResult.databaseId,
                          mapToDocxCitations(runResult.citations)
                        )
                      }
                      className="px-2.5 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium flex items-center gap-1"
                    >
                      <Replace className="w-3.5 h-3.5" />
                      Replace Doc
                    </button>
                    <button
                      type="button"
                      onClick={() => onInsertAtCursor(runResult.html)}
                      className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
                    >
                      <FilePlus2 className="w-3.5 h-3.5" />
                      Insert at Cursor
                    </button>
                    <button
                      type="button"
                      onClick={() => onAppendHtml(runResult.html, runResult.direction)}
                      className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
                    >
                      <ArrowDownToLine className="w-3.5 h-3.5" />
                      Append
                    </button>
                  </div>
                </div>

                {runResult.warnings.length > 0 && (
                  <div className="p-2 rounded bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-900 text-amber-800 dark:text-amber-200 text-[11px] flex items-start gap-1.5">
                    <AlertTriangle className="w-3.5 h-3.5 shrink-0 mt-0.5" />
                    <span>{runResult.warnings.join(' · ')}</span>
                  </div>
                )}

                {/* Keywords */}
                {runResult.keywords.length > 0 && (
                  <div className="flex flex-wrap items-center gap-1">
                    <span className="text-[11px] font-medium text-slate-500 me-1">Indexed Keywords:</span>
                    {runResult.keywords.map((kw) => (
                      <span key={kw} className="px-2 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-[11px] text-slate-700 dark:text-slate-300">
                        {kw}
                      </span>
                    ))}
                  </div>
                )}

                {/* Compliance Checklist */}
                {runResult.complianceChecklist.length > 0 && (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                    {runResult.complianceChecklist.map((c, idx) => (
                      <div key={idx} className="p-2 rounded border border-slate-200 dark:border-slate-800 flex items-start gap-1.5 text-[11px]">
                        <CheckCircle2
                          className={`w-3.5 h-3.5 shrink-0 mt-0.5 ${
                            c.status === 'met' ? 'text-emerald-600' : 'text-amber-500'
                          }`}
                        />
                        <div>
                          <div className="font-medium text-slate-800 dark:text-slate-200">{c.rule}</div>
                          <div className="text-slate-500">{c.note}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                )}

                {/* Citations Extracted */}
                {runResult.citations.length > 0 && (
                  <div className="p-2.5 rounded border border-slate-200 dark:border-slate-800 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <span className="font-semibold text-slate-700 dark:text-slate-200 flex items-center gap-1">
                        <BookOpen className="w-3.5 h-3.5 text-blue-600" />
                        Extracted Reference Templates ({runResult.citations.length})
                      </span>
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => onMergeCitations(mapToDocxCitations(runResult.citations))}
                          className="px-2 py-1 rounded bg-emerald-600 text-white text-[11px] flex items-center gap-1"
                        >
                          <BookmarkPlus className="w-3 h-3" />
                          Attach to Document Refs
                        </button>
                        <button
                          type="button"
                          onClick={() => exportBibtexFile(runResult.title, runResult.citations)}
                          className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 text-[11px] flex items-center gap-1"
                        >
                          <Download className="w-3 h-3" />
                          .bib
                        </button>
                        <button
                          type="button"
                          onClick={() => exportRisFile(runResult.title, runResult.citations)}
                          className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 text-[11px] flex items-center gap-1"
                        >
                          <Download className="w-3 h-3" />
                          .ris
                        </button>
                      </div>
                    </div>
                    <div className="space-y-1 max-h-28 overflow-y-auto text-[11px]">
                      {runResult.citations.map((c, idx) => (
                        <div key={idx} className="text-slate-600 dark:text-slate-300">
                          [{idx + 1}] {c.authors} ({c.year}). <em>{c.title}</em> — {c.source}{' '}
                          <span className="text-amber-600 dark:text-amber-400">{c.doi}</span>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {/* Preview Box */}
                <div
                  dir={runResult.direction}
                  className="doc-editor-prose max-h-56 overflow-y-auto p-3 rounded border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60"
                  dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(runResult.html) }}
                />
              </div>
            )}
          </div>
        </div>
      ) : (
        /* Reviewer #2 Audit Panel */
        <div className="p-4 space-y-3 max-h-[520px] overflow-y-auto">
          <div className="p-3 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <Award className="w-4 h-4 text-emerald-600" />
              <span className="font-semibold">Audit Current Manuscript Against:</span>
              <select
                value={databaseId}
                onChange={(e) => handleSelectDb(e.target.value)}
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              >
                {databases.map((db) => (
                  <option key={db.id} value={db.id}>
                    {db.name}
                  </option>
                ))}
              </select>
              <select
                value={language}
                onChange={(e) => setLanguage(e.target.value as typeof language)}
                className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              >
                <option value="Auto">Audit Lang: Auto</option>
                <option value="Arabic">العربية</option>
                <option value="English">English</option>
                <option value="French">Français</option>
              </select>
            </div>
            <button
              type="button"
              disabled={auditing}
              onClick={handleRunAudit}
              className="h-8 px-4 rounded bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white font-medium flex items-center gap-1.5"
            >
              {auditing ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <ShieldCheck className="w-3.5 h-3.5" />}
              {auditing ? 'Auditing as Reviewer #2...' : 'Run Peer-Review Compliance Audit'}
            </button>
          </div>

          {auditResult && (
            <div className="p-4 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <div className="text-sm font-semibold">{auditResult.databaseName} — Desk-Review Score</div>
                  <p className="text-slate-600 dark:text-slate-300 mt-0.5">{auditResult.summary}</p>
                </div>
                <span
                  className={`px-3 py-1 rounded font-semibold ${
                    auditResult.verdict === 'Ready for Submission' || auditResult.verdict === 'Minor Revision'
                      ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                      : auditResult.verdict === 'Major Revision'
                      ? 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                      : 'bg-red-100 text-red-800 dark:bg-red-950/60 dark:text-red-300'
                  }`}
                >
                  {auditResult.verdict} ({auditResult.overallScore}/100)
                </span>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-5 gap-2">
                {[
                  ['Overall', auditResult.overallScore],
                  ['IMRAD / Structure', auditResult.imradScore],
                  ['Methodology', auditResult.methodologyScore],
                  ['Abstract & Keywords', auditResult.abstractScore],
                  ['Citations & Ethics', auditResult.citationScore],
                ].map(([label, val]) => (
                  <div key={String(label)} className="p-2 rounded border border-slate-200 dark:border-slate-800 text-center">
                    <div className="text-[11px] text-slate-500">{label}</div>
                    <div className="text-base font-bold tabular-nums text-slate-900 dark:text-slate-100">{val}%</div>
                  </div>
                ))}
              </div>

              {auditResult.findings.length > 0 && (
                <div className="space-y-2">
                  <div className="font-semibold text-slate-700 dark:text-slate-200">
                    Reviewer Findings &amp; One-Click AI Remediation
                  </div>
                  {auditResult.findings.map((f, idx) => (
                    <div key={idx} className="p-2.5 rounded border border-slate-200 dark:border-slate-800 flex flex-wrap items-start justify-between gap-2">
                      <div className="space-y-0.5 flex-1 min-w-[220px]">
                        <div className="flex items-center gap-2">
                          <span
                            className={`px-1.5 py-0.5 rounded text-[10px] font-semibold uppercase ${
                              f.severity === 'critical'
                                ? 'bg-red-100 text-red-700'
                                : f.severity === 'major'
                                ? 'bg-amber-100 text-amber-700'
                                : 'bg-slate-100 text-slate-700'
                            }`}
                          >
                            {f.severity}
                          </span>
                          <span className="font-semibold">{f.section}</span>
                        </div>
                        <div className="text-slate-800 dark:text-slate-200">{f.issue}</div>
                        <div className="text-[11px] text-slate-500">Fix: {f.recommendation}</div>
                      </div>
                      <button
                        type="button"
                        disabled={fixingIdx !== null}
                        onClick={async () => {
                          setFixingIdx(idx);
                          try {
                            await onApplyAiFix(f.fixPrompt);
                          } finally {
                            setFixingIdx(null);
                          }
                        }}
                        className="px-2.5 py-1.5 rounded bg-blue-600 text-white font-medium shrink-0 disabled:opacity-50"
                      >
                        {fixingIdx === idx ? 'Applying Fix...' : 'Auto-Fix with AI'}
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
