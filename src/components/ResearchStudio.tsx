import React, { useEffect, useState } from 'react';
import {
  BookOpen,
  Plus,
  Trash2,
  Download,
  Sparkles,
  FileText,
  Copy,
  Check,
} from 'lucide-react';
import type { DocModuleType, DocumentContent, ResearchReference } from '../types/office';

interface ResearchStudioProps {
  aiModel: string;
  onCreateDoc: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
}

type CitationStyle = 'APA' | 'MLA' | 'Chicago' | 'Harvard' | 'IEEE';

function formatCitation(ref: ResearchReference, style: CitationStyle, index: number): string {
  const doiPart = ref.doi ? ` https://doi.org/${ref.doi}` : '';
  if (style === 'APA') {
    return `${ref.authors} (${ref.year}). ${ref.title}. ${ref.journal}.${doiPart}`;
  }
  if (style === 'MLA') {
    return `${ref.authors}. "${ref.title}." ${ref.journal}, ${ref.year}.${doiPart}`;
  }
  if (style === 'Chicago') {
    return `${ref.authors}. ${ref.year}. "${ref.title}." ${ref.journal}.${doiPart}`;
  }
  if (style === 'Harvard') {
    return `${ref.authors} (${ref.year}) '${ref.title}', ${ref.journal}.${doiPart}`;
  }
  return `[${index + 1}] ${ref.authors}, "${ref.title}," ${ref.journal}, ${ref.year}.${doiPart}`;
}

export const ResearchStudio: React.FC<ResearchStudioProps> = ({ aiModel, onCreateDoc }) => {
  const [references, setReferences] = useState<ResearchReference[]>([]);
  const [style, setStyle] = useState<CitationStyle>('APA');
  const [copiedId, setCopiedId] = useState<string | null>(null);

  // New reference form
  const [showAddForm, setShowAddForm] = useState(false);
  const [citationKey, setCitationKey] = useState('');
  const [title, setTitle] = useState('');
  const [authors, setAuthors] = useState('');
  const [year, setYear] = useState('2025');
  const [journal, setJournal] = useState('');
  const [doi, setDoi] = useState('');
  const [abstract, setAbstract] = useState('');
  const [tags, setTags] = useState('');

  // Literature Synthesis
  const [topic, setTopic] = useState('Macroeconomic productivity and empirical AI adoption across emerging markets');
  const [synthesizing, setSynthesizing] = useState(false);
  const [synthesisResult, setSynthesisResult] = useState<{
    synthesis: string;
    gaps: string[];
    bibliographyHtml: string;
  } | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const loadReferences = async () => {
    const res = await fetch('/api/research/references');
    if (res.ok) {
      const data = await res.json();
      setReferences(data.references || []);
    }
  };

  useEffect(() => {
    void loadReferences();
  }, []);

  const handleAddReference = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!citationKey.trim() || !title.trim() || !authors.trim() || !year.trim()) return;
    setErrorMsg(null);
    const res = await fetch('/api/research/references', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ citationKey, title, authors, year, journal, doi, abstract, tags }),
    });
    if (!res.ok) {
      const d = await res.json().catch(() => ({}));
      setErrorMsg(d.error || 'Failed to add reference');
      return;
    }
    setCitationKey('');
    setTitle('');
    setAuthors('');
    setJournal('');
    setDoi('');
    setAbstract('');
    setTags('');
    setShowAddForm(false);
    await loadReferences();
  };

  const handleDeleteRef = async (id: string) => {
    await fetch(`/api/research/references/${encodeURIComponent(id)}`, { method: 'DELETE' });
    await loadReferences();
  };

  const exportBibTeX = () => {
    const content = references
      .map(
        (r) => `@article{${r.citationKey},
  author = {${r.authors}},
  title = {${r.title}},
  journal = {${r.journal}},
  year = {${r.year}},
  doi = {${r.doi}}
}`
      )
      .join('\n\n');
    const blob = new Blob([content], { type: 'application/x-bibtex' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'smartoffice_library.bib';
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportRis = () => {
    const content = references
      .map(
        (r) => `TY  - JOUR
ID  - ${r.citationKey}
AU  - ${r.authors}
TI  - ${r.title}
JO  - ${r.journal}
PY  - ${r.year}
DO  - ${r.doi}
AB  - ${r.abstract}
ER  -`
      )
      .join('\n\n');
    const blob = new Blob([content], { type: 'application/x-research-info-systems' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'smartoffice_library.ris';
    a.click();
    URL.revokeObjectURL(url);
  };

  const runSynthesis = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!topic.trim()) return;
    setSynthesizing(true);
    setErrorMsg(null);
    try {
      const res = await fetch('/api/ai/research/synthesize', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ topic, model: aiModel }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Synthesis failed');
      setSynthesisResult(data);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Synthesis failed');
    } finally {
      setSynthesizing(false);
    }
  };

  const saveSynthesisAsDocx = async () => {
    if (!synthesisResult) return;
    const gapsHtml = synthesisResult.gaps.map((g) => `<li>${g}</li>`).join('');
    const bibHtml = references
      .map((r, i) => `<li>${formatCitation(r, style, i)}</li>`)
      .join('');
    const html = `
      <h1>Literature Synthesis: ${topic}</h1>
      <p><em>Citation Style: ${style} · Grounded in ${references.length} verified workspace references</em></p>
      <h2>Synthesis</h2>
      ${synthesisResult.synthesis
        .split('\n\n')
        .map((p) => `<p>${p}</p>`)
        .join('')}
      <h2>Identified Research Gaps</h2>
      <ul>${gapsHtml}</ul>
      <h2>References (${style})</h2>
      <ol>${bibHtml}</ol>
    `;
    await onCreateDoc(`Literature Review — ${topic.slice(0, 42)}`, 'docx', {
      html,
      headerText: 'Academic Research Studio',
      footerText: `${style} Citation Format`,
      showPageNumbers: true,
      margins: 'normal',
      direction: 'ltr',
    });
  };

  return (
    <div className="flex-1 flex flex-col lg:flex-row min-h-0 bg-slate-50 dark:bg-slate-950 overflow-hidden">
      {/* Reference Manager Column */}
      <div className="flex-1 flex flex-col min-w-0 border-b lg:border-b-0 lg:border-e border-slate-200 dark:border-slate-800 overflow-hidden">
        <div className="p-4 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <BookOpen className="w-4 h-4 text-blue-600" />
            <h2 className="text-sm font-semibold text-slate-900 dark:text-white">
              Academic Reference Library ({references.length})
            </h2>
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <select
              value={style}
              onChange={(e) => setStyle(e.target.value as CitationStyle)}
              className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="APA">APA 7th</option>
              <option value="MLA">MLA 9th</option>
              <option value="Chicago">Chicago</option>
              <option value="Harvard">Harvard</option>
              <option value="IEEE">IEEE</option>
            </select>
            <button
              type="button"
              onClick={exportBibTeX}
              className="flex items-center gap-1 h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              .bib
            </button>
            <button
              type="button"
              onClick={exportRis}
              className="flex items-center gap-1 h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              .ris
            </button>
            <button
              type="button"
              onClick={() => setShowAddForm((v) => !v)}
              className="flex items-center gap-1 h-8 px-3 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              Add Source
            </button>
          </div>
        </div>

        {showAddForm && (
          <form onSubmit={handleAddReference} className="p-4 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs">
            <input type="text" required value={citationKey} onChange={(e) => setCitationKey(e.target.value)} placeholder="Citation Key (e.g. Smith2025)" className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
            <input type="text" required value={year} onChange={(e) => setYear(e.target.value)} placeholder="Year (e.g. 2025)" className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
            <input type="text" required value={authors} onChange={(e) => setAuthors(e.target.value)} placeholder="Authors (e.g. Smith, J., & Lee, K.)" className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 sm:col-span-2" />
            <input type="text" required value={title} onChange={(e) => setTitle(e.target.value)} placeholder="Paper Title" className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 sm:col-span-2" />
            <input type="text" value={journal} onChange={(e) => setJournal(e.target.value)} placeholder="Journal / Publisher" className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
            <input type="text" value={doi} onChange={(e) => setDoi(e.target.value)} placeholder="DOI (optional)" className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
            <textarea rows={2} value={abstract} onChange={(e) => setAbstract(e.target.value)} placeholder="Abstract or key findings..." className="p-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 sm:col-span-2" />
            <div className="sm:col-span-2 flex justify-end gap-2">
              <button type="button" onClick={() => setShowAddForm(false)} className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700">Cancel</button>
              <button type="submit" className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium">Save Reference</button>
            </div>
          </form>
        )}

        <div className="flex-1 overflow-y-auto p-4 space-y-3">
          {references.map((ref, idx) => {
            const formatted = formatCitation(ref, style, idx);
            return (
              <div key={ref.id} className="p-4 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 space-y-2">
                <div className="flex items-start justify-between gap-3">
                  <div>
                    <div className="flex items-center gap-2 text-xs font-mono-tabular text-blue-600 dark:text-blue-400">
                      <span>[{ref.citationKey}]</span>
                      <span className="text-slate-400">· {ref.year}</span>
                      {ref.tags && <span className="text-slate-500 font-sans">· {ref.tags}</span>}
                    </div>
                    <h3 className="text-sm font-semibold text-slate-900 dark:text-white mt-0.5">{ref.title}</h3>
                    <div className="text-xs text-slate-500 mt-0.5">{ref.authors} — {ref.journal}</div>
                  </div>
                  <button
                    type="button"
                    onClick={() => void handleDeleteRef(ref.id)}
                    className="p-1 text-slate-400 hover:text-red-600 shrink-0"
                    title="Delete reference"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
                {ref.abstract && <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">{ref.abstract}</p>}
                <div className="pt-2 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between gap-2 text-[11px] bg-slate-50/70 dark:bg-slate-950/60 p-2 rounded">
                  <span className="text-slate-600 dark:text-slate-300">{formatted}</span>
                  <button
                    type="button"
                    onClick={() => {
                      void navigator.clipboard.writeText(formatted);
                      setCopiedId(ref.id);
                      setTimeout(() => setCopiedId(null), 1500);
                    }}
                    className="flex items-center gap-1 px-2 py-1 rounded border border-slate-200 dark:border-slate-700 shrink-0"
                  >
                    {copiedId === ref.id ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                    Copy {style}
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>

      {/* Literature Synthesis & Gap Analysis Column */}
      <div className="w-full lg:w-[440px] bg-white dark:bg-slate-900 flex flex-col overflow-hidden shrink-0">
        <div className="p-4 border-b border-slate-200 dark:border-slate-800 space-y-2.5">
          <div className="flex items-center gap-2 text-sm font-semibold text-slate-900 dark:text-white">
            <Sparkles className="w-4 h-4 text-blue-600" />
            Literature Synthesis &amp; Gap Finder
          </div>
          <p className="text-xs text-slate-500">
            Synthesizes findings strictly from your verified reference library and workspace files without fabricating external citations.
          </p>
          <form onSubmit={runSynthesis} className="space-y-2">
            <textarea
              rows={2}
              value={topic}
              onChange={(e) => setTopic(e.target.value)}
              className="w-full p-2.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 resize-none"
              placeholder="Research question or literature review focus..."
            />
            <button
              type="submit"
              disabled={synthesizing || references.length === 0}
              className="w-full h-8 rounded bg-blue-600 text-white text-xs font-medium hover:bg-blue-500 disabled:opacity-50"
            >
              {synthesizing ? 'Synthesizing Literature...' : 'Run Grounded Synthesis'}
            </button>
          </form>
        </div>

        <div className="flex-1 overflow-y-auto p-4 space-y-4">
          {errorMsg && (
            <div className="p-2.5 rounded bg-red-50 dark:bg-red-950/30 border border-red-200 dark:border-red-900 text-xs text-red-700 dark:text-red-300">
              {errorMsg}
            </div>
          )}

          {synthesisResult ? (
            <div className="space-y-4">
              <div className="flex items-center justify-between">
                <span className="text-xs font-semibold text-slate-700 dark:text-slate-200">Grounded Synthesis</span>
                <button
                  type="button"
                  onClick={saveSynthesisAsDocx}
                  className="flex items-center gap-1.5 px-2.5 py-1 rounded bg-slate-900 dark:bg-blue-600 text-white text-xs font-medium whitespace-nowrap"
                >
                  <FileText className="w-3.5 h-3.5" />
                  Save to Word Draft
                </button>
              </div>
              <div className="text-xs text-slate-700 dark:text-slate-200 leading-relaxed whitespace-pre-wrap">
                {synthesisResult.synthesis}
              </div>
              {synthesisResult.gaps.length > 0 && (
                <div className="p-3 rounded border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 space-y-1.5">
                  <div className="text-xs font-semibold text-slate-800 dark:text-slate-100">Research Gaps Identified</div>
                  <ul className="list-disc ps-4 space-y-1 text-xs text-slate-600 dark:text-slate-300">
                    {synthesisResult.gaps.map((g, i) => (
                      <li key={i}>{g}</li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          ) : (
            <div className="text-xs text-slate-400 text-center py-12">
              Run synthesis to produce a structured review and gap analysis from stored sources.
            </div>
          )}
        </div>
        <div className="px-4 py-1.5 border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400 shrink-0">
          <span>Academic Research Studio</span>
          <span className="font-medium">Developed by Slimani Salim</span>
        </div>
      </div>
    </div>
  );
};
