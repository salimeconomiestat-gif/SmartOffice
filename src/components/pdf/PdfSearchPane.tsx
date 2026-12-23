import React, { useState } from 'react';
import { Binoculars, X, FileDown, Loader2, ArrowUpRight, Lock } from 'lucide-react';
import { extractAllPagesText } from '../../engines/pdfEngine';
import type { PdfAnnotation, PdfBookmark, PdfPageObject } from '../../types/office';

export interface PdfSearchHit {
  id: string;
  source: 'page' | 'comment' | 'bookmark';
  page: number;
  snippet: string;
  matchCount: number;
  objectId?: string;
}

interface PdfSearchPaneProps {
  open: boolean;
  locked: boolean;
  fileName: string;
  pdfBase64: string;
  activePage: number;
  pageObjects: PdfPageObject[];
  annotations: PdfAnnotation[];
  bookmarks: PdfBookmark[];
  query: string;
  onQueryChange: (q: string) => void;
  onJumpToHit: (page: number, objectId?: string) => void;
  onClose: () => void;
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export const PdfSearchPane: React.FC<PdfSearchPaneProps> = ({
  open,
  locked,
  fileName,
  pdfBase64,
  activePage,
  pageObjects,
  annotations,
  bookmarks,
  query,
  onQueryChange,
  onJumpToHit,
  onClose,
}) => {
  const [criteriaMode, setCriteriaMode] = useState<'phrase' | 'advanced'>('phrase');
  const [whereScope, setWhereScope] = useState<'document' | 'current-page' | 'comments-bookmarks'>('document');
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [wholeWords, setWholeWords] = useState(false);
  const [useRegex, setUseRegex] = useState(false);
  const [includeAnnotations, setIncludeAnnotations] = useState(true);
  const [searching, setSearching] = useState(false);
  const [hits, setHits] = useState<PdfSearchHit[]>([]);
  const [totalOccurrences, setTotalOccurrences] = useState(0);
  const [statusLabel, setStatusLabel] = useState<'idle' | 'ready'>('idle');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  if (!open) return null;

  const runSearch = async () => {
    const raw = query.trim();
    if (!raw) return;
    setSearching(true);
    setErrorMsg(null);
    const nextHits: PdfSearchHit[] = [];
    let countSum = 0;

    try {
      const pattern =
        criteriaMode === 'advanced' && useRegex
          ? raw
          : wholeWords && criteriaMode === 'advanced'
            ? `\\b${escapeRegExp(raw)}\\b`
            : escapeRegExp(raw);
      const flags = caseSensitive && criteriaMode === 'advanced' ? 'g' : 'gi';
      const rx = new RegExp(pattern, flags);

      if (whereScope !== 'comments-bookmarks') {
        const extracted = await extractAllPagesText(pdfBase64);
        extracted.pageTexts.forEach((txt, idx) => {
          const p = idx + 1;
          if (whereScope === 'current-page' && p !== activePage) return;
          if (!txt) return;
          const matches = Array.from(txt.matchAll(rx));
          if (matches.length > 0) {
            countSum += matches.length;
            const firstIdx = matches[0].index ?? 0;
            const start = Math.max(0, firstIdx - 36);
            const end = Math.min(txt.length, firstIdx + 95);
            const snippet = (start > 0 ? '...' : '') + txt.slice(start, end).replace(/\s+/g, ' ') + (end < txt.length ? '...' : '');
            nextHits.push({
              id: `p-${p}`,
              source: 'page',
              page: p,
              snippet,
              matchCount: matches.length,
            });
          }
        });
      }

      if (includeAnnotations || whereScope === 'comments-bookmarks') {
        pageObjects.forEach((o) => {
          if (whereScope === 'current-page' && o.page !== activePage) return;
          const body = `${o.text || ''} ${o.attachmentName || ''} ${o.audioName || ''}`.trim();
          if (!body) return;
          const matches = Array.from(body.matchAll(rx));
          if (matches.length > 0) {
            countSum += matches.length;
            nextHits.push({
              id: `obj-${o.id}`,
              source: 'comment',
              page: o.page,
              snippet: `[${o.kind.toUpperCase()}] ${body.slice(0, 110)}`,
              matchCount: matches.length,
              objectId: o.id,
            });
          }
        });
        annotations.forEach((a) => {
          if (whereScope === 'current-page' && a.page !== activePage) return;
          const matches = Array.from((a.text || '').matchAll(rx));
          if (matches.length > 0) {
            countSum += matches.length;
            nextHits.push({
              id: `ann-${a.id}`,
              source: 'comment',
              page: a.page,
              snippet: `[NOTE] ${a.text.slice(0, 110)}`,
              matchCount: matches.length,
            });
          }
        });
        bookmarks.forEach((b) => {
          if (whereScope === 'current-page' && b.page !== activePage) return;
          const matches = Array.from((b.title || '').matchAll(rx));
          if (matches.length > 0) {
            countSum += matches.length;
            nextHits.push({
              id: `bm-${b.id}`,
              source: 'bookmark',
              page: b.page,
              snippet: `[BOOKMARK] ${b.title}`,
              matchCount: matches.length,
            });
          }
        });
      }

      setHits(nextHits);
      setTotalOccurrences(countSum);
      setStatusLabel('ready');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Invalid search expression.');
    } finally {
      setSearching(false);
    }
  };

  const exportResultsToText = () => {
    const lines = [
      `Search Report — ${fileName}`,
      `Query: "${query}"`,
      `Occurrences: ${totalOccurrences} across ${hits.length} location(s)`,
      '',
      ...hits.map((h) => `Page ${h.page} (${h.source}, ${h.matchCount} hit${h.matchCount > 1 ? 's' : ''}): ${h.snippet}`),
    ];
    const blob = new Blob([lines.join('\n')], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${fileName.replace(/\.pdf$/i, '')}_search_results.txt`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <aside className="w-72 shrink-0 border-l border-slate-800 bg-[#0A101E] flex flex-col overflow-hidden text-xs select-none">
      {/* Header matching Search Pane behind image_f36e5792.png */}
      <div className="px-3 py-2 border-b border-slate-800 flex items-center justify-between bg-[#0E1629]">
        <div className="flex items-center gap-1.5 font-bold text-white">
          <Binoculars className="w-4 h-4 text-amber-300" />
          <span>Search</span>
        </div>
        <div className="flex items-center gap-1">
          {hits.length > 0 && (
            <button
              onClick={exportResultsToText}
              className="p-1 rounded hover:bg-slate-800 text-sky-300"
              title="Export to Text File"
            >
              <FileDown className="w-3.5 h-3.5" />
            </button>
          )}
          <button
            onClick={onClose}
            disabled={locked}
            title={locked ? 'Tool-Panes are locked' : 'Close Search Pane'}
            className="p-1 rounded hover:bg-slate-800 text-slate-400 hover:text-white disabled:opacity-40"
          >
            {locked ? <Lock className="w-3.5 h-3.5 text-amber-300" /> : <X className="w-3.5 h-3.5" />}
          </button>
        </div>
      </div>

      {/* Controls */}
      <div className="p-3 space-y-3 border-b border-slate-800">
        <div className="space-y-1.5">
          <div className="text-[10px] font-bold uppercase tracking-wider text-slate-400">
            WHAT would you like to search?
          </div>
          <div className="flex gap-2 text-[11px]">
            <label className="flex items-center gap-1 cursor-pointer">
              <input
                type="radio"
                checked={criteriaMode === 'phrase'}
                onChange={() => setCriteriaMode('phrase')}
              />
              Phrase / Words
            </label>
            <label className="flex items-center gap-1 cursor-pointer text-sky-300">
              <input
                type="radio"
                checked={criteriaMode === 'advanced'}
                onChange={() => setCriteriaMode('advanced')}
              />
              Advanced Criteria
            </label>
          </div>
          <input
            value={query}
            onChange={(e) => onQueryChange(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') runSearch();
            }}
            dir="auto"
            placeholder="Enter words, phrase, or regex..."
            className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white text-xs focus:outline-none focus:border-blue-500"
          />
          {criteriaMode === 'advanced' && (
            <div className="grid grid-cols-2 gap-1.5 pt-0.5 text-[10px] text-slate-300">
              <label className="flex items-center gap-1.5 cursor-pointer">
                <input type="checkbox" checked={caseSensitive} onChange={(e) => setCaseSensitive(e.target.checked)} />
                Match Case
              </label>
              <label className="flex items-center gap-1.5 cursor-pointer">
                <input type="checkbox" checked={wholeWords} onChange={(e) => setWholeWords(e.target.checked)} />
                Whole Words
              </label>
              <label className="flex items-center gap-1.5 cursor-pointer">
                <input type="checkbox" checked={useRegex} onChange={(e) => setUseRegex(e.target.checked)} />
                Regex
              </label>
              <label className="flex items-center gap-1.5 cursor-pointer">
                <input type="checkbox" checked={includeAnnotations} onChange={(e) => setIncludeAnnotations(e.target.checked)} />
                + Comments
              </label>
            </div>
          )}
        </div>

        <div className="space-y-1">
          <div className="text-[10px] font-bold uppercase tracking-wider text-slate-400">
            WHERE would you like to search?
          </div>
          <select
            value={whereScope}
            onChange={(e) => setWhereScope(e.target.value as typeof whereScope)}
            className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-slate-100 text-[11px]"
          >
            <option value="document">In the Active Document ({fileName})</option>
            <option value="current-page">Current Page Only (Page {activePage})</option>
            <option value="comments-bookmarks">Comments, Notes &amp; Bookmarks</option>
          </select>
        </div>

        <button
          onClick={runSearch}
          disabled={!query.trim() || searching}
          className="w-full py-2 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-40 text-white font-semibold flex items-center justify-center gap-1.5 shadow"
        >
          {searching ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Binoculars className="w-3.5 h-3.5" />}
          Search...
        </button>

        {errorMsg && (
          <div className="text-[11px] text-rose-300 bg-rose-950/40 border border-rose-500/40 rounded-lg p-2">
            {errorMsg}
          </div>
        )}
      </div>

      {/* Status + Results List */}
      <div className="px-3 py-1.5 bg-slate-950/70 border-b border-slate-800 flex items-center justify-between text-[10px] text-slate-400">
        <span>Found: <strong className="text-slate-200">{totalOccurrences}</strong> hit(s)</span>
        <span>State: {searching ? 'searching...' : statusLabel}</span>
      </div>

      <div className="flex-1 overflow-y-auto p-2.5 space-y-1.5">
        {hits.length === 0 ? (
          <div className="text-[11px] text-slate-500 text-center py-6">
            {statusLabel === 'idle'
              ? 'Enter a search term above and click Search...'
              : 'No matches found for this query.'}
          </div>
        ) : (
          hits.map((h) => (
            <button
              key={h.id}
              onClick={() => onJumpToHit(h.page, h.objectId)}
              className="w-full text-left p-2 rounded-lg bg-slate-900/90 hover:bg-slate-800 border border-slate-800 hover:border-blue-500/50 transition space-y-0.5"
            >
              <div className="flex items-center justify-between text-[10px]">
                <span className="font-bold text-sky-300">Page {h.page}</span>
                <span className="text-amber-300 flex items-center gap-0.5">
                  {h.matchCount} match{h.matchCount > 1 ? 'es' : ''} <ArrowUpRight className="w-3 h-3" />
                </span>
              </div>
              <div className="text-[11px] text-slate-200 line-clamp-2" dir="auto">
                {h.snippet}
              </div>
            </button>
          ))
        )}
      </div>
    </aside>
  );
};
