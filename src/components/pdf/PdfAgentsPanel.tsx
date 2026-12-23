import React, { useEffect, useMemo, useState } from 'react';
import {
  Bot,
  Sparkles,
  Search,
  Play,
  Copy,
  Check,
  ArrowRight,
  FileText,
  Table2,
  Presentation,
  AlertCircle,
  Loader2,
  PlusCircle,
} from 'lucide-react';
import type { SmartPdfAgentDef, AgentRunResult, PdfAgentCategory } from '../../../server/smartPdfAi';

interface PdfAgentsPanelProps {
  fileName: string;
  pageCount: number;
  extractedText: string;
  aiModel: string;
  onJumpTab: (tab: 'home' | 'edit' | 'organize' | 'forms' | 'convert' | 'agents' | 'visuals' | 'ocr') => void;
  onInsertTextIntoPdf: (text: string) => Promise<void>;
  onSendToVisualLab: (kind: 'chart' | 'diagram' | 'mindmap', data: unknown) => void;
  onCreateWorkspaceDoc: (type: 'docx' | 'xlsx' | 'pptx' | 'md', title: string, data: unknown) => Promise<void>;
  onOpenDocCreator: (initialPrompt?: string) => void;
}

const CATEGORIES: Array<'All' | PdfAgentCategory> = [
  'All',
  'Analysis',
  'Editing',
  'Conversion',
  'Creation',
  'Design',
  'Visuals',
  'Security & Forms',
  'Quality & Export',
];

const STATUS_BADGE: Record<string, string> = {
  Implemented: 'bg-emerald-500/15 text-emerald-300 border-emerald-500/30',
  Experimental: 'bg-amber-500/15 text-amber-300 border-amber-500/30',
  Planned: 'bg-slate-600/20 text-slate-300 border-slate-500/30',
};

export const PdfAgentsPanel: React.FC<PdfAgentsPanelProps> = ({
  fileName,
  pageCount,
  extractedText,
  aiModel,
  onJumpTab,
  onInsertTextIntoPdf,
  onSendToVisualLab,
  onCreateWorkspaceDoc,
  onOpenDocCreator,
}) => {
  const [agents, setAgents] = useState<SmartPdfAgentDef[]>([]);
  const [loadingAgents, setLoadingAgents] = useState(true);
  const [search, setSearch] = useState('');
  const [category, setCategory] = useState<'All' | PdfAgentCategory>('All');
  const [selectedId, setSelectedId] = useState<string>('pdf-reader');
  const [prompt, setPrompt] = useState('');
  const [targetLang, setTargetLang] = useState<'Auto' | 'Arabic' | 'English' | 'French'>('Auto');
  const [running, setRunning] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<AgentRunResult | null>(null);
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    let active = true;
    fetch('/api/pdf-ai/agents')
      .then((r) => r.json())
      .then((d) => {
        if (!active) return;
        const list = Array.isArray(d.agents) ? (d.agents as SmartPdfAgentDef[]) : [];
        setAgents(list);
        if (list.length > 0 && !prompt) {
          setPrompt(list[0].samplePrompt);
        }
      })
      .catch(() => {
        if (active) setError('Could not load Smart PDF AI agent registry from server.');
      })
      .finally(() => {
        if (active) setLoadingAgents(false);
      });
    return () => {
      active = false;
    };
  }, []);

  const selectedAgent = useMemo(
    () => agents.find((a) => a.id === selectedId) || agents[0] || null,
    [agents, selectedId]
  );

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return agents.filter((a) => {
      if (category !== 'All' && a.category !== category) return false;
      if (!q) return true;
      return (
        a.name.toLowerCase().includes(q) ||
        a.arabicName.toLowerCase().includes(q) ||
        a.description.toLowerCase().includes(q) ||
        a.category.toLowerCase().includes(q)
      );
    });
  }, [agents, search, category]);

  const handleSelectAgent = (agent: SmartPdfAgentDef) => {
    setSelectedId(agent.id);
    setPrompt(agent.samplePrompt);
    setError(null);
    setResult(null);
  };

  const handleRun = async () => {
    if (!selectedAgent) return;
    if (selectedAgent.actionType === 'tool_redirect' && selectedAgent.targetTab) {
      onJumpTab(selectedAgent.targetTab);
      return;
    }
    if (selectedAgent.actionType === 'ai_doc_blueprint') {
      onOpenDocCreator(prompt || selectedAgent.samplePrompt);
      return;
    }

    setRunning(true);
    setError(null);
    setResult(null);
    try {
      const resp = await fetch('/api/pdf-ai/agent-run', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          agentId: selectedAgent.id,
          prompt: prompt.trim() || selectedAgent.samplePrompt,
          documentText: extractedText,
          fileName,
          pageCount,
          targetLanguage: targetLang === 'Auto' ? undefined : targetLang,
          model: aiModel,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) {
        throw new Error(data.error || `Server responded ${resp.status}`);
      }
      setResult(data as AgentRunResult);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Agent execution failed.');
    } finally {
      setRunning(false);
    }
  };

  const handleCopy = () => {
    if (!result?.text) return;
    navigator.clipboard?.writeText(result.text);
    setCopied(true);
    setTimeout(() => setCopied(false), 1500);
  };

  const handleExportTables = async () => {
    if (!result?.structuredData || result.outputKind !== 'tables') return;
    const payload = result.structuredData as {
      tables?: Array<{ title?: string; headers?: string[]; rows?: string[][] }>;
    };
    const first = payload.tables?.[0];
    if (!first || !first.headers) return;
    const cells: Record<string, { raw: string; bold?: boolean; bgColor?: string; textColor?: string }> = {};
    const cols = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
    first.headers.slice(0, 20).forEach((h, c) => {
      cells[`${cols[c]}1`] = { raw: String(h), bold: true, bgColor: '#0F172A', textColor: '#FFFFFF' };
    });
    (first.rows || []).slice(0, 200).forEach((row, r) => {
      row.slice(0, 20).forEach((v, c) => {
        cells[`${cols[c]}${r + 2}`] = { raw: String(v ?? '') };
      });
    });
    await onCreateWorkspaceDoc('xlsx', `${fileName.replace(/\.pdf$/i, '')} — ${first.title || 'Extracted Table'}`, {
      activeSheetIndex: 0,
      sheets: [{ id: 's1', name: 'ExtractedTable', cells, charts: [] }],
    });
  };

  return (
    <div className="flex flex-col lg:flex-row h-full bg-[#090F1D] text-slate-100 overflow-hidden">
      {/* Left Agent Directory */}
      <aside className="w-full lg:w-[360px] shrink-0 border-b lg:border-b-0 lg:border-r border-slate-800 flex flex-col bg-[#0B1222]">
        <div className="p-3.5 border-b border-slate-800 space-y-2.5">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-2">
              <Bot className="w-4 h-4 text-blue-400" />
              <h3 className="text-sm font-semibold text-white">Smart PDF AI Agents ({agents.length})</h3>
            </div>
            <span className="text-[10px] px-2 py-0.5 rounded-full border border-emerald-500/30 bg-emerald-500/10 text-emerald-300">
              {agents.filter((a) => a.status === 'Implemented').length} Active
            </span>
          </div>
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search 26 agents (Arabic or English)..."
              className="w-full pl-8 pr-3 py-1.5 rounded-lg bg-slate-900 border border-slate-700 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-blue-500"
            />
          </div>
          <div className="flex flex-wrap gap-1">
            {CATEGORIES.map((cat) => (
              <button
                key={cat}
                onClick={() => setCategory(cat)}
                className={`px-2 py-0.5 rounded-md text-[10px] font-medium border transition ${
                  category === cat
                    ? 'bg-blue-600/25 border-blue-500/50 text-blue-200'
                    : 'bg-slate-900/70 border-slate-800 text-slate-400 hover:text-slate-200'
                }`}
              >
                {cat}
              </button>
            ))}
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-2 space-y-1.5 max-h-[300px] lg:max-h-none">
          {loadingAgents ? (
            <div className="flex items-center justify-center py-10 text-xs text-slate-400 gap-2">
              <Loader2 className="w-4 h-4 animate-spin" /> Loading agents...
            </div>
          ) : (
            filtered.map((agent) => {
              const active = agent.id === selectedAgent?.id;
              return (
                <button
                  key={agent.id}
                  onClick={() => handleSelectAgent(agent)}
                  className={`w-full text-left p-2.5 rounded-xl border transition ${
                    active
                      ? 'bg-blue-600/15 border-blue-500/50 shadow-sm'
                      : 'bg-slate-900/50 border-slate-800/80 hover:border-slate-700'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-semibold text-white truncate">
                      {agent.index}. {agent.name}
                    </span>
                    <span className={`text-[9px] px-1.5 py-0.5 rounded border shrink-0 ${STATUS_BADGE[agent.status]}`}>
                      {agent.status}
                    </span>
                  </div>
                  <div className="text-[11px] text-blue-300/90 mt-0.5 font-medium" dir="rtl">
                    {agent.arabicName}
                  </div>
                  <div className="text-[10px] text-slate-400 mt-1 line-clamp-2">{agent.description}</div>
                </button>
              );
            })
          )}
        </div>
      </aside>

      {/* Right Runner Workspace */}
      <main className="flex-1 flex flex-col overflow-hidden p-4 gap-4">
        {selectedAgent ? (
          <>
            <div className="bg-slate-900/80 border border-slate-800 rounded-2xl p-4 flex flex-col gap-3">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <div className="flex items-center gap-2 flex-wrap">
                    <Sparkles className="w-4 h-4 text-blue-400" />
                    <h2 className="text-base font-bold text-white">{selectedAgent.name}</h2>
                    <span className="text-xs text-blue-300" dir="rtl">
                      {selectedAgent.arabicName}
                    </span>
                    <span className={`text-[10px] px-2 py-0.5 rounded border ${STATUS_BADGE[selectedAgent.status]}`}>
                      {selectedAgent.status}
                    </span>
                  </div>
                  <p className="text-xs text-slate-300 mt-1">{selectedAgent.description}</p>
                  <div className="text-[10px] text-slate-400 mt-1">
                    Engine: <span className="text-slate-200">{selectedAgent.engine}</span> • Active PDF:{' '}
                    <span className="text-slate-200">
                      {fileName} ({pageCount}p, {extractedText.length.toLocaleString()} chars extracted)
                    </span>
                  </div>
                </div>
                {selectedAgent.targetTab && (
                  <button
                    onClick={() => onJumpTab(selectedAgent.targetTab!)}
                    className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs text-slate-100 flex items-center gap-1.5"
                  >
                    Open Tool Workspace <ArrowRight className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>

              {selectedAgent.actionType !== 'tool_redirect' && (
                <>
                  <textarea
                    value={prompt}
                    onChange={(e) => setPrompt(e.target.value)}
                    rows={3}
                    placeholder="Enter instructions for this specialist agent..."
                    className="w-full rounded-xl bg-slate-950 border border-slate-700 p-3 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-blue-500"
                  />
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <label className="text-[11px] text-slate-400">Output Language:</label>
                      <select
                        value={targetLang}
                        onChange={(e) => setTargetLang(e.target.value as typeof targetLang)}
                        className="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1 text-xs text-slate-200"
                      >
                        <option value="Auto">Auto (Match prompt)</option>
                        <option value="Arabic">Arabic (العربية)</option>
                        <option value="English">English</option>
                        <option value="French">French (Français)</option>
                      </select>
                    </div>
                    <button
                      onClick={handleRun}
                      disabled={running}
                      className="px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 disabled:opacity-50 text-xs font-semibold text-white flex items-center gap-2 shadow"
                    >
                      {running ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Play className="w-3.5 h-3.5" />}
                      {selectedAgent.actionType === 'ai_doc_blueprint' ? 'Open AI Document Creator' : 'Run Agent'}
                    </button>
                  </div>
                </>
              )}

              {selectedAgent.actionType === 'tool_redirect' && (
                <div className="flex items-center justify-between bg-slate-950/60 border border-slate-800 rounded-xl p-3">
                  <span className="text-xs text-slate-300">
                    This agent operates directly via the dedicated local processing engine.
                  </span>
                  <button
                    onClick={handleRun}
                    className="px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 text-xs font-semibold text-white flex items-center gap-2"
                  >
                    Launch {selectedAgent.targetTab?.toUpperCase()} Studio <ArrowRight className="w-3.5 h-3.5" />
                  </button>
                </div>
              )}
            </div>

            {error && (
              <div className="bg-red-500/10 border border-red-500/30 text-red-200 rounded-xl p-3 text-xs flex items-start gap-2">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-red-400" />
                <div>
                  <div className="font-semibold">Agent execution error</div>
                  <div className="mt-0.5 opacity-90">{error}</div>
                </div>
              </div>
            )}

            {/* Result Pane */}
            <div className="flex-1 bg-slate-900/60 border border-slate-800 rounded-2xl flex flex-col overflow-hidden">
              <div className="px-4 py-2.5 border-b border-slate-800 flex flex-wrap items-center justify-between gap-2">
                <span className="text-xs font-semibold text-slate-200">
                  {result ? `Output • ${result.agentName} (${result.model})` : 'Agent Output Console'}
                </span>
                {result && (
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      onClick={handleCopy}
                      className="px-2.5 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 text-[11px] text-slate-200 flex items-center gap-1"
                    >
                      {copied ? <Check className="w-3 h-3 text-emerald-400" /> : <Copy className="w-3 h-3" />}
                      {copied ? 'Copied' : 'Copy'}
                    </button>
                    <button
                      onClick={() => onInsertTextIntoPdf(result.text.slice(0, 1200))}
                      className="px-2.5 py-1 rounded-lg bg-blue-600/20 hover:bg-blue-600/35 border border-blue-500/40 text-[11px] text-blue-200 flex items-center gap-1"
                    >
                      <PlusCircle className="w-3 h-3" /> Stamp on PDF
                    </button>
                    {result.outputKind === 'tables' && (
                      <button
                        onClick={handleExportTables}
                        className="px-2.5 py-1 rounded-lg bg-emerald-600/20 hover:bg-emerald-600/35 border border-emerald-500/40 text-[11px] text-emerald-200 flex items-center gap-1"
                      >
                        <Table2 className="w-3 h-3" /> Open in Smart Sheets
                      </button>
                    )}
                    {(result.outputKind === 'chart' || result.outputKind === 'diagram' || result.outputKind === 'mindmap') && (
                      <button
                        onClick={() => onSendToVisualLab(result.outputKind as 'chart' | 'diagram' | 'mindmap', result.structuredData)}
                        className="px-2.5 py-1 rounded-lg bg-purple-600/25 hover:bg-purple-600/40 border border-purple-500/40 text-[11px] text-purple-200 flex items-center gap-1"
                      >
                        <Sparkles className="w-3 h-3" /> Load in Visual Lab
                      </button>
                    )}
                    <button
                      onClick={() =>
                        onCreateWorkspaceDoc('md', `${fileName.replace(/\.pdf$/i, '')} — ${result.agentName}`, {
                          mode: 'markdown',
                          source: result.text,
                        })
                      }
                      className="px-2.5 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 text-[11px] text-slate-200 flex items-center gap-1"
                    >
                      <FileText className="w-3 h-3" /> Save as MD
                    </button>
                    {result.agentId === 'pdf-presentation' && (
                      <button
                        onClick={() =>
                          onCreateWorkspaceDoc('pptx', `${fileName.replace(/\.pdf$/i, '')} — Deck`, {
                            theme: 'midnight',
                            slides: result.text
                              .split(/\n(?=#+ |Slide \d)/i)
                              .filter((s) => s.trim())
                              .slice(0, 12)
                              .map((chunk, i) => {
                                const lines = chunk.split('\n').filter((l) => l.trim());
                                return {
                                  id: `s-${i + 1}`,
                                  layout: i === 0 ? 'title' : 'content',
                                  title: (lines[0] || `Slide ${i + 1}`).replace(/^#+\s*/, '').slice(0, 70),
                                  subtitle: i === 0 ? fileName : undefined,
                                  bullets: lines.slice(1, 6).map((l) => l.replace(/^[-*•]\s*/, '').slice(0, 120)),
                                  notes: '',
                                };
                              }),
                          })
                        }
                        className="px-2.5 py-1 rounded-lg bg-indigo-600/25 hover:bg-indigo-600/40 border border-indigo-500/40 text-[11px] text-indigo-200 flex items-center gap-1"
                      >
                        <Presentation className="w-3 h-3" /> Send to Smart Slides
                      </button>
                    )}
                  </div>
                )}
              </div>
              <div className="flex-1 overflow-y-auto p-4 text-xs leading-relaxed text-slate-200 whitespace-pre-wrap" dir="auto">
                {running ? (
                  <div className="flex items-center gap-2 text-blue-300">
                    <Loader2 className="w-4 h-4 animate-spin" /> Running {selectedAgent.name} on your document...
                  </div>
                ) : result ? (
                  result.text
                ) : (
                  <div className="text-slate-500">
                    Select any of the 26 specialized PDF AI agents on the left and click <strong className="text-slate-300">Run Agent</strong>.
                    Responses are grounded directly in your active PDF text ({extractedText.length.toLocaleString()} characters extracted).
                  </div>
                )}
              </div>
            </div>
          </>
        ) : null}
      </main>
    </div>
  );
};
