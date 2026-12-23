import React, { useEffect, useState } from 'react';
import {
  Send,
  Sparkles,
  Check,
  Undo2,
  FilePlus2,
  BarChart2,
  X,
  Paperclip,
  ScrollText,
  ShieldCheck,
  Pin,
  PinOff,
} from 'lucide-react';
import type {
  AiAgentLogEntry,
  AiAgentMode,
  AiChatMessage,
  AiProposedAction,
  AiUsageLog,
  DocumentSummary,
  WorkspaceDocument,
} from '../types/office';
import type { TranslationStrings } from '../i18n/translations';

interface AiAssistantPanelProps {
  activeDoc: WorkspaceDocument | null;
  documents: DocumentSummary[];
  model: string;
  onModelChange: (m: string) => void;
  offlineAi: boolean;
  onToggleOfflineAi: () => void;
  onApplyProposedAction: (action: AiProposedAction) => void | Promise<void>;
  onUndoLastAiAction: () => void;
  canUndoAi: boolean;
  t: TranslationStrings;
  onClose?: () => void;
  pinned?: boolean;
  onTogglePin?: () => void;
  floating?: boolean;
}

const AGENT_MODES: Array<{ value: AiAgentMode; label: string }> = [
  { value: 'chat', label: '1. Chat Mode' },
  { value: 'document', label: '2. Document Mode' },
  { value: 'spreadsheet', label: '3. Spreadsheet Mode' },
  { value: 'presentation', label: '4. Presentation Mode' },
  { value: 'research', label: '5. Research Mode' },
  { value: 'datascience', label: '6. Data Science Mode' },
  { value: 'pdf', label: '7. PDF Mode' },
  { value: 'automation', label: '8. Automation Mode' },
  { value: 'coding', label: '9. Coding Mode' },
  { value: 'workflow', label: '10. Workflow Mode' },
];

export const AiAssistantPanel: React.FC<AiAssistantPanelProps> = ({
  activeDoc,
  documents,
  model,
  onModelChange,
  offlineAi,
  onToggleOfflineAi,
  onApplyProposedAction,
  onUndoLastAiAction,
  canUndoAi,
  t,
  onClose,
  pinned = true,
  onTogglePin,
  floating = false,
}) => {
  const [messages, setMessages] = useState<AiChatMessage[]>([]);
  const [agentMode, setAgentMode] = useState<AiAgentMode>('chat');
  const [input, setInput] = useState('');
  const [thinkingDepth, setThinkingDepth] = useState<'low' | 'medium' | 'high'>('medium');
  const [extraDocIds, setExtraDocIds] = useState<string[]>([]);
  const [showContextPicker, setShowContextPicker] = useState(false);
  const [showUsage, setShowUsage] = useState(false);
  const [showAgentLogs, setShowAgentLogs] = useState(false);
  const [agentLogs, setAgentLogs] = useState<AiAgentLogEntry[]>([]);
  const [usageData, setUsageData] = useState<{
    logs: AiUsageLog[];
    totals: { requests: number; tokens: number; costUsd: number };
  } | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const loadUsage = async () => {
    try {
      const res = await fetch('/api/ai/usage');
      if (res.ok) setUsageData(await res.json());
    } catch {
      // ignore transient error
    }
  };

  const loadAgentLogs = async () => {
    try {
      const res = await fetch('/api/ai/agent/logs');
      if (res.ok) {
        const d = await res.json();
        setAgentLogs(d.logs || []);
      }
    } catch {
      // ignore
    }
  };

  useEffect(() => {
    if (showUsage) void loadUsage();
  }, [showUsage]);

  useEffect(() => {
    if (showAgentLogs) void loadAgentLogs();
  }, [showAgentLogs]);

  const sendMessage = async (promptText: string) => {
    const trimmed = promptText.trim();
    if (!trimmed || loading) return;

    const userMsg: AiChatMessage = {
      id: `msg-${Date.now()}-u`,
      role: 'user',
      text: trimmed,
      mode: agentMode,
      createdAt: new Date().toISOString(),
    };

    const nextHistory = [...messages, userMsg];
    setMessages(nextHistory);
    setInput('');
    setLoading(true);
    setError(null);

    try {
      const res = await fetch('/api/ai/chat', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: trimmed,
          mode: agentMode,
          model,
          thinkingDepth,
          offlineOnly: offlineAi,
          activeDocId: activeDoc?.id,
          extraDocIds,
          history: nextHistory.map((m) => ({ role: m.role, text: m.text })),
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'AI request failed');

      const assistantMsg: AiChatMessage = {
        id: `msg-${Date.now()}-a`,
        role: 'assistant',
        text: data.reply,
        mode: agentMode,
        model,
        offlineMode: Boolean(data.offlineMode),
        sources: Array.isArray(data.sources) ? data.sources : undefined,
        provenanceId: typeof data.provenanceId === 'number' ? data.provenanceId : undefined,
        steps: Array.isArray(data.steps) ? data.steps : undefined,
        proposedAction: data.proposedAction,
        applied: false,
        createdAt: new Date().toISOString(),
      };
      setMessages((prev) => [...prev, assistantMsg]);
      if (showUsage) void loadUsage();
      if (showAgentLogs) void loadAgentLogs();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Unable to reach AI service');
    } finally {
      setLoading(false);
    }
  };

  const handleApply = async (msgId: string, action: AiProposedAction) => {
    await onApplyProposedAction(action);
    setMessages((prev) => prev.map((m) => (m.id === msgId ? { ...m, applied: true } : m)));
  };

  const toggleExtraDoc = (id: string) => {
    setExtraDocIds((prev) => (prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]));
  };

  const quickPrompts = activeDoc
    ? activeDoc.type === 'xlsx'
      ? [
          'Summarize key trends and outliers in this sheet',
          'Create an executive Word report summarizing this spreadsheet',
          'Suggest formulas for growth variance and averages',
        ]
      : activeDoc.type === 'pptx'
      ? [
          'Expand this deck with 5 more executive slides',
          'Translate all slides into French',
        ]
      : activeDoc.type === 'pdf'
      ? [
          'Summarize the key findings in 5 concise bullet points',
          'Extract actionable follow-up tasks from this document',
        ]
      : [
          'Summarize this document into executive takeaways',
          'Turn this document into a new 6-slide presentation deck',
          'Translate into Arabic (RTL) preserving headings',
        ]
    : [
        'Draft a strategic Q4 executive briefing report as a new Word document',
        'Create a 6-slide executive briefing deck on AI adoption',
        'Break down our Q3 rollout into Kanban action tasks',
      ];

  const getActionLabel = (action: AiProposedAction) => {
    if (action.type === 'create_docx') return 'Create New Word Document';
    if (action.type === 'create_pptx') return 'Create New Slide Deck';
    if (action.type === 'create_tasks') return 'Add Tasks to Kanban Board';
    return t.applyChanges;
  };

  return (
    <aside
      className={`w-full sm:w-[320px] xl:w-[340px] border-s border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-col h-full shrink-0 ${
        floating ? 'shadow-2xl' : ''
      }`}
    >
      {/* Header */}
      <div className="px-3.5 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <Sparkles className="w-4 h-4 text-blue-600 dark:text-blue-400 shrink-0" />
          <h2 className="text-xs font-semibold text-slate-900 dark:text-white truncate">{t.aiAssistant}</h2>
        </div>
        <div className="flex items-center gap-1">
          {canUndoAi && (
            <button
              type="button"
              onClick={onUndoLastAiAction}
              className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
              title="Undo last AI edit"
            >
              <Undo2 className="w-3 h-3" />
              {t.undo}
            </button>
          )}
          <button
            type="button"
            onClick={() => {
              setShowAgentLogs((v) => !v);
              setShowUsage(false);
            }}
            className={`p-1.5 rounded text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 ${
              showAgentLogs ? 'bg-slate-100 dark:bg-slate-800 text-blue-600' : ''
            }`}
            title="Agent Action History"
          >
            <ScrollText className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => {
              setShowUsage((v) => !v);
              setShowAgentLogs(false);
            }}
            className={`p-1.5 rounded text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 ${
              showUsage ? 'bg-slate-100 dark:bg-slate-800 text-blue-600' : ''
            }`}
            title="Token & Cost Ledger"
          >
            <BarChart2 className="w-4 h-4" />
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
              title={pinned ? 'Unpin panel (auto-hide overlay)' : 'Pin panel docked'}
            >
              {pinned ? <Pin className="w-3.5 h-3.5" /> : <PinOff className="w-3.5 h-3.5" />}
            </button>
          )}
          {onClose && (
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 rounded text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              title="Hide AI Panel"
            >
              <X className="w-4 h-4" />
            </button>
          )}
        </div>
      </div>

      {/* Mode, Model & Context Controls */}
      <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/50 space-y-2">
        <div className="flex items-center gap-2 text-xs">
          <select
            aria-label="Agent Mode"
            value={agentMode}
            onChange={(e) => setAgentMode(e.target.value as AiAgentMode)}
            className="w-full h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 font-medium text-slate-800 dark:text-slate-100"
          >
            {AGENT_MODES.map((m) => (
              <option key={m.value} value={m.value}>
                {m.label}
              </option>
            ))}
          </select>
        </div>

        <div className="flex items-center gap-2 text-xs">
          <select
            aria-label={t.modelLabel}
            value={model}
            onChange={(e) => onModelChange(e.target.value)}
            className="flex-1 h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-200"
          >
            <option value="auto">Auto Free Router (Best per Task)</option>
            <option value="gemini-helium">Gemini Helium — Best Free</option>
            <option value="gemini-3.5-flash-lite">Gemini Flash Lite — Fastest Free</option>
            <option value="gemini-4-hydrogen">Gemini 4 Hydrogen — Deep Free</option>
          </select>

          <select
            aria-label="Reasoning depth"
            value={thinkingDepth}
            onChange={(e) => setThinkingDepth(e.target.value as 'low' | 'medium' | 'high')}
            className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-200"
          >
            <option value="low">Depth: Low</option>
            <option value="medium">Depth: Med</option>
            <option value="high">Depth: High</option>
          </select>
        </div>
        <div className="text-[10px] leading-snug text-slate-500 dark:text-slate-400 px-0.5">
          Free-tier routing: <strong className="text-slate-600 dark:text-slate-300">Helium</strong> (Writer, PDF, Slides, OCR, Research) ·{' '}
          <strong className="text-slate-600 dark:text-slate-300">Flash Lite</strong> (Quick Edits, SQL, Notes) ·{' '}
          <strong className="text-slate-600 dark:text-slate-300">Hydrogen</strong> (Deep Reasoning) — auto-failover on 503/429.
        </div>

        <button
          type="button"
          onClick={onToggleOfflineAi}
          className={`w-full px-2.5 py-1.5 rounded text-[11px] font-medium border flex items-center justify-between transition-colors ${
            offlineAi
              ? 'bg-emerald-50 dark:bg-emerald-950/30 border-emerald-200 dark:border-emerald-800 text-emerald-700 dark:text-emerald-300'
              : 'bg-white dark:bg-slate-900 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
          }`}
        >
          <span className="flex items-center gap-1.5">
            <ShieldCheck className="w-3.5 h-3.5" />
            {offlineAi ? t.offlineAiLabel : t.cloudAiLabel}
          </span>
          <span className="font-mono-tabular text-[10px]">
            {offlineAi ? '0 outbound calls' : 'Toggle'}
          </span>
        </button>

        <div className="flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
          <span className="truncate max-w-[230px]">
            Context: {activeDoc ? activeDoc.title : 'Workspace Overview'}
            {extraDocIds.length > 0 ? ` + ${extraDocIds.length} files` : ''}
          </span>
          <button
            type="button"
            onClick={() => setShowContextPicker((v) => !v)}
            className="flex items-center gap-1 text-blue-600 dark:text-blue-400 hover:underline whitespace-nowrap shrink-0"
          >
            <Paperclip className="w-3 h-3" />
            Attach Files
          </button>
        </div>

        {showContextPicker && (
          <div className="p-2 rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 max-h-36 overflow-y-auto space-y-1">
            {documents
              .filter((d) => d.id !== activeDoc?.id)
              .map((d) => (
                <label key={d.id} className="flex items-center gap-2 text-xs py-0.5 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={extraDocIds.includes(d.id)}
                    onChange={() => toggleExtraDoc(d.id)}
                  />
                  <span className="truncate flex-1">{d.title}</span>
                  <span className="text-[10px] text-slate-400 uppercase">{d.type}</span>
                </label>
              ))}
          </div>
        )}
      </div>

      {/* Token Usage Drawer */}
      {showUsage && usageData && (
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-xs space-y-1.5">
          <div className="flex items-center justify-between font-medium text-slate-700 dark:text-slate-200">
            <span>Session AI Telemetry</span>
            <span className="font-mono-tabular">
              {usageData.totals.tokens.toLocaleString()} tok · ${usageData.totals.costUsd.toFixed(4)}
            </span>
          </div>
          <div className="text-[11px] text-slate-500 tabular-nums">
            {usageData.totals.requests} completed requests stored locally in SQLite.
          </div>
        </div>
      )}

      {/* Agent Audit Log Drawer */}
      {showAgentLogs && (
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-xs space-y-2 max-h-44 overflow-y-auto">
          <div className="font-semibold text-slate-700 dark:text-slate-200">
            Agent Action Audit Log ({agentLogs.length})
          </div>
          {agentLogs.length === 0 ? (
            <div className="text-[11px] text-slate-400">No logged agent runs yet.</div>
          ) : (
            agentLogs.slice(0, 8).map((log) => (
              <div key={log.id} className="p-2 rounded bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 space-y-0.5">
                <div className="flex items-center justify-between text-[11px]">
                  <span className="font-semibold uppercase text-blue-600">{log.mode}</span>
                  <span className="font-mono-tabular text-slate-400">{new Date(log.createdAt).toLocaleTimeString()}</span>
                </div>
                <div className="truncate text-slate-700 dark:text-slate-200">{log.prompt}</div>
                <div className="truncate text-[10px] text-slate-400">{log.stepsSummary}</div>
              </div>
            ))
          )}
        </div>
      )}

      {/* Conversation Thread */}
      <div className="flex-1 overflow-y-auto p-4 space-y-4">
        {messages.length === 0 ? (
          <div className="space-y-4 py-4">
            <p className="text-xs leading-relaxed text-slate-500 dark:text-slate-400">
              Select an Agent Mode above to work across documents, spreadsheets, presentations, research citations, econometrics, or automated multi-app workflows with full preview &amp; rollback.
            </p>
            <div className="space-y-1.5">
              {quickPrompts.map((qp) => (
                <button
                  key={qp}
                  type="button"
                  onClick={() => void sendMessage(qp)}
                  className="w-full text-start px-3 py-2 text-xs rounded-md border border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 transition-colors"
                >
                  {qp}
                </button>
              ))}
            </div>
          </div>
        ) : (
          messages.map((msg) => (
            <div key={msg.id} className={`flex flex-col gap-1.5 ${msg.role === 'user' ? 'items-end' : 'items-start'}`}>
              {msg.steps && msg.steps.length > 0 && (
                <div className="w-full rounded border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 px-3 py-2 text-[11px] text-slate-500 space-y-1">
                  <div className="font-semibold text-slate-700 dark:text-slate-300 uppercase tracking-wider text-[10px]">
                    Agent Plan ({msg.mode || 'chat'})
                  </div>
                  {msg.steps.map((s, idx) => (
                    <div key={idx} className="truncate">
                      {idx + 1}. {s}
                    </div>
                  ))}
                </div>
              )}

              <div
                className={`max-w-[92%] rounded-lg px-3.5 py-2.5 text-xs leading-relaxed whitespace-pre-wrap ${
                  msg.role === 'user'
                    ? 'bg-slate-900 dark:bg-blue-600 text-white'
                    : 'bg-slate-100 dark:bg-slate-800 text-slate-800 dark:text-slate-100'
                }`}
              >
                {msg.text}
              </div>

              {msg.role === 'assistant' && (msg.sources?.length || msg.provenanceId) && (
                <div className="text-[10.5px] text-slate-500 dark:text-slate-400 px-1 flex flex-wrap items-center gap-1.5">
                  <span>{msg.offlineMode ? 'Offline Local' : 'Cloud Hybrid'}</span>
                  {msg.provenanceId && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span className="font-mono-tabular">Audit #{msg.provenanceId}</span>
                    </>
                  )}
                  {msg.sources && msg.sources.length > 0 && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span className="truncate max-w-[240px]">Sources: {msg.sources.join(', ')}</span>
                    </>
                  )}
                </div>
              )}

              {msg.proposedAction && (
                <div className="w-full rounded-md border border-blue-200 dark:border-blue-900 bg-blue-50/70 dark:bg-blue-950/30 p-3 space-y-2">
                  <div className="flex items-start gap-2 text-xs text-slate-800 dark:text-slate-200">
                    <FilePlus2 className="w-4 h-4 text-blue-600 dark:text-blue-400 shrink-0 mt-0.5" />
                    <div>
                      <div className="font-semibold">Preview &amp; Permission Required</div>
                      <div className="text-slate-600 dark:text-slate-400 mt-0.5">
                        {msg.proposedAction.summary}
                      </div>
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      disabled={msg.applied}
                      onClick={() => void handleApply(msg.id, msg.proposedAction!)}
                      className={`px-3 py-1.5 text-xs font-medium rounded flex items-center gap-1.5 ${
                        msg.applied
                          ? 'bg-emerald-600 text-white'
                          : 'bg-blue-600 text-white hover:bg-blue-500'
                      }`}
                    >
                      <Check className="w-3.5 h-3.5" />
                      {msg.applied ? t.applied : getActionLabel(msg.proposedAction)}
                    </button>
                  </div>
                </div>
              )}
            </div>
          ))
        )}

        {loading && (
          <div className="text-xs text-slate-400 px-2">Executing {agentMode} workflow &amp; inspecting context...</div>
        )}
        {error && (
          <div className="p-2.5 rounded border border-red-200 dark:border-red-900 bg-red-50 dark:bg-red-950/40 text-xs text-red-700 dark:text-red-300">
            {error}
          </div>
        )}
      </div>

      {/* Prompt Input */}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          void sendMessage(input);
        }}
        className="p-3 border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900"
      >
        <div className="flex items-end gap-2">
          <textarea
            rows={2}
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                void sendMessage(input);
              }
            }}
            placeholder={t.askAiPlaceholder}
            className="flex-1 p-2.5 text-xs rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 outline-none focus:border-blue-500 resize-none"
          />
          <button
            type="submit"
            disabled={loading || !input.trim()}
            className="h-9 w-9 flex items-center justify-center rounded-md bg-blue-600 text-white hover:bg-blue-500 disabled:opacity-40 shrink-0"
            title="Send"
          >
            <Send className="w-4 h-4" />
          </button>
        </div>
      </form>
    </aside>
  );
};
