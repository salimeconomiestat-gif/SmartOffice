import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  Network,
  Play,
  ShieldCheck,
  Gauge,
  RefreshCw,
  FileText,
  Table2,
  Presentation,
  BookOpen,
  CheckSquare,
  ExternalLink,
  Loader2,
  FlaskConical,
  CheckCircle2,
  AlertTriangle,
} from 'lucide-react';
import type {
  ContradictionAlert,
  DocumentIntelligenceGraph,
  DocumentSummary,
  FlagshipPipelineResult,
  IntelGraphNode,
  IntelNodeKind,
  ProvenanceRecord,
} from '../types/office';

interface BenchmarkData {
  measuredAt: string;
  runtime: string;
  ftsLatencyMs: number;
  ftsHitsCount: number;
  graphBuildMs: number;
  graphNodes: number;
  graphEdges: number;
  sqlLatencyMs: number;
  sandboxRowCount: number;
  olsLatencyMs: number;
  olsSampleR2: number;
}

interface IntelligenceGraphStudioProps {
  documents: DocumentSummary[];
  offlineAi: boolean;
  onToggleOfflineAi: () => void;
  onOpenDoc: (id: string) => void;
  onRefreshDocuments: () => void;
}

type StudioTab = 'graph' | 'flagship' | 'provenance' | 'lab';

const KIND_COLOR: Record<IntelNodeKind, { fill: string; stroke: string; text: string }> = {
  document: { fill: '#eff6ff', stroke: '#2563eb', text: '#1e3a8a' },
  spreadsheet: { fill: '#ecfdf5', stroke: '#059669', text: '#064e3b' },
  presentation: { fill: '#fff7ed', stroke: '#ea580c', text: '#7c2d12' },
  pdf: { fill: '#fff1f2', stroke: '#e11d48', text: '#881337' },
  markdown: { fill: '#eef2ff', stroke: '#4f46e5', text: '#312e81' },
  citation: { fill: '#fefce8', stroke: '#ca8a04', text: '#713f12' },
  task: { fill: '#f8fafc', stroke: '#475569', text: '#0f172a' },
  provenance: { fill: '#f0fdf4', stroke: '#16a34a', text: '#14532d' },
};

export const IntelligenceGraphStudio: React.FC<IntelligenceGraphStudioProps> = ({
  documents,
  offlineAi,
  onToggleOfflineAi,
  onOpenDoc,
  onRefreshDocuments,
}) => {
  const [tab, setTab] = useState<StudioTab>('graph');
  const [graph, setGraph] = useState<DocumentIntelligenceGraph | null>(null);
  const [provenance, setProvenance] = useState<ProvenanceRecord[]>([]);
  const [contradictions, setContradictions] = useState<ContradictionAlert[]>([]);
  const [benchmark, setBenchmark] = useState<BenchmarkData | null>(null);
  const [kindFilter, setKindFilter] = useState<IntelNodeKind | 'all'>('all');
  const [selectedNode, setSelectedNode] = useState<IntelGraphNode | null>(null);
  const [loading, setLoading] = useState(false);

  const spreadsheets = useMemo(() => documents.filter((d) => d.type === 'xlsx'), [documents]);
  const [selectedSheetId, setSelectedSheetId] = useState<string>('');
  const [pipelineTopic, setPipelineTopic] = useState('Regional Digital Productivity & Revenue Assessment');
  const [pipelineRunning, setPipelineRunning] = useState(false);
  const [pipelineResult, setPipelineResult] = useState<FlagshipPipelineResult | null>(null);
  const [pipelineError, setPipelineError] = useState<string | null>(null);

  useEffect(() => {
    if (!selectedSheetId && spreadsheets.length > 0) {
      setSelectedSheetId(spreadsheets[0].id);
    }
  }, [spreadsheets, selectedSheetId]);

  const loadWorkspaceIntel = useCallback(async () => {
    setLoading(true);
    try {
      const [gRes, pRes, bRes, cRes] = await Promise.all([
        fetch('/api/graph'),
        fetch('/api/provenance'),
        fetch('/api/innovation/benchmark'),
        fetch('/api/innovation/contradictions'),
      ]);
      if (gRes.ok) {
        const gData = (await gRes.json()) as DocumentIntelligenceGraph;
        setGraph(gData);
        if (gData.nodes.length > 0) {
          setSelectedNode((prev) =>
            prev ? gData.nodes.find((n) => n.id === prev.id) || gData.nodes[0] : gData.nodes[0]
          );
        }
      }
      if (pRes.ok) {
        const pData = await pRes.json();
        setProvenance(pData.records || []);
      }
      if (bRes.ok) {
        setBenchmark((await bRes.json()) as BenchmarkData);
      }
      if (cRes.ok) {
        const cData = await cRes.json();
        setContradictions(cData.alerts || []);
      }
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void loadWorkspaceIntel();
  }, [loadWorkspaceIntel]);

  const runFlagshipPipeline = async () => {
    setPipelineRunning(true);
    setPipelineError(null);
    try {
      const res = await fetch('/api/innovation/flagship-demo', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sheetDocId: selectedSheetId || undefined,
          topic: pipelineTopic,
          offlineOnly: offlineAi,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Pipeline failed');
      setPipelineResult(data as FlagshipPipelineResult);
      onRefreshDocuments();
      await loadWorkspaceIntel();
    } catch (err) {
      setPipelineError(err instanceof Error ? err.message : 'Pipeline execution error');
    } finally {
      setPipelineRunning(false);
    }
  };

  const visibleNodes = useMemo(() => {
    if (!graph) return [];
    if (kindFilter === 'all') return graph.nodes;
    return graph.nodes.filter((n) => n.kind === kindFilter);
  }, [graph, kindFilter]);

  const visibleNodeIds = useMemo(() => new Set(visibleNodes.map((n) => n.id)), [visibleNodes]);

  const visibleEdges = useMemo(() => {
    if (!graph) return [];
    return graph.edges.filter((e) => visibleNodeIds.has(e.from) && visibleNodeIds.has(e.to));
  }, [graph, visibleNodeIds]);

  const selectedNodeEdges = useMemo(() => {
    if (!graph || !selectedNode) return [];
    return graph.edges.filter((e) => e.from === selectedNode.id || e.to === selectedNode.id);
  }, [graph, selectedNode]);

  const svgHeight = useMemo(() => {
    const maxY = visibleNodes.reduce((m, n) => Math.max(m, n.y), 460);
    return Math.max(540, maxY + 90);
  }, [visibleNodes]);

  return (
    <div className="flex-1 overflow-y-auto p-6 space-y-6 bg-slate-50 dark:bg-slate-950">
      {/* Header */}
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h1 className="text-xl font-bold tracking-tight text-slate-900 dark:text-white">
            Universal Document Intelligence, Provenance &amp; Innovation Hub
          </h1>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-1 max-w-2xl">
            Inspect cross-document lineage, execute the verifiable Research-to-Decision pipeline, audit AI calculations, and benchmark local engines.
          </p>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onToggleOfflineAi}
            className={`px-3 py-1.5 text-xs font-medium rounded-md border flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors ${
              offlineAi
                ? 'bg-emerald-600 border-emerald-600 text-white'
                : 'bg-white dark:bg-slate-900 border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
            }`}
          >
            <ShieldCheck className="w-3.5 h-3.5" />
            {offlineAi ? 'Offline Private AI: ON' : 'Cloud Gemini Hybrid: ON'}
          </button>

          <button
            type="button"
            onClick={() => void loadWorkspaceIntel()}
            disabled={loading}
            className="px-3 py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-1.5 whitespace-nowrap shrink-0"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} />
            Refresh Graph
          </button>
        </div>
      </div>

      {/* Top Metrics Strip */}
      {graph && (
        <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Indexed Files</div>
            <div className="text-2xl font-bold tabular-nums mt-1">{graph.stats.documents}</div>
          </div>
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Research Citations</div>
            <div className="text-2xl font-bold tabular-nums mt-1">{graph.stats.citations}</div>
          </div>
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Linked Tasks</div>
            <div className="text-2xl font-bold tabular-nums mt-1">{graph.stats.tasks}</div>
          </div>
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Provenance Records</div>
            <div className="text-2xl font-bold tabular-nums text-emerald-600 dark:text-emerald-400 mt-1">
              {graph.stats.provenanceRecords}
            </div>
          </div>
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400">Knowledge Edges</div>
            <div className="text-2xl font-bold tabular-nums text-blue-600 dark:text-blue-400 mt-1">
              {graph.stats.edges}
            </div>
          </div>
        </div>
      )}

      {/* Contradiction & Stale Deliverable Impact Banner (One Project, Many Deliverables) */}
      {contradictions.length > 0 && (
        <div className="rounded-lg bg-white dark:bg-slate-900 border border-amber-200 dark:border-amber-900 p-4 space-y-2.5">
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-bold text-amber-700 dark:text-amber-400">
              <AlertTriangle className="w-4 h-4 shrink-0" />
              Cross-Document Contradiction &amp; Deliverable Impact Audit ({contradictions.length})
            </div>
            <button
              type="button"
              onClick={() => setTab('flagship')}
              className="text-xs font-medium text-blue-600 dark:text-blue-400 hover:underline"
            >
              Sync via Flagship Pipeline
            </button>
          </div>
          <div className="divide-y divide-slate-100 dark:divide-slate-800">
            {contradictions.slice(0, 4).map((c) => (
              <div key={c.id} className="py-2 flex items-center justify-between gap-3 text-xs">
                <div className="min-w-0">
                  <span className="font-semibold text-slate-800 dark:text-slate-100">{c.sourceTitle}: </span>
                  <span className="text-slate-600 dark:text-slate-300">{c.description}</span>
                </div>
                {c.sourceDocId && (
                  <button
                    type="button"
                    onClick={() => onOpenDoc(c.sourceDocId!)}
                    className="text-blue-600 dark:text-blue-400 hover:underline whitespace-nowrap shrink-0"
                  >
                    Inspect
                  </button>
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Segmented Navigation Tabs */}
      <div className="flex items-center gap-1 border-b border-slate-200 dark:border-slate-800 pb-3 overflow-x-auto">
        {(
          [
            { id: 'graph', label: 'Document Intelligence Graph', icon: <Network className="w-3.5 h-3.5" /> },
            { id: 'flagship', label: 'Flagship Pipeline: Research to Decision', icon: <Play className="w-3.5 h-3.5" /> },
            { id: 'provenance', label: 'Verifiable Provenance Ledger', icon: <ShieldCheck className="w-3.5 h-3.5" /> },
            { id: 'lab', label: 'Innovation Lab & Measured Benchmarks', icon: <Gauge className="w-3.5 h-3.5" /> },
          ] as Array<{ id: StudioTab; label: string; icon: React.ReactNode }>
        ).map((item) => (
          <button
            key={item.id}
            type="button"
            onClick={() => setTab(item.id)}
            className={`px-3 py-1.5 text-xs font-medium rounded-md flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors ${
              tab === item.id
                ? 'bg-slate-900 dark:bg-blue-600 text-white'
                : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800'
            }`}
          >
            {item.icon}
            {item.label}
          </button>
        ))}
      </div>

      {/* TAB 1: Universal Document Intelligence Graph */}
      {tab === 'graph' && (
        <div className="grid grid-cols-1 xl:grid-cols-3 gap-4 items-start">
          <div className="xl:col-span-2 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-hidden">
            <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs font-semibold text-slate-800 dark:text-slate-100">
                Cross-Document Knowledge Graph ({visibleNodes.length} nodes · {visibleEdges.length} links)
              </span>
              <div className="flex items-center gap-1 overflow-x-auto">
                {(
                  [
                    { k: 'all', label: 'All' },
                    { k: 'document', label: 'Word' },
                    { k: 'spreadsheet', label: 'Excel' },
                    { k: 'presentation', label: 'Slides' },
                    { k: 'citation', label: 'Citations' },
                    { k: 'task', label: 'Tasks' },
                    { k: 'provenance', label: 'Audits' },
                  ] as Array<{ k: IntelNodeKind | 'all'; label: string }>
                ).map((f) => (
                  <button
                    key={f.k}
                    type="button"
                    onClick={() => setKindFilter(f.k)}
                    className={`px-2 py-1 text-[11px] font-medium rounded whitespace-nowrap ${
                      kindFilter === f.k
                        ? 'bg-slate-900 dark:bg-blue-600 text-white'
                        : 'text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    {f.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="overflow-x-auto bg-slate-50/50 dark:bg-slate-950/60">
              <svg viewBox={`0 0 1120 ${svgHeight}`} className="w-full min-w-[780px] h-auto select-none">
                <defs>
                  <marker id="intel-arrow" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto">
                    <path d="M0,0 L8,4 L0,8 Z" fill="#94a3b8" />
                  </marker>
                </defs>

                {visibleEdges.map((edge) => {
                  const fromNode = visibleNodes.find((n) => n.id === edge.from);
                  const toNode = visibleNodes.find((n) => n.id === edge.to);
                  if (!fromNode || !toNode) return null;
                  const isHighlighted =
                    selectedNode && (edge.from === selectedNode.id || edge.to === selectedNode.id);
                  const x1 = fromNode.x + 88;
                  const y1 = fromNode.y + 24;
                  const x2 = toNode.x + 88;
                  const y2 = toNode.y + 24;
                  const mx = (x1 + x2) / 2;
                  const my = (y1 + y2) / 2;

                  return (
                    <g key={edge.id}>
                      <line
                        x1={x1}
                        y1={y1}
                        x2={x2}
                        y2={y2}
                        stroke={isHighlighted ? '#2563eb' : '#cbd5e1'}
                        strokeWidth={isHighlighted ? 2 : 1.25}
                        strokeDasharray={edge.relation.startsWith('shared') ? '4 3' : undefined}
                        markerEnd="url(#intel-arrow)"
                      />
                      {isHighlighted && (
                        <text
                          x={mx}
                          y={my - 4}
                          textAnchor="middle"
                          fontSize="10"
                          fill="#2563eb"
                          fontWeight="600"
                        >
                          {edge.relation}
                        </text>
                      )}
                    </g>
                  );
                })}

                {visibleNodes.map((node) => {
                  const palette = KIND_COLOR[node.kind];
                  const isSelected = selectedNode?.id === node.id;
                  return (
                    <g
                      key={node.id}
                      onClick={() => setSelectedNode(node)}
                      className="cursor-pointer"
                    >
                      <rect
                        x={node.x}
                        y={node.y}
                        width="176"
                        height="48"
                        rx="6"
                        fill={palette.fill}
                        stroke={isSelected ? '#0f172a' : palette.stroke}
                        strokeWidth={isSelected ? 2.2 : 1.25}
                      />
                      <text
                        x={node.x + 10}
                        y={node.y + 20}
                        fontSize="11.5"
                        fontWeight="600"
                        fill={palette.text}
                      >
                        {node.label.length > 23 ? `${node.label.slice(0, 22)}…` : node.label}
                      </text>
                      <text x={node.x + 10} y={node.y + 36} fontSize="9.5" fill="#64748b">
                        {node.subtitle.length > 28 ? `${node.subtitle.slice(0, 27)}…` : node.subtitle}
                      </text>
                    </g>
                  );
                })}
              </svg>
            </div>
          </div>

          {/* Node Inspector */}
          <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 p-4 space-y-4">
            {selectedNode ? (
              <>
                <div className="space-y-1">
                  <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Node Inspector · {selectedNode.kind}
                  </div>
                  <h2 className="text-sm font-bold text-slate-900 dark:text-white">{selectedNode.label}</h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400">{selectedNode.subtitle}</p>
                </div>

                {selectedNode.excerpt && (
                  <div className="p-3 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-xs text-slate-700 dark:text-slate-300 leading-relaxed">
                    {selectedNode.excerpt}
                  </div>
                )}

                {selectedNode.docId && (
                  <button
                    type="button"
                    onClick={() => onOpenDoc(selectedNode.docId!)}
                    className="w-full px-3 py-2 text-xs font-semibold rounded-md bg-blue-600 hover:bg-blue-500 text-white flex items-center justify-center gap-1.5"
                  >
                    <ExternalLink className="w-3.5 h-3.5" />
                    Open Linked Workspace File
                  </button>
                )}

                <div className="space-y-2 pt-2 border-t border-slate-100 dark:border-slate-800">
                  <div className="text-xs font-semibold text-slate-700 dark:text-slate-200">
                    Connected Relationships ({selectedNodeEdges.length})
                  </div>
                  {selectedNodeEdges.length === 0 ? (
                    <div className="text-xs text-slate-400">No active cross-document edges on this node.</div>
                  ) : (
                    <div className="space-y-1.5 max-h-56 overflow-y-auto">
                      {selectedNodeEdges.map((edge) => {
                        const peerId = edge.from === selectedNode.id ? edge.to : edge.from;
                        const peer = graph?.nodes.find((n) => n.id === peerId);
                        return (
                          <button
                            key={edge.id}
                            type="button"
                            onClick={() => peer && setSelectedNode(peer)}
                            className="w-full text-start px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs flex items-center justify-between gap-2"
                          >
                            <span className="truncate font-medium text-slate-800 dark:text-slate-200">
                              {peer?.label || peerId}
                            </span>
                            <span className="text-[11px] font-mono-tabular text-blue-600 dark:text-blue-400 shrink-0">
                              {edge.relation}
                            </span>
                          </button>
                        );
                      })}
                    </div>
                  )}
                </div>
              </>
            ) : (
              <div className="text-xs text-slate-400 py-8 text-center">
                Select any node in the Intelligence Graph to inspect its provenance and relationships.
              </div>
            )}
          </div>
        </div>
      )}

      {/* TAB 2: Flagship Pipeline — "From Research to Decision" */}
      {tab === 'flagship' && (
        <div className="space-y-4">
          <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 p-5 space-y-4">
            <div>
              <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                End-to-End Pipeline: From Research &amp; Spreadsheets to Verifiable Executive Deliverables
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
                Ingests your selected Excel dataset and bibliographic library, runs exact deterministic OLS &amp; HC1 regressions in TypeScript, generates cross-linked Word (.docx), PowerPoint (.pptx), and Markdown (.md) deliverables, and logs verifiable lineage in SQLite.
              </p>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                  Source Excel Dataset
                </label>
                <select
                  value={selectedSheetId}
                  onChange={(e) => setSelectedSheetId(e.target.value)}
                  className="w-full h-9 px-3 text-xs rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
                >
                  {spreadsheets.map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.title}
                    </option>
                  ))}
                </select>
              </div>

              <div className="md:col-span-2">
                <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                  Decision Briefing Topic
                </label>
                <input
                  type="text"
                  value={pipelineTopic}
                  onChange={(e) => setPipelineTopic(e.target.value)}
                  className="w-full h-9 px-3 text-xs rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
                />
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
              <div className="text-xs text-slate-500">
                Execution Engine:{' '}
                <span className="font-semibold text-slate-800 dark:text-slate-200">
                  {offlineAi ? 'Offline Deterministic Engine (0 outbound calls)' : 'Cloud Gemini Hybrid + Deterministic OLS'}
                </span>
              </div>

              <button
                type="button"
                onClick={() => void runFlagshipPipeline()}
                disabled={pipelineRunning || spreadsheets.length === 0}
                className="px-4 py-2 text-xs font-semibold rounded-md bg-blue-600 hover:bg-blue-500 text-white flex items-center gap-2 whitespace-nowrap disabled:opacity-50"
              >
                {pipelineRunning ? <Loader2 className="w-4 h-4 animate-spin" /> : <Play className="w-4 h-4" />}
                {pipelineRunning ? 'Running 5-Stage Pipeline...' : 'Run Flagship Pipeline'}
              </button>
            </div>

            {pipelineError && (
              <div className="p-3 rounded border border-rose-200 dark:border-rose-900 bg-rose-50 dark:bg-rose-950/30 text-xs text-rose-700 dark:text-rose-300">
                {pipelineError}
              </div>
            )}
          </div>

          {pipelineResult && (
            <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 p-5 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2 text-sm font-bold text-emerald-700 dark:text-emerald-400">
                  <CheckCircle2 className="w-4 h-4" />
                  Pipeline Completed · Provenance #{pipelineResult.provenanceId}
                </div>
                <span className="text-xs font-mono-tabular text-slate-500">
                  {pipelineResult.durationMs} ms · {pipelineResult.offlineMode ? 'Offline Verified' : 'Cloud Hybrid'}
                </span>
              </div>

              <div className="p-3 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-xs font-mono-tabular text-slate-800 dark:text-slate-200">
                {pipelineResult.metricsSummary}
              </div>

              <div className="divide-y divide-slate-100 dark:divide-slate-800 border border-slate-200 dark:border-slate-800 rounded-md">
                {pipelineResult.steps.map((s) => (
                  <div key={s.step} className="px-3.5 py-2.5 flex items-start justify-between gap-4 text-xs">
                    <div>
                      <div className="font-semibold text-slate-800 dark:text-slate-100">{s.step}</div>
                      <div className="text-slate-500 dark:text-slate-400 mt-0.5">{s.detail}</div>
                    </div>
                    <span className="font-mono-tabular text-[11px] text-slate-500 whitespace-nowrap shrink-0">
                      {s.ms} ms
                    </span>
                  </div>
                ))}
              </div>

              <div className="space-y-2">
                <div className="text-xs font-semibold text-slate-700 dark:text-slate-200">
                  Generated Cross-Linked Deliverables (Saved to SQLite)
                </div>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
                  {pipelineResult.createdDocs.map((doc) => (
                    <button
                      key={doc.id}
                      type="button"
                      onClick={() => onOpenDoc(doc.id)}
                      className="p-3 rounded-md border border-slate-200 dark:border-slate-700 hover:border-blue-500 bg-slate-50 dark:bg-slate-950 text-start flex items-center justify-between gap-2 transition-colors"
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        {doc.type === 'docx' ? (
                          <FileText className="w-4 h-4 text-blue-600 shrink-0" />
                        ) : doc.type === 'pptx' ? (
                          <Presentation className="w-4 h-4 text-orange-600 shrink-0" />
                        ) : (
                          <Table2 className="w-4 h-4 text-indigo-600 shrink-0" />
                        )}
                        <div className="min-w-0">
                          <div className="text-xs font-semibold truncate">{doc.title}</div>
                          <div className="text-[11px] uppercase text-slate-400">{doc.type}</div>
                        </div>
                      </div>
                      <ExternalLink className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                    </button>
                  ))}
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* TAB 3: Verifiable Provenance Ledger */}
      {tab === 'provenance' && (
        <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 text-[11px] font-semibold text-slate-500">
                <th className="py-2.5 px-4 whitespace-nowrap">Audit ID</th>
                <th className="py-2.5 px-4 whitespace-nowrap">Type &amp; Execution</th>
                <th className="py-2.5 px-4">Verified Sources</th>
                <th className="py-2.5 px-4">Deterministic / Analytical Summary</th>
                <th className="py-2.5 px-4 whitespace-nowrap">Model / Engine</th>
                <th className="py-2.5 px-4 whitespace-nowrap">Target Deliverable</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {provenance.length === 0 ? (
                <tr>
                  <td colSpan={6} className="py-8 text-center text-slate-400">
                    No provenance entries recorded yet.
                  </td>
                </tr>
              ) : (
                provenance.map((rec) => (
                  <tr key={rec.id} className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40 align-top">
                    <td className="py-3 px-4 font-mono-tabular font-semibold whitespace-nowrap">#{rec.id}</td>
                    <td className="py-3 px-4 whitespace-nowrap">
                      <div className="font-semibold text-slate-800 dark:text-slate-100">{rec.sourceType}</div>
                      <div className="text-[11px] text-slate-500">
                        {rec.offlineMode ? 'Offline Local' : 'Cloud Hybrid'}
                      </div>
                    </td>
                    <td className="py-3 px-4 text-slate-600 dark:text-slate-300 min-w-[180px]">{rec.sourceRef}</td>
                    <td className="py-3 px-4 text-slate-800 dark:text-slate-200 min-w-[260px]">
                      <div>{rec.calculationSummary}</div>
                      {rec.confidenceNote && (
                        <div className="text-[11px] text-slate-400 mt-0.5">{rec.confidenceNote}</div>
                      )}
                    </td>
                    <td className="py-3 px-4 font-mono text-[11px] text-slate-600 dark:text-slate-300 whitespace-nowrap">
                      {rec.modelUsed}
                    </td>
                    <td className="py-3 px-4 whitespace-nowrap">
                      {documents.some((d) => d.id === rec.targetDocId) ? (
                        <button
                          type="button"
                          onClick={() => onOpenDoc(rec.targetDocId)}
                          className="text-blue-600 dark:text-blue-400 hover:underline font-medium flex items-center gap-1"
                        >
                          <ExternalLink className="w-3 h-3" />
                          Open Target
                        </button>
                      ) : (
                        <span className="text-slate-400 font-mono text-[11px]">{rec.targetDocId}</span>
                      )}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      )}

      {/* TAB 4: Global Innovation Lab & Measured Benchmarks */}
      {tab === 'lab' && (
        <div className="space-y-6">
          {/* Measured Real-Time Engine Benchmarks */}
          <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                  Measured Local Runtime Benchmarks (Live Execution — Zero Simulated Numbers)
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                  Timings measured directly on this server instance across SQLite FTS5, Graph indexing, Sandbox SQL, and OLS matrix inversion.
                </p>
              </div>
              <button
                type="button"
                onClick={() => void loadWorkspaceIntel()}
                className="px-3 py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1.5"
              >
                <Gauge className="w-3.5 h-3.5" />
                Re-measure Engines
              </button>
            </div>

            {benchmark && (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="p-3.5 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[11px] text-slate-500">SQLite FTS5 Search ("Algeria")</div>
                  <div className="text-xl font-bold font-mono-tabular mt-1">{benchmark.ftsLatencyMs} ms</div>
                  <div className="text-[11px] text-slate-400 mt-0.5">{benchmark.ftsHitsCount} matched doc(s)</div>
                </div>
                <div className="p-3.5 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[11px] text-slate-500">Intelligence Graph Build</div>
                  <div className="text-xl font-bold font-mono-tabular mt-1">{benchmark.graphBuildMs} ms</div>
                  <div className="text-[11px] text-slate-400 mt-0.5">
                    {benchmark.graphNodes} nodes · {benchmark.graphEdges} edges
                  </div>
                </div>
                <div className="p-3.5 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[11px] text-slate-500">Sandbox SQLite Query</div>
                  <div className="text-xl font-bold font-mono-tabular mt-1">{benchmark.sqlLatencyMs} ms</div>
                  <div className="text-[11px] text-slate-400 mt-0.5">{benchmark.sandboxRowCount} dataset rows</div>
                </div>
                <div className="p-3.5 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[11px] text-slate-500">OLS Regression + White HC1</div>
                  <div className="text-xl font-bold font-mono-tabular mt-1">{benchmark.olsLatencyMs} ms</div>
                  <div className="text-[11px] text-slate-400 mt-0.5">Sample R² = {benchmark.olsSampleR2}</div>
                </div>
              </div>
            )}
          </div>

          {/* Stable Production vs Experimental Lab Boundary */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 p-5 space-y-3">
              <div className="flex items-center gap-2 text-sm font-bold text-slate-900 dark:text-white">
                <BookOpen className="w-4 h-4 text-emerald-600" />
                Stable Production Modules
              </div>
              <ul className="space-y-2 text-xs text-slate-600 dark:text-slate-300">
                <li>• Word (.docx), Excel (60+ formulas &amp; charts), PowerPoint (.pptx), PDF Studio &amp; Markdown/HTML</li>
                <li>• SQLite + FTS5 local workspace persistence with version snapshots &amp; undo rollback</li>
                <li>• Multiple OLS, White HC1, VIF, Durbin-Watson, ANOVA, Welch t-test &amp; Jarque-Bera</li>
                <li>• Read-only Workspace DB protection, Read/Write Sandbox SQLite &amp; MCP JSON-RPC 2.0 Bridge</li>
                <li>• 6-language localized interface (EN, FR, AR RTL, ES, ZH, DE) &amp; Ctrl+K Command Palette</li>
              </ul>
            </div>

            <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 p-5 space-y-3">
              <div className="flex items-center gap-2 text-sm font-bold text-slate-900 dark:text-white">
                <FlaskConical className="w-4 h-4 text-blue-600" />
                Global Innovation Lab (Active Prototypes &amp; Honest Roadmap)
              </div>
              <ul className="space-y-2 text-xs text-slate-600 dark:text-slate-300">
                <li className="flex items-start gap-2">
                  <CheckSquare className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                  <span>
                    <strong>Flagship "Research to Decision" Pipeline:</strong> Live cross-file orchestration linking Excel, Citations, OLS, Word &amp; Slides.
                  </span>
                </li>
                <li className="flex items-start gap-2">
                  <CheckSquare className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                  <span>
                    <strong>Offline Deterministic AI Mode:</strong> Zero-network FTS5 + extractive RAG + OLS verification fallback.
                  </span>
                </li>
                <li className="flex items-start gap-2">
                  <FlaskConical className="w-3.5 h-3.5 text-amber-600 shrink-0 mt-0.5" />
                  <span>
                    <strong>Planned Milestone 5 (Native Rust/Tauri 2):</strong> Desktop binary packaging, native `lopdf` AES-256 PDF encryption &amp; local GGUF inference (not active in browser/Node runtime).
                  </span>
                </li>
              </ul>
            </div>
          </div>
        </div>
      )}

      <div className="pt-4 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
        <span>Document Intelligence Graph &amp; Provenance Studio</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
