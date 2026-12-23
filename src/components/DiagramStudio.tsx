import React, { useRef, useState } from 'react';
import {
  Workflow,
  Plus,
  Trash2,
  Download,
  FileText,
  Link2,
} from 'lucide-react';
import type { DiagramEdge, DiagramNode, DocModuleType, DocumentContent } from '../types/office';

interface DiagramStudioProps {
  onCreateDoc: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
}

const PRESETS: Record<string, { name: string; nodes: DiagramNode[]; edges: DiagramEdge[] }> = {
  arch: {
    name: 'SmartOffice+ Enterprise Architecture',
    nodes: [
      { id: 'n1', kind: 'actor', label: 'Office User', x: 60, y: 140, w: 140, h: 58, color: '#1e293b' },
      { id: 'n2', kind: 'process', label: 'Unified Ribbon UI', x: 260, y: 140, w: 160, h: 58, color: '#2563eb' },
      { id: 'n3', kind: 'decision', label: 'AI Agent Router', x: 480, y: 140, w: 160, h: 58, color: '#0284c7' },
      { id: 'n4', kind: 'database', label: 'SQLite FTS5 Store', x: 480, y: 270, w: 160, h: 58, color: '#059669' },
      { id: 'n5', kind: 'entity', label: 'DOCX/XLSX/PPTX/PDF', x: 700, y: 140, w: 170, h: 58, color: '#7c3aed' },
    ],
    edges: [
      { id: 'e1', from: 'n1', to: 'n2', label: 'Edit' },
      { id: 'e2', from: 'n2', to: 'n3', label: 'Command' },
      { id: 'e3', from: 'n3', to: 'n4', label: 'Persist' },
      { id: 'e4', from: 'n3', to: 'n5', label: 'Export' },
    ],
  },
  erd: {
    name: 'Enterprise Data Model (ERD)',
    nodes: [
      { id: 'n1', kind: 'database', label: 'documents (PK id)', x: 80, y: 80, w: 170, h: 64, color: '#1e293b' },
      { id: 'n2', kind: 'entity', label: 'document_versions', x: 340, y: 80, w: 170, h: 64, color: '#2563eb' },
      { id: 'n3', kind: 'entity', label: 'workspace_tasks', x: 80, y: 230, w: 170, h: 64, color: '#059669' },
      { id: 'n4', kind: 'entity', label: 'research_references', x: 340, y: 230, w: 170, h: 64, color: '#d97706' },
    ],
    edges: [
      { id: 'e1', from: 'n1', to: 'n2', label: '1:N' },
      { id: 'e2', from: 'n1', to: 'n3', label: 'linked_doc_id' },
      { id: 'e3', from: 'n1', to: 'n4', label: 'cites' },
    ],
  },
  flow: {
    name: 'Decision Approval Flowchart',
    nodes: [
      { id: 'n1', kind: 'actor', label: 'Draft Proposal', x: 70, y: 140, w: 140, h: 56, color: '#1e293b' },
      { id: 'n2', kind: 'process', label: 'Econometric Audit', x: 260, y: 140, w: 160, h: 56, color: '#2563eb' },
      { id: 'n3', kind: 'decision', label: 'Variance < 5%?', x: 470, y: 140, w: 150, h: 56, color: '#d97706' },
      { id: 'n4', kind: 'process', label: 'Publish Executive Deck', x: 670, y: 80, w: 170, h: 56, color: '#059669' },
      { id: 'n5', kind: 'note', label: 'Revise Assumptions', x: 670, y: 210, w: 170, h: 56, color: '#dc2626' },
    ],
    edges: [
      { id: 'e1', from: 'n1', to: 'n2' },
      { id: 'e2', from: 'n2', to: 'n3' },
      { id: 'e3', from: 'n3', to: 'n4', label: 'Yes' },
      { id: 'e4', from: 'n3', to: 'n5', label: 'No' },
    ],
  },
};

export const DiagramStudio: React.FC<DiagramStudioProps> = ({ onCreateDoc }) => {
  const svgRef = useRef<SVGSVGElement>(null);
  const [diagramTitle, setDiagramTitle] = useState(PRESETS.arch.name);
  const [nodes, setNodes] = useState<DiagramNode[]>(PRESETS.arch.nodes);
  const [edges, setEdges] = useState<DiagramEdge[]>(PRESETS.arch.edges);
  const [selectedNodeId, setSelectedNodeId] = useState<string | null>('n2');
  const [connectFromId, setConnectFromId] = useState<string | null>(null);
  const [draggingId, setDraggingId] = useState<string | null>(null);
  const [dragOffset, setDragOffset] = useState({ x: 0, y: 0 });
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  const selectedNode = nodes.find((n) => n.id === selectedNodeId) || null;

  const loadPreset = (key: string) => {
    const p = PRESETS[key];
    if (!p) return;
    setDiagramTitle(p.name);
    setNodes(structuredClone(p.nodes));
    setEdges(structuredClone(p.edges));
    setSelectedNodeId(p.nodes[0]?.id || null);
    setConnectFromId(null);
  };

  const addNode = (kind: DiagramNode['kind']) => {
    const id = `n-${Date.now().toString().slice(-4)}`;
    const colors: Record<DiagramNode['kind'], string> = {
      process: '#2563eb',
      decision: '#d97706',
      database: '#059669',
      entity: '#7c3aed',
      actor: '#1e293b',
      note: '#475569',
    };
    const newNode: DiagramNode = {
      id,
      kind,
      label: `New ${kind}`,
      x: 120 + (nodes.length % 4) * 50,
      y: 90 + (nodes.length % 3) * 70,
      w: 155,
      h: 58,
      color: colors[kind],
    };
    setNodes((prev) => [...prev, newNode]);
    setSelectedNodeId(id);
  };

  const updateSelectedNode = (patch: Partial<DiagramNode>) => {
    if (!selectedNodeId) return;
    setNodes((prev) => prev.map((n) => (n.id === selectedNodeId ? { ...n, ...patch } : n)));
  };

  const deleteSelectedNode = () => {
    if (!selectedNodeId) return;
    setNodes((prev) => prev.filter((n) => n.id !== selectedNodeId));
    setEdges((prev) => prev.filter((e) => e.from !== selectedNodeId && e.to !== selectedNodeId));
    setSelectedNodeId(null);
  };

  const handleSvgMouseMove = (e: React.MouseEvent<SVGSVGElement>) => {
    if (!draggingId || !svgRef.current) return;
    const rect = svgRef.current.getBoundingClientRect();
    const x = Math.max(10, Math.min(760, e.clientX - rect.left - dragOffset.x));
    const y = Math.max(10, Math.min(410, e.clientY - rect.top - dragOffset.y));
    setNodes((prev) => prev.map((n) => (n.id === draggingId ? { ...n, x, y } : n)));
  };

  const serializeSvg = (): string => {
    if (!svgRef.current) return '';
    const clone = svgRef.current.cloneNode(true) as SVGSVGElement;
    clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    return new XMLSerializer().serializeToString(clone);
  };

  const exportSvg = () => {
    const svg = serializeSvg();
    if (!svg) return;
    const blob = new Blob([svg], { type: 'image/svg+xml' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${diagramTitle.toLowerCase().replace(/\s+/g, '_')}.svg`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportPng = () => {
    const svg = serializeSvg();
    if (!svg) return;
    const img = new Image();
    const blob = new Blob([svg], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = 920;
      canvas.height = 480;
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0);
        const pngUrl = canvas.toDataURL('image/png');
        const a = document.createElement('a');
        a.href = pngUrl;
        a.download = `${diagramTitle.toLowerCase().replace(/\s+/g, '_')}.png`;
        a.click();
      }
      URL.revokeObjectURL(url);
    };
    img.src = url;
  };

  const insertIntoWordDoc = async () => {
    const edgeRows = edges
      .map((e) => {
        const fromNode = nodes.find((n) => n.id === e.from);
        const toNode = nodes.find((n) => n.id === e.to);
        return `<tr><td>${fromNode?.label || e.from}</td><td>${e.label || '→'}</td><td>${toNode?.label || e.to}</td></tr>`;
      })
      .join('');
    const html = `
      <h1>${diagramTitle}</h1>
      <p><em>Diagram generated in SmartOffice+ Architecture Studio (${nodes.length} nodes, ${edges.length} connections).</em></p>
      <h2>Architecture &amp; Flow Connections</h2>
      <table>
        <tr><th>Source Node</th><th>Relation</th><th>Target Node</th></tr>
        ${edgeRows}
      </table>
      <h2>Components</h2>
      <ul>${nodes.map((n) => `<li><strong>${n.label}</strong> (${n.kind})</li>`).join('')}</ul>
    `;
    await onCreateDoc(`${diagramTitle} — Specification`, 'docx', {
      html,
      headerText: 'SmartOffice+ Architecture Studio',
      footerText: diagramTitle,
      showPageNumbers: true,
      margins: 'normal',
      direction: 'ltr',
    });
    setStatusMsg('Inserted diagram structure into a new Word document.');
  };

  return (
    <div className="flex-1 flex flex-col min-h-0 bg-slate-50 dark:bg-slate-950 overflow-hidden">
      {/* Toolbar */}
      <div className="px-4 py-3 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 text-xs">
        <div className="flex flex-wrap items-center gap-2">
          <Workflow className="w-4 h-4 text-blue-600" />
          <input
            type="text"
            value={diagramTitle}
            onChange={(e) => setDiagramTitle(e.target.value)}
            className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-semibold w-56"
          />
          <select
            defaultValue=""
            onChange={(e) => {
              if (e.target.value) loadPreset(e.target.value);
              e.target.value = '';
            }}
            className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
          >
            <option value="">Load Template...</option>
            <option value="arch">System Architecture</option>
            <option value="erd">Enterprise ERD</option>
            <option value="flow">Decision Flowchart</option>
          </select>
          <div className="h-4 w-px bg-slate-200 dark:bg-slate-700" />
          <button type="button" onClick={() => addNode('process')} className="flex items-center gap-1 h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap">
            <Plus className="w-3.5 h-3.5" /> Process
          </button>
          <button type="button" onClick={() => addNode('decision')} className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap">
            + Decision
          </button>
          <button type="button" onClick={() => addNode('database')} className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap">
            + Database
          </button>
          <button
            type="button"
            onClick={() => {
              if (!selectedNodeId) return;
              setConnectFromId(connectFromId ? null : selectedNodeId);
            }}
            className={`flex items-center gap-1 h-8 px-2.5 rounded border whitespace-nowrap ${
              connectFromId ? 'bg-amber-600 text-white border-amber-600' : 'border-slate-200 dark:border-slate-700'
            }`}
          >
            <Link2 className="w-3.5 h-3.5" />
            {connectFromId ? 'Click Target Node...' : 'Connect Nodes'}
          </button>
        </div>

        <div className="flex items-center gap-2">
          <button type="button" onClick={exportSvg} className="flex items-center gap-1 h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
            <Download className="w-3.5 h-3.5" /> SVG
          </button>
          <button type="button" onClick={exportPng} className="flex items-center gap-1 h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
            <Download className="w-3.5 h-3.5" /> PNG
          </button>
          <button type="button" onClick={insertIntoWordDoc} className="flex items-center gap-1.5 h-8 px-3 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap">
            <FileText className="w-3.5 h-3.5" />
            Export Spec to Word
          </button>
        </div>
      </div>

      {statusMsg && (
        <div className="px-4 py-1.5 bg-emerald-50 dark:bg-emerald-950/30 border-b border-emerald-200 dark:border-emerald-900 text-xs text-emerald-700 dark:text-emerald-300">
          {statusMsg}
        </div>
      )}

      {/* Canvas + Inspector */}
      <div className="flex-1 flex flex-col lg:flex-row min-h-0 overflow-hidden">
        <div className="flex-1 overflow-auto p-6 flex items-center justify-center">
          <svg
            ref={svgRef}
            viewBox="0 0 920 480"
            onMouseMove={handleSvgMouseMove}
            onMouseUp={() => setDraggingId(null)}
            onMouseLeave={() => setDraggingId(null)}
            className="w-full max-w-[920px] h-auto rounded-lg border border-slate-200 dark:border-slate-800 bg-white shadow-sm select-none"
          >
            <defs>
              <pattern id="diag-grid" width="24" height="24" patternUnits="userSpaceOnUse">
                <path d="M 24 0 L 0 0 0 24" fill="none" stroke="#f1f5f9" strokeWidth="1" />
              </pattern>
              <marker id="arrow" markerWidth="10" markerHeight="10" refX="8" refY="3" orient="auto">
                <path d="M0,0 L0,6 L9,3 z" fill="#475569" />
              </marker>
            </defs>
            <rect width="920" height="480" fill="url(#diag-grid)" />

            {/* Edges */}
            {edges.map((edge) => {
              const a = nodes.find((n) => n.id === edge.from);
              const b = nodes.find((n) => n.id === edge.to);
              if (!a || !b) return null;
              const x1 = a.x + a.w / 2;
              const y1 = a.y + a.h / 2;
              const x2 = b.x + b.w / 2;
              const y2 = b.y + b.h / 2;
              const mx = (x1 + x2) / 2;
              const my = (y1 + y2) / 2;
              return (
                <g key={edge.id}>
                  <line
                    x1={x1}
                    y1={y1}
                    x2={x2}
                    y2={y2}
                    stroke="#64748b"
                    strokeWidth="2"
                    markerEnd="url(#arrow)"
                  />
                  {edge.label && (
                    <g>
                      <rect x={mx - 34} y={my - 10} width="68" height="18" rx="4" fill="#ffffff" stroke="#e2e8f0" />
                      <text x={mx} y={my + 3} textAnchor="middle" fontSize="10" fill="#334155" fontFamily="sans-serif">
                        {edge.label}
                      </text>
                    </g>
                  )}
                </g>
              );
            })}

            {/* Nodes */}
            {nodes.map((node) => {
              const isSelected = node.id === selectedNodeId;
              return (
                <g
                  key={node.id}
                  onMouseDown={(e) => {
                    if (connectFromId && connectFromId !== node.id) {
                      setEdges((prev) => [
                        ...prev,
                        { id: `e-${Date.now()}`, from: connectFromId, to: node.id, label: 'Flow' },
                      ]);
                      setConnectFromId(null);
                      return;
                    }
                    setSelectedNodeId(node.id);
                    if (svgRef.current) {
                      const rect = svgRef.current.getBoundingClientRect();
                      setDraggingId(node.id);
                      setDragOffset({ x: e.clientX - rect.left - node.x, y: e.clientY - rect.top - node.y });
                    }
                  }}
                  className="cursor-move"
                >
                  <rect
                    x={node.x}
                    y={node.y}
                    width={node.w}
                    height={node.h}
                    rx={node.kind === 'database' ? 16 : node.kind === 'decision' ? 4 : 8}
                    fill={node.color}
                    stroke={isSelected ? '#f59e0b' : '#ffffff'}
                    strokeWidth={isSelected ? 3 : 1.5}
                  />
                  <text
                    x={node.x + node.w / 2}
                    y={node.y + node.h / 2 - 4}
                    textAnchor="middle"
                    fontSize="9"
                    fill="rgba(255,255,255,0.75)"
                    fontFamily="sans-serif"
                  >
                    {node.kind.toUpperCase()}
                  </text>
                  <text
                    x={node.x + node.w / 2}
                    y={node.y + node.h / 2 + 12}
                    textAnchor="middle"
                    fontSize="12"
                    fontWeight="600"
                    fill="#ffffff"
                    fontFamily="sans-serif"
                  >
                    {node.label}
                  </text>
                </g>
              );
            })}
          </svg>
        </div>

        {/* Node & Edge Inspector */}
        <aside className="w-full lg:w-72 border-t lg:border-t-0 lg:border-s border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-4 space-y-4 overflow-y-auto shrink-0 text-xs">
          <div className="font-semibold text-slate-800 dark:text-slate-100">Node Properties</div>
          {selectedNode ? (
            <div className="space-y-3">
              <label className="block space-y-1">
                <span className="text-slate-500">Label</span>
                <input
                  type="text"
                  value={selectedNode.label}
                  onChange={(e) => updateSelectedNode({ label: e.target.value })}
                  className="w-full h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
              </label>
              <label className="block space-y-1">
                <span className="text-slate-500">Shape Kind</span>
                <select
                  value={selectedNode.kind}
                  onChange={(e) => updateSelectedNode({ kind: e.target.value as DiagramNode['kind'] })}
                  className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="process">Process</option>
                  <option value="decision">Decision</option>
                  <option value="database">Database</option>
                  <option value="entity">Entity / Table</option>
                  <option value="actor">Actor</option>
                  <option value="note">Note</option>
                </select>
              </label>
              <label className="flex items-center justify-between">
                <span className="text-slate-500">Fill Color</span>
                <input
                  type="color"
                  value={selectedNode.color}
                  onChange={(e) => updateSelectedNode({ color: e.target.value })}
                  className="w-8 h-7 p-0 border-0 bg-transparent"
                />
              </label>
              <button
                type="button"
                onClick={deleteSelectedNode}
                className="w-full flex items-center justify-center gap-1.5 h-8 rounded border border-red-200 dark:border-red-900 text-red-600 hover:bg-red-50 dark:hover:bg-red-950/30"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Delete Selected Node
              </button>
            </div>
          ) : (
            <div className="text-slate-400">Click any node on the canvas to inspect or drag it.</div>
          )}

          <div className="pt-3 border-t border-slate-200 dark:border-slate-800 space-y-2">
            <div className="font-semibold text-slate-800 dark:text-slate-100">
              Connections ({edges.length})
            </div>
            <div className="space-y-1.5 max-h-48 overflow-y-auto">
              {edges.map((e) => {
                const a = nodes.find((n) => n.id === e.from)?.label || e.from;
                const b = nodes.find((n) => n.id === e.to)?.label || e.to;
                return (
                  <div key={e.id} className="flex items-center justify-between gap-2 p-2 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                    <span className="truncate">{a} → {b}</span>
                    <button
                      type="button"
                      onClick={() => setEdges((prev) => prev.filter((x) => x.id !== e.id))}
                      className="text-slate-400 hover:text-red-600"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                );
              })}
            </div>
          </div>
        </aside>
      </div>

      <div className="h-6 px-4 border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400 shrink-0">
        <span>Smart Diagram &amp; Flowchart Studio</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
