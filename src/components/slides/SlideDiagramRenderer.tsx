import React from 'react';
import type { SlideDesignTokens, SlideDiagramKind, SlideDiagramNode } from '../../types/office';

interface SlideDiagramRendererProps {
  kind: SlideDiagramKind;
  nodes: SlideDiagramNode[];
  tokens: SlideDesignTokens;
}

const DEFAULT_NODES: SlideDiagramNode[] = [
  { id: '1', label: 'Core Input', sub: 'Data & Research', color: '#1677FF' },
  { id: '2', label: 'Synthesis', sub: 'AI & Econometrics', parentId: '1', color: '#773BFF' },
  { id: '3', label: 'Executive Output', sub: 'Decision Deck', parentId: '2', color: '#10B981' },
];

export const SlideDiagramRenderer: React.FC<SlideDiagramRendererProps> = ({
  kind,
  nodes,
  tokens,
}) => {
  const list = nodes?.length ? nodes : DEFAULT_NODES;
  const w = 440;
  const h = 260;

  if (kind === 'mindmap') {
    const center = list[0];
    const branches = list.slice(1);
    const cx = w / 2;
    const cy = h / 2;
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        {branches.map((b, i) => {
          const angle = (i / Math.max(1, branches.length)) * Math.PI * 2 - Math.PI / 4;
          const bx = cx + 132 * Math.cos(angle);
          const by = cy + 82 * Math.sin(angle);
          return (
            <g key={b.id}>
              <line x1={cx} y1={cy} x2={bx} y2={by} stroke={b.color || tokens.accentHex} strokeWidth="2.5" strokeDasharray="4 3" />
              <rect x={bx - 56} y={by - 22} width="112" height="44" rx="8" fill={b.color || tokens.surfaceHex} stroke={tokens.borderHex} />
              <text x={bx} y={by - 2} textAnchor="middle" fill="#FFFFFF" fontSize="10.5" fontWeight="700">{b.label.slice(0, 18)}</text>
              {b.sub && <text x={bx} y={by + 12} textAnchor="middle" fill="#E2E8F0" fontSize="8.5">{b.sub.slice(0, 20)}</text>}
            </g>
          );
        })}
        <rect x={cx - 64} y={cy - 26} width="128" height="52" rx="12" fill={center.color || '#1677FF'} />
        <text x={cx} y={cy - 2} textAnchor="middle" fill="#FFFFFF" fontSize="11.5" fontWeight="800">{center.label.slice(0, 18)}</text>
        {center.sub && <text x={cx} y={cy + 14} textAnchor="middle" fill="#DBEAFE" fontSize="8.5">{center.sub.slice(0, 22)}</text>}
      </svg>
    );
  }

  if (kind === 'orgchart') {
    const root = list[0];
    const children = list.slice(1);
    const step = w / Math.max(1, children.length);
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        <rect x={w / 2 - 74} y="24" width="148" height="48" rx="8" fill={root.color || '#1677FF'} />
        <text x={w / 2} y="46" textAnchor="middle" fill="#FFFFFF" fontSize="11" fontWeight="700">{root.label.slice(0, 20)}</text>
        {root.sub && <text x={w / 2} y="60" textAnchor="middle" fill="#DBEAFE" fontSize="9">{root.sub.slice(0, 22)}</text>}
        {children.length > 0 && <line x1={w / 2} y1="72" x2={w / 2} y2="112" stroke={tokens.subHex} strokeWidth="2" />}
        {children.length > 1 && (
          <line x1={step / 2} y1="112" x2={w - step / 2} y2="112" stroke={tokens.subHex} strokeWidth="2" />
        )}
        {children.map((ch, i) => {
          const cx = step * i + step / 2;
          return (
            <g key={ch.id}>
              <line x1={cx} y1="112" x2={cx} y2="146" stroke={tokens.subHex} strokeWidth="2" />
              <rect x={cx - 62} y="146" width="124" height="58" rx="8" fill={ch.color || '#773BFF'} />
              <text x={cx} y="172" textAnchor="middle" fill="#FFFFFF" fontSize="10.5" fontWeight="700">{ch.label.slice(0, 18)}</text>
              {ch.sub && <text x={cx} y="188" textAnchor="middle" fill="#E2E8F0" fontSize="8.5">{ch.sub.slice(0, 20)}</text>}
            </g>
          );
        })}
      </svg>
    );
  }

  if (kind === 'gis') {
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        <rect width={w} height={h} rx="10" fill={tokens.bgHex} stroke={tokens.borderHex} />
        <path d="M24 84 Q120 34 224 72 T416 64 L416 226 L24 226 Z" fill={tokens.surfaceHex} stroke={tokens.accentHex} strokeWidth="1.5" />
        <path d="M52 132 Q165 98 258 148 T392 118" fill="none" stroke="#F5B942" strokeWidth="2.5" strokeDasharray="5 4" />
        {list.slice(0, 5).map((node, i) => {
          const x = 86 + i * Math.min(100, 280 / Math.max(1, list.length - 1));
          const y = 112 + (i % 2 === 0 ? -16 : 22);
          return (
            <g key={node.id}>
              <circle cx={x} cy={y} r="18" fill={node.color || tokens.accentHex} fillOpacity="0.22" />
              <circle cx={x} cy={y} r="7" fill={node.color || tokens.accentHex} stroke="#FFFFFF" strokeWidth="1.5" />
              <text x={x} y={y + 28} textAnchor="middle" fill={tokens.fgHex} fontSize="10" fontWeight="700">{node.label.slice(0, 16)}</text>
              {node.sub && <text x={x} y={y + 40} textAnchor="middle" fill={tokens.subHex} fontSize="8.5">{node.sub.slice(0, 18)}</text>}
            </g>
          );
        })}
      </svg>
    );
  }

  if (kind === 'timeline') {
    const step = (w - 60) / Math.max(1, list.length);
    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
        <line x1="36" y1={h / 2} x2={w - 36} y2={h / 2} stroke={tokens.accentHex} strokeWidth="3" />
        {list.map((node, i) => {
          const cx = 30 + step * i + step / 2;
          const above = i % 2 === 0;
          return (
            <g key={node.id}>
              <circle cx={cx} cy={h / 2} r="9" fill={node.color || tokens.accentHex} stroke={tokens.bgHex} strokeWidth="2.5" />
              <rect x={cx - 56} y={above ? 32 : h / 2 + 26} width="112" height="58" rx="8" fill={node.color || tokens.surfaceHex} stroke={tokens.borderHex} />
              <text x={cx} y={above ? 56 : h / 2 + 50} textAnchor="middle" fill="#FFFFFF" fontSize="10.5" fontWeight="700">{node.label.slice(0, 16)}</text>
              {node.sub && <text x={cx} y={above ? 72 : h / 2 + 66} textAnchor="middle" fill="#E2E8F0" fontSize="8.5">{node.sub.slice(0, 18)}</text>}
            </g>
          );
        })}
      </svg>
    );
  }

  // Flowchart / Process
  const count = list.length;
  const boxW = Math.min(120, (w - 48 - (count - 1) * 20) / Math.max(1, count));
  return (
    <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-full">
      {list.map((node, i) => {
        const x = 24 + i * (boxW + 20);
        const y = h / 2 - 42;
        return (
          <g key={node.id}>
            <rect x={x} y={y} width={boxW} height="84" rx={kind === 'flowchart' ? 4 : 10} fill={node.color || tokens.accentHex} />
            <text x={x + boxW / 2} y={y + 34} textAnchor="middle" fill="#FFFFFF" fontSize="10.5" fontWeight="700">
              {node.label.slice(0, 15)}
            </text>
            {node.sub && (
              <text x={x + boxW / 2} y={y + 52} textAnchor="middle" fill="#E2E8F0" fontSize="8.5">
                {node.sub.slice(0, 17)}
              </text>
            )}
            {i < count - 1 && (
              <path
                d={`M ${x + boxW + 3} ${h / 2} L ${x + boxW + 17} ${h / 2}`}
                stroke={tokens.subHex}
                strokeWidth="2.5"
                markerEnd="url(#arrow)"
              />
            )}
          </g>
        );
      })}
    </svg>
  );
};
