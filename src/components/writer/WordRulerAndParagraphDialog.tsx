import React, { useEffect, useRef, useState } from 'react';
import { X, HelpCircle } from 'lucide-react';

export type TabStopAlign = 'left' | 'center' | 'right' | 'decimal' | 'bar';

export interface RulerTabStop {
  id: string;
  posCm: number;
  align: TabStopAlign;
  leader?: 'none' | 'dots' | 'dashes' | 'underline';
}

export type ParagraphLineSpacingMode =
  | 'Single'
  | '1.5 lines'
  | 'Double'
  | 'At least'
  | 'Exactly'
  | 'Multiple';

export interface ParagraphSettingsPayload {
  alignment: 'left' | 'center' | 'right' | 'justify';
  outlineLevel: 'Body Text' | 'Level 1' | 'Level 2' | 'Level 3' | 'Level 4';
  collapsedByDefault: boolean;
  direction: 'ltr' | 'rtl';
  beforeTextCm: number;
  afterTextCm: number;
  special: 'none' | 'first' | 'hanging';
  specialByCm: number;
  mirrorIndents: boolean;
  beforePt: number;
  afterPt: number;
  lineSpacingMode: ParagraphLineSpacingMode;
  lineSpacingAt: number;
  dontAddSpaceSameStyle: boolean;
  widowOrphan: boolean;
  keepWithNext: boolean;
  keepLinesTogether: boolean;
  pageBreakBefore: boolean;
  suppressLineNumbers: boolean;
  dontHyphenate: boolean;
}

export const DEFAULT_PARAGRAPH_SETTINGS: ParagraphSettingsPayload = {
  alignment: 'left',
  outlineLevel: 'Body Text',
  collapsedByDefault: false,
  direction: 'ltr',
  beforeTextCm: 0,
  afterTextCm: 0,
  special: 'none',
  specialByCm: 0,
  mirrorIndents: false,
  beforePt: 0,
  afterPt: 8,
  lineSpacingMode: 'Multiple',
  lineSpacingAt: 1.16,
  dontAddSpaceSameStyle: false,
  widowOrphan: true,
  keepWithNext: false,
  keepLinesTogether: false,
  pageBreakBefore: false,
  suppressLineNumbers: false,
  dontHyphenate: false,
};

const TAB_TYPES_ORDER: TabStopAlign[] = ['left', 'center', 'right', 'decimal', 'bar'];

const TAB_TYPE_LABELS: Record<TabStopAlign, string> = {
  left: 'Left Tab',
  center: 'Center Tab',
  right: 'Right Tab',
  decimal: 'Decimal Tab',
  bar: 'Bar Tab',
};

const TabGlyph: React.FC<{ align: TabStopAlign; className?: string }> = ({ align, className = 'w-3 h-3' }) => {
  if (align === 'left') {
    return (
      <svg viewBox="0 0 12 12" className={className} fill="none" stroke="currentColor" strokeWidth="1.9" strokeLinecap="square">
        <path d="M3 2v7.5h6.5" />
      </svg>
    );
  }
  if (align === 'center') {
    return (
      <svg viewBox="0 0 12 12" className={className} fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="square">
        <path d="M6 2v7.5M2 9.5h8" />
      </svg>
    );
  }
  if (align === 'right') {
    return (
      <svg viewBox="0 0 12 12" className={className} fill="none" stroke="currentColor" strokeWidth="1.9" strokeLinecap="square">
        <path d="M9 2v7.5H2.5" />
      </svg>
    );
  }
  if (align === 'decimal') {
    return (
      <svg viewBox="0 0 12 12" className={className} fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="square">
        <path d="M5.5 2v7.5M2 9.5h7" />
        <circle cx="9.6" cy="7.3" r="1" fill="currentColor" stroke="none" />
      </svg>
    );
  }
  return (
    <svg viewBox="0 0 12 12" className={className} fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="square">
      <path d="M6 1.5v9" />
    </svg>
  );
};

interface WordRulerProps {
  maxPageWidthClass: string;
  leftMarginCm: number;
  rightMarginCm: number;
  printableWidthCm?: number;
  indentLeftCm: number;
  indentRightCm: number;
  firstLineCm: number;
  hangingCm: number;
  tabStops: RulerTabStop[];
  activeTabAlign: TabStopAlign;
  onChangeActiveTabAlign: (align: TabStopAlign) => void;
  onChangeIndents: (next: {
    indentLeftCm: number;
    indentRightCm: number;
    firstLineCm: number;
    hangingCm: number;
  }) => void;
  onChangeTabStops: (next: RulerTabStop[]) => void;
  onOpenParagraphDialog: () => void;
  zoom?: number;
}

type DragTarget =
  | { kind: 'firstLine' }
  | { kind: 'hanging' }
  | { kind: 'leftIndent' }
  | { kind: 'rightIndent' }
  | { kind: 'tab'; id: string };

export const WordRuler: React.FC<WordRulerProps> = ({
  maxPageWidthClass,
  leftMarginCm,
  rightMarginCm,
  printableWidthCm = 14.5,
  indentLeftCm,
  indentRightCm,
  firstLineCm,
  hangingCm,
  tabStops,
  activeTabAlign,
  onChangeActiveTabAlign,
  onChangeIndents,
  onChangeTabStops,
  onOpenParagraphDialog,
  zoom = 100,
}) => {
  const trackRef = useRef<HTMLDivElement>(null);
  const [dragTarget, setDragTarget] = useState<DragTarget | null>(null);
  const [dragTooltip, setDragTooltip] = useState<string | null>(null);

  const totalCm = Math.max(12, leftMarginCm + printableWidthCm + rightMarginCm);
  const cmToPct = (absCm: number) => Math.max(0, Math.min(100, (absCm / totalCm) * 100));

  const pointerToPrintableCm = (clientX: number): number => {
    const el = trackRef.current;
    if (!el) return 0;
    const rect = el.getBoundingClientRect();
    const ratio = Math.max(0, Math.min(1, (clientX - rect.left) / rect.width));
    const absCm = ratio * totalCm;
    const relCm = absCm - leftMarginCm;
    // Snap to nearest 0.25 cm like Microsoft Word ruler
    return Math.round(relCm * 4) / 4;
  };

  useEffect(() => {
    if (!dragTarget) return;

    const handleMove = (e: PointerEvent) => {
      const relCm = pointerToPrintableCm(e.clientX);
      if (dragTarget.kind === 'firstLine') {
        const clampedAbs = Math.max(-1.5, Math.min(printableWidthCm - indentRightCm - 0.5, relCm));
        const nextFirst = Number((clampedAbs - indentLeftCm).toFixed(2));
        if (nextFirst >= 0) {
          onChangeIndents({ indentLeftCm, indentRightCm, firstLineCm: nextFirst, hangingCm: 0 });
          setDragTooltip(`First Line Indent: ${nextFirst.toFixed(2)} cm`);
        } else {
          const nextHang = Number(Math.abs(nextFirst).toFixed(2));
          onChangeIndents({ indentLeftCm, indentRightCm, firstLineCm: 0, hangingCm: nextHang });
          setDragTooltip(`Hanging Indent: ${nextHang.toFixed(2)} cm`);
        }
      } else if (dragTarget.kind === 'hanging') {
        const clampedLeft = Math.max(0, Math.min(printableWidthCm - indentRightCm - 0.5, relCm));
        const delta = Number((clampedLeft - indentLeftCm).toFixed(2));
        if (delta >= 0) {
          onChangeIndents({
            indentLeftCm: Number(clampedLeft.toFixed(2)),
            indentRightCm,
            firstLineCm: 0,
            hangingCm: delta,
          });
          setDragTooltip(`Hanging Indent: ${delta.toFixed(2)} cm`);
        }
      } else if (dragTarget.kind === 'leftIndent') {
        const clamped = Math.max(0, Math.min(printableWidthCm - indentRightCm - 1, relCm));
        const rounded = Number(clamped.toFixed(2));
        onChangeIndents({ indentLeftCm: rounded, indentRightCm, firstLineCm, hangingCm });
        setDragTooltip(`Left Indent: ${rounded.toFixed(2)} cm`);
      } else if (dragTarget.kind === 'rightIndent') {
        const clampedPos = Math.max(indentLeftCm + 1, Math.min(printableWidthCm + rightMarginCm - 0.5, relCm));
        const nextRight = Number(Math.max(0, printableWidthCm - clampedPos).toFixed(2));
        onChangeIndents({ indentLeftCm, indentRightCm: nextRight, firstLineCm, hangingCm });
        setDragTooltip(`Right Indent: ${nextRight.toFixed(2)} cm`);
      } else if (dragTarget.kind === 'tab') {
        const trackRect = trackRef.current?.getBoundingClientRect();
        if (trackRect && Math.abs(e.clientY - (trackRect.top + trackRect.height / 2)) > 36) {
          // Dragged vertically off ruler -> preview removal
          setDragTooltip('Release to remove tab stop');
          return;
        }
        const clampedTab = Number(Math.max(0.25, Math.min(printableWidthCm - 0.25, relCm)).toFixed(2));
        onChangeTabStops(
          tabStops
            .map((t) => (t.id === dragTarget.id ? { ...t, posCm: clampedTab } : t))
            .sort((a, b) => a.posCm - b.posCm)
        );
        setDragTooltip(`Tab Stop: ${clampedTab.toFixed(2)} cm`);
      }
    };

    const handleUp = (e: PointerEvent) => {
      if (dragTarget.kind === 'tab') {
        const trackRect = trackRef.current?.getBoundingClientRect();
        if (trackRect && Math.abs(e.clientY - (trackRect.top + trackRect.height / 2)) > 36) {
          onChangeTabStops(tabStops.filter((t) => t.id !== dragTarget.id));
        }
      }
      setDragTarget(null);
      setDragTooltip(null);
    };

    window.addEventListener('pointermove', handleMove);
    window.addEventListener('pointerup', handleUp);
    return () => {
      window.removeEventListener('pointermove', handleMove);
      window.removeEventListener('pointerup', handleUp);
    };
  }, [
    dragTarget,
    indentLeftCm,
    indentRightCm,
    firstLineCm,
    hangingCm,
    leftMarginCm,
    rightMarginCm,
    printableWidthCm,
    tabStops,
    onChangeIndents,
    onChangeTabStops,
  ]);

  const cycleTabAlign = () => {
    const idx = TAB_TYPES_ORDER.indexOf(activeTabAlign);
    const next = TAB_TYPES_ORDER[(idx + 1) % TAB_TYPES_ORDER.length];
    onChangeActiveTabAlign(next);
  };

  const handleTrackClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if (e.detail >= 2) {
      onOpenParagraphDialog();
      return;
    }
    const relCm = pointerToPrintableCm(e.clientX);
    if (relCm <= 0.2 || relCm >= printableWidthCm - 0.2) return;
    const existing = tabStops.find((t) => Math.abs(t.posCm - relCm) < 0.25);
    if (existing) return;
    const nextStop: RulerTabStop = {
      id: `tab-${Date.now()}-${Math.round(relCm * 100)}`,
      posCm: relCm,
      align: activeTabAlign,
      leader: 'none',
    };
    onChangeTabStops([...tabStops, nextStop].sort((a, b) => a.posCm - b.posCm));
  };

  const leftShadePct = cmToPct(leftMarginCm);
  const printablePct = cmToPct(leftMarginCm + printableWidthCm) - leftShadePct;
  const rightShadePct = 100 - leftShadePct - printablePct;

  const firstLineAbsCm = leftMarginCm + indentLeftCm + firstLineCm;
  const hangingAbsCm = leftMarginCm + indentLeftCm + (hangingCm > 0 ? hangingCm : 0);
  const leftIndentAbsCm = leftMarginCm + indentLeftCm;
  const rightIndentAbsCm = leftMarginCm + printableWidthCm - indentRightCm;

  // Build quarter-cm tick grid across entire ruler (0 .. totalCm)
  const quarterSteps = Math.floor(totalCm * 4);

  return (
    <div className="sticky top-0 z-20 -mx-2 md:-mx-5 px-2 md:px-5 py-1 bg-[#f3f4f6] dark:bg-slate-950 border-b border-slate-200/90 dark:border-slate-800 select-none">
      <div
        style={zoom !== 100 ? { zoom: zoom / 100 } : undefined}
        className={`mx-auto ${maxPageWidthClass} flex items-center gap-0 relative`}
      >
        {/* Left Corner Tab-Type Selector */}
        <button
          type="button"
          onClick={cycleTabAlign}
          title={`${TAB_TYPE_LABELS[activeTabAlign]} — Click to cycle tab alignment`}
          className="w-[22px] h-[22px] shrink-0 flex items-center justify-center bg-[#f3f4f6] dark:bg-slate-900 border border-slate-300 dark:border-slate-700 hover:bg-white dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 rounded-xs me-2"
        >
          <TabGlyph align={activeTabAlign} className="w-3.5 h-3.5" />
        </button>

        {/* Horizontal Ruler Bar */}
        <div
          ref={trackRef}
          onClick={handleTrackClick}
          onDoubleClick={(e) => {
            e.stopPropagation();
            onOpenParagraphDialog();
          }}
          className="relative flex-1 h-[22px] flex items-center cursor-text border border-slate-300/80 dark:border-slate-700 bg-[#e5e7eb] dark:bg-slate-800"
          title="Click to set a tab stop · Double-click to open Paragraph settings · Drag markers to adjust indents"
        >
          {/* Left shaded margin */}
          <div
            style={{ width: `${leftShadePct}%` }}
            className="h-full bg-[#e5e7eb] dark:bg-slate-800/90 shrink-0"
          />
          {/* White printable body zone */}
          <div
            style={{ width: `${printablePct}%` }}
            className="h-full bg-white dark:bg-slate-900 shrink-0"
          />
          {/* Right shaded margin */}
          <div
            style={{ width: `${rightShadePct}%` }}
            className="h-full bg-[#e5e7eb] dark:bg-slate-800/90 shrink-0"
          />

          {/* Tick Marks & Cm Numbers relative to printable origin (0 at leftMarginCm) */}
          <div className="pointer-events-none absolute inset-0">
            {Array.from({ length: quarterSteps + 1 }, (_, step) => {
              const absCm = step * 0.25;
              const relCm = Number((absCm - leftMarginCm).toFixed(2));
              const pct = cmToPct(absCm);
              if (pct < 1.5 || pct > 98.5) return null;

              const isWhole = Math.abs(relCm - Math.round(relCm)) < 0.05;
              const isHalf = Math.abs(Math.abs(relCm % 1) - 0.5) < 0.05;
              const wholeNum = Math.round(relCm);

              if (isWhole && wholeNum > 0 && wholeNum <= Math.floor(printableWidthCm)) {
                return (
                  <div
                    key={step}
                    style={{ left: `${pct}%` }}
                    className="absolute inset-y-0 -translate-x-1/2 flex items-center justify-center text-[10px] font-medium text-slate-600 dark:text-slate-300 tabular-nums"
                  >
                    {wholeNum}
                  </div>
                );
              }
              if (isHalf || (isWhole && wholeNum <= 0)) {
                return (
                  <div
                    key={step}
                    style={{ left: `${pct}%` }}
                    className="absolute top-1/2 -translate-y-1/2 -translate-x-1/2 w-px h-[7px] bg-slate-500/75 dark:bg-slate-400/70"
                  />
                );
              }
              return (
                <div
                  key={step}
                  style={{ left: `${pct}%` }}
                  className="absolute top-1/2 -translate-y-1/2 -translate-x-1/2 w-px h-[3px] bg-slate-400/80 dark:bg-slate-500"
                />
              );
            })}
          </div>

          {/* Placed Tab Stops */}
          {tabStops.map((stop) => {
            const pct = cmToPct(leftMarginCm + stop.posCm);
            return (
              <button
                key={stop.id}
                type="button"
                onClick={(e) => e.stopPropagation()}
                onContextMenu={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  onChangeTabStops(tabStops.filter((t) => t.id !== stop.id));
                }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  setDragTarget({ kind: 'tab', id: stop.id });
                }}
                style={{ left: `${pct}%` }}
                title={`${TAB_TYPE_LABELS[stop.align]} at ${stop.posCm.toFixed(2)} cm (Drag to move · Right-click to remove)`}
                className="absolute bottom-[1px] -translate-x-1/2 z-20 p-0.5 text-slate-800 dark:text-slate-100 hover:text-blue-600 cursor-ew-resize"
              >
                <TabGlyph align={stop.align} className="w-2.5 h-2.5" />
              </button>
            );
          })}

          {/* 1. First Line Indent (Top downward pentagon) */}
          <div
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.stopPropagation();
              setDragTarget({ kind: 'firstLine' });
            }}
            style={{ left: `${cmToPct(firstLineAbsCm)}%` }}
            title={`First Line Indent (${firstLineCm.toFixed(2)} cm)`}
            className="absolute -top-[4px] -translate-x-1/2 z-30 cursor-ew-resize group"
          >
            <svg width="11" height="10" viewBox="0 0 11 10" className="drop-shadow-xs">
              <polygon
                points="1,1 10,1 10,5.5 5.5,9.5 1,5.5"
                className="fill-white dark:fill-slate-200 stroke-slate-600 group-hover:fill-blue-100 group-hover:stroke-blue-600"
                strokeWidth="1"
              />
            </svg>
          </div>

          {/* 2. Hanging Indent (Bottom upward pentagon) */}
          <div
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.stopPropagation();
              setDragTarget({ kind: 'hanging' });
            }}
            style={{ left: `${cmToPct(hangingAbsCm)}%` }}
            title={`Hanging Indent (${hangingCm.toFixed(2)} cm)`}
            className="absolute bottom-[2px] -translate-x-1/2 z-30 cursor-ew-resize group"
          >
            <svg width="11" height="9" viewBox="0 0 11 9">
              <polygon
                points="5.5,0.5 10,4.5 10,8.5 1,8.5 1,4.5"
                className="fill-white dark:fill-slate-200 stroke-slate-600 group-hover:fill-blue-100 group-hover:stroke-blue-600"
                strokeWidth="1"
              />
            </svg>
          </div>

          {/* 3. Left Indent (Bottom square beneath hanging pentagon) */}
          <div
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.stopPropagation();
              setDragTarget({ kind: 'leftIndent' });
            }}
            style={{ left: `${cmToPct(leftIndentAbsCm)}%` }}
            title={`Left Indent (${indentLeftCm.toFixed(2)} cm)`}
            className="absolute -bottom-[5px] -translate-x-1/2 z-30 cursor-ew-resize group"
          >
            <svg width="11" height="6" viewBox="0 0 11 6">
              <rect
                x="1"
                y="0.5"
                width="9"
                height="4.5"
                className="fill-white dark:fill-slate-200 stroke-slate-600 group-hover:fill-blue-100 group-hover:stroke-blue-600"
                strokeWidth="1"
              />
            </svg>
          </div>

          {/* 4. Right Indent (Upward pentagon on right boundary) */}
          <div
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.stopPropagation();
              setDragTarget({ kind: 'rightIndent' });
            }}
            style={{ left: `${cmToPct(rightIndentAbsCm)}%` }}
            title={`Right Indent (${indentRightCm.toFixed(2)} cm)`}
            className="absolute -bottom-[3px] -translate-x-1/2 z-30 cursor-ew-resize group"
          >
            <svg width="11" height="10" viewBox="0 0 11 10">
              <polygon
                points="5.5,0.5 10,4.5 10,9.5 1,9.5 1,4.5"
                className="fill-white dark:fill-slate-200 stroke-slate-600 group-hover:fill-blue-100 group-hover:stroke-blue-600"
                strokeWidth="1"
              />
            </svg>
          </div>

          {/* Live Vertical Alignment Guide Line + Tooltip while dragging */}
          {dragTarget && dragTooltip && (
            <div className="pointer-events-none fixed left-1/2 top-28 -translate-x-1/2 z-50 px-2.5 py-1 rounded bg-slate-900 text-white text-[11px] font-medium shadow-lg tabular-nums">
              {dragTooltip}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

interface WordVerticalRulerProps {
  topMarginCm: number;
  bottomMarginCm: number;
  pageHeightPx?: number;
  onOpenParagraphDialog: () => void;
}

export const WordVerticalRuler: React.FC<WordVerticalRulerProps> = ({
  topMarginCm,
  bottomMarginCm,
  pageHeightPx,
  onOpenParagraphDialog,
}) => {
  const topPct = Math.min(22, Math.max(5, (topMarginCm / 28) * 100));
  const bottomPct = Math.min(22, Math.max(5, (bottomMarginCm / 28) * 100));
  const bodyPct = 100 - topPct - bottomPct;

  return (
    <div
      onDoubleClick={onOpenParagraphDialog}
      title="Vertical Ruler (Double-click for Paragraph Settings)"
      style={pageHeightPx ? { height: `${pageHeightPx}px` } : undefined}
      className="hidden lg:flex flex-col w-[22px] shrink-0 me-2 rounded-xs border border-slate-300/80 dark:border-slate-700 bg-[#e5e7eb] dark:bg-slate-800 relative overflow-hidden select-none min-h-[520px]"
    >
      <div style={{ height: `${topPct}%` }} className="w-full bg-[#e5e7eb] dark:bg-slate-800/90" />
      <div style={{ height: `${bodyPct}%` }} className="w-full bg-white dark:bg-slate-900" />
      <div style={{ height: `${bottomPct}%` }} className="w-full bg-[#e5e7eb] dark:bg-slate-800/90" />

      <div className="pointer-events-none absolute inset-0 flex flex-col justify-between py-2 items-center text-[9px] text-slate-500 dark:text-slate-400 tabular-nums">
        {Array.from({ length: 24 }, (_, idx) => (
          <div key={idx} className="w-full flex items-center justify-center relative h-5">
            {idx > 0 && idx < 23 ? (
              <span className="-rotate-90 leading-none">{idx}</span>
            ) : (
              <span className="w-1.5 h-px bg-slate-400" />
            )}
          </div>
        ))}
      </div>
    </div>
  );
};

interface WordParagraphDialogProps {
  open: boolean;
  initialSettings: ParagraphSettingsPayload;
  tabStops: RulerTabStop[];
  previewSampleText?: string;
  onSaveSettings: (settings: ParagraphSettingsPayload, updatedTabs: RulerTabStop[]) => void;
  onSetDefault: (settings: ParagraphSettingsPayload) => void;
  onClose: () => void;
}

export const WordParagraphDialog: React.FC<WordParagraphDialogProps> = ({
  open,
  initialSettings,
  tabStops,
  previewSampleText,
  onSaveSettings,
  onSetDefault,
  onClose,
}) => {
  const [activeTab, setActiveTab] = useState<'indents' | 'breaks'>('indents');
  const [showTabsSubView, setShowTabsSubView] = useState(false);
  const [draft, setDraft] = useState<ParagraphSettingsPayload>(initialSettings);
  const [draftTabs, setDraftTabs] = useState<RulerTabStop[]>(tabStops);
  const [tabInputCm, setTabInputCm] = useState('1.25');
  const [tabInputAlign, setTabInputAlign] = useState<TabStopAlign>('left');
  const [tabInputLeader, setTabInputLeader] = useState<'none' | 'dots' | 'dashes' | 'underline'>('none');
  const [selectedTabId, setSelectedTabId] = useState<string | null>(null);
  const [showHelpTip, setShowHelpTip] = useState(false);

  useEffect(() => {
    if (open) {
      setDraft(initialSettings);
      setDraftTabs(tabStops);
      setShowTabsSubView(false);
      setActiveTab('indents');
      setShowHelpTip(false);
    }
  }, [open, initialSettings, tabStops]);

  if (!open) return null;

  const handleLineSpacingModeChange = (mode: ParagraphLineSpacingMode) => {
    let nextAt = draft.lineSpacingAt;
    if (mode === 'Single') nextAt = 1.0;
    else if (mode === '1.5 lines') nextAt = 1.5;
    else if (mode === 'Double') nextAt = 2.0;
    else if (mode === 'Multiple') nextAt = 1.16;
    else if (mode === 'At least' || mode === 'Exactly') nextAt = 12;
    setDraft({ ...draft, lineSpacingMode: mode, lineSpacingAt: nextAt });
  };

  const computedPreviewLineHeight =
    draft.lineSpacingMode === 'Single'
      ? 1.15
      : draft.lineSpacingMode === '1.5 lines'
      ? 1.55
      : draft.lineSpacingMode === 'Double'
      ? 2.0
      : draft.lineSpacingMode === 'Multiple'
      ? Math.max(0.8, Math.min(3, draft.lineSpacingAt || 1.16))
      : `${Math.max(10, draft.lineSpacingAt || 12)}pt`;

  const previewIndentStart = `${Math.max(0, draft.beforeTextCm * 12)}px`;
  const previewIndentEnd = `${Math.max(0, draft.afterTextCm * 12)}px`;
  const previewTextIndent =
    draft.special === 'first'
      ? `${(draft.specialByCm || 1.25) * 12}px`
      : draft.special === 'hanging'
      ? `${-(draft.specialByCm || 1.25) * 12}px`
      : '0px';

  const handleAddOrUpdateTab = () => {
    const pos = Math.max(0.25, Math.min(18, Number(tabInputCm) || 0));
    if (!pos) return;
    const cleaned = draftTabs.filter((t) => Math.abs(t.posCm - pos) > 0.05);
    const next: RulerTabStop = {
      id: `tab-${Date.now()}`,
      posCm: Number(pos.toFixed(2)),
      align: tabInputAlign,
      leader: tabInputLeader,
    };
    setDraftTabs([...cleaned, next].sort((a, b) => a.posCm - b.posCm));
    setSelectedTabId(next.id);
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-2 sm:p-3">
      <div className="w-full max-w-[490px] max-h-[calc(100vh-1.5rem)] flex flex-col bg-[#f0f0f0] dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl text-[12px] text-slate-800 dark:text-slate-100 select-none overflow-hidden">
        {/* Title Bar */}
        <div className="shrink-0 flex items-center justify-between px-3.5 py-1.5 bg-white dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-normal text-[13px] text-slate-700 dark:text-slate-200">
            {showTabsSubView ? 'Tabs' : 'Paragraph'}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setShowHelpTip((v) => !v)}
              className="p-0.5 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              title="Paragraph Formatting Help"
            >
              <HelpCircle className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-0.5 text-slate-500 hover:text-slate-900 dark:hover:text-white"
              title="Close"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {showHelpTip && (
          <div className="shrink-0 px-4 py-1.5 bg-blue-50 dark:bg-blue-950/40 border-b border-blue-200 dark:border-blue-900 text-[11px] text-blue-800 dark:text-blue-200">
            Changes apply to the active paragraph in your document and synchronize directly with the Horizontal Ruler indents and tab stops.
          </div>
        )}

        {showTabsSubView ? (
          /* TABS SUB-DIALOG */
          <div className="p-3.5 space-y-3 bg-[#f5f5f5] dark:bg-slate-900 overflow-y-auto flex-1 min-h-0">
            <div className="grid grid-cols-2 gap-4">
              <div className="space-y-1.5">
                <label className="block text-[11.5px] font-medium">Tab stop position:</label>
                <div className="flex items-center gap-1">
                  <input
                    type="number"
                    step={0.25}
                    min={0.25}
                    max={18}
                    value={tabInputCm}
                    onChange={(e) => setTabInputCm(e.target.value)}
                    className="w-full h-7 px-2 bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded-xs tabular-nums"
                  />
                  <span className="text-[11px] text-slate-500">cm</span>
                </div>
                <div className="h-32 overflow-y-auto bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 p-1 space-y-0.5">
                  {draftTabs.length === 0 ? (
                    <div className="text-[11px] text-slate-400 p-2">No custom tab stops set</div>
                  ) : (
                    draftTabs.map((t) => (
                      <button
                        key={t.id}
                        type="button"
                        onClick={() => {
                          setSelectedTabId(t.id);
                          setTabInputCm(String(t.posCm));
                          setTabInputAlign(t.align);
                          setTabInputLeader(t.leader || 'none');
                        }}
                        className={`w-full text-start px-2 py-0.5 text-[11.5px] flex items-center justify-between ${
                          selectedTabId === t.id
                            ? 'bg-blue-600 text-white'
                            : 'hover:bg-slate-100 dark:hover:bg-slate-700'
                        }`}
                      >
                        <span className="tabular-nums">{t.posCm.toFixed(2)} cm</span>
                        <span className="text-[10px] opacity-80 uppercase">{t.align}</span>
                      </button>
                    ))
                  )}
                </div>
              </div>

              <div className="space-y-3">
                <fieldset className="border border-slate-300 dark:border-slate-700 rounded-xs p-2.5 space-y-1.5">
                  <legend className="px-1 text-[11px] text-slate-600 dark:text-slate-300">Alignment</legend>
                  {(['left', 'center', 'right', 'decimal', 'bar'] as TabStopAlign[]).map((al) => (
                    <label key={al} className="flex items-center gap-2 cursor-pointer">
                      <input
                        type="radio"
                        name="tab-align"
                        checked={tabInputAlign === al}
                        onChange={() => setTabInputAlign(al)}
                      />
                      <span className="capitalize">{al}</span>
                    </label>
                  ))}
                </fieldset>

                <fieldset className="border border-slate-300 dark:border-slate-700 rounded-xs p-2.5 space-y-1">
                  <legend className="px-1 text-[11px] text-slate-600 dark:text-slate-300">Leader</legend>
                  {(
                    [
                      ['none', '1 None'],
                      ['dots', '2 ........'],
                      ['dashes', '3 --------'],
                      ['underline', '4 ________'],
                    ] as const
                  ).map(([val, lbl]) => (
                    <label key={val} className="flex items-center gap-2 cursor-pointer text-[11.5px]">
                      <input
                        type="radio"
                        name="tab-leader"
                        checked={tabInputLeader === val}
                        onChange={() => setTabInputLeader(val)}
                      />
                      <span>{lbl}</span>
                    </label>
                  ))}
                </fieldset>
              </div>
            </div>

            <div className="flex items-center justify-between pt-2 border-t border-slate-300 dark:border-slate-700">
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handleAddOrUpdateTab}
                  className="px-3.5 py-1 bg-[#e1e1e1] dark:bg-slate-800 hover:bg-[#e5f1fb] border border-slate-400 dark:border-slate-600 rounded-xs"
                >
                  Set
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (!selectedTabId) return;
                    setDraftTabs((prev) => prev.filter((t) => t.id !== selectedTabId));
                    setSelectedTabId(null);
                  }}
                  className="px-3.5 py-1 bg-[#e1e1e1] dark:bg-slate-800 hover:bg-[#e5f1fb] border border-slate-400 dark:border-slate-600 rounded-xs"
                >
                  Clear
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setDraftTabs([]);
                    setSelectedTabId(null);
                  }}
                  className="px-3 py-1 bg-[#e1e1e1] dark:bg-slate-800 hover:bg-[#e5f1fb] border border-slate-400 dark:border-slate-600 rounded-xs"
                >
                  Clear All
                </button>
              </div>
              <button
                type="button"
                onClick={() => setShowTabsSubView(false)}
                className="px-5 py-1 bg-[#e1e1e1] dark:bg-slate-800 border border-[#0078d7] rounded-xs font-medium"
              >
                Done
              </button>
            </div>
          </div>
        ) : (
          /* MAIN PARAGRAPH TABS */
          <div className="p-2.5 bg-[#f0f0f0] dark:bg-slate-900 flex flex-col flex-1 min-h-0">
            {/* Word Classic Tab Strip */}
            <div className="shrink-0 flex items-end px-1 gap-0.5 relative z-10 -mb-px">
              <button
                type="button"
                onClick={() => setActiveTab('indents')}
                className={`px-3 py-1 text-[11.5px] border border-b-0 rounded-t-xs ${
                  activeTab === 'indents'
                    ? 'bg-white dark:bg-slate-950 border-slate-300 dark:border-slate-700 font-medium text-slate-900 dark:text-white'
                    : 'bg-[#e6e6e6] dark:bg-slate-800 border-slate-300/70 dark:border-slate-700 text-slate-600 dark:text-slate-300'
                }`}
              >
                <span className="underline">I</span>ndents and Spacing
              </button>
              <button
                type="button"
                onClick={() => setActiveTab('breaks')}
                className={`px-3 py-1 text-[11.5px] border border-b-0 rounded-t-xs ${
                  activeTab === 'breaks'
                    ? 'bg-white dark:bg-slate-950 border-slate-300 dark:border-slate-700 font-medium text-slate-900 dark:text-white'
                    : 'bg-[#e6e6e6] dark:bg-slate-800 border-slate-300/70 dark:border-slate-700 text-slate-600 dark:text-slate-300'
                }`}
              >
                Line and <span className="underline">P</span>age Breaks
              </button>
            </div>

            {/* Tab Sheet Body */}
            <div className="flex-1 min-h-0 overflow-y-auto bg-white dark:bg-slate-950 border border-slate-300 dark:border-slate-700 p-3 space-y-2.5">
              {activeTab === 'indents' ? (
                <>
                  {/* GENERAL */}
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-2 text-[11px] text-slate-700 dark:text-slate-300">
                      <span>General</span>
                      <div className="flex-1 h-px bg-slate-200 dark:bg-slate-800" />
                    </div>
                    <div className="grid grid-cols-[90px_135px_1fr] items-center gap-y-1.5 gap-x-2 ps-1">
                      <label className="text-[11.5px]">
                        <span className="underline">A</span>lignment:
                      </label>
                      <select
                        value={draft.alignment}
                        onChange={(e) =>
                          setDraft({
                            ...draft,
                            alignment: e.target.value as ParagraphSettingsPayload['alignment'],
                          })
                        }
                        className="h-6 px-1.5 border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 rounded-xs"
                      >
                        <option value="left">Left</option>
                        <option value="center">Centered</option>
                        <option value="right">Right</option>
                        <option value="justify">Justified</option>
                      </select>
                      <div />

                      <label className="text-[11.5px]">
                        <span className="underline">O</span>utline level:
                      </label>
                      <select
                        value={draft.outlineLevel}
                        onChange={(e) =>
                          setDraft({
                            ...draft,
                            outlineLevel: e.target.value as ParagraphSettingsPayload['outlineLevel'],
                          })
                        }
                        className="h-6 px-1.5 border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 rounded-xs"
                      >
                        <option value="Body Text">Body Text</option>
                        <option value="Level 1">Level 1</option>
                        <option value="Level 2">Level 2</option>
                        <option value="Level 3">Level 3</option>
                        <option value="Level 4">Level 4</option>
                      </select>
                      <label
                        className={`flex items-center gap-1.5 ps-2 ${
                          draft.outlineLevel === 'Body Text' ? 'opacity-45 cursor-not-allowed' : 'cursor-pointer'
                        }`}
                      >
                        <input
                          type="checkbox"
                          disabled={draft.outlineLevel === 'Body Text'}
                          checked={draft.collapsedByDefault}
                          onChange={(e) => setDraft({ ...draft, collapsedByDefault: e.target.checked })}
                        />
                        <span>Collapsed by default</span>
                      </label>

                      <span className="text-[11.5px]">Direction:</span>
                      <div className="col-span-2 flex items-center gap-8">
                        <label className="flex items-center gap-1.5 cursor-pointer">
                          <input
                            type="radio"
                            name="para-dir"
                            checked={draft.direction === 'rtl'}
                            onChange={() => setDraft({ ...draft, direction: 'rtl' })}
                          />
                          <span>Right-to-left</span>
                        </label>
                        <label className="flex items-center gap-1.5 cursor-pointer">
                          <input
                            type="radio"
                            name="para-dir"
                            checked={draft.direction === 'ltr'}
                            onChange={() => setDraft({ ...draft, direction: 'ltr' })}
                          />
                          <span>
                            <span className="underline">L</span>eft-to-right
                          </span>
                        </label>
                      </div>
                    </div>
                  </div>

                  {/* INDENTATION */}
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-2 text-[11px] text-slate-700 dark:text-slate-300">
                      <span>Indentation</span>
                      <div className="flex-1 h-px bg-slate-200 dark:bg-slate-800" />
                    </div>
                    <div className="grid grid-cols-[90px_84px_56px_1fr] items-center gap-y-1.5 gap-x-2 ps-1">
                      <label>
                        <span className="underline">B</span>efore text:
                      </label>
                      <div className="flex items-center border border-slate-300 dark:border-slate-700 rounded-xs bg-white dark:bg-slate-900 h-6 px-1.5">
                        <input
                          type="number"
                          step={0.25}
                          min={0}
                          max={10}
                          value={draft.beforeTextCm}
                          onChange={(e) =>
                            setDraft({ ...draft, beforeTextCm: Math.max(0, Number(e.target.value) || 0) })
                          }
                          className="w-full bg-transparent outline-none tabular-nums"
                        />
                        <span className="text-[11px] text-slate-500 ms-1">cm</span>
                      </div>

                      <label className="ps-3">
                        <span className="underline">S</span>pecial:
                      </label>
                      <div className="grid grid-cols-[1fr_70px] gap-2">
                        <select
                          value={draft.special}
                          onChange={(e) => {
                            const val = e.target.value as ParagraphSettingsPayload['special'];
                            setDraft({
                              ...draft,
                              special: val,
                              specialByCm: val === 'none' ? 0 : draft.specialByCm || 1.25,
                            });
                          }}
                          className="h-6 px-1.5 border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 rounded-xs"
                        >
                          <option value="none">(none)</option>
                          <option value="first">First line</option>
                          <option value="hanging">Hanging</option>
                        </select>
                        <div
                          className={`flex items-center border border-slate-300 dark:border-slate-700 rounded-xs h-6 px-1.5 ${
                            draft.special === 'none'
                              ? 'bg-slate-100 dark:bg-slate-800/50 opacity-60'
                              : 'bg-white dark:bg-slate-900'
                          }`}
                        >
                          <input
                            type="number"
                            step={0.25}
                            min={0}
                            max={8}
                            disabled={draft.special === 'none'}
                            value={draft.special === 'none' ? '' : draft.specialByCm}
                            onChange={(e) =>
                              setDraft({ ...draft, specialByCm: Math.max(0, Number(e.target.value) || 0) })
                            }
                            className="w-full bg-transparent outline-none tabular-nums"
                          />
                        </div>
                      </div>

                      <label>
                        After te<span className="underline">x</span>t:
                      </label>
                      <div className="flex items-center border border-slate-300 dark:border-slate-700 rounded-xs bg-white dark:bg-slate-900 h-6 px-1.5">
                        <input
                          type="number"
                          step={0.25}
                          min={0}
                          max={10}
                          value={draft.afterTextCm}
                          onChange={(e) =>
                            setDraft({ ...draft, afterTextCm: Math.max(0, Number(e.target.value) || 0) })
                          }
                          className="w-full bg-transparent outline-none tabular-nums"
                        />
                        <span className="text-[11px] text-slate-500 ms-1">cm</span>
                      </div>

                      <div />
                      <div className="text-[11px] text-slate-500 flex items-center justify-end pe-1">
                        <span>
                          B<span className="underline">y</span>: cm
                        </span>
                      </div>
                    </div>

                    <label className="flex items-center gap-2 ps-1 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={draft.mirrorIndents}
                        onChange={(e) => setDraft({ ...draft, mirrorIndents: e.target.checked })}
                      />
                      <span>
                        <span className="underline">M</span>irror indents
                      </span>
                    </label>
                  </div>

                  {/* SPACING */}
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-2 text-[11px] text-slate-700 dark:text-slate-300">
                      <span>Spacing</span>
                      <div className="flex-1 h-px bg-slate-200 dark:bg-slate-800" />
                    </div>
                    <div className="grid grid-cols-[90px_84px_78px_1fr] items-center gap-y-1.5 gap-x-2 ps-1">
                      <label>
                        <span className="underline">B</span>efore:
                      </label>
                      <div className="flex items-center border border-slate-300 dark:border-slate-700 rounded-xs bg-white dark:bg-slate-900 h-6 px-1.5">
                        <input
                          type="number"
                          step={2}
                          min={0}
                          max={72}
                          value={draft.beforePt}
                          onChange={(e) =>
                            setDraft({ ...draft, beforePt: Math.max(0, Number(e.target.value) || 0) })
                          }
                          className="w-full bg-transparent outline-none tabular-nums"
                        />
                        <span className="text-[11px] text-slate-500 ms-1">pt</span>
                      </div>

                      <label className="ps-3">
                        Li<span className="underline">n</span>e spacing:
                      </label>
                      <div className="text-[11px] text-slate-500 flex items-center justify-end">
                        <span>
                          A<span className="underline">t</span>:
                        </span>
                      </div>

                      <label>
                        Aft<span className="underline">e</span>r:
                      </label>
                      <div className="flex items-center border border-slate-300 dark:border-slate-700 rounded-xs bg-white dark:bg-slate-900 h-6 px-1.5">
                        <input
                          type="number"
                          step={2}
                          min={0}
                          max={72}
                          value={draft.afterPt}
                          onChange={(e) =>
                            setDraft({ ...draft, afterPt: Math.max(0, Number(e.target.value) || 0) })
                          }
                          className="w-full bg-transparent outline-none tabular-nums"
                        />
                        <span className="text-[11px] text-slate-500 ms-1">pt</span>
                      </div>

                      <div className="col-span-2 grid grid-cols-[1fr_70px] gap-2 ps-3">
                        <select
                          value={draft.lineSpacingMode}
                          onChange={(e) =>
                            handleLineSpacingModeChange(e.target.value as ParagraphLineSpacingMode)
                          }
                          className="h-6 px-1.5 border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 rounded-xs"
                        >
                          <option value="Single">Single</option>
                          <option value="1.5 lines">1.5 lines</option>
                          <option value="Double">Double</option>
                          <option value="At least">At least</option>
                          <option value="Exactly">Exactly</option>
                          <option value="Multiple">Multiple</option>
                        </select>
                        <input
                          type="number"
                          step={draft.lineSpacingMode === 'At least' || draft.lineSpacingMode === 'Exactly' ? 1 : 0.05}
                          min={0.5}
                          max={72}
                          value={draft.lineSpacingAt}
                          onChange={(e) =>
                            setDraft({ ...draft, lineSpacingAt: Math.max(0.5, Number(e.target.value) || 1) })
                          }
                          className="h-6 px-1.5 border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 rounded-xs tabular-nums"
                        />
                      </div>
                    </div>

                    <label className="flex items-center gap-2 ps-1 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={draft.dontAddSpaceSameStyle}
                        onChange={(e) =>
                          setDraft({ ...draft, dontAddSpaceSameStyle: e.target.checked })
                        }
                      />
                      <span>
                        Don&apos;t add spa<span className="underline">c</span>e between paragraphs of the same style
                      </span>
                    </label>
                  </div>
                </>
              ) : (
                /* LINE AND PAGE BREAKS TAB */
                <div className="space-y-3">
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-2 text-[11px] text-slate-700 dark:text-slate-300">
                      <span>Pagination</span>
                      <div className="flex-1 h-px bg-slate-200 dark:bg-slate-800" />
                    </div>
                    <div className="grid grid-cols-1 gap-1.5 ps-2">
                      <label className="flex items-center gap-2 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={draft.widowOrphan}
                          onChange={(e) => setDraft({ ...draft, widowOrphan: e.target.checked })}
                        />
                        <span>
                          <span className="underline">W</span>idow/Orphan control
                        </span>
                      </label>
                      <label className="flex items-center gap-2 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={draft.keepWithNext}
                          onChange={(e) => setDraft({ ...draft, keepWithNext: e.target.checked })}
                        />
                        <span>
                          Keep with <span className="underline">n</span>ext
                        </span>
                      </label>
                      <label className="flex items-center gap-2 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={draft.keepLinesTogether}
                          onChange={(e) => setDraft({ ...draft, keepLinesTogether: e.target.checked })}
                        />
                        <span>
                          <span className="underline">K</span>eep lines together
                        </span>
                      </label>
                      <label className="flex items-center gap-2 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={draft.pageBreakBefore}
                          onChange={(e) => setDraft({ ...draft, pageBreakBefore: e.target.checked })}
                        />
                        <span>
                          Page <span className="underline">b</span>reak before
                        </span>
                      </label>
                    </div>
                  </div>

                  <div className="space-y-1.5">
                    <div className="flex items-center gap-2 text-[11px] text-slate-700 dark:text-slate-300">
                      <span>Formatting exceptions</span>
                      <div className="flex-1 h-px bg-slate-200 dark:bg-slate-800" />
                    </div>
                    <div className="grid grid-cols-1 gap-1.5 ps-2">
                      <label className="flex items-center gap-2 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={draft.suppressLineNumbers}
                          onChange={(e) => setDraft({ ...draft, suppressLineNumbers: e.target.checked })}
                        />
                        <span>
                          <span className="underline">S</span>uppress line numbers
                        </span>
                      </label>
                      <label className="flex items-center gap-2 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={draft.dontHyphenate}
                          onChange={(e) => setDraft({ ...draft, dontHyphenate: e.target.checked })}
                        />
                        <span>
                          Don&apos;t <span className="underline">h</span>yphenate
                        </span>
                      </label>
                    </div>
                  </div>
                </div>
              )}

              {/* LIVE PREVIEW BOX */}
              <div className="space-y-1 pt-0.5">
                <div className="flex items-center gap-2 text-[11px] text-slate-700 dark:text-slate-300">
                  <span>Preview</span>
                  <div className="flex-1 h-px bg-slate-200 dark:bg-slate-800" />
                </div>
                <div
                  dir={draft.direction}
                  className="bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 px-5 py-1.5 h-[78px] overflow-hidden text-[8.5px] leading-tight"
                >
                  <p className="text-slate-400">
                    Previous Paragraph Previous Paragraph Previous Paragraph Previous Paragraph Previous Paragraph Previous Paragraph
                  </p>
                  <p
                    style={{
                      textAlign: draft.alignment,
                      marginInlineStart: previewIndentStart,
                      marginInlineEnd: previewIndentEnd,
                      textIndent: previewTextIndent,
                      marginTop: `${Math.min(12, Math.round(draft.beforePt * 0.4))}px`,
                      marginBottom: `${Math.min(12, Math.round(draft.afterPt * 0.4))}px`,
                      lineHeight: computedPreviewLineHeight,
                    }}
                    className="text-slate-900 dark:text-slate-100 font-semibold truncate"
                  >
                    {previewSampleText || 'Active Paragraph Preview — Indents, Alignment & Spacing'}
                  </p>
                  <p className="text-slate-400">
                    Following Paragraph Following Paragraph Following Paragraph Following Paragraph Following Paragraph Following Paragraph
                  </p>
                </div>
              </div>
            </div>

            {/* Footer Buttons */}
            <div className="shrink-0 flex items-center justify-between pt-2.5 px-0.5">
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowTabsSubView(true)}
                  className="px-3.5 py-1 bg-[#e1e1e1] dark:bg-slate-800 hover:bg-[#e5f1fb] dark:hover:bg-slate-700 border border-slate-400 dark:border-slate-600 rounded-xs"
                >
                  <span className="underline">T</span>abs...{draftTabs.length > 0 ? ` (${draftTabs.length})` : ''}
                </button>
                <button
                  type="button"
                  onClick={() => onSetDefault(draft)}
                  className="px-3 py-1 bg-[#e1e1e1] dark:bg-slate-800 hover:bg-[#e5f1fb] dark:hover:bg-slate-700 border border-slate-400 dark:border-slate-600 rounded-xs"
                >
                  Set As <span className="underline">D</span>efault
                </button>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    onSaveSettings(draft, draftTabs);
                    onClose();
                  }}
                  className="px-5 py-1 bg-[#e1e1e1] dark:bg-blue-700 hover:bg-[#e5f1fb] dark:hover:bg-blue-600 border-2 border-[#0078d7] dark:border-blue-500 rounded-xs font-medium text-slate-900 dark:text-white"
                >
                  OK
                </button>
                <button
                  type="button"
                  onClick={onClose}
                  className="px-4 py-1 bg-[#e1e1e1] dark:bg-slate-800 hover:bg-[#e5f1fb] dark:hover:bg-slate-700 border border-slate-400 dark:border-slate-600 rounded-xs"
                >
                  Cancel
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
