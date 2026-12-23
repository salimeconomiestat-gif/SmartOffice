import React, { useMemo, useRef, useState } from 'react';
import { StickyNote, Link2, ExternalLink, Paperclip, Volume2, Box, Download } from 'lucide-react';
import type { PdfPageObject } from '../../types/office';
import type { PdfTextBoxItem } from '../../engines/pdfEngine';
import type { HomeTool } from './PdfHomeRibbon';
import type { CommentStyleConfig, CommentVisibilityFilter, MeasureUnit } from './PdfCommentRibbon';

function formatMeasure(ptVal: number, unit: MeasureUnit, isArea = false): string {
  const factor = unit === 'pt' ? 1 : unit === 'in' ? 1 / 72 : unit === 'cm' ? 2.54 / 72 : 25.4 / 72;
  const scaled = isArea ? ptVal * factor * factor : ptVal * factor;
  const suffix = isArea ? `${unit}²` : unit;
  return `${scaled.toFixed(unit === 'pt' ? 0 : 1)} ${suffix}`;
}

function calcPathLengthPt(pts: Array<{ x: number; y: number }>, pw: number, ph: number, closed = false): number {
  let sum = 0;
  for (let i = 0; i < pts.length - 1; i++) {
    sum += Math.hypot((pts[i + 1].x - pts[i].x) * pw, (pts[i + 1].y - pts[i].y) * ph);
  }
  if (closed && pts.length >= 3) {
    sum += Math.hypot((pts[0].x - pts[pts.length - 1].x) * pw, (pts[0].y - pts[pts.length - 1].y) * ph);
  }
  return sum;
}

function calcPolygonAreaPt2(pts: Array<{ x: number; y: number }>, pw: number, ph: number): number {
  if (pts.length < 3) return 0;
  let area = 0;
  for (let i = 0; i < pts.length; i++) {
    const j = (i + 1) % pts.length;
    area += pts[i].x * pw * (pts[j].y * ph) - pts[j].x * pw * (pts[i].y * ph);
  }
  return Math.abs(area) / 2;
}

function matchesCommentFilter(kind: PdfPageObject['kind'], filter: CommentVisibilityFilter): boolean {
  if (filter === 'all') return true;
  if (filter === 'none') return false;
  if (filter === 'notes') return kind === 'note' || kind === 'attachment' || kind === 'sound' || kind === 'callout' || kind === 'text' || kind === 'typewriter';
  if (filter === 'markup') return kind === 'highlight' || kind === 'underline' || kind === 'strikeout' || kind === 'insert-text' || kind === 'replace-text';
  if (filter === 'drawings') return kind === 'line' || kind === 'arrow' || kind === 'rect' || kind === 'oval' || kind === 'cloud' || kind === 'polyline' || kind === 'polygon' || kind === 'pencil' || kind === 'stamp' || kind === 'model3d';
  if (filter === 'measure') return kind === 'distance' || kind === 'perimeter' || kind === 'area';
  return true;
}

interface PdfInteractiveLayerProps {
  activeTool: HomeTool;
  pageNumber: number;
  zoom: number;
  objects: PdfPageObject[];
  textBoxes: PdfTextBoxItem[];
  searchQuery: string;
  selectedId: string | null;
  pageSizePt?: { w: number; h: number };
  commentStyle?: CommentStyleConfig;
  visibilityFilter?: CommentVisibilityFilter;
  onSelect: (id: string | null) => void;
  onCreateObject: (obj: PdfPageObject) => void;
  onUpdateObject: (id: string, patch: Partial<PdfPageObject>) => void;
  onDeleteObject?: (id: string) => void;
  onOpenLinkEditor: (draft: Partial<PdfPageObject>) => void;
  onJumpToPage: (p: number) => void;
  onSnapshotRect: (rect: { x: number; y: number; w: number; h: number }) => void;
  onCropRect?: (rect: { x: number; y: number; w: number; h: number }) => void;
  onReplaceImage: (id: string) => void;
}

type DragState =
  | {
      kind: 'move';
      id: string;
      startX: number;
      startY: number;
      origX: number;
      origY: number;
      origW: number;
      origH: number;
    }
  | {
      kind: 'resize';
      id: string;
      handle: 'nw' | 'ne' | 'sw' | 'se';
      startX: number;
      startY: number;
      origX: number;
      origY: number;
      origW: number;
      origH: number;
      aspectLock: boolean;
    }
  | {
      kind: 'marquee';
      startX: number;
      startY: number;
      curX: number;
      curY: number;
    }
  | {
      kind: 'pencil';
      points: Array<{ x: number; y: number }>;
    };

export const PdfInteractiveLayer: React.FC<PdfInteractiveLayerProps> = ({
  activeTool,
  pageNumber,
  zoom,
  objects,
  textBoxes,
  searchQuery,
  selectedId,
  pageSizePt = { w: 595, h: 842 },
  commentStyle,
  visibilityFilter = 'all',
  onSelect,
  onCreateObject,
  onUpdateObject,
  onDeleteObject,
  onOpenLinkEditor,
  onJumpToPage,
  onSnapshotRect,
  onCropRect,
  onReplaceImage,
}) => {
  const layerRef = useRef<HTMLDivElement>(null);
  const [drag, setDrag] = useState<DragState | null>(null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [polyPoints, setPolyPoints] = useState<Array<{ x: number; y: number }>>([]);
  const [playingAudioId, setPlayingAudioId] = useState<string | null>(null);

  const strokeCol = commentStyle?.strokeColor || '#EF4444';
  const fillCol = commentStyle?.fillColor || '';
  const lineW = commentStyle?.borderWidth || 2;
  const objOpacity = commentStyle?.opacity ?? 1;
  const unit: MeasureUnit = commentStyle?.measureUnit || 'mm';

  const pageObjects = useMemo(
    () =>
      objects
        .filter((o) => o.page === pageNumber && matchesCommentFilter(o.kind, visibilityFilter))
        .sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0)),
    [objects, pageNumber, visibilityFilter]
  );

  const matchedTextBoxes = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [] as PdfTextBoxItem[];
    return textBoxes.filter((tb) => tb.str.toLowerCase().includes(q));
  }, [textBoxes, searchQuery]);

  const toRatio = (clientX: number, clientY: number) => {
    const r = layerRef.current?.getBoundingClientRect();
    if (!r || !r.width || !r.height) return { x: 0, y: 0 };
    return {
      x: Math.max(0, Math.min(1, (clientX - r.left) / r.width)),
      y: Math.max(0, Math.min(1, (clientY - r.top) / r.height)),
    };
  };

  const isMarqueeTool =
    activeTool === 'highlight' ||
    activeTool === 'underline' ||
    activeTool === 'strikeout' ||
    activeTool === 'arrow' ||
    activeTool === 'line' ||
    activeTool === 'rect' ||
    activeTool === 'oval' ||
    activeTool === 'cloud' ||
    activeTool === 'distance' ||
    activeTool === 'create-link' ||
    activeTool === 'snapshot' ||
    activeTool === 'crop-page';

  const isMultiPointTool =
    activeTool === 'polyline' ||
    activeTool === 'polygon' ||
    activeTool === 'perimeter' ||
    activeTool === 'area';

  const isClickPlaceTool =
    activeTool === 'add-text' ||
    activeTool === 'typewriter' ||
    activeTool === 'callout' ||
    activeTool === 'insert-text' ||
    activeTool === 'replace-text' ||
    activeTool === 'note';

  const finishMultiPoint = () => {
    if (polyPoints.length < 2) {
      setPolyPoints([]);
      return;
    }
    const isClosed = activeTool === 'polygon' || activeTool === 'area';
    const isMeasure = activeTool === 'perimeter' || activeTool === 'area';
    const kind = activeTool as PdfPageObject['kind'];
    const xs = polyPoints.map((p) => p.x);
    const ys = polyPoints.map((p) => p.y);
    const minX = Math.max(0, Math.min(...xs) - 0.01);
    const minY = Math.max(0, Math.min(...ys) - 0.01);
    const maxX = Math.min(1, Math.max(...xs) + 0.01);
    const maxY = Math.min(1, Math.max(...ys) + 0.01);
    const measureValue =
      activeTool === 'area'
        ? formatMeasure(calcPolygonAreaPt2(polyPoints, pageSizePt.w, pageSizePt.h), unit, true)
        : activeTool === 'perimeter'
          ? formatMeasure(calcPathLengthPt(polyPoints, pageSizePt.w, pageSizePt.h, true), unit)
          : undefined;
    const id = crypto.randomUUID();
    onCreateObject({
      id,
      page: pageNumber,
      kind,
      x: minX,
      y: minY,
      w: Math.max(0.05, maxX - minX),
      h: Math.max(0.05, maxY - minY),
      points: polyPoints,
      color: strokeCol,
      borderColor: strokeCol,
      bgColor: isClosed && fillCol ? fillCol : isMeasure ? 'rgba(239,68,68,0.08)' : '',
      borderWidth: lineW,
      opacity: objOpacity,
      measureValue,
      text: measureValue,
      zIndex: objects.length + 1,
      createdAt: new Date().toISOString(),
    });
    setPolyPoints([]);
    onSelect(id);
  };

  const handleBackgroundMouseDown = (e: React.MouseEvent<HTMLDivElement>) => {
    if (e.target !== e.currentTarget) return;
    if (activeTool === 'hand') return;
    if (activeTool === 'select-text') return;

    const pt = toRatio(e.clientX, e.clientY);

    if (activeTool === 'pencil') {
      e.preventDefault();
      setEditingId(null);
      setDrag({ kind: 'pencil', points: [pt] });
      return;
    }

    if (isMultiPointTool) {
      e.preventDefault();
      if (e.detail >= 2) {
        finishMultiPoint();
      } else {
        setPolyPoints((prev) => [...prev, pt]);
      }
      return;
    }

    if (isClickPlaceTool) {
      e.preventDefault();
      const id = crypto.randomUUID();
      if (activeTool === 'note') {
        const obj: PdfPageObject = {
          id,
          page: pageNumber,
          kind: 'note',
          x: Math.min(0.88, pt.x),
          y: Math.min(0.88, pt.y),
          w: 0.24,
          h: 0.1,
          text: 'New comment...',
          color: '#713F12',
          bgColor: '#FEF08A',
          borderColor: '#CA8A04',
          opacity: 1,
          zIndex: objects.length + 1,
          createdAt: new Date().toISOString(),
        };
        onCreateObject(obj);
        onSelect(id);
        setEditingId(id);
      } else if (activeTool === 'callout') {
        onCreateObject({
          id,
          page: pageNumber,
          kind: 'callout',
          x: Math.min(0.7, pt.x + 0.08),
          y: Math.max(0.04, pt.y - 0.04),
          w: 0.22,
          h: 0.08,
          targetX: pt.x,
          targetY: pt.y,
          text: 'Callout note...',
          fontSize: 11,
          color: '#0F172A',
          bgColor: '#EFF6FF',
          borderColor: strokeCol,
          borderWidth: 1.5,
          opacity: objOpacity,
          zIndex: objects.length + 1,
          createdAt: new Date().toISOString(),
        });
        onSelect(id);
        setEditingId(id);
      } else if (activeTool === 'insert-text' || activeTool === 'replace-text') {
        onCreateObject({
          id,
          page: pageNumber,
          kind: activeTool,
          x: Math.min(0.82, pt.x),
          y: Math.min(0.9, pt.y),
          w: 0.18,
          h: 0.055,
          text: activeTool === 'insert-text' ? '^ Insert text' : '⇄ Replace with...',
          fontSize: 10,
          color: '#0C4A6E',
          bgColor: activeTool === 'insert-text' ? '#E0F2FE' : '#FEE2E2',
          borderColor: activeTool === 'insert-text' ? '#0284C7' : '#DC2626',
          borderWidth: 1.5,
          opacity: 1,
          zIndex: objects.length + 1,
          createdAt: new Date().toISOString(),
        });
        onSelect(id);
        setEditingId(id);
      } else {
        const isTypewriter = activeTool === 'typewriter';
        const obj: PdfPageObject = {
          id,
          page: pageNumber,
          kind: isTypewriter ? 'typewriter' : 'text',
          x: Math.min(0.82, pt.x),
          y: Math.min(0.9, pt.y),
          w: 0.28,
          h: 0.06,
          text: isTypewriter ? '' : 'Type text here',
          fontSize: 13,
          fontFamily: 'Cairo',
          color: '#0F172A',
          bgColor: isTypewriter ? '' : '#FFFFFF',
          borderColor: isTypewriter ? '' : strokeCol,
          borderWidth: isTypewriter ? 0 : 1,
          align: 'left',
          dir: 'ltr',
          opacity: 1,
          zIndex: objects.length + 1,
          createdAt: new Date().toISOString(),
        };
        onCreateObject(obj);
        onSelect(id);
        setEditingId(id);
      }
      return;
    }

    if (isMarqueeTool) {
      e.preventDefault();
      setEditingId(null);
      onSelect(null);
      setDrag({ kind: 'marquee', startX: pt.x, startY: pt.y, curX: pt.x, curY: pt.y });
      return;
    }

    setEditingId(null);
    onSelect(null);
  };

  const handleMouseMove = (e: React.MouseEvent<HTMLDivElement>) => {
    if (!drag) return;
    const pt = toRatio(e.clientX, e.clientY);

    if (drag.kind === 'move') {
      const nx = Math.max(0, Math.min(1 - drag.origW, drag.origX + (pt.x - drag.startX)));
      const ny = Math.max(0, Math.min(1 - drag.origH, drag.origY + (pt.y - drag.startY)));
      onUpdateObject(drag.id, { x: nx, y: ny });
    } else if (drag.kind === 'resize') {
      const dx = pt.x - drag.startX;
      const dy = pt.y - drag.startY;
      let nx = drag.origX;
      let ny = drag.origY;
      let nw = drag.origW;
      let nh = drag.origH;

      if (drag.handle.includes('e')) nw = Math.max(0.03, drag.origW + dx);
      if (drag.handle.includes('s')) nh = Math.max(0.018, drag.origH + dy);
      if (drag.handle.includes('w')) {
        const nextW = Math.max(0.03, drag.origW - dx);
        nx = drag.origX + (drag.origW - nextW);
        nw = nextW;
      }
      if (drag.handle.includes('n')) {
        const nextH = Math.max(0.018, drag.origH - dy);
        ny = drag.origY + (drag.origH - nextH);
        nh = nextH;
      }

      if (drag.aspectLock && drag.origW > 0 && drag.origH > 0) {
        const ratio = drag.origH / drag.origW;
        nh = Math.max(0.018, nw * ratio);
      }

      nx = Math.max(0, Math.min(0.98, nx));
      ny = Math.max(0, Math.min(0.98, ny));
      nw = Math.min(1 - nx, nw);
      nh = Math.min(1 - ny, nh);

      onUpdateObject(drag.id, { x: nx, y: ny, w: nw, h: nh });
    } else if (drag.kind === 'marquee') {
      setDrag({ ...drag, curX: pt.x, curY: pt.y });
    } else if (drag.kind === 'pencil') {
      setDrag({ ...drag, points: [...drag.points, pt] });
    }
  };

  const handleMouseUp = () => {
    if (!drag) return;
    if (drag.kind === 'pencil' && drag.points.length >= 2) {
      const xs = drag.points.map((p) => p.x);
      const ys = drag.points.map((p) => p.y);
      const minX = Math.max(0, Math.min(...xs) - 0.005);
      const minY = Math.max(0, Math.min(...ys) - 0.005);
      const maxX = Math.min(1, Math.max(...xs) + 0.005);
      const maxY = Math.min(1, Math.max(...ys) + 0.005);
      const id = crypto.randomUUID();
      onCreateObject({
        id,
        page: pageNumber,
        kind: 'pencil',
        x: minX,
        y: minY,
        w: Math.max(0.02, maxX - minX),
        h: Math.max(0.02, maxY - minY),
        points: drag.points,
        color: strokeCol,
        borderWidth: lineW,
        opacity: objOpacity,
        zIndex: objects.length + 1,
        createdAt: new Date().toISOString(),
      });
      onSelect(id);
      setDrag(null);
      return;
    }
    if (drag.kind === 'marquee') {
      const x = Math.min(drag.startX, drag.curX);
      const y = Math.min(drag.startY, drag.curY);
      const w = Math.abs(drag.curX - drag.startX);
      const h = Math.abs(drag.curY - drag.startY);

      if (w >= 0.015 || h >= 0.012) {
        const safeW = Math.max(0.03, w);
        const safeH = Math.max(activeTool === 'underline' ? 0.014 : 0.02, h);

        if (activeTool === 'snapshot') {
          onSnapshotRect({ x, y, w: safeW, h: safeH });
        } else if (activeTool === 'crop-page') {
          onCropRect?.({ x, y, w: safeW, h: safeH });
        } else if (activeTool === 'create-link') {
          onOpenLinkEditor({
            page: pageNumber,
            x,
            y,
            w: safeW,
            h: safeH,
            linkType: 'url',
            linkTarget: 'https://',
            borderColor: '#0284C7',
          });
        } else if (activeTool === 'arrow') {
          const x2 = drag.curX >= drag.startX ? 0.94 : 0.06;
          const y2 = drag.curY >= drag.startY ? 0.94 : 0.06;
          const id = crypto.randomUUID();
          onCreateObject({
            id,
            page: pageNumber,
            kind: 'arrow',
            x,
            y,
            w: Math.max(0.05, safeW),
            h: Math.max(0.04, safeH),
            x2,
            y2,
            color: '#EF4444',
            borderWidth: 2.5,
            opacity: 1,
            zIndex: objects.length + 1,
            createdAt: new Date().toISOString(),
          });
          onSelect(id);
        } else if (activeTool === 'highlight') {
          const id = crypto.randomUUID();
          onCreateObject({
            id,
            page: pageNumber,
            kind: 'highlight',
            x,
            y,
            w: safeW,
            h: Math.max(0.022, safeH),
            bgColor: '#FACC15',
            color: '#FACC15',
            opacity: 0.9,
            zIndex: objects.length + 1,
            createdAt: new Date().toISOString(),
          });
          onSelect(id);
        } else if (activeTool === 'underline') {
          const id = crypto.randomUUID();
          onCreateObject({
            id,
            page: pageNumber,
            kind: 'underline',
            x,
            y: drag.startY,
            w: safeW,
            h: 0.014,
            color: '#10B981',
            borderWidth: 2.5,
            opacity: 1,
            zIndex: objects.length + 1,
            createdAt: new Date().toISOString(),
          });
          onSelect(id);
        } else if (activeTool === 'strikeout') {
          const id = crypto.randomUUID();
          onCreateObject({
            id,
            page: pageNumber,
            kind: 'strikeout',
            x,
            y: drag.startY - 0.008,
            w: safeW,
            h: 0.016,
            color: strokeCol,
            borderWidth: lineW,
            opacity: objOpacity,
            zIndex: objects.length + 1,
            createdAt: new Date().toISOString(),
          });
          onSelect(id);
        } else if (activeTool === 'line') {
          const x2 = drag.curX >= drag.startX ? 0.96 : 0.04;
          const y2 = drag.curY >= drag.startY ? 0.96 : 0.04;
          const id = crypto.randomUUID();
          onCreateObject({
            id,
            page: pageNumber,
            kind: 'line',
            x,
            y,
            w: Math.max(0.03, safeW),
            h: Math.max(0.02, safeH),
            x2,
            y2,
            color: strokeCol,
            borderWidth: lineW,
            opacity: objOpacity,
            zIndex: objects.length + 1,
            createdAt: new Date().toISOString(),
          });
          onSelect(id);
        } else if (activeTool === 'distance') {
          const pts = [
            { x: drag.startX, y: drag.startY },
            { x: drag.curX, y: drag.curY },
          ];
          const distPt = calcPathLengthPt(pts, pageSizePt.w, pageSizePt.h, false);
          const mv = formatMeasure(distPt, unit, false);
          const id = crypto.randomUUID();
          onCreateObject({
            id,
            page: pageNumber,
            kind: 'distance',
            x: Math.max(0, x - 0.01),
            y: Math.max(0, y - 0.015),
            w: Math.max(0.06, safeW + 0.02),
            h: Math.max(0.04, safeH + 0.03),
            points: pts,
            color: strokeCol,
            borderWidth: lineW,
            opacity: objOpacity,
            measureValue: mv,
            text: mv,
            zIndex: objects.length + 1,
            createdAt: new Date().toISOString(),
          });
          onSelect(id);
        } else if (activeTool === 'rect' || activeTool === 'oval' || activeTool === 'cloud') {
          const id = crypto.randomUUID();
          onCreateObject({
            id,
            page: pageNumber,
            kind: activeTool,
            x,
            y,
            w: safeW,
            h: safeH,
            borderColor: strokeCol,
            color: strokeCol,
            bgColor: fillCol,
            borderWidth: lineW,
            opacity: objOpacity,
            zIndex: objects.length + 1,
            createdAt: new Date().toISOString(),
          });
          onSelect(id);
        }
      }
    }
    setDrag(null);
  };

  const canInteractObject = (obj: PdfPageObject): boolean => {
    if (activeTool === 'hand') return false;
    if (activeTool === 'select-text') return false;
    if (activeTool === 'eraser') return true;
    if (activeTool === 'edit-text') {
      return obj.kind === 'text' || obj.kind === 'typewriter' || obj.kind === 'stamp' || obj.kind === 'callout';
    }
    if (activeTool === 'edit-image') {
      return obj.kind === 'image' || obj.kind === 'signature';
    }
    if (activeTool === 'select-comments') {
      return obj.kind !== 'image' && obj.kind !== 'signature' && obj.kind !== 'link';
    }
    return true;
  };

  const cursorClass =
    activeTool === 'hand'
      ? 'cursor-grab active:cursor-grabbing pointer-events-none'
      : activeTool === 'select-text'
        ? 'cursor-text'
        : isMarqueeTool || isClickPlaceTool || isMultiPointTool || activeTool === 'pencil'
          ? 'cursor-crosshair'
          : activeTool === 'eraser'
            ? 'cursor-cell'
            : 'cursor-default';

  const startMove = (e: React.MouseEvent, obj: PdfPageObject) => {
    if (activeTool === 'eraser') {
      e.stopPropagation();
      onDeleteObject?.(obj.id);
      return;
    }
    if (!canInteractObject(obj) || editingId === obj.id) return;
    e.stopPropagation();
    const pt = toRatio(e.clientX, e.clientY);
    onSelect(obj.id);
    if (obj.locked) return;
    setDrag({
      kind: 'move',
      id: obj.id,
      startX: pt.x,
      startY: pt.y,
      origX: obj.x,
      origY: obj.y,
      origW: obj.w,
      origH: obj.h,
    });
  };

  const startResize = (
    e: React.MouseEvent,
    obj: PdfPageObject,
    handle: 'nw' | 'ne' | 'sw' | 'se'
  ) => {
    e.stopPropagation();
    e.preventDefault();
    const pt = toRatio(e.clientX, e.clientY);
    setDrag({
      kind: 'resize',
      id: obj.id,
      handle,
      startX: pt.x,
      startY: pt.y,
      origX: obj.x,
      origY: obj.y,
      origW: obj.w,
      origH: obj.h,
      aspectLock: (obj.kind === 'image' || obj.kind === 'signature') && obj.aspectLock !== false,
    });
  };

  return (
    <div
      ref={layerRef}
      onMouseDown={handleBackgroundMouseDown}
      onMouseMove={handleMouseMove}
      onMouseUp={handleMouseUp}
      onMouseLeave={handleMouseUp}
      className={`absolute inset-0 ${cursorClass}`}
    >
      {/* Search match highlights */}
      {matchedTextBoxes.map((tb) => (
        <div
          key={`hit-${tb.id}`}
          className="absolute pointer-events-none bg-amber-400/35 ring-1 ring-amber-500 rounded-[2px]"
          style={{
            left: `${tb.xRatio * 100}%`,
            top: `${tb.yRatio * 100}%`,
            width: `${tb.wRatio * 100}%`,
            height: `${tb.hRatio * 100}%`,
          }}
        />
      ))}

      {/* Real PDF text layer for Select Text (copyable) OR Edit Text (click existing text to replace!) */}
      {(activeTool === 'select-text' || activeTool === 'edit-text') &&
        textBoxes.map((tb) => {
          if (activeTool === 'select-text') {
            return (
              <span
                key={tb.id}
                dir={tb.dir}
                className="absolute text-transparent selection:bg-blue-500/35 selection:text-transparent select-text whitespace-pre leading-none cursor-text"
                style={{
                  left: `${tb.xRatio * 100}%`,
                  top: `${tb.yRatio * 100}%`,
                  width: `${tb.wRatio * 100}%`,
                  height: `${tb.hRatio * 100}%`,
                  fontSize: `${Math.max(8, tb.fontSizePt * zoom)}px`,
                }}
              >
                {tb.str}
              </span>
            );
          }

          return (
            <button
              key={tb.id}
              type="button"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => {
                e.stopPropagation();
                const id = crypto.randomUUID();
                onCreateObject({
                  id,
                  page: pageNumber,
                  kind: 'text',
                  x: tb.xRatio,
                  y: tb.yRatio,
                  w: Math.max(0.14, Math.min(0.95 - tb.xRatio, tb.wRatio + 0.04)),
                  h: Math.max(0.035, tb.hRatio + 0.012),
                  text: tb.str,
                  fontSize: Math.max(8, Math.round(tb.fontSizePt)),
                  fontFamily: 'Cairo',
                  color: '#0F172A',
                  bgColor: '#FFFFFF',
                  borderColor: '#3B82F6',
                  borderWidth: 1,
                  dir: tb.dir,
                  align: tb.dir === 'rtl' ? 'right' : 'left',
                  maskOriginal: true,
                  opacity: 1,
                  zIndex: objects.length + 1,
                  createdAt: new Date().toISOString(),
                });
                onSelect(id);
                setEditingId(id);
              }}
              title="Click to edit this PDF text"
              className="absolute rounded-[2px] border border-transparent hover:border-blue-500 hover:bg-blue-500/10 transition cursor-text"
              style={{
                left: `${tb.xRatio * 100}%`,
                top: `${tb.yRatio * 100}%`,
                width: `${tb.wRatio * 100}%`,
                height: `${tb.hRatio * 100}%`,
              }}
            />
          );
        })}

      {/* Interactive Live Page Objects */}
      {pageObjects.map((obj) => {
        const isSelected = selectedId === obj.id;
        const isEditing = editingId === obj.id;
        const interactable = canInteractObject(obj);
        const transformParts: string[] = [];
        if (obj.rotation) transformParts.push(`rotate(${obj.rotation}deg)`);
        if (obj.flipH) transformParts.push('scaleX(-1)');
        if (obj.flipV) transformParts.push('scaleY(-1)');
        const transformCss = transformParts.join(' ') || undefined;

        const baseStyle: React.CSSProperties = {
          left: `${obj.x * 100}%`,
          top: `${obj.y * 100}%`,
          width: `${obj.w * 100}%`,
          height: `${obj.h * 100}%`,
          opacity: obj.opacity ?? 1,
          transform: transformCss,
          zIndex: isSelected ? 40 : (obj.zIndex ?? 10),
        };

        return (
          <div
            key={obj.id}
            style={baseStyle}
            onMouseDown={(e) => startMove(e, obj)}
            onDoubleClick={(e) => {
              e.stopPropagation();
              if (obj.kind === 'link') {
                onOpenLinkEditor(obj);
              } else if (obj.kind === 'image' || obj.kind === 'signature') {
                onReplaceImage(obj.id);
              } else if (
                obj.kind === 'text' ||
                obj.kind === 'typewriter' ||
                obj.kind === 'stamp' ||
                obj.kind === 'note'
              ) {
                setEditingId(obj.id);
              }
            }}
            className={`absolute group ${
              interactable ? 'pointer-events-auto cursor-move' : 'pointer-events-none'
            } ${
              isSelected
                ? 'ring-2 ring-blue-500 shadow-[0_0_0_1px_rgba(255,255,255,0.6)]'
                : interactable
                  ? 'hover:ring-1 hover:ring-blue-400/70'
                  : ''
            }`}
          >
            {/* HIGHLIGHT */}
            {obj.kind === 'highlight' && (
              <div
                className="w-full h-full rounded-[2px]"
                style={{ backgroundColor: obj.bgColor || obj.color || '#FACC15', opacity: 0.36 }}
              />
            )}

            {/* UNDERLINE */}
            {obj.kind === 'underline' && (
              <div className="w-full h-full flex items-end">
                <div
                  className="w-full rounded-full"
                  style={{
                    height: `${Math.max(2, (obj.borderWidth || 2.5) * zoom * 0.7)}px`,
                    backgroundColor: obj.color || '#10B981',
                  }}
                />
              </div>
            )}

            {/* STRIKEOUT */}
            {obj.kind === 'strikeout' && (
              <div className="w-full h-full flex items-center">
                <div
                  className="w-full rounded-full"
                  style={{
                    height: `${Math.max(2, (obj.borderWidth || 2) * zoom * 0.7)}px`,
                    backgroundColor: obj.color || '#EF4444',
                  }}
                />
              </div>
            )}

            {/* RECTANGLE */}
            {obj.kind === 'rect' && (
              <div
                className="w-full h-full"
                style={{
                  border: `${obj.borderWidth || 2}px solid ${obj.borderColor || obj.color || '#2563EB'}`,
                  backgroundColor: obj.bgColor || 'transparent',
                }}
              />
            )}

            {/* OVAL */}
            {obj.kind === 'oval' && (
              <div
                className="w-full h-full rounded-full"
                style={{
                  border: `${obj.borderWidth || 2}px solid ${obj.borderColor || obj.color || '#EF4444'}`,
                  backgroundColor: obj.bgColor || 'transparent',
                }}
              />
            )}

            {/* CLOUD */}
            {obj.kind === 'cloud' && (
              <svg className="w-full h-full overflow-visible" viewBox="0 0 100 60" preserveAspectRatio="none">
                <path
                  d="M18,52 C6,52 2,42 10,33 C4,22 14,10 26,14 C32,4 48,4 54,12 C66,4 82,10 82,22 C94,24 98,36 90,44 C92,52 84,56 72,54 C64,58 50,58 42,54 C32,58 22,56 18,52 Z"
                  fill={obj.bgColor || 'none'}
                  stroke={obj.borderColor || obj.color || '#EF4444'}
                  strokeWidth={Math.max(1.5, obj.borderWidth || 2)}
                />
              </svg>
            )}

            {/* LINE */}
            {obj.kind === 'line' && (() => {
              const x2 = (obj.x2 ?? 0.96) * 100;
              const y2 = (obj.y2 ?? 0.04) * 100;
              const x1 = x2 < 50 ? 96 : 4;
              const y1 = y2 < 50 ? 96 : 4;
              return (
                <svg className="w-full h-full overflow-visible" viewBox="0 0 100 100" preserveAspectRatio="none">
                  <line x1={x1} y1={y1} x2={x2} y2={y2} stroke={obj.color || '#EF4444'} strokeWidth={Math.max(2, obj.borderWidth || 2)} />
                </svg>
              );
            })()}

            {/* ARROW */}
            {obj.kind === 'arrow' && (() => {
              const x2 = (obj.x2 ?? 0.94) * 100;
              const y2 = (obj.y2 ?? 0.06) * 100;
              const x1 = x2 < 50 ? 94 : 6;
              const y1 = y2 < 50 ? 94 : 6;
              const col = obj.color || '#EF4444';
              const markerId = `arrow-${obj.id}`;
              return (
                <svg className="w-full h-full overflow-visible" viewBox="0 0 100 100" preserveAspectRatio="none">
                  <defs>
                    <marker id={markerId} markerWidth="8" markerHeight="8" refX="6" refY="4" orient="auto">
                      <path d="M0,0 L8,4 L0,8 Z" fill={col} />
                    </marker>
                  </defs>
                  <line
                    x1={x1}
                    y1={y1}
                    x2={x2}
                    y2={y2}
                    stroke={col}
                    strokeWidth={Math.max(2, obj.borderWidth || 2.5)}
                    markerEnd={`url(#${markerId})`}
                  />
                </svg>
              );
            })()}

            {/* ATTACHMENT PIN */}
            {obj.kind === 'attachment' && (
              <button
                type="button"
                onMouseDown={(e) => e.stopPropagation()}
                onClick={(e) => {
                  e.stopPropagation();
                  if (activeTool === 'eraser') {
                    onDeleteObject?.(obj.id);
                    return;
                  }
                  if (obj.attachmentDataUrl) {
                    const a = document.createElement('a');
                    a.href = obj.attachmentDataUrl;
                    a.download = obj.attachmentName || 'attachment';
                    a.click();
                  }
                }}
                title={`Download ${obj.attachmentName || 'attachment'}`}
                className="w-full h-full flex items-center gap-1 px-2 rounded-lg bg-amber-100 border border-amber-500 text-amber-950 text-[10px] font-semibold shadow hover:bg-amber-200 transition overflow-hidden"
              >
                <Paperclip className="w-3.5 h-3.5 shrink-0 text-amber-700" />
                <span className="truncate flex-1 text-left">{obj.attachmentName || 'File'}</span>
                <Download className="w-3 h-3 shrink-0 opacity-70" />
              </button>
            )}

            {/* SOUND PIN */}
            {obj.kind === 'sound' && (
              <div className="w-full h-full flex flex-col justify-center gap-1 p-1.5 rounded-lg bg-sky-100 border border-sky-500 text-sky-950 text-[10px] font-semibold shadow">
                <button
                  type="button"
                  onMouseDown={(e) => e.stopPropagation()}
                  onClick={(e) => {
                    e.stopPropagation();
                    if (activeTool === 'eraser') {
                      onDeleteObject?.(obj.id);
                      return;
                    }
                    setPlayingAudioId((cur) => (cur === obj.id ? null : obj.id));
                  }}
                  className="flex items-center gap-1 text-left truncate"
                >
                  <Volume2 className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                  <span className="truncate">{obj.audioName || 'Audio Note'}</span>
                </button>
                {playingAudioId === obj.id && obj.audioDataUrl && (
                  <audio controls autoPlay src={obj.audioDataUrl} className="w-full h-6" onMouseDown={(e) => e.stopPropagation()} />
                )}
              </div>
            )}

            {/* 3D MODEL BADGE */}
            {obj.kind === 'model3d' && (
              <div className="w-full h-full flex flex-col items-center justify-center rounded-xl bg-gradient-to-br from-indigo-50 to-purple-100 border-2 border-indigo-500 text-indigo-950 p-1.5 shadow-md">
                <Box className="w-7 h-7 text-indigo-600 animate-pulse" />
                <div className="text-[10px] font-bold truncate max-w-full mt-0.5">{obj.text || '3D Model'}</div>
                <div className="text-[8px] uppercase text-indigo-600/80">{obj.model3dShape || 'cube'}{obj.model3dFileName ? ` • ${obj.model3dFileName}` : ''}</div>
              </div>
            )}

            {/* IMAGE / SIGNATURE */}
            {(obj.kind === 'image' || obj.kind === 'signature') && obj.imageDataUrl && (
              <img
                src={obj.imageDataUrl}
                alt={obj.kind}
                draggable={false}
                className="w-full h-full object-fill select-none"
                style={{
                  border: obj.borderColor && obj.borderWidth ? `${obj.borderWidth}px solid ${obj.borderColor}` : undefined,
                }}
              />
            )}

            {/* LINK */}
            {obj.kind === 'link' && (
              <div
                className="w-full h-full flex items-center justify-between px-1.5 bg-sky-500/10 hover:bg-sky-500/20 transition rounded-[2px] text-[10px] text-sky-900 font-semibold"
                style={{
                  border: obj.borderColor ? `1px dashed ${obj.borderColor}` : '1px dashed transparent',
                }}
                title={`${obj.linkType === 'page' ? `Go to Page ${obj.linkTarget}` : obj.linkTarget} (Double-click to edit)`}
              >
                <span className="truncate flex items-center gap-1">
                  <Link2 className="w-3 h-3 text-sky-600 shrink-0" />
                  {obj.text || ''}
                </span>
                <button
                  type="button"
                  onMouseDown={(e) => e.stopPropagation()}
                  onClick={(e) => {
                    e.stopPropagation();
                    if (obj.linkType === 'page') {
                      onJumpToPage(parseInt(obj.linkTarget || '1', 10) || 1);
                    } else if (obj.linkTarget) {
                      const href = /^https?:\/\//i.test(obj.linkTarget) || /^mailto:/i.test(obj.linkTarget)
                        ? obj.linkTarget
                        : `https://${obj.linkTarget}`;
                      const a = document.createElement('a');
                      a.href = href;
                      a.target = '_blank';
                      a.rel = 'noopener noreferrer';
                      a.click();
                    }
                  }}
                  className="p-0.5 rounded bg-sky-600 text-white opacity-0 group-hover:opacity-100 transition shrink-0"
                  title="Open Link"
                >
                  <ExternalLink className="w-2.5 h-2.5" />
                </button>
              </div>
            )}

            {/* TEXT / TYPEWRITER / CALLOUT / INSERT-TEXT / REPLACE-TEXT / STAMP / NOTE */}
            {(obj.kind === 'text' ||
              obj.kind === 'typewriter' ||
              obj.kind === 'callout' ||
              obj.kind === 'insert-text' ||
              obj.kind === 'replace-text' ||
              obj.kind === 'stamp' ||
              obj.kind === 'note') && (
              <div
                className={`w-full h-full flex ${obj.kind === 'stamp' ? 'items-center justify-center' : 'items-start'} overflow-hidden rounded-[3px]`}
                style={{
                  backgroundColor: obj.bgColor || (obj.kind === 'note' ? '#FEF08A' : 'transparent'),
                  border:
                    obj.borderColor && (obj.borderWidth ?? 1) > 0
                      ? `${obj.borderWidth ?? 1}px solid ${obj.borderColor}`
                      : obj.kind === 'stamp'
                        ? `2px solid ${obj.color || '#059669'}`
                        : obj.kind === 'note'
                          ? '1px solid #CA8A04'
                          : undefined,
                }}
              >
                {obj.kind === 'note' && !isEditing && (
                  <StickyNote className="w-3.5 h-3.5 text-amber-700 shrink-0 m-1" />
                )}
                {isEditing ? (
                  <textarea
                    autoFocus
                    value={obj.text || ''}
                    dir={obj.dir || 'auto'}
                    onMouseDown={(e) => e.stopPropagation()}
                    onChange={(e) => onUpdateObject(obj.id, { text: e.target.value })}
                    onBlur={() => setEditingId(null)}
                    className="w-full h-full resize-none bg-transparent outline-none p-1 leading-snug"
                    style={{
                      color: obj.color || '#0F172A',
                      fontSize: `${Math.max(8, (obj.fontSize || 13) * zoom * 0.9)}px`,
                      fontFamily: obj.fontFamily || 'Cairo, sans-serif',
                      fontWeight: obj.bold ? 700 : 400,
                      fontStyle: obj.italic ? 'italic' : 'normal',
                      textDecoration: obj.underline ? 'underline' : 'none',
                      textAlign: obj.align || 'left',
                    }}
                  />
                ) : (
                  <div
                    dir={obj.dir || 'auto'}
                    className="w-full h-full p-1 whitespace-pre-wrap break-words leading-snug select-none"
                    style={{
                      color: obj.color || '#0F172A',
                      fontSize: `${Math.max(8, (obj.fontSize || (obj.kind === 'stamp' ? 16 : 13)) * zoom * 0.9)}px`,
                      fontFamily: obj.fontFamily || 'Cairo, sans-serif',
                      fontWeight: obj.bold || obj.kind === 'stamp' ? 700 : 400,
                      fontStyle: obj.italic ? 'italic' : 'normal',
                      textDecoration: obj.underline ? 'underline' : 'none',
                      textAlign: obj.kind === 'stamp' ? 'center' : obj.align || 'left',
                    }}
                  >
                    {obj.text || (obj.kind === 'typewriter' ? 'Type...' : '')}
                  </div>
                )}
              </div>
            )}

            {/* 4-Corner Resize Handles */}
            {isSelected && interactable && !obj.locked && (
              <>
                {(['nw', 'ne', 'sw', 'se'] as const).map((h) => (
                  <div
                    key={h}
                    onMouseDown={(e) => startResize(e, obj, h)}
                    className={`absolute w-2.5 h-2.5 bg-white border-2 border-blue-600 rounded-[2px] z-50 ${
                      h === 'nw' ? '-top-1.5 -left-1.5 cursor-nwse-resize' :
                      h === 'ne' ? '-top-1.5 -right-1.5 cursor-nesw-resize' :
                      h === 'sw' ? '-bottom-1.5 -left-1.5 cursor-nesw-resize' :
                      '-bottom-1.5 -right-1.5 cursor-nwse-resize'
                    }`}
                  />
                ))}
              </>
            )}
          </div>
        );
      })}

      {/* Vector SVG Layer for Pencil, Polyline, Polygon, Callout Leaders, Measurements & Live Previews */}
      <svg className="absolute inset-0 w-full h-full pointer-events-none z-30" viewBox="0 0 100 100" preserveAspectRatio="none">
        {pageObjects.map((obj) => {
          if (obj.kind === 'callout' && obj.targetX !== undefined && obj.targetY !== undefined) {
            return (
              <line
                key={`leader-${obj.id}`}
                x1={obj.x * 100}
                y1={(obj.y + obj.h / 2) * 100}
                x2={obj.targetX * 100}
                y2={obj.targetY * 100}
                stroke={obj.borderColor || '#2563EB'}
                strokeWidth={0.5}
              />
            );
          }
          if (
            (obj.kind === 'pencil' || obj.kind === 'polyline' || obj.kind === 'polygon' || obj.kind === 'distance' || obj.kind === 'perimeter' || obj.kind === 'area') &&
            obj.points &&
            obj.points.length >= 2
          ) {
            const ptsStr = obj.points.map((p) => `${p.x * 100},${p.y * 100}`).join(' ');
            const isClosed = obj.kind === 'polygon' || obj.kind === 'area';
            return isClosed ? (
              <polygon
                key={`vec-${obj.id}`}
                points={ptsStr}
                fill={obj.bgColor || 'none'}
                stroke={obj.color || obj.borderColor || '#EF4444'}
                strokeWidth={Math.max(0.35, (obj.borderWidth || 2) * 0.22)}
                strokeLinejoin="round"
              />
            ) : (
              <polyline
                key={`vec-${obj.id}`}
                points={ptsStr}
                fill="none"
                stroke={obj.color || obj.borderColor || '#EF4444'}
                strokeWidth={Math.max(0.35, (obj.borderWidth || 2) * 0.22)}
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            );
          }
          return null;
        })}

        {/* Active Pencil Stroke Preview */}
        {drag?.kind === 'pencil' && drag.points.length >= 2 && (
          <polyline
            points={drag.points.map((p) => `${p.x * 100},${p.y * 100}`).join(' ')}
            fill="none"
            stroke={strokeCol}
            strokeWidth={Math.max(0.4, lineW * 0.22)}
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        )}

        {/* Active Multi-Point Preview */}
        {polyPoints.length >= 1 && (
          <>
            <polyline
              points={polyPoints.map((p) => `${p.x * 100},${p.y * 100}`).join(' ')}
              fill={activeTool === 'area' ? 'rgba(239,68,68,0.12)' : 'none'}
              stroke={strokeCol}
              strokeWidth={0.45}
              strokeDasharray="1.5 1"
            />
            {polyPoints.map((p, i) => (
              <circle key={i} cx={p.x * 100} cy={p.y * 100} r={0.8} fill={strokeCol} />
            ))}
          </>
        )}
      </svg>

      {/* Measurement Pill Badges */}
      {pageObjects
        .filter((o) => (o.kind === 'distance' || o.kind === 'perimeter' || o.kind === 'area') && o.measureValue && o.points?.length)
        .map((o) => {
          const mid = o.points![Math.floor(o.points!.length / 2)];
          return (
            <div
              key={`m-${o.id}`}
              className="absolute z-40 px-1.5 py-0.5 rounded bg-rose-600 text-white text-[10px] font-mono font-bold shadow pointer-events-none -translate-x-1/2 -translate-y-full"
              style={{ left: `${mid.x * 100}%`, top: `${mid.y * 100}%` }}
            >
              {o.measureValue}
            </div>
          );
        })}

      {/* Multi-Point Hint Bar */}
      {polyPoints.length > 0 && (
        <div className="absolute top-2 left-1/2 -translate-x-1/2 z-50 px-3 py-1 rounded-full bg-slate-950/90 border border-amber-400 text-[10px] text-amber-200 flex items-center gap-2 shadow-xl">
          <span>{polyPoints.length} point(s) • Double-click to finish</span>
          <button
            type="button"
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation();
              finishMultiPoint();
            }}
            className="px-2 py-0.5 rounded bg-emerald-600 text-white font-semibold"
          >
            Finish
          </button>
          <button
            type="button"
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation();
              setPolyPoints([]);
            }}
            className="px-1.5 py-0.5 rounded bg-slate-700 text-white"
          >
            Cancel
          </button>
        </div>
      )}

      {/* Live Drag Marquee Preview */}
      {drag?.kind === 'marquee' && (
        <div
          className={`absolute pointer-events-none border-2 ${
            activeTool === 'snapshot'
              ? 'border-sky-400 bg-sky-400/15 border-dashed'
              : activeTool === 'crop-page'
                ? 'border-cyan-400 bg-cyan-400/15 border-dashed shadow-[0_0_0_9999px_rgba(2,6,23,0.45)]'
                : activeTool === 'highlight'
                  ? 'border-yellow-400 bg-yellow-300/30'
                  : activeTool === 'underline'
                    ? 'border-emerald-500 bg-emerald-500/20'
                    : activeTool === 'strikeout'
                      ? 'border-rose-500 bg-rose-500/15'
                      : activeTool === 'oval'
                        ? 'border-rose-500 bg-rose-500/10 rounded-full'
                        : activeTool === 'create-link'
                          ? 'border-sky-500 bg-sky-500/15 border-dashed'
                          : 'border-blue-500 bg-blue-500/10'
          }`}
          style={{
            left: `${Math.min(drag.startX, drag.curX) * 100}%`,
            top: `${Math.min(drag.startY, drag.curY) * 100}%`,
            width: `${Math.abs(drag.curX - drag.startX) * 100}%`,
            height: `${Math.max(0.008, Math.abs(drag.curY - drag.startY)) * 100}%`,
          }}
        />
      )}
    </div>
  );
};
