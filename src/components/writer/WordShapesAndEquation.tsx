import React, { useEffect, useRef, useState } from 'react';
import {
  ChevronDown,
  Eraser,
  PenTool,
  Plus,
  RotateCcw,
  Sigma,
  X,
} from 'lucide-react';

// ============================================================================
// 1. WORD SHAPES GALLERY (Matches Insert -> Shapes dropdown screenshot)
// ============================================================================

export interface ShapeDef {
  id: string;
  label: string;
  category:
    | 'Lines'
    | 'Rectangles'
    | 'Basic Shapes'
    | 'Block Arrows'
    | 'Equation Shapes'
    | 'Flowchart'
    | 'Stars & Banners';
  iconSvg: string;
  insertHtml: string;
}

const SHAPE_STROKE = '#334155';
const SHAPE_FILL = '#eff6ff';
const SHAPE_ACCENT = '#2563eb';

const makeSvgIcon = (inner: string) =>
  `<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`;

const makeDocShape = (inner: string, w = 110, h = 72) =>
  `<div style="display:inline-block;margin:6px 8px;vertical-align:middle;"><svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" style="display:block;">${inner}</svg></div> `;

export const WORD_SHAPES: ShapeDef[] = [
  // ---- LINES ----
  {
    id: 'line-plain',
    label: 'Line',
    category: 'Lines',
    iconSvg: makeSvgIcon('<line x1="4" y1="4" x2="20" y2="20"/>'),
    insertHtml: makeDocShape(`<line x1="8" y1="24" x2="112" y2="24" stroke="${SHAPE_STROKE}" stroke-width="2.2"/>`, 120, 48),
  },
  {
    id: 'line-arrow',
    label: 'Arrow',
    category: 'Lines',
    iconSvg: makeSvgIcon('<line x1="4" y1="4" x2="19" y2="19"/><polyline points="13 19 19 19 19 13"/>'),
    insertHtml: makeDocShape(`<line x1="8" y1="24" x2="108" y2="24" stroke="${SHAPE_ACCENT}" stroke-width="2.2"/><polygon points="108,18 118,24 108,30" fill="${SHAPE_ACCENT}"/>`, 124, 48),
  },
  {
    id: 'line-double-arrow',
    label: 'Double Arrow',
    category: 'Lines',
    iconSvg: makeSvgIcon('<line x1="5" y1="5" x2="19" y2="19"/><polyline points="10 5 5 5 5 10"/><polyline points="14 19 19 19 19 14"/>'),
    insertHtml: makeDocShape(`<polygon points="6,24 16,18 16,30" fill="${SHAPE_ACCENT}"/><line x1="16" y1="24" x2="108" y2="24" stroke="${SHAPE_ACCENT}" stroke-width="2.2"/><polygon points="118,24 108,18 108,30" fill="${SHAPE_ACCENT}"/>`, 124, 48),
  },
  {
    id: 'line-elbow',
    label: 'Elbow Connector',
    category: 'Lines',
    iconSvg: makeSvgIcon('<polyline points="4 6 12 6 12 18 20 18"/>'),
    insertHtml: makeDocShape(`<polyline points="8,12 60,12 60,48 112,48" fill="none" stroke="${SHAPE_STROKE}" stroke-width="2"/>`, 120, 60),
  },
  {
    id: 'line-elbow-arrow',
    label: 'Elbow Arrow Connector',
    category: 'Lines',
    iconSvg: makeSvgIcon('<polyline points="4 6 12 6 12 18 19 18"/><polyline points="16 15 19 18 16 21"/>'),
    insertHtml: makeDocShape(`<polyline points="8,12 60,12 60,48 106,48" fill="none" stroke="${SHAPE_ACCENT}" stroke-width="2"/><polygon points="106,43 116,48 106,53" fill="${SHAPE_ACCENT}"/>`, 120, 60),
  },
  {
    id: 'line-elbow-double',
    label: 'Elbow Double-Arrow Connector',
    category: 'Lines',
    iconSvg: makeSvgIcon('<polyline points="5 6 12 6 12 18 19 18"/><polyline points="8 3 5 6 8 9"/><polyline points="16 15 19 18 16 21"/>'),
    insertHtml: makeDocShape(`<polyline points="14,12 60,12 60,48 106,48" fill="none" stroke="${SHAPE_ACCENT}" stroke-width="2"/><polygon points="6,12 15,7 15,17" fill="${SHAPE_ACCENT}"/><polygon points="116,48 106,43 106,53" fill="${SHAPE_ACCENT}"/>`, 120, 60),
  },
  {
    id: 'line-curved',
    label: 'Curved Connector',
    category: 'Lines',
    iconSvg: makeSvgIcon('<path d="M5 5 C 16 5, 8 19, 19 19"/>'),
    insertHtml: makeDocShape(`<path d="M 10 12 C 65 12, 55 52, 110 52" fill="none" stroke="${SHAPE_STROKE}" stroke-width="2"/>`, 120, 64),
  },
  {
    id: 'line-curved-arrow',
    label: 'Curved Arrow Connector',
    category: 'Lines',
    iconSvg: makeSvgIcon('<path d="M5 5 C 16 5, 8 19, 18 19"/><polyline points="15 16 19 19 15 22"/>'),
    insertHtml: makeDocShape(`<path d="M 10 12 C 65 12, 55 52, 105 52" fill="none" stroke="${SHAPE_ACCENT}" stroke-width="2"/><polygon points="104,47 114,52 104,57" fill="${SHAPE_ACCENT}"/>`, 120, 64),
  },
  {
    id: 'line-wave',
    label: 'Curve',
    category: 'Lines',
    iconSvg: makeSvgIcon('<path d="M4 17 Q 9 4 13 13 T 20 8"/>'),
    insertHtml: makeDocShape(`<path d="M 8 44 Q 36 8 60 32 T 112 18" fill="none" stroke="${SHAPE_ACCENT}" stroke-width="2.2"/>`, 120, 56),
  },
  {
    id: 'line-freeform',
    label: 'Freeform Shape',
    category: 'Lines',
    iconSvg: makeSvgIcon('<polygon points="5 18 5 6 12 6 12 11 19 11 19 18"/>'),
    insertHtml: makeDocShape(`<polygon points="10,60 10,12 58,12 58,34 106,34 106,60" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 116, 70),
  },
  {
    id: 'line-scribble',
    label: 'Scribble',
    category: 'Lines',
    iconSvg: makeSvgIcon('<path d="M4 16 C 8 6, 14 6, 11 14 C 9 19, 18 16, 20 9"/>'),
    insertHtml: makeDocShape(`<path d="M 10 46 C 30 8, 65 8, 52 38 C 42 58, 92 54, 110 18" fill="none" stroke="${SHAPE_STROKE}" stroke-width="2.2"/>`, 120, 64),
  },

  // ---- RECTANGLES ----
  {
    id: 'rect-plain',
    label: 'Rectangle',
    category: 'Rectangles',
    iconSvg: makeSvgIcon('<rect x="3" y="6" width="18" height="12"/>'),
    insertHtml: makeDocShape(`<rect x="4" y="4" width="112" height="62" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'rect-rounded',
    label: 'Rectangle: Rounded Corners',
    category: 'Rectangles',
    iconSvg: makeSvgIcon('<rect x="3" y="6" width="18" height="12" rx="4"/>'),
    insertHtml: makeDocShape(`<rect x="4" y="4" width="112" height="62" rx="12" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'rect-snip-1',
    label: 'Rectangle: Single Corner Snipped',
    category: 'Rectangles',
    iconSvg: makeSvgIcon('<polygon points="3 6 16 6 21 11 21 18 3 18"/>'),
    insertHtml: makeDocShape(`<polygon points="4,4 94,4 116,24 116,66 4,66" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'rect-snip-same',
    label: 'Rectangle: Same Side Corner Snipped',
    category: 'Rectangles',
    iconSvg: makeSvgIcon('<polygon points="7 6 17 6 21 10 21 18 3 18 3 10"/>'),
    insertHtml: makeDocShape(`<polygon points="20,4 100,4 116,20 116,66 4,66 4,20" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'rect-snip-diag',
    label: 'Rectangle: Diagonal Corners Snipped',
    category: 'Rectangles',
    iconSvg: makeSvgIcon('<polygon points="3 6 16 6 21 11 21 18 8 18 3 13"/>'),
    insertHtml: makeDocShape(`<polygon points="4,4 96,4 116,24 116,66 24,66 4,46" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'rect-round-1',
    label: 'Rectangle: Single Corner Rounded',
    category: 'Rectangles',
    iconSvg: makeSvgIcon('<path d="M3 6 H16 Q21 6 21 11 V18 H3 Z"/>'),
    insertHtml: makeDocShape(`<path d="M4 4 H96 Q116 4 116 24 V66 H4 Z" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'rect-round-same',
    label: 'Rectangle: Top Corners Rounded',
    category: 'Rectangles',
    iconSvg: makeSvgIcon('<path d="M3 11 Q3 6 8 6 H16 Q21 6 21 11 V18 H3 Z"/>'),
    insertHtml: makeDocShape(`<path d="M4 22 Q4 4 22 4 H98 Q116 4 116 22 V66 H4 Z" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },

  // ---- BASIC SHAPES ----
  {
    id: 'basic-textbox',
    label: 'Text Box',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<rect x="3" y="5" width="18" height="14"/><text x="12" y="15" font-size="9" text-anchor="middle" fill="#2563eb" stroke="none" font-weight="bold">A</text>'),
    insertHtml: `<div style="display:inline-block;min-width:180px;padding:10px 14px;border:1.5px solid #2563eb;background:#ffffff;color:#0f172a;border-radius:3px;margin:8px 0;">Type text box content here...</div><p></p>`,
  },
  {
    id: 'basic-oval',
    label: 'Oval',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<ellipse cx="12" cy="12" rx="9" ry="6"/>'),
    insertHtml: makeDocShape(`<ellipse cx="60" cy="35" rx="54" ry="30" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'basic-triangle',
    label: 'Isosceles Triangle',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="12 4 21 19 3 19"/>'),
    insertHtml: makeDocShape(`<polygon points="60,4 114,66 6,66" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'basic-right-tri',
    label: 'Right Triangle',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="4 4 4 20 20 20"/>'),
    insertHtml: makeDocShape(`<polygon points="8,6 8,66 112,66" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'basic-parallelogram',
    label: 'Parallelogram',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="7 6 21 6 17 18 3 18"/>'),
    insertHtml: makeDocShape(`<polygon points="24,6 116,6 96,64 4,64" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'basic-trapezoid',
    label: 'Trapezoid',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="7 6 17 6 21 18 3 18"/>'),
    insertHtml: makeDocShape(`<polygon points="26,6 94,6 114,64 6,64" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'basic-diamond',
    label: 'Diamond',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="12 3 21 12 12 21 3 12"/>'),
    insertHtml: makeDocShape(`<polygon points="60,4 114,35 60,66 6,35" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'basic-pentagon',
    label: 'Pentagon',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="12 3 21 10 17 20 7 20 3 10"/>'),
    insertHtml: makeDocShape(`<polygon points="50,4 94,30 77,72 23,72 6,30" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 100, 78),
  },
  {
    id: 'basic-hexagon',
    label: 'Hexagon',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="7 4 17 4 21 12 17 20 7 20 3 12"/>'),
    insertHtml: makeDocShape(`<polygon points="28,6 76,6 98,38 76,70 28,70 6,38" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 104, 76),
  },
  {
    id: 'basic-octagon',
    label: 'Octagon (8)',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="8 3 16 3 21 8 21 16 16 21 8 21 3 16 3 8"/>'),
    insertHtml: makeDocShape(`<polygon points="30,6 68,6 92,26 92,52 68,72 30,72 6,52 6,26" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 98, 78),
  },
  {
    id: 'basic-cross',
    label: 'Cross',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="9 3 15 3 15 9 21 9 21 15 15 15 15 21 9 21 9 15 3 15 3 9 9 9"/>'),
    insertHtml: makeDocShape(`<polygon points="34,6 56,6 56,28 78,28 78,50 56,50 56,72 34,72 34,50 12,50 12,28 34,28" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 90, 78),
  },
  {
    id: 'basic-can',
    label: 'Cylinder / Database',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<ellipse cx="12" cy="6" rx="7" ry="2.5"/><path d="M5 6 V18 C5 19.5 19 19.5 19 18 V6"/>'),
    insertHtml: makeDocShape(`<ellipse cx="50" cy="14" rx="34" ry="9" fill="#dbeafe" stroke="${SHAPE_ACCENT}" stroke-width="2"/><path d="M16 14 V60 C16 66 84 66 84 60 V14" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/><ellipse cx="50" cy="14" rx="34" ry="9" fill="#bfdbfe" stroke="${SHAPE_ACCENT}" stroke-width="1.5"/>`, 100, 76),
  },
  {
    id: 'basic-cube',
    label: 'Cube',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="4 8 15 8 15 19 4 19"/><polyline points="4 8 9 4 20 4 20 15 15 19"/><line x1="15" y1="8" x2="20" y2="4"/>'),
    insertHtml: makeDocShape(`<rect x="12" y="22" width="52" height="48" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/><polygon points="12,22 28,8 80,8 64,22" fill="#dbeafe" stroke="${SHAPE_ACCENT}" stroke-width="2"/><polygon points="64,22 80,8 80,56 64,70" fill="#bfdbfe" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 96, 78),
  },
  {
    id: 'basic-donut',
    label: 'Donut',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<circle cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="4"/>'),
    insertHtml: makeDocShape(`<circle cx="44" cy="40" r="32" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/><circle cx="44" cy="40" r="14" fill="#ffffff" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 88, 80),
  },
  {
    id: 'basic-heart',
    label: 'Heart',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<path d="M12 20 C7 15 3 12 3 8 A4.5 4.5 0 0 1 12 6.5 A4.5 4.5 0 0 1 21 8 C21 12 17 15 12 20 Z"/>'),
    insertHtml: makeDocShape(`<path d="M50 70 C24 50 10 38 10 24 A18 18 0 0 1 50 19 A18 18 0 0 1 90 24 C90 38 76 50 50 70 Z" fill="#fee2e2" stroke="#dc2626" stroke-width="2"/>`, 100, 76),
  },
  {
    id: 'basic-lightning',
    label: 'Lightning Bolt',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<polygon points="13 2 5 13 11 13 10 22 19 10 13 10"/>'),
    insertHtml: makeDocShape(`<polygon points="52,4 22,40 44,40 38,72 72,32 50,32" fill="#fef3c7" stroke="#d97706" stroke-width="2"/>`, 92, 76),
  },
  {
    id: 'basic-sun',
    label: 'Sun',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<circle cx="12" cy="12" r="4.5"/><line x1="12" y1="2" x2="12" y2="5"/><line x1="12" y1="19" x2="12" y2="22"/><line x1="2" y1="12" x2="5" y2="12"/><line x1="19" y1="12" x2="22" y2="12"/>'),
    insertHtml: makeDocShape(`<circle cx="44" cy="40" r="18" fill="#fef3c7" stroke="#d97706" stroke-width="2"/><polygon points="44,6 48,17 40,17" fill="#f59e0b"/><polygon points="44,74 48,63 40,63" fill="#f59e0b"/><polygon points="10,40 21,36 21,44" fill="#f59e0b"/><polygon points="78,40 67,36 67,44" fill="#f59e0b"/>`, 88, 80),
  },
  {
    id: 'basic-moon',
    label: 'Moon',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<path d="M17 16.5A7.5 7.5 0 0 1 11 4.5a7.5 7.5 0 1 0 9.5 11.5 6 6 0 0 1-3.5.5z"/>'),
    insertHtml: makeDocShape(`<path d="M64 60 A26 26 0 0 1 42 12 A28 28 0 1 0 74 56 A20 20 0 0 1 64 60 Z" fill="#fef9c3" stroke="#ca8a04" stroke-width="2"/>`, 90, 76),
  },
  {
    id: 'basic-cloud',
    label: 'Cloud',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<path d="M6.5 18H18a3.5 3.5 0 0 0 .5-6.96A5 5 0 0 0 8.8 9.2 4 4 0 0 0 6.5 18Z"/>'),
    insertHtml: makeDocShape(`<path d="M26 58 H94 A14 14 0 0 0 96 30 A20 20 0 0 0 56 22 A16 16 0 0 0 26 58 Z" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 124, 70),
  },
  {
    id: 'basic-braces',
    label: 'Double Brace { }',
    category: 'Basic Shapes',
    iconSvg: makeSvgIcon('<path d="M8 4 C6 4 6 9 4 12 C6 15 6 20 8 20"/><path d="M16 4 C18 4 18 9 20 12 C18 15 18 20 16 20"/>'),
    insertHtml: makeDocShape(`<path d="M22 8 C12 8 14 26 6 35 C14 44 12 62 22 62" fill="none" stroke="${SHAPE_STROKE}" stroke-width="2.5"/><path d="M98 8 C108 8 106 26 114 35 C106 44 108 62 98 62" fill="none" stroke="${SHAPE_STROKE}" stroke-width="2.5"/>`, 120, 70),
  },

  // ---- BLOCK ARROWS ----
  {
    id: 'arrow-right',
    label: 'Arrow: Right',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="4 9 13 9 13 5 20 12 13 19 13 15 4 15"/>'),
    insertHtml: makeDocShape(`<polygon points="6,22 76,22 76,8 114,34 76,60 76,46 6,46" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 68),
  },
  {
    id: 'arrow-left',
    label: 'Arrow: Left',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="20 9 11 9 11 5 4 12 11 19 11 15 20 15"/>'),
    insertHtml: makeDocShape(`<polygon points="114,22 44,22 44,8 6,34 44,60 44,46 114,46" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 68),
  },
  {
    id: 'arrow-up',
    label: 'Arrow: Up',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="9 20 9 11 5 11 12 4 19 11 15 11 15 20"/>'),
    insertHtml: makeDocShape(`<polygon points="34,74 34,32 16,32 48,6 80,32 62,32 62,74" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 96, 80),
  },
  {
    id: 'arrow-down',
    label: 'Arrow: Down',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="9 4 9 13 5 13 12 20 19 13 15 13 15 4"/>'),
    insertHtml: makeDocShape(`<polygon points="34,6 34,48 16,48 48,74 80,48 62,48 62,6" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 96, 80),
  },
  {
    id: 'arrow-leftright',
    label: 'Arrow: Left-Right',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="3 12 8 7 8 10 16 10 16 7 21 12 16 17 16 14 8 14 8 17"/>'),
    insertHtml: makeDocShape(`<polygon points="6,34 30,12 30,24 90,24 90,12 114,34 90,56 90,44 30,44 30,56" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 68),
  },
  {
    id: 'arrow-quad',
    label: 'Arrow: Quad',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="12 3 15 7 13 7 13 11 17 11 17 9 21 12 17 15 17 13 13 13 13 17 15 17 12 21 9 17 11 17 11 13 7 13 7 15 3 12 7 9 7 11 11 11 11 7 9 7"/>'),
    insertHtml: makeDocShape(`<polygon points="48,4 58,16 52,16 52,30 68,30 68,24 80,36 68,48 68,42 52,42 52,56 58,56 48,68 38,56 44,56 44,42 28,42 28,48 16,36 28,24 28,30 44,30 44,16 38,16" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/>`, 96, 72),
  },
  {
    id: 'arrow-chevron',
    label: 'Arrow: Chevron',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="4 6 15 6 20 12 15 18 4 18 9 12"/>'),
    insertHtml: makeDocShape(`<polygon points="8,10 86,10 112,35 86,60 8,60 30,35" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },
  {
    id: 'arrow-pentagon',
    label: 'Arrow: Pentagon',
    category: 'Block Arrows',
    iconSvg: makeSvgIcon('<polygon points="4 6 15 6 20 12 15 18 4 18"/>'),
    insertHtml: makeDocShape(`<polygon points="8,10 86,10 112,35 86,60 8,60" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 120, 70),
  },

  // ---- EQUATION SHAPES ----
  {
    id: 'eq-plus',
    label: 'Plus',
    category: 'Equation Shapes',
    iconSvg: makeSvgIcon('<polygon points="10 4 14 4 14 10 20 10 20 14 14 14 14 20 10 20 10 14 4 14 4 10 10 10"/>'),
    insertHtml: makeDocShape(`<polygon points="30,6 46,6 46,26 66,26 66,42 46,42 46,62 30,62 30,42 10,42 10,26 30,26" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 76, 68),
  },
  {
    id: 'eq-minus',
    label: 'Minus',
    category: 'Equation Shapes',
    iconSvg: makeSvgIcon('<rect x="4" y="10" width="16" height="4"/>'),
    insertHtml: makeDocShape(`<rect x="8" y="24" width="60" height="16" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="2"/>`, 76, 64),
  },
  {
    id: 'eq-multiply',
    label: 'Multiply',
    category: 'Equation Shapes',
    iconSvg: makeSvgIcon('<line x1="6" y1="6" x2="18" y2="18" stroke-width="3"/><line x1="18" y1="6" x2="6" y2="18" stroke-width="3"/>'),
    insertHtml: makeDocShape(`<polygon points="14,12 24,6 38,24 52,6 62,12 46,32 62,52 52,58 38,40 24,58 14,52 30,32" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/>`, 76, 64),
  },
  {
    id: 'eq-divide',
    label: 'Division',
    category: 'Equation Shapes',
    iconSvg: makeSvgIcon('<rect x="4" y="10" width="16" height="4"/><circle cx="12" cy="5.5" r="1.8"/><circle cx="12" cy="18.5" r="1.8"/>'),
    insertHtml: makeDocShape(`<rect x="10" y="26" width="56" height="12" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/><circle cx="38" cy="12" r="6" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/><circle cx="38" cy="52" r="6" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/>`, 76, 64),
  },
  {
    id: 'eq-equal',
    label: 'Equal',
    category: 'Equation Shapes',
    iconSvg: makeSvgIcon('<rect x="4" y="7" width="16" height="3.5"/><rect x="4" y="13.5" width="16" height="3.5"/>'),
    insertHtml: makeDocShape(`<rect x="10" y="16" width="56" height="11" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/><rect x="10" y="37" width="56" height="11" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/>`, 76, 64),
  },
  {
    id: 'eq-notequal',
    label: 'Not Equal',
    category: 'Equation Shapes',
    iconSvg: makeSvgIcon('<rect x="4" y="7" width="16" height="3.5"/><rect x="4" y="13.5" width="16" height="3.5"/><line x1="7" y1="20" x2="17" y2="4" stroke-width="2"/>'),
    insertHtml: makeDocShape(`<rect x="10" y="16" width="56" height="11" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/><rect x="10" y="37" width="56" height="11" fill="${SHAPE_FILL}" stroke="${SHAPE_ACCENT}" stroke-width="1.8"/><line x1="20" y1="56" x2="54" y2="8" stroke="${SHAPE_ACCENT}" stroke-width="4"/>`, 76, 64),
  },

  // ---- FLOWCHART ----
  {
    id: 'fc-process',
    label: 'Flowchart: Process',
    category: 'Flowchart',
    iconSvg: makeSvgIcon('<rect x="3" y="6" width="18" height="12"/>'),
    insertHtml: makeDocShape(`<rect x="4" y="6" width="112" height="58" fill="#f8fafc" stroke="#1e293b" stroke-width="2"/><text x="60" y="39" font-size="11" text-anchor="middle" fill="#0f172a">Process</text>`, 120, 70),
  },
  {
    id: 'fc-decision',
    label: 'Flowchart: Decision',
    category: 'Flowchart',
    iconSvg: makeSvgIcon('<polygon points="12 4 21 12 12 20 3 12"/>'),
    insertHtml: makeDocShape(`<polygon points="60,4 114,35 60,66 6,35" fill="#fffbeb" stroke="#b45309" stroke-width="2"/><text x="60" y="39" font-size="11" text-anchor="middle" fill="#78350f">Decision?</text>`, 120, 70),
  },
  {
    id: 'fc-data',
    label: 'Flowchart: Data (I/O)',
    category: 'Flowchart',
    iconSvg: makeSvgIcon('<polygon points="7 6 21 6 17 18 3 18"/>'),
    insertHtml: makeDocShape(`<polygon points="24,6 116,6 96,64 4,64" fill="#ecfdf5" stroke="#047857" stroke-width="2"/><text x="60" y="39" font-size="11" text-anchor="middle" fill="#065f46">Data I/O</text>`, 120, 70),
  },
  {
    id: 'fc-terminator',
    label: 'Flowchart: Terminator',
    category: 'Flowchart',
    iconSvg: makeSvgIcon('<rect x="3" y="7" width="18" height="10" rx="5"/>'),
    insertHtml: makeDocShape(`<rect x="6" y="10" width="108" height="48" rx="24" fill="#eff6ff" stroke="#1d4ed8" stroke-width="2"/><text x="60" y="38" font-size="11" text-anchor="middle" fill="#1e3a8a">Start / End</text>`, 120, 68),
  },
  {
    id: 'fc-document',
    label: 'Flowchart: Document',
    category: 'Flowchart',
    iconSvg: makeSvgIcon('<path d="M4 5 H20 V17 Q16 20 12 17 Q8 14 4 17 Z"/>'),
    insertHtml: makeDocShape(`<path d="M6 6 H114 V52 Q87 66 60 52 Q33 38 6 52 Z" fill="#f8fafc" stroke="#334155" stroke-width="2"/><text x="60" y="32" font-size="11" text-anchor="middle" fill="#0f172a">Document</text>`, 120, 70),
  },
  {
    id: 'fc-storage',
    label: 'Flowchart: Magnetic Disk',
    category: 'Flowchart',
    iconSvg: makeSvgIcon('<ellipse cx="12" cy="6" rx="7" ry="2.5"/><path d="M5 6 V18 C5 19.5 19 19.5 19 18 V6"/>'),
    insertHtml: makeDocShape(`<ellipse cx="52" cy="14" rx="36" ry="9" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/><path d="M16 14 V58 C16 64 88 64 88 58 V14" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/><text x="52" y="42" font-size="10" text-anchor="middle" fill="#312e81">Database</text>`, 104, 74),
  },

  // ---- STARS & BANNERS ----
  {
    id: 'star-5',
    label: '5-Point Star',
    category: 'Stars & Banners',
    iconSvg: makeSvgIcon('<polygon points="12 2 15 9 22 9 16.5 14 18.5 21 12 17 5.5 21 7.5 14 2 9 9 9"/>'),
    insertHtml: makeDocShape(`<polygon points="48,4 60,30 88,30 65,48 73,74 48,58 23,74 31,48 8,30 36,30" fill="#fef3c7" stroke="#d97706" stroke-width="2"/>`, 96, 80),
  },
  {
    id: 'callout-rect',
    label: 'Rectangular Callout',
    category: 'Stars & Banners',
    iconSvg: makeSvgIcon('<path d="M4 5 H20 V15 H11 L7 20 V15 H4 Z"/>'),
    insertHtml: `<div style="padding:10px 14px;border:1.5px solid #2563eb;border-radius:6px;background:#eff6ff;color:#1e3a8a;margin:8px 0;"><strong>Callout Note:</strong> Edit annotation text here.</div><p></p>`,
  },
];

const RECENT_STORAGE_KEY = 'smartwriter_recent_shapes_v1';
const DEFAULT_RECENT_IDS = [
  'basic-textbox',
  'line-plain',
  'line-arrow',
  'rect-plain',
  'basic-oval',
  'rect-rounded',
  'basic-triangle',
  'line-elbow',
  'line-elbow-arrow',
  'arrow-right',
  'arrow-down',
  'line-freeform',
  'line-scribble',
  'line-wave',
  'basic-braces',
  'star-5',
];

export const WordShapesGallery: React.FC<{
  onInsertHtml: (html: string) => void;
  onClose: () => void;
}> = ({ onInsertHtml, onClose }) => {
  const [recentIds, setRecentIds] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem(RECENT_STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed) && parsed.length) return parsed;
      }
    } catch {
      // ignore
    }
    return DEFAULT_RECENT_IDS;
  });

  const handleSelectShape = (shape: ShapeDef) => {
    onInsertHtml(shape.insertHtml);
    const next = [shape.id, ...recentIds.filter((id) => id !== shape.id)].slice(0, 16);
    setRecentIds(next);
    try {
      localStorage.setItem(RECENT_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore
    }
    onClose();
  };

  const recentShapes = recentIds
    .map((id) => WORD_SHAPES.find((s) => s.id === id))
    .filter((s): s is ShapeDef => Boolean(s));

  const categories: ShapeDef['category'][] = [
    'Lines',
    'Rectangles',
    'Basic Shapes',
    'Block Arrows',
    'Equation Shapes',
    'Flowchart',
    'Stars & Banners',
  ];

  return (
    <div className="absolute top-7 start-0 z-50 w-[336px] rounded-md bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
      <div className="max-h-[410px] overflow-y-auto p-2 space-y-2.5">
        {/* Recently Used Shapes */}
        <div>
          <div className="px-1.5 py-0.5 text-[11px] font-bold text-slate-700 dark:text-slate-200 bg-slate-100/80 dark:bg-slate-800/80 rounded mb-1">
            Recently Used Shapes
          </div>
          <div className="grid grid-cols-10 gap-0.5">
            {recentShapes.map((shape) => (
              <button
                key={`recent-${shape.id}`}
                type="button"
                title={shape.label}
                onClick={() => handleSelectShape(shape)}
                className="w-7 h-7 flex items-center justify-center rounded hover:bg-blue-50 dark:hover:bg-blue-950/60 hover:ring-1 hover:ring-blue-400 text-slate-700 dark:text-slate-200"
                dangerouslySetInnerHTML={{ __html: shape.iconSvg }}
              />
            ))}
          </div>
        </div>

        {/* All Categorized Sections */}
        {categories.map((cat) => {
          const list = WORD_SHAPES.filter((s) => s.category === cat);
          return (
            <div key={cat}>
              <div className="px-1.5 py-0.5 text-[11px] font-bold text-slate-700 dark:text-slate-200 bg-slate-100/80 dark:bg-slate-800/80 rounded mb-1">
                {cat}
              </div>
              <div className="grid grid-cols-10 gap-0.5">
                {list.map((shape) => (
                  <button
                    key={shape.id}
                    type="button"
                    title={shape.label}
                    onClick={() => handleSelectShape(shape)}
                    className="w-7 h-7 flex items-center justify-center rounded hover:bg-blue-50 dark:hover:bg-blue-950/60 hover:ring-1 hover:ring-blue-400 text-slate-700 dark:text-slate-200"
                    dangerouslySetInnerHTML={{ __html: shape.iconSvg }}
                  />
                ))}
              </div>
            </div>
          );
        })}
      </div>

      {/* Sticky Footer: New Drawing Canvas */}
      <div className="border-t border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 p-1.5">
        <button
          type="button"
          onClick={() => {
            onInsertHtml(
              `<div data-drawing-canvas="true" style="border:1.5px dashed #64748b;border-radius:6px;background:#f8fafc;min-height:140px;padding:16px;margin:12px 0;text-align:center;color:#475569;"><div style="font-size:11px;font-weight:700;color:#1e3a8a;margin-bottom:8px;">Drawing Canvas — Insert Shapes or Diagrams Inside</div><p>Click here and insert shapes from Insert → Shapes.</p></div><p></p>`
            );
            onClose();
          }}
          className="w-full flex items-center gap-2 px-2 py-1.5 rounded hover:bg-blue-50 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 font-medium text-start"
        >
          <span className="inline-flex items-center justify-center w-5 h-5 border border-blue-500 rounded-xs text-[10px] font-bold text-blue-600">
            A
          </span>
          <span className="underline underline-offset-2">New Drawing Canvas</span>
        </button>
      </div>
    </div>
  );
};

// ============================================================================
// 2. INK EQUATION MODAL (Interactive handwriting pad for Equation -> Ink)
// ============================================================================

export const InkEquationModal: React.FC<{
  open: boolean;
  onClose: () => void;
  onInsertEquation: (expr: string) => void;
}> = ({ open, onClose, onInsertEquation }) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [drawing, setDrawing] = useState(false);
  const [strokesCount, setStrokesCount] = useState(0);
  const [recognizedExpr, setRecognizedExpr] = useState('f(x) = ∫ₐᵇ x² dx');

  useEffect(() => {
    if (!open) return;
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
    }
  }, [open]);

  if (!open) return null;

  const getPos = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const rect = e.currentTarget.getBoundingClientRect();
    return {
      x: ((e.clientX - rect.left) / rect.width) * e.currentTarget.width,
      y: ((e.clientY - rect.top) / rect.height) * e.currentTarget.height,
    };
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = canvasRef.current;
    const ctx = canvas?.getContext('2d');
    if (!canvas || !ctx) return;
    const { x, y } = getPos(e);
    ctx.strokeStyle = '#1e293b';
    ctx.lineWidth = 2.6;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(x, y);
    setDrawing(true);
    setStrokesCount((c) => c + 1);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!drawing) return;
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const { x, y } = getPos(e);
    ctx.lineTo(x, y);
    ctx.stroke();
  };

  const handlePointerUp = () => setDrawing(false);

  const clearCanvas = () => {
    const canvas = canvasRef.current;
    const ctx = canvas?.getContext('2d');
    if (!canvas || !ctx) return;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    setStrokesCount(0);
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
      <div className="w-full max-w-lg rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-2.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-950">
          <span className="font-semibold text-sm flex items-center gap-1.5">
            <PenTool className="w-4 h-4 text-blue-600" />
            Math Input Control (Ink Equation)
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="p-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-center font-serif text-base italic">
            {recognizedExpr || 'Draw math equation below...'}
          </div>

          <canvas
            ref={canvasRef}
            width={460}
            height={190}
            onPointerDown={handlePointerDown}
            onPointerMove={handlePointerMove}
            onPointerUp={handlePointerUp}
            onPointerLeave={handlePointerUp}
            className="w-full h-[190px] rounded border border-amber-300 bg-white cursor-crosshair touch-none"
          />

          <div className="flex flex-wrap items-center gap-1.5">
            <input
              type="text"
              value={recognizedExpr}
              onChange={(e) => setRecognizedExpr(e.target.value)}
              placeholder="Edit recognized expression..."
              className="flex-1 h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono text-[11px]"
            />
            <button
              type="button"
              onClick={clearCanvas}
              className="px-2.5 h-8 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-1"
            >
              <Eraser className="w-3.5 h-3.5" />
              Clear ({strokesCount})
            </button>
          </div>

          <div className="flex flex-wrap gap-1">
            {[
              'x = (−b ± √(b² − 4ac)) / 2a',
              '∑ᵢ₌₁ⁿ (xᵢ − x̄)² / (n − 1)',
              'Yᵢ = β₀ + β₁Xᵢ + εᵢ',
              'lim_{n→∞} (1 + 1/n)ⁿ = e',
            ].map((preset) => (
              <button
                key={preset}
                type="button"
                onClick={() => setRecognizedExpr(preset)}
                className="px-2 py-0.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-blue-50 text-[10.5px]"
              >
                {preset}
              </button>
            ))}
          </div>

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button
              type="button"
              onClick={() => {
                if (recognizedExpr.trim()) {
                  onInsertEquation(recognizedExpr.trim());
                }
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium hover:bg-blue-700"
            >
              Insert
            </button>
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-1.5 rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
            >
              Cancel
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 3. WORD EQUATION CONTEXTUAL RIBBON BAR (Matches Equation Ribbon screenshot)
// ============================================================================

const EQUATION_PRIMARY_SYMBOLS = [
  '±', '∞', '=', '≠', '~', '×', '÷', '!', '∝', '<', '≪', '>',
  '≫', '≤', '≥', '∓', '≅', '≈', '≡', '∀', '∁', '∂', '√', '∛',
];

const EQUATION_EXTRA_SYMBOLS = [
  'α', 'β', 'γ', 'δ', 'ε', 'θ', 'λ', 'μ', 'π', 'ρ', 'σ', 'φ',
  'ω', 'Δ', 'Σ', 'Ω', '∈', '∉', '⊂', '⊆', '∪', '∩', '∅', '∃',
  '∧', '∨', '⇒', '⇔', '→', '↦', '∫', '∬', '∮', '∇', '⊕', '⊗',
];

type StructureKey =
  | null
  | 'builtin'
  | 'convert'
  | 'moresym'
  | 'fraction'
  | 'script'
  | 'radical'
  | 'integral'
  | 'largeop'
  | 'bracket'
  | 'function'
  | 'accent'
  | 'limit'
  | 'operator'
  | 'matrix';

const STRUCTURE_ITEMS: Record<
  Exclude<StructureKey, null | 'builtin' | 'convert' | 'moresym'>,
  { label: string; glyph: string; items: Array<{ label: string; snippet: string; htmlSnippet?: string }> }
> = {
  fraction: {
    label: 'Fraction',
    glyph: 'x/y',
    items: [
      {
        label: 'Stacked Fraction (a / b)',
        snippet: '(a / b)',
        htmlSnippet: `<span style="display:inline-flex;flex-direction:column;align-items:center;vertical-align:middle;line-height:1.05;margin:0 3px;"><span style="border-bottom:1px solid currentColor;padding:0 3px;">a</span><span style="padding:0 3px;">b</span></span>`,
      },
      {
        label: 'Skewed Fraction (a/b)',
        snippet: 'ᵃ⁄ᵦ',
      },
      {
        label: 'Derivative dy/dx',
        snippet: 'dy/dx',
        htmlSnippet: `<span style="display:inline-flex;flex-direction:column;align-items:center;vertical-align:middle;line-height:1.05;margin:0 3px;"><span style="border-bottom:1px solid currentColor;padding:0 3px;">dy</span><span style="padding:0 3px;">dx</span></span>`,
      },
      {
        label: 'Partial ∂y/∂x',
        snippet: '∂y/∂x',
        htmlSnippet: `<span style="display:inline-flex;flex-direction:column;align-items:center;vertical-align:middle;line-height:1.05;margin:0 3px;"><span style="border-bottom:1px solid currentColor;padding:0 3px;">∂y</span><span style="padding:0 3px;">∂x</span></span>`,
      },
      { label: 'Half Pi (π/2)', snippet: 'π/2' },
    ],
  },
  script: {
    label: 'Script',
    glyph: 'eˣ',
    items: [
      { label: 'Superscript (x²)', snippet: 'x²', htmlSnippet: 'x<sup>2</sup>' },
      { label: 'Subscript (xᵢ)', snippet: 'xᵢ', htmlSnippet: 'x<sub>i</sub>' },
      { label: 'Sub & Superscript (xᵢ²)', snippet: 'xᵢ²', htmlSnippet: 'x<sub>i</sub><sup>2</sup>' },
      { label: 'Exponential (eˣ)', snippet: 'eˣ', htmlSnippet: 'e<sup>x</sup>' },
      { label: 'Gaussian Exponent (e^(-x²/2))', snippet: 'exp(−x²/2)' },
    ],
  },
  radical: {
    label: 'Radical',
    glyph: 'ⁿ√x',
    items: [
      { label: 'Square Root (√x)', snippet: '√(x)' },
      { label: 'Radical with Degree (ⁿ√x)', snippet: 'ⁿ√(x)' },
      { label: 'Cube Root (∛x)', snippet: '∛(x)' },
      { label: 'Quadratic Discriminant', snippet: '√(b² − 4ac)' },
    ],
  },
  integral: {
    label: 'Integral',
    glyph: '∫',
    items: [
      { label: 'Indefinite Integral (∫ f(x) dx)', snippet: '∫ f(x) dx' },
      { label: 'Definite Integral (∫ₐᵇ f(x) dx)', snippet: '∫ₐᵇ f(x) dx' },
      { label: 'Double Integral (∬ f(x,y) dA)', snippet: '∬ f(x,y) dA' },
      { label: 'Contour Integral (∮ F·dr)', snippet: '∮ F · dr' },
    ],
  },
  largeop: {
    label: 'Large Operator',
    glyph: '∑',
    items: [
      { label: 'Summation (∑ᵢ₌₁ⁿ xᵢ)', snippet: '∑ᵢ₌₁ⁿ xᵢ' },
      { label: 'Product (∏ᵢ₌₁ⁿ xᵢ)', snippet: '∏ᵢ₌₁ⁿ xᵢ' },
      { label: 'Union (⋃ᵢ₌₁ⁿ Aᵢ)', snippet: '⋃ᵢ₌₁ⁿ Aᵢ' },
      { label: 'Intersection (⋂ᵢ₌₁ⁿ Aᵢ)', snippet: '⋂ᵢ₌₁ⁿ Aᵢ' },
    ],
  },
  bracket: {
    label: 'Bracket',
    glyph: '{()}',
    items: [
      { label: 'Parentheses (x)', snippet: '(x)' },
      { label: 'Square Brackets [x]', snippet: '[x]' },
      { label: 'Curly Braces {x}', snippet: '{x}' },
      { label: 'Absolute Value |x|', snippet: '|x|' },
      { label: 'Euclidean Norm ‖x‖', snippet: '‖x‖' },
      { label: 'Inner Product ⟨x, y⟩', snippet: '⟨x, y⟩' },
    ],
  },
  function: {
    label: 'Function',
    glyph: 'sinθ',
    items: [
      { label: 'sin θ', snippet: 'sin θ' },
      { label: 'cos θ', snippet: 'cos θ' },
      { label: 'tan θ', snippet: 'tan θ' },
      { label: 'csc θ', snippet: 'csc θ' },
      { label: 'sec θ', snippet: 'sec θ' },
      { label: 'cot θ', snippet: 'cot θ' },
      { label: 'sin⁻¹(x)', snippet: 'sin⁻¹(x)' },
    ],
  },
  accent: {
    label: 'Accent',
    glyph: 'ä',
    items: [
      { label: 'Sample Mean (x̄)', snippet: 'x̄' },
      { label: 'Hat Estimator (β̂)', snippet: 'β̂' },
      { label: 'Tilde (x̃)', snippet: 'x̃' },
      { label: 'Time Derivative (ẋ)', snippet: 'ẋ' },
      { label: 'Vector (v⃗)', snippet: 'v⃗' },
    ],
  },
  limit: {
    label: 'Limit and Log',
    glyph: 'lim',
    items: [
      { label: 'Limit (lim_{x→∞} f(x))', snippet: 'lim_{x→∞} f(x)' },
      { label: 'Limit to Zero (lim_{h→0})', snippet: 'lim_{h→0}' },
      { label: 'Logarithm (log_b(x))', snippet: 'log_b(x)' },
      { label: 'Natural Log (ln x)', snippet: 'ln(x)' },
      { label: 'max / min', snippet: 'max_{x ∈ S} f(x)' },
    ],
  },
  operator: {
    label: 'Operator',
    glyph: 'Δ',
    items: [
      { label: 'Defined As (:=)', snippet: ' := ' },
      { label: 'Delta Equal (≜)', snippet: ' ≜ ' },
      { label: 'Maps To (↦)', snippet: ' ↦ ' },
      { label: 'Implies (⇒)', snippet: ' ⇒ ' },
      { label: 'If and Only If (⇔)', snippet: ' ⇔ ' },
    ],
  },
  matrix: {
    label: 'Matrix',
    glyph: '[1 0; 0 1]',
    items: [
      {
        label: '2×2 Matrix',
        snippet: '[a  b ; c  d]',
        htmlSnippet: `<table style="display:inline-table;vertical-align:middle;border-left:2px solid #0f172a;border-right:2px solid #0f172a;margin:0 4px;"><tbody><tr><td style="border:none;padding:2px 6px;">a</td><td style="border:none;padding:2px 6px;">b</td></tr><tr><td style="border:none;padding:2px 6px;">c</td><td style="border:none;padding:2px 6px;">d</td></tr></tbody></table>`,
      },
      {
        label: '2×2 Identity Matrix',
        snippet: '[1  0 ; 0  1]',
        htmlSnippet: `<table style="display:inline-table;vertical-align:middle;border-left:2px solid #0f172a;border-right:2px solid #0f172a;margin:0 4px;"><tbody><tr><td style="border:none;padding:2px 6px;">1</td><td style="border:none;padding:2px 6px;">0</td></tr><tr><td style="border:none;padding:2px 6px;">0</td><td style="border:none;padding:2px 6px;">1</td></tr></tbody></table>`,
      },
      {
        label: '3×3 Identity Matrix',
        snippet: 'I₃',
        htmlSnippet: `<table style="display:inline-table;vertical-align:middle;border-left:2px solid #0f172a;border-right:2px solid #0f172a;margin:0 4px;"><tbody><tr><td style="border:none;padding:1px 5px;">1</td><td style="border:none;padding:1px 5px;">0</td><td style="border:none;padding:1px 5px;">0</td></tr><tr><td style="border:none;padding:1px 5px;">0</td><td style="border:none;padding:1px 5px;">1</td><td style="border:none;padding:1px 5px;">0</td></tr><tr><td style="border:none;padding:1px 5px;">0</td><td style="border:none;padding:1px 5px;">0</td><td style="border:none;padding:1px 5px;">1</td></tr></tbody></table>`,
      },
      {
        label: '2×1 Column Vector',
        snippet: '[x₁ ; x₂]',
        htmlSnippet: `<table style="display:inline-table;vertical-align:middle;border-left:2px solid #0f172a;border-right:2px solid #0f172a;margin:0 4px;"><tbody><tr><td style="border:none;padding:2px 6px;">x₁</td></tr><tr><td style="border:none;padding:2px 6px;">x₂</td></tr></tbody></table>`,
      },
    ],
  },
};

function convertLatexQuick(expr: string): string {
  return expr
    .replace(/\\frac\{([^}]+)\}\{([^}]+)\}/g, '($1 / $2)')
    .replace(/\\sqrt\{([^}]+)\}/g, '√($1)')
    .replace(/\\sum/g, '∑')
    .replace(/\\prod/g, '∏')
    .replace(/\\int/g, '∫')
    .replace(/\\infty/g, '∞')
    .replace(/\\alpha/g, 'α')
    .replace(/\\beta/g, 'β')
    .replace(/\\gamma/g, 'γ')
    .replace(/\\theta/g, 'θ')
    .replace(/\\lambda/g, 'λ')
    .replace(/\\mu/g, 'μ')
    .replace(/\\sigma/g, 'σ')
    .replace(/\\pi/g, 'π')
    .replace(/\\pm/g, '±')
    .replace(/\\neq/g, '≠')
    .replace(/\\leq/g, '≤')
    .replace(/\\geq/g, '≥')
    .replace(/\\approx/g, '≈')
    .replace(/\\times/g, '×')
    .replace(/\\cdot/g, '·')
    .replace(/\\to/g, '→')
    .replace(/\^2/g, '²')
    .replace(/\^3/g, '³')
    .replace(/\^n/g, 'ⁿ');
}

export const WordEquationRibbon: React.FC<{
  onInsertHtml: (html: string) => void;
  onExec: (command: string, value?: string) => void;
  onOpenInkModal: () => void;
  onClose?: () => void;
}> = ({ onInsertHtml, onExec, onOpenInkModal, onClose }) => {
  const [openMenu, setOpenMenu] = useState<StructureKey>(null);
  const [convMode, setConvMode] = useState<'unicode' | 'latex' | 'text'>('unicode');
  const [draftEq, setDraftEq] = useState('Yᵢ = β₀ + β₁Xᵢ + εᵢ');

  const toggle = (k: StructureKey) => setOpenMenu((prev) => (prev === k ? null : k));

  const appendToComposerOrInsert = (snippet: string, htmlSnippet?: string) => {
    if (htmlSnippet && convMode === 'unicode') {
      onInsertHtml(
        `<span style="font-family:Georgia,serif;font-size:15px;font-style:italic;background:#f8fafc;padding:2px 6px;border-radius:3px;">${htmlSnippet}</span> `
      );
      setOpenMenu(null);
      return;
    }
    setDraftEq((prev) => `${prev}${prev && !prev.endsWith(' ') ? ' ' : ''}${snippet}`);
    setOpenMenu(null);
  };

  const insertComposedEquation = () => {
    const rendered = convMode === 'latex' ? convertLatexQuick(draftEq) : draftEq;
    if (!rendered.trim()) return;
    onInsertHtml(
      `<div style="text-align:center;font-family:'Cambria Math',Georgia,serif;font-size:16px;font-style:${convMode === 'text' ? 'normal' : 'italic'};padding:8px 14px;margin:10px 0;background:#f8fafc;border:1px solid #e2e8f0;border-radius:4px;">${rendered}</div><p></p>`
    );
  };

  const structureKeys: Array<Exclude<StructureKey, null | 'builtin' | 'convert' | 'moresym'>> = [
    'fraction',
    'script',
    'radical',
    'integral',
    'largeop',
    'bracket',
    'function',
    'accent',
    'limit',
    'operator',
    'matrix',
  ];

  return (
    <div className="w-full space-y-1.5 text-xs">
      <div className="flex flex-wrap items-stretch gap-1">
        {/* 1. TOOLS */}
        <div className="relative flex flex-col justify-between pe-2 border-e border-slate-200 dark:border-slate-700">
          <div className="space-y-0.5">
            <button
              type="button"
              onClick={() => toggle('builtin')}
              className="w-full flex items-center justify-between gap-1 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
            >
              <span className="flex items-center gap-1.5">
                <span className="font-serif text-sm font-bold text-slate-700 dark:text-slate-200">π</span>
                <span>Equation</span>
              </span>
              <ChevronDown className="w-3 h-3 text-slate-400" />
            </button>
            <button
              type="button"
              onClick={() => {
                setOpenMenu(null);
                onOpenInkModal();
              }}
              className="w-full flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
            >
              <PenTool className="w-3.5 h-3.5 text-rose-600" />
              <span>Ink Equation</span>
            </button>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Tools</div>

          {openMenu === 'builtin' && (
            <div className="absolute top-12 start-0 z-50 w-72 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              {[
                ['Area of Circle', 'A = πr²'],
                ['Binomial Theorem', '(x + a)ⁿ = ∑ₖ₌₀ⁿ C(n,k) xᵏ aⁿ⁻ᵏ'],
                ['Pythagorean Theorem', 'a² + b² = c²'],
                ['Quadratic Formula', 'x = (−b ± √(b² − 4ac)) / 2a'],
                ['Fourier Series', 'f(x) = a₀ + ∑ₙ₌₁∞ (aₙ cos(nx) + bₙ sin(nx))'],
                ['OLS Regression', 'Yᵢ = β₀ + β₁Xᵢ + εᵢ'],
                ['Bayes’ Theorem', 'P(A|B) = [P(B|A) · P(A)] / P(B)'],
              ].map(([name, expr]) => (
                <button
                  key={name}
                  type="button"
                  onClick={() => {
                    setDraftEq(expr);
                    onInsertHtml(
                      `<div style="text-align:center;font-family:'Cambria Math',Georgia,serif;font-size:15px;font-style:italic;padding:8px 14px;background:#f8fafc;border-radius:4px;margin:8px 0;">${expr}</div><p></p>`
                    );
                    setOpenMenu(null);
                  }}
                  className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                >
                  <div className="font-semibold text-[11px]">{name}</div>
                  <div className="text-[10.5px] text-slate-500 font-serif italic truncate">{expr}</div>
                </button>
              ))}
            </div>
          )}
        </div>

        {/* 2. CONVERSIONS */}
        <div className="relative flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-center gap-1.5">
            <div className="space-y-0.5">
              <button
                type="button"
                onClick={() => setConvMode('unicode')}
                className={`w-full flex items-center gap-1.5 px-2 py-0.5 rounded whitespace-nowrap ${
                  convMode === 'unicode'
                    ? 'bg-slate-200 dark:bg-slate-700 font-semibold'
                    : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <span className="font-mono text-[11px]">/</span>
                <span>Unicode</span>
              </button>
              <button
                type="button"
                onClick={() => setConvMode('latex')}
                className={`w-full flex items-center gap-1.5 px-2 py-0.5 rounded whitespace-nowrap ${
                  convMode === 'latex'
                    ? 'bg-slate-200 dark:bg-slate-700 font-semibold'
                    : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <span className="font-mono text-[11px]">{'{}'}</span>
                <span>LaTeX</span>
              </button>
              <button
                type="button"
                onClick={() => setConvMode('text')}
                className={`w-full flex items-center gap-1.5 px-2 py-0.5 rounded whitespace-nowrap ${
                  convMode === 'text'
                    ? 'bg-slate-200 dark:bg-slate-700 font-semibold'
                    : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <span className="font-mono text-[11px]">ab</span>
                <span>Text</span>
              </button>
            </div>
            <button
              type="button"
              onClick={() => toggle('convert')}
              className="flex flex-col items-center justify-center px-2 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
            >
              <span className="font-serif italic text-base leading-none text-slate-800 dark:text-slate-100">eˣ</span>
              <span className="text-[10.5px] mt-1 flex items-center gap-0.5">
                Convert <ChevronDown className="w-2.5 h-2.5" />
              </span>
            </button>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Conversions</div>

          {openMenu === 'convert' && (
            <div className="absolute top-14 start-16 z-50 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <button
                type="button"
                onClick={() => {
                  setDraftEq((v) => convertLatexQuick(v));
                  setConvMode('unicode');
                  setOpenMenu(null);
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Current — Professional
              </button>
              <button
                type="button"
                onClick={() => {
                  setConvMode('latex');
                  setOpenMenu(null);
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Current — Linear (LaTeX)
              </button>
            </div>
          )}
        </div>

        {/* 3. SYMBOLS PALETTE */}
        <div className="relative flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-1">
            <div className="grid grid-cols-12 gap-0.5 p-0.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-950/50">
              {EQUATION_PRIMARY_SYMBOLS.map((sym) => (
                <button
                  key={sym}
                  type="button"
                  onClick={() => {
                    setDraftEq((v) => `${v}${sym}`);
                    onExec('insertText', sym);
                  }}
                  className="w-6 h-6 rounded border border-slate-200/80 dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-blue-50 dark:hover:bg-blue-950/50 text-[12px] font-serif flex items-center justify-center"
                >
                  {sym}
                </button>
              ))}
            </div>
            <button
              type="button"
              onClick={() => toggle('moresym')}
              title="More Math & Greek Symbols"
              className="px-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-center"
            >
              <ChevronDown className="w-3.5 h-3.5" />
            </button>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Symbols</div>

          {openMenu === 'moresym' && (
            <div className="absolute top-14 start-0 z-50 w-72 p-2 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl grid grid-cols-9 gap-1">
              {EQUATION_EXTRA_SYMBOLS.map((sym) => (
                <button
                  key={sym}
                  type="button"
                  onClick={() => {
                    setDraftEq((v) => `${v}${sym}`);
                    onExec('insertText', sym);
                    setOpenMenu(null);
                  }}
                  className="h-7 rounded border border-slate-200 dark:border-slate-700 hover:bg-blue-50 font-serif text-sm"
                >
                  {sym}
                </button>
              ))}
            </div>
          )}
        </div>

        {/* 4. STRUCTURES (11 Word math structures) */}
        <div className="relative flex flex-col justify-between px-1.5 flex-1">
          <div className="flex flex-wrap items-center gap-0.5">
            {structureKeys.map((key) => {
              const info = STRUCTURE_ITEMS[key];
              return (
                <div key={key} className="relative">
                  <button
                    type="button"
                    onClick={() => toggle(key)}
                    className={`flex flex-col items-center justify-center px-1.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 min-w-[44px] ${
                      openMenu === key ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-700' : ''
                    }`}
                  >
                    <span className="font-serif italic text-[13px] leading-tight text-slate-800 dark:text-slate-100">
                      {info.glyph}
                    </span>
                    <span className="text-[9.5px] leading-tight text-center mt-0.5 whitespace-nowrap flex items-center gap-0.5">
                      {info.label}
                      <ChevronDown className="w-2.5 h-2.5 opacity-60" />
                    </span>
                  </button>

                  {openMenu === key && (
                    <div className="absolute top-12 end-0 z-50 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                      <div className="px-3 py-1 text-[10.5px] font-bold text-slate-400 border-b border-slate-100 dark:border-slate-800">
                        {info.label} Templates
                      </div>
                      {info.items.map((it) => (
                        <button
                          key={it.label}
                          type="button"
                          onClick={() => appendToComposerOrInsert(it.snippet, it.htmlSnippet)}
                          className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between gap-2"
                        >
                          <span className="truncate">{it.label}</span>
                          <span className="font-serif italic text-blue-600 dark:text-blue-400 shrink-0">
                            {it.snippet}
                          </span>
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              );
            })}
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Structures</div>
        </div>
      </div>

      {/* Live Equation Composer Strip */}
      <div className="flex flex-wrap items-center gap-1.5 pt-1 border-t border-slate-100 dark:border-slate-800">
        <Sigma className="w-3.5 h-3.5 text-blue-600" />
        <input
          type="text"
          value={draftEq}
          onChange={(e) => setDraftEq(e.target.value)}
          placeholder={
            convMode === 'latex'
              ? 'Type LaTeX e.g. \\frac{a}{b} + \\sqrt{x^2 + y^2}'
              : 'Type or assemble equation symbols & structures...'
          }
          className="flex-1 min-w-[220px] h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-serif text-xs"
        />
        {convMode === 'latex' && (
          <span className="px-2 py-0.5 rounded bg-blue-50 dark:bg-blue-950/40 text-blue-700 dark:text-blue-300 font-serif italic text-xs">
            Preview: {convertLatexQuick(draftEq)}
          </span>
        )}
        <button
          type="button"
          onClick={insertComposedEquation}
          className="px-3 h-7 rounded bg-blue-600 text-white font-medium hover:bg-blue-700 flex items-center gap-1"
        >
          <Plus className="w-3.5 h-3.5" />
          Insert Equation
        </button>
        <button
          type="button"
          onClick={() => setDraftEq('')}
          title="Clear equation composer"
          className="px-2 h-7 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
        >
          <RotateCcw className="w-3.5 h-3.5" />
        </button>
        {onClose && (
          <button
            type="button"
            onClick={onClose}
            className="px-2 h-7 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
          >
            Hide Equation Bar
          </button>
        )}
      </div>
    </div>
  );
};
