import JSZip from 'jszip';
import type {
  PptxContent,
  SlideChartData,
  SlideChartType,
  SlideElement,
  SlideItem,
  SlideShapeType,
} from '../types/office';

interface RelsMap {
  [rId: string]: { target: string; type: string };
}

interface ThemeData {
  colors: Record<string, string>;
  majorFont: string;
  minorFont: string;
}

interface TransformBox {
  x: number; // EMU
  y: number; // EMU
  w: number; // EMU
  h: number; // EMU
  rot: number; // degrees
  flipH: boolean;
  flipV: boolean;
}

interface PlaceholderMap {
  byTypeIdx: Record<string, TransformBox>;
  byType: Record<string, TransformBox>;
  byIdx: Record<string, TransformBox>;
}

const DEFAULT_THEME: ThemeData = {
  colors: {
    dk1: '#0F172A',
    lt1: '#FFFFFF',
    dk2: '#1E293B',
    lt2: '#F1F5F9',
    accent1: '#2563EB',
    accent2: '#F97316',
    accent3: '#64748B',
    accent4: '#EAB308',
    accent5: '#0EA5E9',
    accent6: '#10B981',
    hlink: '#2563EB',
    folHlink: '#7C3AED',
    tx1: '#0F172A',
    tx2: '#1E293B',
    bg1: '#FFFFFF',
    bg2: '#F1F5F9',
  },
  majorFont: 'Calibri',
  minorFont: 'Calibri',
};

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  bmp: 'image/bmp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
};

function directChildren(el: Element | null | undefined, localName?: string): Element[] {
  if (!el) return [];
  const out: Element[] = [];
  for (let i = 0; i < el.childNodes.length; i++) {
    const n = el.childNodes[i];
    if (n.nodeType === 1) {
      const child = n as Element;
      if (!localName || child.localName === localName) out.push(child);
    }
  }
  return out;
}

function firstChild(el: Element | null | undefined, localName: string): Element | null {
  if (!el) return null;
  for (let i = 0; i < el.childNodes.length; i++) {
    const n = el.childNodes[i];
    if (n.nodeType === 1 && (n as Element).localName === localName) return n as Element;
  }
  return null;
}

function findDescendant(el: Element | null | undefined, localName: string): Element | null {
  if (!el) return null;
  const queue: Element[] = [el];
  while (queue.length) {
    const cur = queue.shift()!;
    for (let i = 0; i < cur.childNodes.length; i++) {
      const n = cur.childNodes[i];
      if (n.nodeType === 1) {
        const ch = n as Element;
        if (ch.localName === localName) return ch;
        queue.push(ch);
      }
    }
  }
  return null;
}

function findAllDescendants(el: Element | null | undefined, localName: string): Element[] {
  if (!el) return [];
  const out: Element[] = [];
  const walk = (node: Element) => {
    for (let i = 0; i < node.childNodes.length; i++) {
      const n = node.childNodes[i];
      if (n.nodeType === 1) {
        const ch = n as Element;
        if (ch.localName === localName) out.push(ch);
        walk(ch);
      }
    }
  };
  walk(el);
  return out;
}

function getAttr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null;
  const direct = el.getAttribute(name);
  if (direct !== null) return direct;
  // Fallback matching namespace-prefixed attr by localName (e.g. r:embed -> embed)
  const local = name.includes(':') ? name.split(':')[1] : name;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.localName === local || a.name === name) return a.value;
  }
  return null;
}

function normalizeZipPath(baseFile: string, target: string): string {
  if (target.startsWith('/')) return target.replace(/^\/+/, '');
  const parts = baseFile.split('/');
  parts.pop(); // remove filename
  for (const seg of target.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

function relsPathFor(xmlPath: string): string {
  const parts = xmlPath.split('/');
  const file = parts.pop() || '';
  return `${parts.join('/')}/_rels/${file}.rels`;
}

function clamp(val: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, val));
}

function round2(val: number): number {
  return Math.round(val * 100) / 100;
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace('#', '').trim();
  if (clean.length === 3) {
    return [
      parseInt(clean[0] + clean[0], 16) || 0,
      parseInt(clean[1] + clean[1], 16) || 0,
      parseInt(clean[2] + clean[2], 16) || 0,
    ];
  }
  return [
    parseInt(clean.slice(0, 2), 16) || 0,
    parseInt(clean.slice(2, 4), 16) || 0,
    parseInt(clean.slice(4, 6), 16) || 0,
  ];
}

function rgbToHex(r: number, g: number, b: number): string {
  const toH = (n: number) => clamp(Math.round(n), 0, 255).toString(16).padStart(2, '0');
  return `#${toH(r)}${toH(g)}${toH(b)}`.toUpperCase();
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  r /= 255;
  g /= 255;
  b /= 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r:
        h = (g - b) / d + (g < b ? 6 : 0);
        break;
      case g:
        h = (b - r) / d + 2;
        break;
      default:
        h = (r - g) / d + 4;
        break;
    }
    h /= 6;
  }
  return [h, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = Math.round(l * 255);
    return [v, v, v];
  }
  const hue2rgb = (p: number, q: number, t: number) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [hue2rgb(p, q, h + 1 / 3) * 255, hue2rgb(p, q, h) * 255, hue2rgb(p, q, h - 1 / 3) * 255];
}

function applyColorTransforms(hex: string, colorNode: Element): { hex: string; alpha: number } {
  let [r, g, b] = hexToRgb(hex);
  let alpha = 1;

  for (const mod of directChildren(colorNode)) {
    const valRaw = parseInt(getAttr(mod, 'val') || '0', 10);
    const pct = valRaw / 100000;
    switch (mod.localName) {
      case 'alpha':
        alpha = clamp(pct, 0, 1);
        break;
      case 'lumMod': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp(l * pct, 0, 1));
        break;
      }
      case 'lumOff': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp(l + pct, 0, 1));
        break;
      }
      case 'tint': {
        r = r + (255 - r) * (1 - pct);
        g = g + (255 - g) * (1 - pct);
        b = b + (255 - b) * (1 - pct);
        break;
      }
      case 'shade': {
        r = r * pct;
        g = g * pct;
        b = b * pct;
        break;
      }
      default:
        break;
    }
  }
  return { hex: rgbToHex(r, g, b), alpha };
}

function resolveColorNode(
  container: Element | null | undefined,
  theme: ThemeData,
  clrMap?: Record<string, string>
): { hex: string; alpha: number } | null {
  if (!container) return null;
  const srgb = firstChild(container, 'srgbClr');
  if (srgb) {
    const raw = getAttr(srgb, 'val');
    if (raw) return applyColorTransforms(`#${raw}`, srgb);
  }
  const scheme = firstChild(container, 'schemeClr');
  if (scheme) {
    const key = getAttr(scheme, 'val') || '';
    const mappedKey = clrMap?.[key] || key;
    const base = theme.colors[mappedKey] || theme.colors[key] || DEFAULT_THEME.colors[key] || '#1E293B';
    return applyColorTransforms(base, scheme);
  }
  const sys = firstChild(container, 'sysClr');
  if (sys) {
    const last = getAttr(sys, 'lastClr');
    const val = getAttr(sys, 'val');
    const base = last ? `#${last}` : val === 'window' ? '#FFFFFF' : '#000000';
    return applyColorTransforms(base, sys);
  }
  const prst = firstChild(container, 'prstClr');
  if (prst) {
    const name = (getAttr(prst, 'val') || '').toLowerCase();
    const map: Record<string, string> = {
      black: '#000000',
      white: '#FFFFFF',
      red: '#EF4444',
      green: '#22C55E',
      blue: '#3B82F6',
      yellow: '#EAB308',
      orange: '#F97316',
      gray: '#6B7280',
      grey: '#6B7280',
    };
    return applyColorTransforms(map[name] || '#1E293B', prst);
  }
  return null;
}

function hexWithAlpha(c: { hex: string; alpha: number }): string {
  if (c.alpha >= 0.99) return c.hex;
  const [r, g, b] = hexToRgb(c.hex);
  return `rgba(${r}, ${g}, ${b}, ${round2(c.alpha)})`;
}

function parseSolidOrGradFill(
  el: Element | null | undefined,
  theme: ThemeData,
  clrMap?: Record<string, string>
): { color?: string; gradient?: string; opacity?: number; isNoFill?: boolean } {
  if (!el) return {};
  if (firstChild(el, 'noFill')) return { isNoFill: true };
  const solid = firstChild(el, 'solidFill');
  if (solid) {
    const c = resolveColorNode(solid, theme, clrMap);
    if (c) return { color: hexWithAlpha(c), opacity: c.alpha };
  }
  const grad = firstChild(el, 'gradFill');
  if (grad) {
    const gsLst = firstChild(grad, 'gsLst');
    const stops = directChildren(gsLst, 'gs')
      .map((gs) => {
        const pos = clamp(parseInt(getAttr(gs, 'pos') || '0', 10) / 1000, 0, 100);
        const c = resolveColorNode(gs, theme, clrMap);
        return c ? { pos, css: hexWithAlpha(c) } : null;
      })
      .filter((s): s is { pos: number; css: string } => s !== null)
      .sort((a, b) => a.pos - b.pos);
    if (stops.length >= 2) {
      const lin = firstChild(grad, 'lin');
      const angRaw = parseInt(getAttr(lin, 'ang') || '5400000', 10);
      const deg = Math.round(((angRaw / 60000) + 90) % 360);
      return { gradient: `linear-gradient(${deg}deg, ${stops.map((s) => `${s.css} ${round2(s.pos)}%`).join(', ')})` };
    }
    if (stops.length === 1) {
      return { color: stops[0].css };
    }
  }
  return {};
}

function mapPresetShape(prst: string | null): SlideShapeType | undefined {
  if (!prst) return undefined;
  switch (prst) {
    case 'rect':
      return 'rect';
    case 'roundRect':
    case 'snipRoundRect':
    case 'round1Rect':
    case 'round2SameRect':
      return 'roundRect';
    case 'ellipse':
    case 'oval':
      return 'circle';
    case 'diamond':
      return 'diamond';
    case 'hexagon':
    case 'pentagon':
    case 'octagon':
      return 'hexagon';
    case 'triangle':
    case 'rtTriangle':
      return 'triangle';
    case 'rightArrow':
    case 'leftArrow':
    case 'upArrow':
    case 'downArrow':
    case 'stripedRightArrow':
    case 'notchedRightArrow':
    case 'chevron':
    case 'homePlate':
      return 'arrow';
    case 'wedgeRoundRectCallout':
    case 'wedgeRectCallout':
    case 'wedgeEllipseCallout':
    case 'cloudCallout':
      return 'callout';
    default:
      return 'rect';
  }
}

function parseTransform(xfrm: Element | null | undefined): TransformBox | null {
  if (!xfrm) return null;
  const off = firstChild(xfrm, 'off');
  const ext = firstChild(xfrm, 'ext');
  if (!off || !ext) return null;
  const x = parseInt(getAttr(off, 'x') || '0', 10);
  const y = parseInt(getAttr(off, 'y') || '0', 10);
  const w = parseInt(getAttr(ext, 'cx') || '0', 10);
  const h = parseInt(getAttr(ext, 'cy') || '0', 10);
  const rotRaw = parseInt(getAttr(xfrm, 'rot') || '0', 10);
  const rot = rotRaw ? Math.round((rotRaw / 60000) * 10) / 10 : 0;
  const flipH = getAttr(xfrm, 'flipH') === '1' || getAttr(xfrm, 'flipH') === 'true';
  const flipV = getAttr(xfrm, 'flipV') === '1' || getAttr(xfrm, 'flipV') === 'true';
  return { x, y, w, h, rot, flipH, flipV };
}

function mapFontName(name: string | null | undefined, theme: ThemeData): string | undefined {
  if (!name) return undefined;
  if (name === '+mj-lt' || name === '+mj-cs' || name === '+mj-ea') return theme.majorFont;
  if (name === '+mn-lt' || name === '+mn-cs' || name === '+mn-ea') return theme.minorFont;
  return name;
}

function parsePlaceholders(xmlDoc: Document | null): PlaceholderMap {
  const map: PlaceholderMap = { byTypeIdx: {}, byType: {}, byIdx: {} };
  if (!xmlDoc) return map;
  const spList = findAllDescendants(xmlDoc.documentElement, 'sp');
  for (const sp of spList) {
    const ph = findDescendant(sp, 'ph');
    if (!ph) continue;
    const spPr = firstChild(sp, 'spPr');
    const box = parseTransform(firstChild(spPr, 'xfrm'));
    if (!box || (box.w === 0 && box.h === 0)) continue;
    const type = getAttr(ph, 'type') || '';
    const idx = getAttr(ph, 'idx') || '';
    if (type && idx) map.byTypeIdx[`${type}:${idx}`] = box;
    if (type && !map.byType[type]) map.byType[type] = box;
    if (idx && !map.byIdx[idx]) map.byIdx[idx] = box;
  }
  return map;
}

function lookupPlaceholder(ph: Element | null, ...maps: PlaceholderMap[]): TransformBox | null {
  if (!ph) return null;
  const type = getAttr(ph, 'type') || '';
  const idx = getAttr(ph, 'idx') || '';
  for (const m of maps) {
    if (type && idx && m.byTypeIdx[`${type}:${idx}`]) return m.byTypeIdx[`${type}:${idx}`];
    if (type && m.byType[type]) return m.byType[type];
    if (idx && m.byIdx[idx]) return m.byIdx[idx];
  }
  // Common default boxes for title/body if PowerPoint omitted explicit geometry
  if (type === 'title' || type === 'ctrTitle') {
    return { x: 600000, y: 380000, w: 10992000, h: 1200000, rot: 0, flipH: false, flipV: false };
  }
  if (type === 'subTitle') {
    return { x: 900000, y: 1750000, w: 10392000, h: 900000, rot: 0, flipH: false, flipV: false };
  }
  return null;
}

function mapChartType(plotArea: Element): SlideChartType {
  if (firstChild(plotArea, 'barChart') || firstChild(plotArea, 'bar3DChart')) {
    const bc = firstChild(plotArea, 'barChart') || firstChild(plotArea, 'bar3DChart');
    const dir = getAttr(firstChild(bc, 'barDir'), 'val');
    return dir === 'bar' ? 'bar' : 'column';
  }
  if (firstChild(plotArea, 'lineChart') || firstChild(plotArea, 'line3DChart')) return 'line';
  if (firstChild(plotArea, 'areaChart') || firstChild(plotArea, 'area3DChart')) return 'area';
  if (firstChild(plotArea, 'pieChart') || firstChild(plotArea, 'pie3DChart')) return 'pie';
  if (firstChild(plotArea, 'doughnutChart')) return 'doughnut';
  if (firstChild(plotArea, 'scatterChart')) return 'scatter';
  if (firstChild(plotArea, 'radarChart')) return 'radar';
  if (firstChild(plotArea, 'bubbleChart')) return 'bubble';
  return 'column';
}

export async function importPptxFile(arrayBuffer: ArrayBuffer): Promise<PptxContent> {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const parser = new DOMParser();

  const xmlCache: Record<string, Document | null> = {};
  const relsCache: Record<string, RelsMap> = {};
  const mediaCache: Record<string, string | null> = {};

  const loadXml = async (path: string): Promise<Document | null> => {
    if (path in xmlCache) return xmlCache[path];
    const entry = zip.files[path];
    if (!entry) {
      xmlCache[path] = null;
      return null;
    }
    const str = await entry.async('string');
    const doc = parser.parseFromString(str, 'application/xml');
    xmlCache[path] = doc;
    return doc;
  };

  const loadRels = async (xmlPath: string): Promise<RelsMap> => {
    if (xmlPath in relsCache) return relsCache[xmlPath];
    const doc = await loadXml(relsPathFor(xmlPath));
    const map: RelsMap = {};
    if (doc) {
      for (const rel of findAllDescendants(doc.documentElement, 'Relationship')) {
        const id = getAttr(rel, 'Id');
        const target = getAttr(rel, 'Target');
        const type = getAttr(rel, 'Type') || '';
        const mode = getAttr(rel, 'TargetMode');
        if (id && target && mode !== 'External') {
          map[id] = { target: normalizeZipPath(xmlPath, target), type };
        }
      }
    }
    relsCache[xmlPath] = map;
    return map;
  };

  const loadMediaDataUrl = async (path: string): Promise<string | null> => {
    if (path in mediaCache) return mediaCache[path];
    const entry = zip.files[path];
    if (!entry) {
      mediaCache[path] = null;
      return null;
    }
    const ext = (path.split('.').pop() || '').toLowerCase();
    const mime = MIME_BY_EXT[ext];
    if (!mime) {
      mediaCache[path] = null;
      return null;
    }
    const b64 = await entry.async('base64');
    const url = `data:${mime};base64,${b64}`;
    mediaCache[path] = url;
    return url;
  };

  // 1. Presentation size & slide order
  let slideW = 12192000; // default 16:9 widescreen
  let slideH = 6858000;
  const presDoc = await loadXml('ppt/presentation.xml');
  const presRels = await loadRels('ppt/presentation.xml');
  const orderedSlidePaths: string[] = [];

  if (presDoc) {
    const sldSz = findDescendant(presDoc.documentElement, 'sldSz');
    if (sldSz) {
      const cx = parseInt(getAttr(sldSz, 'cx') || '0', 10);
      const cy = parseInt(getAttr(sldSz, 'cy') || '0', 10);
      if (cx > 0 && cy > 0) {
        slideW = cx;
        slideH = cy;
      }
    }
    for (const sldId of findAllDescendants(presDoc.documentElement, 'sldId')) {
      const rId = getAttr(sldId, 'r:id') || getAttr(sldId, 'id');
      if (rId && presRels[rId]) {
        orderedSlidePaths.push(presRels[rId].target);
      }
    }
  }

  const slideFiles = orderedSlidePaths.length
    ? orderedSlidePaths.filter((p) => !!zip.files[p])
    : Object.keys(zip.files)
        .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
        .sort((a, b) => {
          const na = parseInt(a.match(/\d+/)?.[0] || '0', 10);
          const nb = parseInt(b.match(/\d+/)?.[0] || '0', 10);
          return na - nb;
        });

  const aspectRatio: '16:9' | '4:3' = slideW / slideH < 1.55 ? '4:3' : '16:9';
  const canvasPxScale = 940 / (slideW / 12700); // approximate pt -> 940px canvas width

  // 2. Theme colors & fonts
  const parseTheme = async (themePath: string): Promise<ThemeData> => {
    const doc = await loadXml(themePath);
    const theme: ThemeData = {
      colors: { ...DEFAULT_THEME.colors },
      majorFont: DEFAULT_THEME.majorFont,
      minorFont: DEFAULT_THEME.minorFont,
    };
    if (!doc) return theme;
    const clrScheme = findDescendant(doc.documentElement, 'clrScheme');
    if (clrScheme) {
      for (const node of directChildren(clrScheme)) {
        const key = node.localName;
        const srgb = firstChild(node, 'srgbClr');
        const sys = firstChild(node, 'sysClr');
        const val = srgb ? getAttr(srgb, 'val') : sys ? getAttr(sys, 'lastClr') : null;
        if (val) theme.colors[key] = `#${val}`.toUpperCase();
      }
      theme.colors.tx1 = theme.colors.dk1;
      theme.colors.tx2 = theme.colors.dk2;
      theme.colors.bg1 = theme.colors.lt1;
      theme.colors.bg2 = theme.colors.lt2;
    }
    const fontScheme = findDescendant(doc.documentElement, 'fontScheme');
    if (fontScheme) {
      const mjLatin = firstChild(firstChild(fontScheme, 'majorFont'), 'latin');
      const mnLatin = firstChild(firstChild(fontScheme, 'minorFont'), 'latin');
      const mj = getAttr(mjLatin, 'typeface');
      const mn = getAttr(mnLatin, 'typeface');
      if (mj) theme.majorFont = mj;
      if (mn) theme.minorFont = mn;
    }
    return theme;
  };

  const defaultTheme = await parseTheme('ppt/theme/theme1.xml');

  const parseClrMap = (masterDoc: Document | null): Record<string, string> => {
    const map: Record<string, string> = {
      tx1: 'dk1',
      tx2: 'dk2',
      bg1: 'lt1',
      bg2: 'lt2',
    };
    const cm = findDescendant(masterDoc?.documentElement, 'clrMap');
    if (cm) {
      for (let i = 0; i < cm.attributes.length; i++) {
        const a = cm.attributes[i];
        map[a.localName] = a.value;
      }
    }
    return map;
  };

  // Extract slide background from a cSld node
  const extractBackground = async (
    doc: Document | null,
    rels: RelsMap,
    theme: ThemeData,
    clrMap: Record<string, string>
  ): Promise<{ color?: string; gradient?: string; image?: string }> => {
    if (!doc) return {};
    const cSld = findDescendant(doc.documentElement, 'cSld');
    const bg = firstChild(cSld, 'bg');
    if (!bg) return {};
    const bgPr = firstChild(bg, 'bgPr');
    if (bgPr) {
      const blipFill = firstChild(bgPr, 'blipFill');
      if (blipFill) {
        const blip = firstChild(blipFill, 'blip');
        const rId = getAttr(blip, 'r:embed') || getAttr(blip, 'embed');
        if (rId && rels[rId]) {
          const url = await loadMediaDataUrl(rels[rId].target);
          if (url) return { image: url };
        }
      }
      const f = parseSolidOrGradFill(bgPr, theme, clrMap);
      if (f.gradient) return { gradient: f.gradient };
      if (f.color) return { color: f.color };
    }
    const bgRef = firstChild(bg, 'bgRef');
    if (bgRef) {
      const c = resolveColorNode(bgRef, theme, clrMap);
      if (c) return { color: hexWithAlpha(c) };
    }
    return {};
  };

  // Coordinate mapper (EMU -> % of slide)
  const mapBoxToPct = (
    box: TransformBox,
    parent?: { x: number; y: number; w: number; h: number; chX: number; chY: number; chW: number; chH: number; rot: number }
  ) => {
    let absX = box.x;
    let absY = box.y;
    let absW = box.w;
    let absH = box.h;
    let rot = box.rot;
    if (parent && parent.chW > 0 && parent.chH > 0) {
      const sx = parent.w / parent.chW;
      const sy = parent.h / parent.chH;
      absX = parent.x + (box.x - parent.chX) * sx;
      absY = parent.y + (box.y - parent.chY) * sy;
      absW = box.w * sx;
      absH = box.h * sy;
      rot = parent.rot + box.rot;
    }
    return {
      x: round2((absX / slideW) * 100),
      y: round2((absY / slideH) * 100),
      w: round2(Math.max(0.8, (absW / slideW) * 100)),
      h: round2(Math.max(0.5, (absH / slideH) * 100)),
      rot,
      absX,
      absY,
      absW,
      absH,
    };
  };

  const extractTextProps = (
    txBody: Element | null,
    theme: ThemeData,
    clrMap: Record<string, string>,
    isShape: boolean,
    defaultDarkBg: boolean
  ) => {
    if (!txBody) return null;
    const bodyPr = firstChild(txBody, 'bodyPr');
    const anchor = getAttr(bodyPr, 'anchor');
    const valign: 'top' | 'middle' | 'bottom' =
      anchor === 'b' ? 'bottom' : anchor === 't' ? 'top' : isShape ? 'middle' : 'top';

    const paragraphs = directChildren(txBody, 'p');
    const lines: string[] = [];
    let firstAlign: 'left' | 'center' | 'right' | undefined;
    let firstRtl = false;
    let totalWeightPt = 0;
    let weightedFontSize = 0;
    let boldCount = 0;
    let italicCount = 0;
    let underlineCount = 0;
    let charCount = 0;
    let dominantColor: string | undefined;
    let dominantFont: string | undefined;

    for (const p of paragraphs) {
      const pPr = firstChild(p, 'pPr');
      const algn = getAttr(pPr, 'algn');
      if (!firstAlign && algn) {
        firstAlign = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';
      }
      if (getAttr(pPr, 'rtl') === '1') firstRtl = true;

      const buChar = firstChild(pPr, 'buChar');
      const buAuto = firstChild(pPr, 'buAutoNum');
      const buNone = firstChild(pPr, 'buNone');
      const prefix = !buNone && buChar ? `${getAttr(buChar, 'char') || '•'} ` : !buNone && buAuto ? '• ' : '';

      let line = '';
      for (const ch of directChildren(p)) {
        if (ch.localName === 'br') {
          line += '\n';
        } else if (ch.localName === 'r' || ch.localName === 'fld') {
          const tEl = firstChild(ch, 't');
          const txt = tEl?.textContent || '';
          if (!txt) continue;
          line += txt;
          const len = txt.trim().length || 1;
          charCount += len;

          const rPr = firstChild(ch, 'rPr') || firstChild(pPr, 'defRPr');
          const szAttr = getAttr(rPr, 'sz');
          const pt = szAttr ? parseInt(szAttr, 10) / 100 : 16;
          weightedFontSize += pt * len;
          totalWeightPt += len;

          if (getAttr(rPr, 'b') === '1' || getAttr(rPr, 'b') === 'true') boldCount += len;
          if (getAttr(rPr, 'i') === '1' || getAttr(rPr, 'i') === 'true') italicCount += len;
          const uAttr = getAttr(rPr, 'u');
          if (uAttr && uAttr !== 'none') underlineCount += len;

          if (!dominantColor) {
            const solid = firstChild(rPr, 'solidFill');
            const c = resolveColorNode(solid, theme, clrMap);
            if (c) dominantColor = hexWithAlpha(c);
          }
          if (!dominantFont) {
            const lat = firstChild(rPr, 'latin') || firstChild(rPr, 'cs') || firstChild(rPr, 'ea');
            const tf = mapFontName(getAttr(lat, 'typeface'), theme);
            if (tf) dominantFont = tf;
          }
        }
      }
      if (line.trim()) {
        lines.push(`${prefix}${line}`);
      } else if (lines.length > 0 && lines.length < paragraphs.length) {
        lines.push('');
      }
    }

    const text = lines.join('\n').trim();
    if (!text) return null;

    const avgPt = totalWeightPt > 0 ? weightedFontSize / totalWeightPt : 16;
    const scaledPx = Math.round(clamp(avgPt * canvasPxScale, 9, 88));
    const hasArabic = /[\u0600-\u06FF]/.test(text);

    return {
      text,
      fontSize: scaledPx,
      fontFamily: dominantFont || theme.minorFont,
      fontWeight: (boldCount / Math.max(1, charCount) > 0.5 ? '700' : '400') as '400' | '700',
      textItalic: italicCount / Math.max(1, charCount) > 0.5,
      textUnderline: underlineCount / Math.max(1, charCount) > 0.5,
      textColor: dominantColor || (defaultDarkBg ? '#FFFFFF' : '#0F172A'),
      align: firstAlign || (hasArabic || firstRtl ? 'right' : isShape ? 'center' : 'left'),
      valign,
      dir: (hasArabic || firstRtl ? 'rtl' : 'ltr') as 'ltr' | 'rtl',
    };
  };

  const extractBorder = (
    spPr: Element | null,
    theme: ThemeData,
    clrMap: Record<string, string>
  ): { borderWidth?: number; borderColor?: string; borderStyle?: 'solid' | 'dashed' | 'dotted' } => {
    const ln = firstChild(spPr, 'ln');
    if (!ln || firstChild(ln, 'noFill')) return {};
    const solid = firstChild(ln, 'solidFill');
    const c = resolveColorNode(solid, theme, clrMap);
    if (!c) return {};
    const wEmu = parseInt(getAttr(ln, 'w') || '12700', 10);
    const widthPx = round2(clamp(wEmu / 12700, 0.75, 12));
    const dash = getAttr(firstChild(ln, 'prstDash'), 'val');
    const borderStyle: 'solid' | 'dashed' | 'dotted' =
      dash === 'sysDot' || dash === 'dot'
        ? 'dotted'
        : dash && dash !== 'solid'
        ? 'dashed'
        : 'solid';
    return {
      borderWidth: widthPx,
      borderColor: hexWithAlpha(c),
      borderStyle,
    };
  };

  const parseChartXml = async (chartPath: string): Promise<SlideChartData | null> => {
    const doc = await loadXml(chartPath);
    if (!doc) return null;
    const plotArea = findDescendant(doc.documentElement, 'plotArea');
    if (!plotArea) return null;
    const chartType = mapChartType(plotArea);
    const titleEl = findDescendant(doc.documentElement, 'title');
    const chartTitle = titleEl
      ? findAllDescendants(titleEl, 't')
          .map((t) => t.textContent || '')
          .join('')
          .trim()
      : 'Chart';

    const serList = findAllDescendants(plotArea, 'ser');
    const labels: string[] = [];
    const seriesList: Array<{ name: string; values: number[]; color?: string }> = [];

    for (let si = 0; si < serList.length; si++) {
      const ser = serList[si];
      const txEl = firstChild(ser, 'tx');
      const serName = txEl
        ? (findDescendant(txEl, 'v')?.textContent || `Series ${si + 1}`).trim()
        : `Series ${si + 1}`;
      const catEl = firstChild(ser, 'cat') || firstChild(ser, 'xVal');
      if (si === 0 && catEl) {
        const pts = findAllDescendants(catEl, 'pt');
        pts.forEach((pt) => {
          const v = firstChild(pt, 'v')?.textContent || '';
          labels.push(v);
        });
      }
      const valEl = firstChild(ser, 'val') || firstChild(ser, 'yVal');
      const values: number[] = [];
      if (valEl) {
        const pts = findAllDescendants(valEl, 'pt');
        pts.forEach((pt) => {
          const v = parseFloat(firstChild(pt, 'v')?.textContent || '0');
          values.push(Number.isFinite(v) ? v : 0);
        });
      }
      if (values.length > 0) {
        seriesList.push({ name: serName, values });
      }
    }

    if (seriesList.length === 0) return null;
    const count = seriesList[0].values.length;
    const safeLabels =
      labels.length === count
        ? labels
        : Array.from({ length: count }, (_, idx) => labels[idx] || `Item ${idx + 1}`);

    return {
      title: chartTitle || 'Imported Chart',
      seriesName: seriesList[0].name,
      chartType,
      labels: safeLabels,
      values: seriesList[0].values,
      series: seriesList.length > 1 ? seriesList : undefined,
    };
  };

  // Recursive shape tree walker
  const parseSpTree = async (
    spTree: Element | null,
    rels: RelsMap,
    theme: ThemeData,
    clrMap: Record<string, string>,
    phMaps: PlaceholderMap[],
    idPrefix: string,
    zStart: number,
    isMasterOrLayout: boolean,
    defaultDarkBg: boolean,
    parent?: { x: number; y: number; w: number; h: number; chX: number; chY: number; chW: number; chH: number; rot: number }
  ): Promise<{ elements: SlideElement[]; titleCandidate?: string; nextZ: number }> => {
    const elements: SlideElement[] = [];
    let z = zStart;
    let titleCandidate: string | undefined;
    if (!spTree) return { elements, nextZ: z };

    for (const node of directChildren(spTree)) {
      const tag = node.localName;

      // Group shape (recursive coordinate transform)
      if (tag === 'grpSp') {
        const grpPr = firstChild(node, 'grpSpPr');
        const xfrm = firstChild(grpPr, 'xfrm');
        const box = parseTransform(xfrm);
        const chOff = firstChild(xfrm, 'chOff');
        const chExt = firstChild(xfrm, 'chExt');
        if (box && chOff && chExt) {
          const mapped = mapBoxToPct(box, parent);
          const chX = parseInt(getAttr(chOff, 'x') || '0', 10);
          const chY = parseInt(getAttr(chOff, 'y') || '0', 10);
          const chW = parseInt(getAttr(chExt, 'cx') || String(box.w), 10);
          const chH = parseInt(getAttr(chExt, 'cy') || String(box.h), 10);
          const sub = await parseSpTree(
            node,
            rels,
            theme,
            clrMap,
            phMaps,
            `${idPrefix}-g${z}`,
            z,
            isMasterOrLayout,
            defaultDarkBg,
            { x: mapped.absX, y: mapped.absY, w: mapped.absW, h: mapped.absH, chX, chY, chW, chH, rot: mapped.rot }
          );
          elements.push(...sub.elements);
          z = sub.nextZ;
          if (!titleCandidate && sub.titleCandidate) titleCandidate = sub.titleCandidate;
        }
        continue;
      }

      // Shape or textbox
      if (tag === 'sp') {
        const nvSpPr = firstChild(node, 'nvSpPr');
        const nvPr = firstChild(nvSpPr, 'nvPr');
        const ph = nvPr ? firstChild(nvPr, 'ph') : null;
        // Skip master/layout placeholder prompt boxes ("Click to add title")
        if (isMasterOrLayout && ph) continue;

        const spPr = firstChild(node, 'spPr');
        let box = parseTransform(firstChild(spPr, 'xfrm'));
        if (!box && ph) box = lookupPlaceholder(ph, ...phMaps);
        if (!box) continue;

        const prstGeom = firstChild(spPr, 'prstGeom');
        const prst = getAttr(prstGeom, 'prst');
        const border = extractBorder(spPr, theme, clrMap);

        // Horizontal or vertical straight line encoded as <p:sp> with prst="line" and 0 height or 0 width
        if (prst === 'line' || prst === 'straightConnector1') {
          const mappedLn = mapBoxToPct(box, parent);
          const isVertical = mappedLn.h > mappedLn.w * 2;
          elements.push({
            id: `${idPrefix}-ln-${z}`,
            kind: 'line',
            x: mappedLn.x,
            y: mappedLn.y,
            w: isVertical ? Math.max(0.5, mappedLn.w) : Math.max(2, mappedLn.w),
            h: isVertical ? Math.max(2, mappedLn.h) : Math.max(0.6, mappedLn.h),
            zIndex: z++,
            rotation: mappedLn.rot || undefined,
            flipH: box.flipH || undefined,
            flipV: box.flipV || undefined,
            borderWidth: border.borderWidth || 2,
            borderColor: border.borderColor || '#64748B',
            borderStyle: border.borderStyle || 'solid',
          });
          continue;
        }

        if (box.w <= 0 || box.h <= 0) continue;

        const mapped = mapBoxToPct(box, parent);
        const fill = parseSolidOrGradFill(spPr, theme, clrMap);
        const shapeType = mapPresetShape(prst);
        const hasFill = Boolean((fill.color || fill.gradient) && !fill.isNoFill);
        const hasBorder = Boolean(border.borderWidth && border.borderColor);
        const txBody = firstChild(node, 'txBody');
        const textProps = extractTextProps(txBody, theme, clrMap, hasFill || hasBorder, defaultDarkBg);

        // Skip totally empty invisible shapes
        if (!hasFill && !hasBorder && !textProps) continue;

        const cNvSpPr = firstChild(nvSpPr, 'cNvSpPr');
        const isTxBoxAttr = getAttr(cNvSpPr, 'txBox') === '1';
        const kind: SlideElement['kind'] = !hasFill && !hasBorder && (isTxBoxAttr || !!textProps) ? 'textbox' : 'shape';

        // Corner radius for roundRect
        let borderRadius: number | undefined;
        if (prst === 'roundRect') {
          const gd = findDescendant(prstGeom, 'gd');
          const fmla = getAttr(gd, 'fmla') || '';
          const valMatch = fmla.match(/val\s+(\d+)/);
          borderRadius = valMatch ? clamp(Math.round(parseInt(valMatch[1], 10) / 2500), 4, 36) : 12;
        }

        // Shadow check
        const effectLst = firstChild(spPr, 'effectLst');
        const hasShadow = !!firstChild(effectLst, 'outerShdw');

        if (!titleCandidate && textProps?.text && !isMasterOrLayout) {
          const phType = getAttr(ph, 'type');
          if (phType === 'title' || phType === 'ctrTitle' || !ph) {
            titleCandidate = textProps.text.split('\n')[0].trim();
          }
        }

        elements.push({
          id: `${idPrefix}-sp-${z}`,
          kind,
          shapeType: kind === 'shape' ? shapeType : undefined,
          x: mapped.x,
          y: mapped.y,
          w: mapped.w,
          h: mapped.h,
          zIndex: z++,
          rotation: mapped.rot || undefined,
          flipH: box.flipH || undefined,
          flipV: box.flipV || undefined,
          opacity: fill.opacity !== undefined && fill.opacity < 0.99 ? round2(fill.opacity) : undefined,
          fillColor: fill.isNoFill ? undefined : fill.color,
          gradientBg: fill.gradient,
          borderWidth: border.borderWidth,
          borderColor: border.borderColor,
          borderStyle: border.borderStyle,
          borderRadius,
          shadow: hasShadow || undefined,
          ...(textProps || {}),
        });
        continue;
      }

      // Picture / Image
      if (tag === 'pic') {
        const spPr = firstChild(node, 'spPr');
        const box = parseTransform(firstChild(spPr, 'xfrm'));
        if (!box || box.w <= 0 || box.h <= 0) continue;
        const blipFill = firstChild(node, 'blipFill');
        const blip = firstChild(blipFill, 'blip');
        const rId = getAttr(blip, 'r:embed') || getAttr(blip, 'embed');
        if (!rId || !rels[rId]) continue;
        const imageDataUrl = await loadMediaDataUrl(rels[rId].target);
        if (!imageDataUrl) continue;

        const mapped = mapBoxToPct(box, parent);
        const border = extractBorder(spPr, theme, clrMap);
        const prstGeom = firstChild(spPr, 'prstGeom');
        const prst = getAttr(prstGeom, 'prst');
        const maskShape: SlideElement['maskShape'] =
          prst === 'ellipse' || prst === 'oval'
            ? 'circle'
            : prst === 'roundRect'
            ? 'rounded'
            : 'none';
        const alphaNode = firstChild(blip, 'alphaModFix');
        const amtRaw = alphaNode ? parseInt(getAttr(alphaNode, 'amt') || '100000', 10) : 100000;
        const opacity = amtRaw < 99000 ? round2(clamp(amtRaw / 100000, 0.05, 1)) : undefined;
        const hasShadow = !!firstChild(firstChild(spPr, 'effectLst'), 'outerShdw');

        elements.push({
          id: `${idPrefix}-img-${z}`,
          kind: 'image',
          x: mapped.x,
          y: mapped.y,
          w: mapped.w,
          h: mapped.h,
          zIndex: z++,
          rotation: mapped.rot || undefined,
          flipH: box.flipH || undefined,
          flipV: box.flipV || undefined,
          opacity,
          maskShape,
          imageDataUrl,
          imageFit: 'fill',
          borderWidth: border.borderWidth,
          borderColor: border.borderColor,
          borderStyle: border.borderStyle,
          shadow: hasShadow || undefined,
        });
        continue;
      }

      // Connector / Line
      if (tag === 'cxnSp') {
        const spPr = firstChild(node, 'spPr');
        const box = parseTransform(firstChild(spPr, 'xfrm'));
        if (!box) continue;
        const mapped = mapBoxToPct(box, parent);
        const border = extractBorder(spPr, theme, clrMap);
        const isVertical = mapped.h > mapped.w * 2;
        elements.push({
          id: `${idPrefix}-ln-${z}`,
          kind: 'line',
          x: mapped.x,
          y: mapped.y,
          w: isVertical ? Math.max(0.5, mapped.w) : Math.max(2, mapped.w),
          h: isVertical ? Math.max(2, mapped.h) : Math.max(0.5, mapped.h),
          zIndex: z++,
          rotation: mapped.rot || undefined,
          flipH: box.flipH || undefined,
          flipV: box.flipV || undefined,
          borderWidth: border.borderWidth || 2,
          borderColor: border.borderColor || '#64748B',
          borderStyle: border.borderStyle || 'solid',
        });
        continue;
      }

      // GraphicFrame (Tables & Charts)
      if (tag === 'graphicFrame') {
        const box = parseTransform(firstChild(node, 'xfrm'));
        if (!box || box.w <= 0 || box.h <= 0) continue;
        const mapped = mapBoxToPct(box, parent);
        const graphicData = findDescendant(node, 'graphicData');
        if (!graphicData) continue;

        // Table
        const tbl = firstChild(graphicData, 'tbl');
        if (tbl) {
          const tableData: string[][] = [];
          const tableCellColors: string[][] = [];
          const tableCellTextColors: string[][] = [];
          for (const tr of directChildren(tbl, 'tr')) {
            const rowText: string[] = [];
            const rowBg: string[] = [];
            const rowFg: string[] = [];
            for (const tc of directChildren(tr, 'tc')) {
              const txBody = firstChild(tc, 'txBody');
              const tcPr = firstChild(tc, 'tcPr');
              const tp = extractTextProps(txBody, theme, clrMap, false, false);
              const f = parseSolidOrGradFill(tcPr, theme, clrMap);
              rowText.push(tp?.text || '');
              rowBg.push(f.color || '');
              rowFg.push(tp?.textColor || '');
            }
            if (rowText.length) {
              tableData.push(rowText);
              tableCellColors.push(rowBg);
              tableCellTextColors.push(rowFg);
            }
          }
          if (tableData.length) {
            elements.push({
              id: `${idPrefix}-tbl-${z}`,
              kind: 'table',
              x: mapped.x,
              y: mapped.y,
              w: mapped.w,
              h: mapped.h,
              zIndex: z++,
              tableData,
              tableCellColors,
              tableCellTextColors,
              fontSize: 12,
            });
          }
          continue;
        }

        // Chart
        const chartRef = firstChild(graphicData, 'chart');
        if (chartRef) {
          const rId = getAttr(chartRef, 'r:id') || getAttr(chartRef, 'id');
          if (rId && rels[rId]) {
            const chartData = await parseChartXml(rels[rId].target);
            if (chartData) {
              elements.push({
                id: `${idPrefix}-ch-${z}`,
                kind: 'chart',
                x: mapped.x,
                y: mapped.y,
                w: mapped.w,
                h: mapped.h,
                zIndex: z++,
                chartData,
              });
            }
          }
        }
      }
    }

    return { elements, titleCandidate, nextZ: z };
  };

  // Helper to check if a color string is dark
  const isHexDark = (colorStr?: string): boolean => {
    if (!colorStr) return false;
    const match = colorStr.match(/#([0-9a-fA-F]{3,6})/);
    if (!match) return false;
    const [r, g, b] = hexToRgb(match[1]);
    return (r * 299 + g * 587 + b * 114) / 1000 < 128;
  };

  // 3. Parse every slide faithfully
  const slides: SlideItem[] = [];
  let deckHasArabic = false;

  for (let i = 0; i < slideFiles.length; i++) {
    const slidePath = slideFiles[i];
    const slideDoc = await loadXml(slidePath);
    if (!slideDoc) continue;
    const slideRels = await loadRels(slidePath);

    // Find linked slideLayout and slideMaster
    const layoutRel = Object.values(slideRels).find((r) => r.type.includes('/slideLayout'));
    const layoutPath = layoutRel?.target || '';
    const layoutDoc = layoutPath ? await loadXml(layoutPath) : null;
    const layoutRels = layoutPath ? await loadRels(layoutPath) : {};

    const masterRel = Object.values(layoutRels).find((r) => r.type.includes('/slideMaster'));
    const masterPath = masterRel?.target || '';
    const masterDoc = masterPath ? await loadXml(masterPath) : null;
    const masterRels = masterPath ? await loadRels(masterPath) : {};

    const themeRel = Object.values(masterRels).find((r) => r.type.includes('/theme'));
    const theme = themeRel ? await parseTheme(themeRel.target) : defaultTheme;
    const clrMap = parseClrMap(masterDoc);

    // Background precedence: slide -> layout -> master -> white
    const slideBg = await extractBackground(slideDoc, slideRels, theme, clrMap);
    const layoutBg =
      !slideBg.color && !slideBg.gradient && !slideBg.image
        ? await extractBackground(layoutDoc, layoutRels, theme, clrMap)
        : {};
    const masterBg =
      !slideBg.color && !slideBg.gradient && !slideBg.image && !layoutBg.color && !layoutBg.gradient && !layoutBg.image
        ? await extractBackground(masterDoc, masterRels, theme, clrMap)
        : {};

    const customBgImage = slideBg.image || layoutBg.image || masterBg.image;
    const customBgGradient = slideBg.gradient || layoutBg.gradient || masterBg.gradient;
    const customBgColor = slideBg.color || layoutBg.color || masterBg.color || '#FFFFFF';
    const darkBg = isHexDark(customBgColor) || isHexDark(customBgGradient);

    const layoutPh = parsePlaceholders(layoutDoc);
    const masterPh = parsePlaceholders(masterDoc);
    const phMaps = [layoutPh, masterPh];

    const showMasterSp = getAttr(slideDoc.documentElement, 'showMasterSp') !== '0';
    const elements: SlideElement[] = [];
    let z = 1;

    // Master non-placeholder decorative elements (logos, accent bars, footers)
    if (showMasterSp && masterDoc) {
      const mTree = firstChild(findDescendant(masterDoc.documentElement, 'cSld'), 'spTree');
      const mRes = await parseSpTree(mTree, masterRels, theme, clrMap, phMaps, `s${i + 1}-m`, z, true, darkBg);
      elements.push(...mRes.elements);
      z = mRes.nextZ;
    }

    // Layout non-placeholder decorative elements
    if (showMasterSp && layoutDoc) {
      const lTree = firstChild(findDescendant(layoutDoc.documentElement, 'cSld'), 'spTree');
      const lRes = await parseSpTree(lTree, layoutRels, theme, clrMap, phMaps, `s${i + 1}-l`, z, true, darkBg);
      elements.push(...lRes.elements);
      z = lRes.nextZ;
    }

    // Slide elements
    const sTree = firstChild(findDescendant(slideDoc.documentElement, 'cSld'), 'spTree');
    const sRes = await parseSpTree(sTree, slideRels, theme, clrMap, phMaps, `s${i + 1}`, z, false, darkBg);
    elements.push(...sRes.elements);

    // Speaker notes (skip slide-number placeholder field)
    let notes = '';
    const notesRel = Object.values(slideRels).find((r) => r.type.includes('/notesSlide'));
    if (notesRel) {
      const notesDoc = await loadXml(notesRel.target);
      if (notesDoc) {
        const noteSpList = findAllDescendants(notesDoc.documentElement, 'sp');
        const noteParts: string[] = [];
        for (const nsp of noteSpList) {
          const nph = findDescendant(nsp, 'ph');
          if (getAttr(nph, 'type') === 'sldNum' || getAttr(nph, 'type') === 'sldImg') continue;
          const tNodes = findAllDescendants(nsp, 't');
          for (const tn of tNodes) {
            if (tn.textContent?.trim()) noteParts.push(tn.textContent.trim());
          }
        }
        notes = noteParts.join(' ').replace(/\s+/g, ' ').trim();
      }
    }

    const slideTitle = sRes.titleCandidate || `Slide ${i + 1}`;
    const slideTextAll = elements.map((e) => e.text || '').join(' ');
    if (/[\u0600-\u06FF]/.test(slideTextAll)) deckHasArabic = true;

    slides.push({
      id: `imported-slide-${i + 1}-${Date.now()}`,
      layout: 'blank',
      title: slideTitle,
      customBgColor,
      customBgGradient,
      customBgImage,
      elements,
      notes,
    });
  }

  return {
    theme: 'smartoffice-signature',
    presetId: 'smartoffice-signature',
    direction: deckHasArabic ? 'rtl' : 'ltr',
    aspectRatio,
    slides: slides.length
      ? slides
      : [{ id: 's1', layout: 'title', title: '', subtitle: '', notes: '' }],
  };
}
