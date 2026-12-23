import {
  PDFDocument,
  PDFName,
  PDFString,
  StandardFonts,
  rgb,
  degrees,
  PDFTextField,
  PDFCheckBox,
  PDFDropdown,
  PDFRadioGroup,
} from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import type { PdfPageObject, PdfWatermarkItem } from '../types/office';

// ---------- Binary Helpers ----------
export function base64ToUint8Array(base64: string): Uint8Array {
  const clean = base64.includes(',') ? base64.split(',')[1] : base64;
  const bin = atob(clean);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes;
}

export function uint8ArrayToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

export function dataUrlToUint8Array(dataUrl: string): { bytes: Uint8Array; mime: string } {
  const [header, data] = dataUrl.split(',');
  const mimeMatch = header.match(/data:([^;]+)/i);
  return { bytes: base64ToUint8Array(data || ''), mime: mimeMatch ? mimeMatch[1].toLowerCase() : 'image/png' };
}

export function hasNonWinAnsi(text: string): boolean {
  // Standard pdf-lib Helvetica only encodes basic Latin-1/WinAnsi safely
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code > 255) return true;
  }
  return false;
}

export function hasArabicChars(text: string): boolean {
  return /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/.test(text);
}

function hexToRgb01(hex: string): { r: number; g: number; b: number } {
  const clean = hex.replace('#', '');
  const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean;
  const num = parseInt(full || '0f172a', 16);
  return {
    r: ((num >> 16) & 255) / 255,
    g: ((num >> 8) & 255) / 255,
    b: (num & 255) / 255,
  };
}

// ---------- Canvas Arabic / RTL / Unicode Text Rasterizer ----------
export function renderTextToPngDataUrl(options: {
  text: string;
  fontSize?: number;
  color?: string;
  bgColor?: string;
  borderColor?: string;
  bold?: boolean;
  italic?: boolean;
  paddingX?: number;
  paddingY?: number;
  maxWidthPx?: number;
  align?: 'left' | 'center' | 'right';
  rtl?: boolean;
  opacity?: number;
  scale?: number;
}): { dataUrl: string; widthPt: number; heightPt: number } {
  const scale = options.scale ?? 2.5;
  const fontSize = options.fontSize ?? 14;
  const padX = options.paddingX ?? 10;
  const padY = options.paddingY ?? 6;
  const isRtl = options.rtl ?? hasArabicChars(options.text);
  const weight = options.bold ? 'bold ' : '';
  const style = options.italic ? 'italic ' : '';
  const fontSpec = `${style}${weight}${fontSize * scale}px "Cairo", "Noto Sans Arabic", "Segoe UI", system-ui, -apple-system, sans-serif`;

  const measureCanvas = document.createElement('canvas');
  const mctx = measureCanvas.getContext('2d')!;
  mctx.font = fontSpec;

  const rawLines = options.text.split(/\r?\n/);
  const maxContentW = options.maxWidthPx ? options.maxWidthPx * scale : 0;
  const wrappedLines: string[] = [];

  for (const rawLine of rawLines) {
    if (!maxContentW || mctx.measureText(rawLine).width <= maxContentW) {
      wrappedLines.push(rawLine);
      continue;
    }
    const words = rawLine.split(' ');
    let cur = '';
    for (const w of words) {
      const test = cur ? `${cur} ${w}` : w;
      if (mctx.measureText(test).width > maxContentW && cur) {
        wrappedLines.push(cur);
        cur = w;
      } else {
        cur = test;
      }
    }
    if (cur) wrappedLines.push(cur);
  }

  let widest = 0;
  for (const line of wrappedLines) {
    widest = Math.max(widest, mctx.measureText(line || ' ').width);
  }

  const lineHeight = fontSize * 1.42 * scale;
  const cw = Math.max(16, Math.ceil(widest + padX * 2 * scale));
  const ch = Math.max(16, Math.ceil(wrappedLines.length * lineHeight + padY * 2 * scale));

  const canvas = document.createElement('canvas');
  canvas.width = cw;
  canvas.height = ch;
  const ctx = canvas.getContext('2d')!;
  ctx.save();
  ctx.globalAlpha = options.opacity ?? 1;

  if (options.bgColor) {
    ctx.fillStyle = options.bgColor;
    ctx.beginPath();
    ctx.roundRect(0, 0, cw, ch, 6 * scale);
    ctx.fill();
  }
  if (options.borderColor) {
    ctx.strokeStyle = options.borderColor;
    ctx.lineWidth = 2 * scale;
    ctx.beginPath();
    ctx.roundRect(scale, scale, cw - 2 * scale, ch - 2 * scale, 6 * scale);
    ctx.stroke();
  }

  ctx.font = fontSpec;
  ctx.fillStyle = options.color || '#0F172A';
  ctx.textBaseline = 'middle';
  ctx.direction = isRtl ? 'rtl' : 'ltr';
  const align = options.align ?? (isRtl ? 'right' : 'left');
  ctx.textAlign = align;

  const xPos = align === 'center' ? cw / 2 : align === 'right' ? cw - padX * scale : padX * scale;
  wrappedLines.forEach((line, idx) => {
    const yPos = padY * scale + lineHeight * (idx + 0.5);
    ctx.fillText(line, xPos, yPos);
  });
  ctx.restore();

  return {
    dataUrl: canvas.toDataURL('image/png'),
    widthPt: cw / scale,
    heightPt: ch / scale,
  };
}

// ---------- Blank PDF Factory ----------
export async function createBlankPdfBase64(widthPt = 595.28, heightPt = 841.89, pages = 1): Promise<string> {
  const doc = await PDFDocument.create();
  for (let i = 0; i < Math.max(1, pages); i++) {
    doc.addPage([widthPt, heightPt]);
  }
  const bytes = await doc.save();
  return uint8ArrayToBase64(bytes);
}

// ---------- PDF.js Rendering & Extraction ----------
export async function extractAllPagesText(pdfBase64: string): Promise<{
  pageCount: number;
  pageTexts: string[];
  combinedText: string;
}> {
  const data = base64ToUint8Array(pdfBase64);
  const task = pdfjsLib.getDocument({ data });
  const pdf = await task.promise;
  const pageTexts: string[] = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const text = tc.items
      .map((item) => ('str' in item ? item.str : ''))
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim();
    pageTexts.push(text);
  }
  const combinedText = pageTexts
    .map((t, i) => `--- Page ${i + 1} ---\n${t}`)
    .join('\n\n')
    .trim();
  return { pageCount: pdf.numPages, pageTexts, combinedText };
}

export async function renderPageToDataUrl(
  pdfBase64: string,
  pageNumber: number,
  options?: { scale?: number; format?: 'png' | 'jpeg' | 'webp'; quality?: number }
): Promise<{ dataUrl: string; width: number; height: number }> {
  const data = base64ToUint8Array(pdfBase64);
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const clamped = Math.max(1, Math.min(pdf.numPages, pageNumber));
  const page = await pdf.getPage(clamped);
  const viewport = page.getViewport({ scale: options?.scale ?? 1.5 });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.floor(viewport.width));
  canvas.height = Math.max(1, Math.floor(viewport.height));
  const ctx = canvas.getContext('2d')!;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, canvas, viewport }).promise;
  const fmt = options?.format ?? 'png';
  const mime = fmt === 'jpeg' ? 'image/jpeg' : fmt === 'webp' ? 'image/webp' : 'image/png';
  return {
    dataUrl: canvas.toDataURL(mime, options?.quality ?? 0.9),
    width: canvas.width,
    height: canvas.height,
  };
}

export async function renderAllThumbnails(
  pdfBase64: string,
  scale = 0.25,
  maxPages = 40
): Promise<Array<{ page: number; dataUrl: string; width: number; height: number }>> {
  const data = base64ToUint8Array(pdfBase64);
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const limit = Math.min(pdf.numPages, maxPages);
  const thumbs: Array<{ page: number; dataUrl: string; width: number; height: number }> = [];
  for (let p = 1; p <= limit; p++) {
    const page = await pdf.getPage(p);
    const vp = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(vp.width));
    canvas.height = Math.max(1, Math.floor(vp.height));
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, canvas, viewport: vp }).promise;
    thumbs.push({ page: p, dataUrl: canvas.toDataURL('image/jpeg', 0.72), width: canvas.width, height: canvas.height });
  }
  return thumbs;
}

// ---------- Arabic/RTL-Safe Text, Watermark, Header/Footer, Stamps ----------
export async function embedTextBlockOnPage(
  pdfBase64: string,
  params: {
    pageNumber: number;
    text: string;
    xRatio: number; // 0..1 from left
    yRatio: number; // 0..1 from top
    fontSize?: number;
    color?: string;
    bgColor?: string;
    borderColor?: string;
    bold?: boolean;
    maxWidthPt?: number;
    opacity?: number;
  }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const pages = doc.getPages();
  const page = pages[Math.max(0, Math.min(pages.length - 1, params.pageNumber - 1))];
  const { width, height } = page.getSize();

  const rendered = renderTextToPngDataUrl({
    text: params.text,
    fontSize: params.fontSize ?? 14,
    color: params.color ?? '#0F172A',
    bgColor: params.bgColor,
    borderColor: params.borderColor,
    bold: params.bold,
    maxWidthPx: params.maxWidthPt ?? width * 0.7,
    opacity: params.opacity ?? 1,
  });

  const pngBytes = base64ToUint8Array(rendered.dataUrl);
  const img = await doc.embedPng(pngBytes);
  const x = Math.max(8, Math.min(width - rendered.widthPt - 8, params.xRatio * width));
  const y = Math.max(8, Math.min(height - rendered.heightPt - 8, height - params.yRatio * height - rendered.heightPt));

  page.drawImage(img, { x, y, width: rendered.widthPt, height: rendered.heightPt });
  return uint8ArrayToBase64(await doc.save());
}

export async function embedImageDataUrlOnPage(
  pdfBase64: string,
  params: {
    pageNumber: number;
    dataUrl: string;
    xRatio?: number;
    yRatio?: number;
    widthRatio?: number; // fraction of page width
    opacity?: number;
    rotationDeg?: number;
  }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const pages = doc.getPages();
  const page = pages[Math.max(0, Math.min(pages.length - 1, params.pageNumber - 1))];
  const { width, height } = page.getSize();

  let imageBytes: Uint8Array;
  let mime: string;

  if (params.dataUrl.startsWith('data:image/svg+xml')) {
    // Rasterize SVG to high-DPI PNG via Image + Canvas
    const pngDataUrl = await svgDataUrlToPngDataUrl(params.dataUrl, 1200);
    const parsed = dataUrlToUint8Array(pngDataUrl);
    imageBytes = parsed.bytes;
    mime = 'image/png';
  } else {
    const parsed = dataUrlToUint8Array(params.dataUrl);
    imageBytes = parsed.bytes;
    mime = parsed.mime;
  }

  let embedded;
  if (mime.includes('jpeg') || mime.includes('jpg')) {
    embedded = await doc.embedJpg(imageBytes);
  } else if (mime.includes('png')) {
    embedded = await doc.embedPng(imageBytes);
  } else {
    // Convert WEBP / GIF / BMP to PNG through canvas
    const pngUrl = await rasterImageToPngDataUrl(params.dataUrl);
    embedded = await doc.embedPng(dataUrlToUint8Array(pngUrl).bytes);
  }

  const targetW = Math.min(width * 0.92, Math.max(24, width * (params.widthRatio ?? 0.55)));
  const ratio = embedded.height / Math.max(1, embedded.width);
  const targetH = Math.min(height * 0.85, targetW * ratio);
  const finalW = targetH / Math.max(0.01, ratio);

  const x = Math.max(4, Math.min(width - finalW - 4, (params.xRatio ?? 0.5) * width - finalW / 2));
  const y = Math.max(4, Math.min(height - targetH - 4, height - (params.yRatio ?? 0.5) * height - targetH / 2));

  page.drawImage(embedded, {
    x,
    y,
    width: finalW,
    height: targetH,
    opacity: params.opacity ?? 1,
    rotate: degrees(params.rotationDeg ?? 0),
  });
  return uint8ArrayToBase64(await doc.save());
}

export async function svgDataUrlToPngDataUrl(svgDataUrlOrMarkup: string, targetWidth = 1100): Promise<string> {
  const isMarkup = svgDataUrlOrMarkup.trim().startsWith('<');
  const src = isMarkup
    ? `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgDataUrlOrMarkup)}`
    : svgDataUrlOrMarkup;
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const aspect = (img.height || 400) / Math.max(1, img.width || 600);
      const canvas = document.createElement('canvas');
      canvas.width = targetWidth;
      canvas.height = Math.max(100, Math.round(targetWidth * aspect));
      const ctx = canvas.getContext('2d')!;
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      resolve(canvas.toDataURL('image/png'));
    };
    img.onerror = () => reject(new Error('Failed to rasterize SVG image.'));
    img.src = src;
  });
}

export async function rasterImageToPngDataUrl(dataUrl: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = img.naturalWidth || img.width || 800;
      canvas.height = img.naturalHeight || img.height || 600;
      const ctx = canvas.getContext('2d')!;
      ctx.drawImage(img, 0, 0);
      resolve(canvas.toDataURL('image/png'));
    };
    img.onerror = () => reject(new Error('Failed to decode image file.'));
    img.src = dataUrl;
  });
}

export async function applyWatermarkToAllPages(
  pdfBase64: string,
  text: string,
  options?: { color?: string; opacity?: number; fontSize?: number; angle?: number }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const rendered = renderTextToPngDataUrl({
    text,
    fontSize: options?.fontSize ?? 42,
    bold: true,
    color: options?.color ?? '#64748B',
    opacity: options?.opacity ?? 0.24,
    paddingX: 16,
    paddingY: 10,
  });
  const img = await doc.embedPng(base64ToUint8Array(rendered.dataUrl));
  for (const page of doc.getPages()) {
    const { width, height } = page.getSize();
    const scale = Math.min((width * 0.8) / rendered.widthPt, 1.4);
    const w = rendered.widthPt * scale;
    const h = rendered.heightPt * scale;
    page.drawImage(img, {
      x: width / 2 - w / 2,
      y: height / 2 - h / 2,
      width: w,
      height: h,
      rotate: degrees(options?.angle ?? 28),
      opacity: 1,
    });
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function applyHeaderFooterToAllPages(
  pdfBase64: string,
  params: { header?: string; footer?: string; color?: string; fontSize?: number; showDivider?: boolean }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const pages = doc.getPages();
  const c = hexToRgb01(params.color ?? '#475569');
  const headerImg = params.header?.trim()
    ? await doc.embedPng(
        base64ToUint8Array(
          renderTextToPngDataUrl({
            text: params.header.trim(),
            fontSize: params.fontSize ?? 9,
            color: params.color ?? '#475569',
            paddingX: 4,
            paddingY: 2,
            align: 'center',
          }).dataUrl
        )
      )
    : null;
  const headerSize = params.header?.trim()
    ? renderTextToPngDataUrl({
        text: params.header.trim(),
        fontSize: params.fontSize ?? 9,
        color: params.color ?? '#475569',
        paddingX: 4,
        paddingY: 2,
      })
    : null;

  const footerImg = params.footer?.trim()
    ? await doc.embedPng(
        base64ToUint8Array(
          renderTextToPngDataUrl({
            text: params.footer.trim(),
            fontSize: params.fontSize ?? 9,
            color: params.color ?? '#475569',
            paddingX: 4,
            paddingY: 2,
            align: 'center',
          }).dataUrl
        )
      )
    : null;
  const footerSize = params.footer?.trim()
    ? renderTextToPngDataUrl({
        text: params.footer.trim(),
        fontSize: params.fontSize ?? 9,
        color: params.color ?? '#475569',
        paddingX: 4,
        paddingY: 2,
      })
    : null;

  for (const page of pages) {
    const { width, height } = page.getSize();
    if (headerImg && headerSize) {
      page.drawImage(headerImg, {
        x: Math.max(12, width / 2 - headerSize.widthPt / 2),
        y: height - headerSize.heightPt - 14,
        width: Math.min(width - 24, headerSize.widthPt),
        height: headerSize.heightPt,
      });
      if (params.showDivider) {
        page.drawLine({
          start: { x: 28, y: height - 34 },
          end: { x: width - 28, y: height - 34 },
          thickness: 0.5,
          color: rgb(c.r, c.g, c.b),
          opacity: 0.35,
        });
      }
    }
    if (footerImg && footerSize) {
      page.drawImage(footerImg, {
        x: Math.max(12, width / 2 - footerSize.widthPt / 2),
        y: 12,
        width: Math.min(width - 24, footerSize.widthPt),
        height: footerSize.heightPt,
      });
      if (params.showDivider) {
        page.drawLine({
          start: { x: 28, y: 32 },
          end: { x: width - 28, y: 32 },
          thickness: 0.5,
          color: rgb(c.r, c.g, c.b),
          opacity: 0.35,
        });
      }
    }
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function applyPageNumbers(
  pdfBase64: string,
  options?: {
    format?: 'plain' | 'short' | 'full' | 'ar';
    position?: 'bottom-center' | 'bottom-right' | 'top-right';
    startNumber?: number;
  }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const pages = doc.getPages();
  const total = pages.length;
  const pos = options?.position ?? 'bottom-center';
  const start = options?.startNumber ?? 1;

  for (let i = 0; i < total; i++) {
    const page = pages[i];
    const { width, height } = page.getSize();
    const num = start + i;
    const label =
      options?.format === 'plain'
        ? `${num}`
        : options?.format === 'ar'
          ? `صفحة ${num} من ${start + total - 1}`
          : options?.format === 'full'
            ? `Page ${num} of ${start + total - 1}`
            : `${num} / ${start + total - 1}`;

    if (options?.format === 'ar' || hasNonWinAnsi(label)) {
      const r = renderTextToPngDataUrl({ text: label, fontSize: 9, color: '#475569', paddingX: 4, paddingY: 2 });
      const img = await doc.embedPng(base64ToUint8Array(r.dataUrl));
      const x = pos === 'bottom-center' ? width / 2 - r.widthPt / 2 : width - r.widthPt - 28;
      const y = pos === 'top-right' ? height - r.heightPt - 14 : 14;
      page.drawImage(img, { x, y, width: r.widthPt, height: r.heightPt });
    } else {
      const tw = font.widthOfTextAtSize(label, 9);
      const x = pos === 'bottom-center' ? width / 2 - tw / 2 : width - tw - 28;
      const y = pos === 'top-right' ? height - 24 : 18;
      page.drawText(label, { x, y, size: 9, font, color: rgb(0.32, 0.36, 0.44) });
    }
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function applyPageBorderAndBackground(
  pdfBase64: string,
  options: { borderColor?: string; borderWidth?: number; marginPt?: number; tintColor?: string; tintOpacity?: number }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const m = options.marginPt ?? 22;
  for (const page of doc.getPages()) {
    const { width, height } = page.getSize();
    if (options.tintColor) {
      const tc = hexToRgb01(options.tintColor);
      page.drawRectangle({
        x: 0,
        y: 0,
        width,
        height,
        color: rgb(tc.r, tc.g, tc.b),
        opacity: options.tintOpacity ?? 0.08,
      });
    }
    if (options.borderColor) {
      const bc = hexToRgb01(options.borderColor);
      page.drawRectangle({
        x: m,
        y: m,
        width: Math.max(10, width - 2 * m),
        height: Math.max(10, height - 2 * m),
        borderColor: rgb(bc.r, bc.g, bc.b),
        borderWidth: options.borderWidth ?? 1.5,
        opacity: 0.9,
      });
    }
  }
  return uint8ArrayToBase64(await doc.save());
}

// ---------- Page Organization ----------
export const PAGE_SIZE_PRESETS: Record<string, { label: string; w: number; h: number }> = {
  'a4-portrait': { label: 'A4 Portrait', w: 595.28, h: 841.89 },
  'a4-landscape': { label: 'A4 Landscape', w: 841.89, h: 595.28 },
  'a3-portrait': { label: 'A3 Portrait', w: 841.89, h: 1190.55 },
  'a5-portrait': { label: 'A5 Portrait', w: 419.53, h: 595.28 },
  'letter-portrait': { label: 'US Letter', w: 612, h: 792 },
  'letter-landscape': { label: 'US Letter Landscape', w: 792, h: 612 },
  'slide-16x9': { label: 'Presentation 16:9', w: 960, h: 540 },
};

export async function reorderPdfPage(pdfBase64: string, fromIndex: number, toIndex: number): Promise<string> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = src.getPageCount();
  if (fromIndex < 0 || fromIndex >= total || toIndex < 0 || toIndex >= total || fromIndex === toIndex) {
    return pdfBase64;
  }
  const order = Array.from({ length: total }, (_, i) => i);
  const [moved] = order.splice(fromIndex, 1);
  order.splice(toIndex, 0, moved);
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, order);
  copied.forEach((p) => out.addPage(p));
  return uint8ArrayToBase64(await out.save());
}

export async function cropAllPagesByMargin(pdfBase64: string, marginPt: number): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const m = Math.max(0, Math.min(120, marginPt));
  for (const page of doc.getPages()) {
    const { width, height } = page.getSize();
    if (width > m * 2 + 40 && height > m * 2 + 40) {
      page.setCropBox(m, m, width - 2 * m, height - 2 * m);
    }
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function resizePdfPages(pdfBase64: string, presetKey: string): Promise<string> {
  const preset = PAGE_SIZE_PRESETS[presetKey];
  if (!preset) return pdfBase64;
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const out = await PDFDocument.create();
  const pages = src.getPages();
  for (let i = 0; i < pages.length; i++) {
    const target = out.addPage([preset.w, preset.h]);
    if (!pages[i].node.Contents()) {
      continue;
    }
    const [embedded] = await out.embedPages([pages[i]]);
    const scale = Math.min(preset.w / embedded.width, preset.h / embedded.height);
    const drawW = embedded.width * scale;
    const drawH = embedded.height * scale;
    target.drawPage(embedded, {
      x: (preset.w - drawW) / 2,
      y: (preset.h - drawH) / 2,
      width: drawW,
      height: drawH,
    });
  }
  return uint8ArrayToBase64(await out.save());
}

export async function extractPageIndices(pdfBase64: string, pageNumbers1Based: number[]): Promise<string> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = src.getPageCount();
  const valid = pageNumbers1Based
    .map((n) => n - 1)
    .filter((i) => i >= 0 && i < total);
  if (!valid.length) throw new Error('No valid pages specified to extract.');
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, valid);
  copied.forEach((p) => out.addPage(p));
  return uint8ArrayToBase64(await out.save());
}

export async function mergeMultiplePdfs(pdfBase64List: string[]): Promise<string> {
  const out = await PDFDocument.create();
  for (const b64 of pdfBase64List) {
    const src = await PDFDocument.load(base64ToUint8Array(b64), { ignoreEncryption: true });
    const copied = await out.copyPages(src, src.getPageIndices());
    copied.forEach((p) => out.addPage(p));
  }
  return uint8ArrayToBase64(await out.save());
}

export function parsePageRange(rangeText: string, totalPages: number): number[] {
  const result: number[] = [];
  for (const token of rangeText.split(',')) {
    const clean = token.trim();
    if (!clean) continue;
    if (clean.includes('-')) {
      const [a, b] = clean.split('-').map((n) => parseInt(n.trim(), 10));
      if (!Number.isNaN(a) && !Number.isNaN(b)) {
        const start = Math.max(1, Math.min(a, b));
        const end = Math.min(totalPages, Math.max(a, b));
        for (let i = start; i <= end; i++) result.push(i);
      }
    } else {
      const n = parseInt(clean, 10);
      if (!Number.isNaN(n) && n >= 1 && n <= totalPages) result.push(n);
    }
  }
  return Array.from(new Set(result)).sort((a, b) => a - b);
}

// ---------- Compression & Repair ----------
export type CompressionPreset = 'streams-only' | 'balanced' | 'compact' | 'print';

export async function compressPdf(
  pdfBase64: string,
  preset: CompressionPreset
): Promise<{ pdfBase64: string; beforeBytes: number; afterBytes: number; ratioPct: number; method: string }> {
  const origBytes = base64ToUint8Array(pdfBase64);
  if (preset === 'streams-only') {
    const doc = await PDFDocument.load(origBytes, { ignoreEncryption: true });
    const saved = await doc.save({ useObjectStreams: true });
    const ratioPct = origBytes.length ? Math.round(((origBytes.length - saved.length) / origBytes.length) * 100) : 0;
    return {
      pdfBase64: uint8ArrayToBase64(saved),
      beforeBytes: origBytes.length,
      afterBytes: saved.length,
      ratioPct,
      method: 'Object Stream Packing (Lossless text/vectors)',
    };
  }

  const config =
    preset === 'compact'
      ? { scale: 1.0, quality: 0.58, label: 'Compact JPEG Rasterization (1.0x, q=0.58)' }
      : preset === 'balanced'
        ? { scale: 1.35, quality: 0.72, label: 'Balanced JPEG Rasterization (1.35x, q=0.72)' }
        : { scale: 1.85, quality: 0.88, label: 'Print JPEG Rasterization (1.85x, q=0.88)' };

  const pdf = await pdfjsLib.getDocument({ data: origBytes }).promise;
  const out = await PDFDocument.create();
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const vp1 = page.getViewport({ scale: 1.0 });
    const vp = page.getViewport({ scale: config.scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(vp.width));
    canvas.height = Math.max(1, Math.floor(vp.height));
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, canvas, viewport: vp }).promise;
    const jpgUrl = canvas.toDataURL('image/jpeg', config.quality);
    const jpg = await out.embedJpg(base64ToUint8Array(jpgUrl));
    const newPage = out.addPage([vp1.width, vp1.height]);
    newPage.drawImage(jpg, { x: 0, y: 0, width: vp1.width, height: vp1.height });
  }
  const saved = await out.save({ useObjectStreams: true });
  const ratioPct = origBytes.length ? Math.round(((origBytes.length - saved.length) / origBytes.length) * 100) : 0;
  return {
    pdfBase64: uint8ArrayToBase64(saved),
    beforeBytes: origBytes.length,
    afterBytes: saved.length,
    ratioPct,
    method: config.label,
  };
}

export async function repairPdf(pdfBase64: string): Promise<{ pdfBase64: string; pageCount: number; message: string }> {
  const raw = base64ToUint8Array(pdfBase64);
  const src = await PDFDocument.load(raw, {
    ignoreEncryption: true,
    throwOnInvalidObject: false,
    updateMetadata: false,
  });
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, src.getPageIndices());
  copied.forEach((p) => out.addPage(p));
  out.setTitle(src.getTitle() || 'Repaired Document');
  out.setProducer('Smart PDF AI Repair Engine');
  const saved = await out.save({ useObjectStreams: true });
  return {
    pdfBase64: uint8ArrayToBase64(saved),
    pageCount: out.getPageCount(),
    message: `Rebuilt xref and ${out.getPageCount()} page stream(s) cleanly.`,
  };
}

// ---------- Interactive AcroForm Engine ----------
export interface FormFieldInfo {
  name: string;
  type: 'text' | 'checkbox' | 'dropdown' | 'radio' | 'other';
  value: string;
  options?: string[];
}

export async function readPdfFormFields(pdfBase64: string): Promise<FormFieldInfo[]> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const form = doc.getForm();
  const fields = form.getFields();
  return fields.map((f) => {
    const name = f.getName();
    if (f instanceof PDFTextField) {
      return { name, type: 'text', value: f.getText() || '' };
    }
    if (f instanceof PDFCheckBox) {
      return { name, type: 'checkbox', value: f.isChecked() ? 'true' : 'false' };
    }
    if (f instanceof PDFDropdown) {
      return { name, type: 'dropdown', value: (f.getSelected() || [])[0] || '', options: f.getOptions() };
    }
    if (f instanceof PDFRadioGroup) {
      return { name, type: 'radio', value: f.getSelected() || '', options: f.getOptions() };
    }
    return { name, type: 'other', value: '' };
  });
}

export async function createAcroFormField(
  pdfBase64: string,
  params: {
    pageNumber: number;
    fieldName: string;
    fieldType: 'text' | 'checkbox' | 'dropdown' | 'radio';
    options?: string[];
    x?: number;
    y?: number;
    width?: number;
  }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const pages = doc.getPages();
  const page = pages[Math.max(0, Math.min(pages.length - 1, params.pageNumber - 1))];
  const { height } = page.getSize();
  const form = doc.getForm();
  const safeName = params.fieldName.trim().replace(/\s+/g, '_') || `Field_${Date.now().toString().slice(-4)}`;
  const font = await doc.embedFont(StandardFonts.Helvetica);

  const x = params.x ?? 48;
  const y = params.y ?? Math.max(80, height - 160 - form.getFields().length * 36);
  const w = params.width ?? 220;

  if (!hasNonWinAnsi(params.fieldName)) {
    page.drawText(`${params.fieldName}:`, { x, y: y + 24, size: 10, font, color: rgb(0.15, 0.2, 0.3) });
  } else {
    const r = renderTextToPngDataUrl({ text: `${params.fieldName}:`, fontSize: 10, color: '#1E293B', paddingX: 2, paddingY: 1 });
    const img = await doc.embedPng(base64ToUint8Array(r.dataUrl));
    page.drawImage(img, { x, y: y + 22, width: r.widthPt, height: r.heightPt });
  }

  if (params.fieldType === 'checkbox') {
    const cb = form.createCheckBox(safeName);
    cb.addToPage(page, { x, y, width: 18, height: 18, borderColor: rgb(0.2, 0.35, 0.65), borderWidth: 1 });
  } else if (params.fieldType === 'dropdown') {
    const dd = form.createDropdown(safeName);
    const opts = (params.options && params.options.length ? params.options : ['Option A', 'Option B', 'Option C']).map((o) =>
      o.trim()
    );
    dd.setOptions(opts);
    dd.select(opts[0]);
    dd.addToPage(page, { x, y, width: w, height: 22, borderColor: rgb(0.2, 0.35, 0.65), borderWidth: 1 });
  } else if (params.fieldType === 'radio') {
    const rg = form.createRadioGroup(safeName);
    const opts = (params.options && params.options.length ? params.options : ['Yes', 'No']).slice(0, 4);
    opts.forEach((opt, idx) => {
      rg.addOptionToPage(opt.trim(), page, {
        x: x + idx * 72,
        y,
        width: 16,
        height: 16,
        borderColor: rgb(0.2, 0.35, 0.65),
        borderWidth: 1,
      });
      if (!hasNonWinAnsi(opt)) {
        page.drawText(opt.trim(), { x: x + idx * 72 + 20, y: y + 3, size: 9, font, color: rgb(0.2, 0.25, 0.35) });
      }
    });
  } else {
    const tf = form.createTextField(safeName);
    tf.setText('');
    tf.addToPage(page, { x, y, width: w, height: 22, borderColor: rgb(0.2, 0.35, 0.65), borderWidth: 1 });
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function fillPdfFormFields(pdfBase64: string, values: Record<string, string>, flatten = false): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const form = doc.getForm();
  for (const field of form.getFields()) {
    const name = field.getName();
    if (!(name in values)) continue;
    const val = values[name];
    if (field instanceof PDFTextField) {
      field.setText(val);
    } else if (field instanceof PDFCheckBox) {
      if (val === 'true' || val === '1' || val.toLowerCase() === 'yes') field.check();
      else field.uncheck();
    } else if (field instanceof PDFDropdown) {
      if (field.getOptions().includes(val)) field.select(val);
    } else if (field instanceof PDFRadioGroup) {
      if (field.getOptions().includes(val)) field.select(val);
    }
  }
  if (flatten) {
    form.flatten();
  }
  return uint8ArrayToBase64(await doc.save());
}

export function exportFormFieldsToXlsxBlob(fields: FormFieldInfo[]): Blob {
  const rows = fields.map((f) => ({ Field: f.name, Type: f.type, Value: f.value, Options: (f.options || []).join(' | ') }));
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'FormFields');
  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

export function exportFormFieldsToCsvBlob(fields: FormFieldInfo[]): Blob {
  const header = ['Field', 'Type', 'Value', 'Options'];
  const rows = fields.map((f) => [f.name, f.type, f.value, (f.options || []).join(' | ')]);
  const csv = '\uFEFF' + [header, ...rows].map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(',')).join('\r\n');
  return new Blob([csv], { type: 'text/csv;charset=utf-8' });
}

export async function replacePdfPageWithPdf(
  pdfBase64: string,
  targetPageNumber1Based: number,
  replacementPdfBase64: string
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const repl = await PDFDocument.load(base64ToUint8Array(replacementPdfBase64), { ignoreEncryption: true });
  if (repl.getPageCount() === 0) throw new Error('Replacement PDF contains no pages.');
  const idx = Math.max(0, Math.min(doc.getPageCount() - 1, targetPageNumber1Based - 1));
  const [copied] = await doc.copyPages(repl, [0]);
  doc.insertPage(idx, copied);
  doc.removePage(idx + 1);
  return uint8ArrayToBase64(await doc.save());
}

export async function enhanceScannedPage(
  pdfBase64: string,
  pageNumber1Based: number,
  options?: { grayscale?: boolean; contrast?: number }
): Promise<string> {
  const rendered = await renderPageToDataUrl(pdfBase64, pageNumber1Based, { scale: 1.85, format: 'png' });
  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error('Failed to load rendered page image.'));
    el.src = rendered.dataUrl;
  });
  const canvas = document.createElement('canvas');
  canvas.width = img.width;
  canvas.height = img.height;
  const ctx = canvas.getContext('2d')!;
  const gray = options?.grayscale !== false;
  const contrast = options?.contrast ?? 1.28;
  ctx.filter = `${gray ? 'grayscale(1) ' : ''}contrast(${contrast}) brightness(1.06)`;
  ctx.drawImage(img, 0, 0);
  const enhancedJpg = canvas.toDataURL('image/jpeg', 0.9);

  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const idx = Math.max(0, Math.min(doc.getPageCount() - 1, pageNumber1Based - 1));
  const { width, height } = doc.getPage(idx).getSize();
  const embedded = await doc.embedJpg(base64ToUint8Array(enhancedJpg));
  const newPage = doc.insertPage(idx, [width, height]);
  newPage.drawImage(embedded, { x: 0, y: 0, width, height });
  doc.removePage(idx + 1);
  return uint8ArrayToBase64(await doc.save());
}

// ---------- Compare Two PDFs ----------
export interface PdfDiffItem {
  page: number;
  status: 'same' | 'modified' | 'added' | 'removed';
  summary: string;
  onlyInA: string[];
  onlyInB: string[];
}

export async function compareTwoPdfs(pdfABase64: string, pdfBBase64: string): Promise<PdfDiffItem[]> {
  const [a, b] = await Promise.all([extractAllPagesText(pdfABase64), extractAllPagesText(pdfBBase64)]);
  const maxP = Math.max(a.pageCount, b.pageCount);
  const diffs: PdfDiffItem[] = [];

  for (let i = 0; i < maxP; i++) {
    const tA = a.pageTexts[i] ?? '';
    const tB = b.pageTexts[i] ?? '';
    if (i >= a.pageCount) {
      diffs.push({ page: i + 1, status: 'added', summary: 'Page exists only in Document B', onlyInA: [], onlyInB: [tB.slice(0, 140)] });
    } else if (i >= b.pageCount) {
      diffs.push({ page: i + 1, status: 'removed', summary: 'Page exists only in Document A', onlyInA: [tA.slice(0, 140)], onlyInB: [] });
    } else if (tA === tB) {
      diffs.push({ page: i + 1, status: 'same', summary: 'Identical extracted text', onlyInA: [], onlyInB: [] });
    } else {
      const wordsA = new Set(tA.split(/\s+/).filter(Boolean));
      const wordsB = new Set(tB.split(/\s+/).filter(Boolean));
      const onlyInA = Array.from(wordsA).filter((w) => !wordsB.has(w)).slice(0, 18);
      const onlyInB = Array.from(wordsB).filter((w) => !wordsA.has(w)).slice(0, 18);
      diffs.push({
        page: i + 1,
        status: 'modified',
        summary: `${onlyInA.length} removed / ${onlyInB.length} added unique tokens`,
        onlyInA,
        onlyInB,
      });
    }
  }
  return diffs;
}

// ---------- Quality Control Audit Engine ----------
export interface QcIssue {
  id: string;
  severity: 'pass' | 'warning' | 'error' | 'info';
  category: string;
  title: string;
  detail: string;
  fixAction?: 'remove-blanks' | 'set-metadata' | 'add-page-numbers' | 'compress' | 'run-ocr';
}

export interface PdfQualityReport {
  score: number;
  fileSizeBytes: number;
  pageCount: number;
  blankPages: number[];
  duplicatePages: number[];
  scannedPages: number[];
  hasArabic: boolean;
  formFieldCount: number;
  metadata: { title?: string; author?: string; subject?: string; keywords?: string };
  pageSizes: string[];
  issues: QcIssue[];
}

export async function runPdfQualityAudit(pdfBase64: string, fileName: string): Promise<PdfQualityReport> {
  const bytes = base64ToUint8Array(pdfBase64);
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const pages = doc.getPages();
  const pageCount = pages.length;
  const pageSizeSet = new Set<string>();
  pages.forEach((p) => {
    const s = p.getSize();
    pageSizeSet.add(`${Math.round(s.width)}×${Math.round(s.height)}pt`);
  });

  const metadata = {
    title: doc.getTitle(),
    author: doc.getAuthor(),
    subject: doc.getSubject(),
    keywords: doc.getKeywords(),
  };

  let formFieldCount = 0;
  try {
    formFieldCount = doc.getForm().getFields().length;
  } catch {
    formFieldCount = 0;
  }

  const extracted = await extractAllPagesText(pdfBase64);
  const blankPages: number[] = [];
  const scannedPages: number[] = [];
  const seenText = new Map<string, number>();
  const duplicatePages: number[] = [];

  extracted.pageTexts.forEach((txt, idx) => {
    const pNum = idx + 1;
    const norm = txt.replace(/\s+/g, ' ').trim();
    if (!norm) {
      blankPages.push(pNum);
      scannedPages.push(pNum);
    } else {
      if (norm.length < 30) scannedPages.push(pNum);
      const key = norm.toLowerCase();
      if (seenText.has(key)) duplicatePages.push(pNum);
      else seenText.set(key, pNum);
    }
  });

  const hasArabic = hasArabicChars(extracted.combinedText);
  const issues: QcIssue[] = [];
  let score = 100;

  if (!metadata.title || !metadata.author) {
    score -= 8;
    issues.push({
      id: 'meta-missing',
      severity: 'warning',
      category: 'Accessibility & SEO',
      title: 'Missing PDF title or author metadata',
      detail: 'Add document title, author, and subject to improve accessibility and archival compliance.',
      fixAction: 'set-metadata',
    });
  } else {
    issues.push({
      id: 'meta-ok',
      severity: 'pass',
      category: 'Accessibility & SEO',
      title: 'Document metadata populated',
      detail: `Title: "${metadata.title}" — Author: "${metadata.author}".`,
    });
  }

  if (pageSizeSet.size > 1) {
    score -= 8;
    issues.push({
      id: 'size-mismatch',
      severity: 'warning',
      category: 'Layout',
      title: 'Inconsistent page dimensions',
      detail: `Detected ${pageSizeSet.size} different sizes: ${Array.from(pageSizeSet).join(', ')}.`,
    });
  } else {
    issues.push({
      id: 'size-ok',
      severity: 'pass',
      category: 'Layout',
      title: 'Uniform page dimensions',
      detail: `All ${pageCount} page(s) match ${Array.from(pageSizeSet)[0] || 'A4'}.`,
    });
  }

  if (blankPages.length > 0 && blankPages.length < pageCount) {
    score -= Math.min(20, blankPages.length * 6);
    issues.push({
      id: 'blank-pages',
      severity: 'warning',
      category: 'Pages',
      title: `${blankPages.length} page(s) have no extracted text`,
      detail: `Pages ${blankPages.join(', ')} may be blank or scanned images.`,
      fixAction: 'run-ocr',
    });
  }

  if (duplicatePages.length > 0) {
    score -= Math.min(18, duplicatePages.length * 6);
    issues.push({
      id: 'dup-pages',
      severity: 'warning',
      category: 'Content',
      title: `${duplicatePages.length} potential duplicate page(s)`,
      detail: `Pages ${duplicatePages.join(', ')} match the text of an earlier page.`,
      fixAction: 'remove-blanks',
    });
  }

  if (bytes.length > 4 * 1024 * 1024) {
    score -= 10;
    issues.push({
      id: 'size-large',
      severity: 'warning',
      category: 'Performance',
      title: 'Large PDF file size (> 4 MB)',
      detail: `Current file "${fileName}" is ${(bytes.length / 1024 / 1024).toFixed(2)} MB. Compression recommended.`,
      fixAction: 'compress',
    });
  } else {
    issues.push({
      id: 'size-perf-ok',
      severity: 'pass',
      category: 'Performance',
      title: 'Compact file size',
      detail: `Current file size is ${(bytes.length / 1024).toFixed(1)} KB.`,
    });
  }

  if (hasArabic) {
    issues.push({
      id: 'rtl-note',
      severity: 'info',
      category: 'Typography / RTL',
      title: 'Arabic / RTL content detected',
      detail: 'Smart PDF AI uses high-DPI Canvas PNG text rendering so Arabic stamps, headers, footers, and created PDFs shape properly.',
    });
  }

  issues.push({
    id: 'acroform-info',
    severity: 'info',
    category: 'Interactive Forms',
    title: `${formFieldCount} interactive AcroForm field(s) detected`,
    detail: formFieldCount > 0 ? 'Inspect, fill, flatten, or export form data in the Forms & Security tab.' : 'No interactive form fields attached.',
  });

  issues.push({
    id: 'security-honest',
    severity: 'info',
    category: 'Security & Archival',
    title: 'Native AES-256 encryption & PKI signatures',
    detail: 'Permanent flattened redaction is active in-browser. Full AES-256 password encryption and cryptographic PKI signing are flagged as Planned (native Rust lopdf engine).',
  });

  return {
    score: Math.max(0, Math.min(100, score)),
    fileSizeBytes: bytes.length,
    pageCount,
    blankPages,
    duplicatePages,
    scannedPages,
    hasArabic,
    formFieldCount,
    metadata,
    pageSizes: Array.from(pageSizeSet),
    issues,
  };
}

export function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ---------- Positioned PDF Text Layer, Rotation & Interactive Object Flattening ----------
export interface PdfTextBoxItem {
  id: string;
  str: string;
  xRatio: number; // 0..1 from left
  yRatio: number; // 0..1 from top
  wRatio: number; // 0..1 of page width
  hRatio: number; // 0..1 of page height
  fontSizePt: number;
  dir: 'ltr' | 'rtl';
}

export async function extractPageTextBoxes(pdfBase64: string, pageNumber1Based: number): Promise<PdfTextBoxItem[]> {
  const data = base64ToUint8Array(pdfBase64);
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const clamped = Math.max(1, Math.min(pdf.numPages, pageNumber1Based));
  const page = await pdf.getPage(clamped);
  const vp = page.getViewport({ scale: 1.0 });
  const tc = await page.getTextContent();
  const out: PdfTextBoxItem[] = [];

  for (let i = 0; i < tc.items.length; i++) {
    const raw = tc.items[i] as {
      str?: string;
      transform?: number[];
      width?: number;
      height?: number;
    };
    const str = (raw.str || '').trim();
    if (!str || !raw.transform || raw.transform.length < 6) continue;
    const tx = pdfjsLib.Util.transform(vp.transform, raw.transform);
    const fontH = Math.max(6, Math.hypot(tx[2], tx[3]) || Math.abs(raw.height || 10));
    const left = tx[4];
    const baselineY = tx[5];
    const top = baselineY - fontH * 0.88;
    const w = Math.max(8, (raw.width || str.length * fontH * 0.5) * Math.abs(vp.scale));
    const h = Math.max(8, fontH * 1.18);

    const xRatio = Math.max(0, Math.min(0.99, left / Math.max(1, vp.width)));
    const yRatio = Math.max(0, Math.min(0.99, top / Math.max(1, vp.height)));
    const wRatio = Math.max(0.01, Math.min(1 - xRatio, w / Math.max(1, vp.width)));
    const hRatio = Math.max(0.012, Math.min(1 - yRatio, h / Math.max(1, vp.height)));

    out.push({
      id: `tb-${clamped}-${i}`,
      str,
      xRatio,
      yRatio,
      wRatio,
      hRatio,
      fontSizePt: Math.round(Math.max(7, Math.min(60, fontH)) * 10) / 10,
      dir: hasArabicChars(str) ? 'rtl' : 'ltr',
    });
  }
  return out;
}

export async function rotateSinglePdfPage(
  pdfBase64: string,
  pageNumber1Based: number,
  deltaDeg: number
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const idx = Math.max(0, Math.min(doc.getPageCount() - 1, pageNumber1Based - 1));
  const page = doc.getPage(idx);
  const next = (((page.getRotation().angle + deltaDeg) % 360) + 360) % 360;
  page.setRotation(degrees(next));
  return uint8ArrayToBase64(await doc.save());
}

async function renderTransformedImageToPng(
  dataUrl: string,
  flipH?: boolean,
  flipV?: boolean
): Promise<string> {
  const srcUrl = dataUrl.startsWith('data:image/svg+xml')
    ? await svgDataUrlToPngDataUrl(dataUrl, 1200)
    : dataUrl;
  if (!flipH && !flipV && (srcUrl.startsWith('data:image/png') || srcUrl.startsWith('data:image/jpeg') || srcUrl.startsWith('data:image/jpg'))) {
    return srcUrl;
  }
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = img.naturalWidth || img.width || 800;
      canvas.height = img.naturalHeight || img.height || 600;
      const ctx = canvas.getContext('2d')!;
      ctx.save();
      ctx.translate(flipH ? canvas.width : 0, flipV ? canvas.height : 0);
      ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      ctx.restore();
      resolve(canvas.toDataURL('image/png'));
    };
    img.onerror = () => reject(new Error('Failed to transform image for PDF embedding.'));
    img.src = srcUrl;
  });
}

function renderArrowToPngDataUrl(obj: PdfPageObject, widthPt: number, heightPt: number): string {
  const scale = 2.5;
  const cw = Math.max(24, Math.ceil(widthPt * scale));
  const ch = Math.max(24, Math.ceil(heightPt * scale));
  const canvas = document.createElement('canvas');
  canvas.width = cw;
  canvas.height = ch;
  const ctx = canvas.getContext('2d')!;
  const stroke = obj.color || '#EF4444';
  const lw = Math.max(1.5, obj.borderWidth ?? 2.5) * scale;
  const x1 = obj.x2 !== undefined && obj.x2 < 0.5 ? cw - 8 * scale : 8 * scale;
  const y1 = obj.y2 !== undefined && obj.y2 < 0.5 ? ch - 8 * scale : 8 * scale;
  const x2 = (obj.x2 ?? 0.95) * cw;
  const y2 = (obj.y2 ?? 0.05) * ch;

  ctx.save();
  ctx.globalAlpha = obj.opacity ?? 1;
  ctx.strokeStyle = stroke;
  ctx.fillStyle = stroke;
  ctx.lineWidth = lw;
  ctx.lineCap = 'round';
  ctx.beginPath();
  ctx.moveTo(x1, y1);
  ctx.lineTo(x2, y2);
  ctx.stroke();

  const angle = Math.atan2(y2 - y1, x2 - x1);
  const head = 10 * scale + lw * 0.8;
  ctx.beginPath();
  ctx.moveTo(x2, y2);
  ctx.lineTo(x2 - head * Math.cos(angle - Math.PI / 6), y2 - head * Math.sin(angle - Math.PI / 6));
  ctx.lineTo(x2 - head * Math.cos(angle + Math.PI / 6), y2 - head * Math.sin(angle + Math.PI / 6));
  ctx.closePath();
  ctx.fill();
  ctx.restore();
  return canvas.toDataURL('image/png');
}

export async function embedPageObjectsIntoPdf(
  pdfBase64: string,
  objects: PdfPageObject[]
): Promise<string> {
  if (!objects.length) return pdfBase64;
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const pages = doc.getPages();

  const sorted = [...objects].sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0));

  for (const obj of sorted) {
    const pageIdx = Math.max(0, Math.min(pages.length - 1, obj.page - 1));
    const page = pages[pageIdx];
    const { width, height } = page.getSize();
    const boxW = Math.max(8, obj.w * width);
    const boxH = Math.max(8, obj.h * height);
    const leftX = obj.x * width;
    const bottomY = height - obj.y * height - boxH;
    const opacity = obj.opacity ?? 1;
    const rot = degrees(-(obj.rotation ?? 0));

    try {
      if (obj.kind === 'highlight') {
        const c = hexToRgb01(obj.bgColor || obj.color || '#FACC15');
        page.drawRectangle({
          x: leftX,
          y: bottomY,
          width: boxW,
          height: boxH,
          color: rgb(c.r, c.g, c.b),
          opacity: Math.min(0.65, opacity * 0.36),
          rotate: rot,
        });
      } else if (obj.kind === 'underline') {
        const c = hexToRgb01(obj.color || '#10B981');
        page.drawLine({
          start: { x: leftX, y: bottomY + 2 },
          end: { x: leftX + boxW, y: bottomY + 2 },
          thickness: Math.max(1.5, obj.borderWidth ?? 2.2),
          color: rgb(c.r, c.g, c.b),
          opacity,
        });
      } else if (obj.kind === 'rect') {
        const bc = hexToRgb01(obj.borderColor || obj.color || '#2563EB');
        const fill = obj.bgColor ? hexToRgb01(obj.bgColor) : undefined;
        page.drawRectangle({
          x: leftX,
          y: bottomY,
          width: boxW,
          height: boxH,
          borderColor: rgb(bc.r, bc.g, bc.b),
          borderWidth: obj.borderWidth ?? 2,
          color: fill ? rgb(fill.r, fill.g, fill.b) : undefined,
          opacity,
          rotate: rot,
        });
      } else if (obj.kind === 'arrow') {
        const pngUrl = renderArrowToPngDataUrl(obj, boxW, boxH);
        const img = await doc.embedPng(base64ToUint8Array(pngUrl));
        page.drawImage(img, { x: leftX, y: bottomY, width: boxW, height: boxH, opacity: 1 });
      } else if (obj.kind === 'note') {
        const noteText = (obj.text || 'Note').trim();
        const r = renderTextToPngDataUrl({
          text: noteText,
          fontSize: 9,
          color: '#713F12',
          bgColor: '#FEF08A',
          borderColor: '#CA8A04',
          paddingX: 8,
          paddingY: 6,
          maxWidthPx: Math.max(120, boxW),
          opacity,
        });
        const img = await doc.embedPng(base64ToUint8Array(r.dataUrl));
        page.drawImage(img, {
          x: leftX,
          y: Math.max(4, height - obj.y * height - r.heightPt),
          width: Math.min(width - leftX - 4, r.widthPt),
          height: r.heightPt,
        });
      } else if (obj.kind === 'image' || obj.kind === 'signature') {
        if (!obj.imageDataUrl) continue;
        const prepared = await renderTransformedImageToPng(obj.imageDataUrl, obj.flipH, obj.flipV);
        const parsed = dataUrlToUint8Array(prepared);
        const embedded =
          parsed.mime.includes('jpeg') || parsed.mime.includes('jpg')
            ? await doc.embedJpg(parsed.bytes)
            : await doc.embedPng(parsed.bytes);
        page.drawImage(embedded, {
          x: leftX,
          y: bottomY,
          width: boxW,
          height: boxH,
          opacity,
          rotate: rot,
        });
        if (obj.borderColor && (obj.borderWidth ?? 0) > 0) {
          const bc = hexToRgb01(obj.borderColor);
          page.drawRectangle({
            x: leftX,
            y: bottomY,
            width: boxW,
            height: boxH,
            borderColor: rgb(bc.r, bc.g, bc.b),
            borderWidth: obj.borderWidth,
            opacity,
          });
        }
      } else if (obj.kind === 'text' || obj.kind === 'typewriter' || obj.kind === 'stamp') {
        const textVal = (obj.text || '').trim();
        if (!textVal) continue;
        if (obj.maskOriginal) {
          page.drawRectangle({
            x: Math.max(0, leftX - 2),
            y: Math.max(0, bottomY - 2),
            width: boxW + 4,
            height: boxH + 4,
            color: rgb(1, 1, 1),
          });
        }
        const rendered = renderTextToPngDataUrl({
          text: textVal,
          fontSize: obj.fontSize ?? (obj.kind === 'stamp' ? 16 : 13),
          bold: obj.bold ?? obj.kind === 'stamp',
          italic: obj.italic,
          color: obj.color || '#0F172A',
          bgColor: obj.bgColor || (obj.kind === 'stamp' ? '#FFFFFF' : undefined),
          borderColor: obj.borderColor || (obj.kind === 'stamp' ? obj.color || '#059669' : undefined),
          align: obj.align,
          rtl: obj.dir ? obj.dir === 'rtl' : hasArabicChars(textVal),
          maxWidthPx: Math.max(40, boxW),
          paddingX: obj.kind === 'typewriter' ? 3 : 8,
          paddingY: obj.kind === 'typewriter' ? 2 : 5,
          opacity,
        });
        const img = await doc.embedPng(base64ToUint8Array(rendered.dataUrl));
        const drawW = obj.kind === 'stamp' ? Math.max(boxW, rendered.widthPt) : Math.max(boxW, rendered.widthPt);
        const drawH = obj.kind === 'stamp' ? Math.max(boxH, rendered.heightPt) : Math.max(boxH, rendered.heightPt);
        page.drawImage(img, {
          x: leftX,
          y: Math.max(2, height - obj.y * height - drawH),
          width: Math.min(width - leftX - 2, drawW),
          height: drawH,
          rotate: rot,
        });
      } else if (obj.kind === 'link') {
        const target = (obj.linkTarget || '').trim();
        if (!target) continue;
        // Optional subtle visible underline / border indicator
        if (obj.borderColor) {
          const bc = hexToRgb01(obj.borderColor);
          page.drawRectangle({
            x: leftX,
            y: bottomY,
            width: boxW,
            height: boxH,
            borderColor: rgb(bc.r, bc.g, bc.b),
            borderWidth: 1,
            opacity: 0.7,
          });
        }
        const rectArr = [leftX, bottomY, leftX + boxW, bottomY + boxH];
        if (obj.linkType === 'page') {
          const destIdx = Math.max(0, Math.min(pages.length - 1, (parseInt(target, 10) || 1) - 1));
          const destPageRef = pages[destIdx].ref;
          const linkAnnot = doc.context.obj({
            Type: 'Annot',
            Subtype: 'Link',
            Rect: rectArr,
            Border: [0, 0, obj.borderColor ? 1 : 0],
            Dest: [destPageRef, 'Fit'],
          });
          page.node.addAnnot(doc.context.register(linkAnnot));
        } else {
          const safeUrl = /^https?:\/\//i.test(target) || /^mailto:/i.test(target) ? target : `https://${target}`;
          const linkAnnot = doc.context.obj({
            Type: 'Annot',
            Subtype: 'Link',
            Rect: rectArr,
            Border: [0, 0, obj.borderColor ? 1 : 0],
            A: {
              Type: 'Action',
              S: PDFName.of('URI'),
              URI: PDFString.of(safeUrl),
            },
          });
          page.node.addAnnot(doc.context.register(linkAnnot));
        }
      } else if (obj.kind === 'strikeout') {
        const col = hexToRgb01(obj.color || '#EF4444');
        page.drawLine({
          start: { x: leftX, y: bottomY + boxH / 2 },
          end: { x: leftX + boxW, y: bottomY + boxH / 2 },
          thickness: obj.borderWidth || 2,
          color: rgb(col.r, col.g, col.b),
          opacity,
        });
      } else if (obj.kind === 'line') {
        const col = hexToRgb01(obj.color || '#EF4444');
        page.drawLine({
          start: { x: leftX, y: bottomY + boxH * (1 - (obj.y2 ?? 0.06)) },
          end: { x: leftX + boxW, y: bottomY + boxH * (obj.y2 ?? 0.06) },
          thickness: obj.borderWidth || 2,
          color: rgb(col.r, col.g, col.b),
          opacity,
        });
      } else if (obj.kind === 'oval' || obj.kind === 'cloud') {
        const bc = hexToRgb01(obj.borderColor || obj.color || '#EF4444');
        page.drawEllipse({
          x: leftX + boxW / 2,
          y: bottomY + boxH / 2,
          xScale: Math.max(4, boxW / 2),
          yScale: Math.max(4, boxH / 2),
          borderColor: rgb(bc.r, bc.g, bc.b),
          borderWidth: obj.borderWidth || 2,
          color: obj.bgColor ? rgb(hexToRgb01(obj.bgColor).r, hexToRgb01(obj.bgColor).g, hexToRgb01(obj.bgColor).b) : undefined,
          opacity,
        });
      } else if (
        (obj.kind === 'pencil' || obj.kind === 'polyline' || obj.kind === 'polygon' || obj.kind === 'distance' || obj.kind === 'perimeter' || obj.kind === 'area') &&
        obj.points &&
        obj.points.length >= 2
      ) {
        const col = hexToRgb01(obj.color || obj.borderColor || '#EF4444');
        const pts = obj.points.map((p) => ({ x: p.x * width, y: height - p.y * height }));
        for (let k = 0; k < pts.length - 1; k++) {
          page.drawLine({
            start: pts[k],
            end: pts[k + 1],
            thickness: obj.borderWidth || 2,
            color: rgb(col.r, col.g, col.b),
            opacity,
          });
        }
        if ((obj.kind === 'polygon' || obj.kind === 'area') && pts.length >= 3) {
          page.drawLine({
            start: pts[pts.length - 1],
            end: pts[0],
            thickness: obj.borderWidth || 2,
            color: rgb(col.r, col.g, col.b),
            opacity,
          });
        }
        if (obj.measureValue) {
          const mid = pts[Math.floor(pts.length / 2)];
          const lbl = renderTextToPngDataUrl({
            text: obj.measureValue,
            fontSize: 9,
            bold: true,
            color: '#FFFFFF',
            bgColor: obj.color || '#DC2626',
            paddingX: 5,
            paddingY: 2,
          });
          const lImg = await doc.embedPng(base64ToUint8Array(lbl.dataUrl));
          page.drawImage(lImg, {
            x: Math.max(4, mid.x - lbl.widthPt / 2),
            y: Math.max(4, mid.y + 4),
            width: lbl.widthPt,
            height: lbl.heightPt,
          });
        }
      } else if (obj.kind === 'callout' || obj.kind === 'insert-text' || obj.kind === 'replace-text') {
        const col = hexToRgb01(obj.borderColor || obj.color || '#2563EB');
        if (obj.kind === 'callout' && obj.targetX !== undefined && obj.targetY !== undefined) {
          page.drawLine({
            start: { x: leftX, y: bottomY + boxH / 2 },
            end: { x: obj.targetX * width, y: height - obj.targetY * height },
            thickness: 1.5,
            color: rgb(col.r, col.g, col.b),
            opacity,
          });
        }
        const label = (obj.text || (obj.kind === 'insert-text' ? '^ Insert text' : obj.kind === 'replace-text' ? '⇄ Replace text' : 'Callout')).trim();
        const r = renderTextToPngDataUrl({
          text: label,
          fontSize: obj.fontSize || 10,
          color: obj.color || '#0F172A',
          bgColor: obj.bgColor || '#EFF6FF',
          borderColor: obj.borderColor || '#2563EB',
          paddingX: 6,
          paddingY: 4,
          maxWidthPx: Math.max(90, boxW),
          opacity,
        });
        const img = await doc.embedPng(base64ToUint8Array(r.dataUrl));
        page.drawImage(img, {
          x: leftX,
          y: Math.max(4, height - obj.y * height - r.heightPt),
          width: Math.min(width - leftX - 4, r.widthPt),
          height: r.heightPt,
        });
      } else if (obj.kind === 'attachment' || obj.kind === 'sound' || obj.kind === 'model3d') {
        const badgeText =
          obj.kind === 'attachment'
            ? `📎 ${obj.attachmentName || 'Attachment'}`
            : obj.kind === 'sound'
              ? `🔊 ${obj.audioName || 'Audio Note'}`
              : `🧊 3D: ${obj.model3dFileName || obj.model3dShape || 'Model'}`;
        const r = renderTextToPngDataUrl({
          text: badgeText,
          fontSize: 9,
          bold: true,
          color: '#0F172A',
          bgColor: obj.kind === 'sound' ? '#DBEAFE' : obj.kind === 'model3d' ? '#EDE9FE' : '#FEF3C7',
          borderColor: obj.kind === 'sound' ? '#2563EB' : obj.kind === 'model3d' ? '#7C3AED' : '#D97706',
          paddingX: 6,
          paddingY: 4,
          opacity,
        });
        const img = await doc.embedPng(base64ToUint8Array(r.dataUrl));
        page.drawImage(img, {
          x: leftX,
          y: Math.max(4, height - obj.y * height - r.heightPt),
          width: Math.min(width - leftX - 4, r.widthPt),
          height: r.heightPt,
        });
      }
    } catch {
      // Skip malformed individual object without aborting remaining flattening
    }
  }

  return uint8ArrayToBase64(await doc.save());
}

// ---------- Advanced PDF Organize Engine Helpers ----------
export async function swapPdfPages(
  pdfBase64: string,
  pageA1Based: number,
  pageB1Based: number
): Promise<string> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = src.getPageCount();
  const a = pageA1Based - 1;
  const b = pageB1Based - 1;
  if (a < 0 || a >= total || b < 0 || b >= total || a === b) return pdfBase64;
  const order = Array.from({ length: total }, (_, i) => i);
  const tmp = order[a];
  order[a] = order[b];
  order[b] = tmp;
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, order);
  copied.forEach((p) => out.addPage(p));
  return uint8ArrayToBase64(await out.save());
}

export async function movePdfPages(
  pdfBase64: string,
  pageNumbers1Based: number[],
  insertBeforeIndex0Based: number
): Promise<string> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = src.getPageCount();
  const moveSet = new Set(pageNumbers1Based.map((n) => n - 1).filter((i) => i >= 0 && i < total));
  if (!moveSet.size || moveSet.size >= total) return pdfBase64;

  const moving = Array.from(moveSet).sort((x, y) => x - y);
  const remaining: number[] = [];
  let adjustedInsert = 0;
  for (let i = 0; i < total; i++) {
    if (moveSet.has(i)) continue;
    if (i < insertBeforeIndex0Based) adjustedInsert++;
    remaining.push(i);
  }
  const order = [
    ...remaining.slice(0, adjustedInsert),
    ...moving,
    ...remaining.slice(adjustedInsert),
  ];
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, order);
  copied.forEach((p) => out.addPage(p));
  return uint8ArrayToBase64(await out.save());
}

export async function deletePdfPages(
  pdfBase64: string,
  pageNumbers1Based: number[]
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const dropSet = new Set(pageNumbers1Based.map((n) => n - 1).filter((i) => i >= 0 && i < total));
  if (!dropSet.size) return pdfBase64;
  if (dropSet.size >= total) throw new Error('Cannot delete all pages from a PDF.');
  const indicesDesc = Array.from(dropSet).sort((a, b) => b - a);
  indicesDesc.forEach((i) => doc.removePage(i));
  return uint8ArrayToBase64(await doc.save());
}

export async function duplicatePdfPages(
  pdfBase64: string,
  pageNumbers1Based: number[],
  copies = 1
): Promise<string> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = src.getPageCount();
  const dupSet = new Set(pageNumbers1Based.map((n) => n - 1).filter((i) => i >= 0 && i < total));
  if (!dupSet.size) return pdfBase64;
  const order: number[] = [];
  for (let i = 0; i < total; i++) {
    order.push(i);
    if (dupSet.has(i)) {
      for (let c = 0; c < Math.max(1, copies); c++) order.push(i);
    }
  }
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, order);
  copied.forEach((p) => out.addPage(p));
  return uint8ArrayToBase64(await out.save());
}

export async function reversePdfPages(pdfBase64: string): Promise<string> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = src.getPageCount();
  if (total <= 1) return pdfBase64;
  const order = Array.from({ length: total }, (_, i) => total - 1 - i);
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, order);
  copied.forEach((p) => out.addPage(p));
  return uint8ArrayToBase64(await out.save());
}

export async function rotatePdfPages(
  pdfBase64: string,
  pageNumbers1Based: number[],
  deltaDeg: number
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets = pageNumbers1Based.map((n) => n - 1).filter((i) => i >= 0 && i < total);
  for (const idx of targets) {
    const p = doc.getPage(idx);
    const next = (((p.getRotation().angle + deltaDeg) % 360) + 360) % 360;
    p.setRotation(degrees(next));
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function cropPdfPages(
  pdfBase64: string,
  pageNumbers1Based: number[],
  margins: { top: number; right: number; bottom: number; left: number }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets = pageNumbers1Based.map((n) => n - 1).filter((i) => i >= 0 && i < total);
  for (const idx of targets) {
    const p = doc.getPage(idx);
    const { width, height } = p.getSize();
    const l = Math.max(0, Math.min(width * 0.4, margins.left));
    const r = Math.max(0, Math.min(width * 0.4, margins.right));
    const b = Math.max(0, Math.min(height * 0.4, margins.bottom));
    const t = Math.max(0, Math.min(height * 0.4, margins.top));
    if (width - l - r > 40 && height - b - t > 40) {
      p.setCropBox(l, b, width - l - r, height - b - t);
    }
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function resetPdfCropBoxes(
  pdfBase64: string,
  pageNumbers1Based: number[]
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets = pageNumbers1Based.map((n) => n - 1).filter((i) => i >= 0 && i < total);
  for (const idx of targets) {
    const p = doc.getPage(idx);
    const mb = p.getMediaBox();
    p.setCropBox(mb.x, mb.y, mb.width, mb.height);
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function insertBlankPageAt(
  pdfBase64: string,
  insertIndex0Based: number,
  options?: { widthPt?: number; heightPt?: number; count?: number }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const idx = Math.max(0, Math.min(total, insertIndex0Based));
  const refSize = doc.getPage(Math.max(0, Math.min(total - 1, idx > 0 ? idx - 1 : 0))).getSize();
  const w = options?.widthPt ?? refSize.width;
  const h = options?.heightPt ?? refSize.height;
  const count = Math.max(1, Math.min(20, options?.count ?? 1));
  for (let i = 0; i < count; i++) {
    doc.insertPage(idx + i, [w, h]);
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function insertPdfFileAt(
  pdfBase64: string,
  otherPdfBase64: string,
  insertIndex0Based: number
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const other = await PDFDocument.load(base64ToUint8Array(otherPdfBase64), { ignoreEncryption: true });
  const copied = await doc.copyPages(other, other.getPageIndices());
  const idx = Math.max(0, Math.min(doc.getPageCount(), insertIndex0Based));
  copied.forEach((p, i) => doc.insertPage(idx + i, p));
  return uint8ArrayToBase64(await doc.save());
}

export async function insertImagesAsPdfPages(
  pdfBase64: string,
  dataUrls: string[],
  insertIndex0Based: number
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const idx = Math.max(0, Math.min(doc.getPageCount(), insertIndex0Based));
  for (let i = 0; i < dataUrls.length; i++) {
    const pngUrl = await renderTransformedImageToPng(dataUrls[i]);
    const parsed = dataUrlToUint8Array(pngUrl);
    const img =
      parsed.mime.includes('jpeg') || parsed.mime.includes('jpg')
        ? await doc.embedJpg(parsed.bytes)
        : await doc.embedPng(parsed.bytes);
    const pageW = 595.28;
    const pageH = 841.89;
    const page = doc.insertPage(idx + i, [pageW, pageH]);
    const margin = 24;
    const scale = Math.min((pageW - margin * 2) / img.width, (pageH - margin * 2) / img.height);
    const w = img.width * scale;
    const h = img.height * scale;
    page.drawImage(img, {
      x: (pageW - w) / 2,
      y: (pageH - h) / 2,
      width: w,
      height: h,
    });
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function splitPdfIntoChunks(
  pdfBase64: string,
  pagesPerChunk: number
): Promise<Array<{ label: string; pdfBase64: string }>> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = src.getPageCount();
  const size = Math.max(1, Math.min(total, pagesPerChunk));
  const chunks: Array<{ label: string; pdfBase64: string }> = [];
  for (let start = 0; start < total; start += size) {
    const end = Math.min(total, start + size);
    const indices = Array.from({ length: end - start }, (_, k) => start + k);
    const out = await PDFDocument.create();
    const copied = await out.copyPages(src, indices);
    copied.forEach((p) => out.addPage(p));
    chunks.push({
      label: start + 1 === end ? `page_${start + 1}` : `pages_${start + 1}-${end}`,
      pdfBase64: uint8ArrayToBase64(await out.save()),
    });
  }
  return chunks;
}

export async function applyBatesNumbering(
  pdfBase64: string,
  options: {
    prefix?: string;
    suffix?: string;
    startNumber?: number;
    digits?: number;
    position?: 'top-left' | 'top-center' | 'top-right' | 'bottom-left' | 'bottom-center' | 'bottom-right';
    fontSize?: number;
    color?: string;
  }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const font = await doc.embedFont(StandardFonts.HelveticaBold);
  const pages = doc.getPages();
  const prefix = options.prefix || '';
  const suffix = options.suffix || '';
  const start = options.startNumber ?? 1;
  const digits = Math.max(1, Math.min(10, options.digits ?? 6));
  const fs = Math.max(7, Math.min(20, options.fontSize ?? 10));
  const col = hexToRgb01(options.color || '#0F172A');
  const pos = options.position || 'bottom-right';

  for (let i = 0; i < pages.length; i++) {
    const page = pages[i];
    const { width, height } = page.getSize();
    const stamp = `${prefix}${String(start + i).padStart(digits, '0')}${suffix}`;
    const isBottom = pos.startsWith('bottom');
    const isLeft = pos.endsWith('left');
    const isRight = pos.endsWith('right');
    const margin = 22;

    if (hasNonWinAnsi(stamp)) {
      const r = renderTextToPngDataUrl({ text: stamp, fontSize: fs, bold: true, color: options.color || '#0F172A', paddingX: 4, paddingY: 2 });
      const img = await doc.embedPng(base64ToUint8Array(r.dataUrl));
      const x = isLeft ? margin : isRight ? width - r.widthPt - margin : width / 2 - r.widthPt / 2;
      const y = isBottom ? margin : height - r.heightPt - margin;
      page.drawImage(img, { x, y, width: r.widthPt, height: r.heightPt });
    } else {
      const tw = font.widthOfTextAtSize(stamp, fs);
      const x = isLeft ? margin : isRight ? width - tw - margin : width / 2 - tw / 2;
      const y = isBottom ? margin : height - fs - margin;
      page.drawText(stamp, { x, y, size: fs, font, color: rgb(col.r, col.g, col.b) });
    }
  }
  return uint8ArrayToBase64(await doc.save());
}

export async function applyBackgroundImageToAllPages(
  pdfBase64: string,
  dataUrl: string,
  opacity = 0.2
): Promise<string> {
  const src = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const pngUrl = await renderTransformedImageToPng(dataUrl);
  const parsed = dataUrlToUint8Array(pngUrl);
  const bgImg =
    parsed.mime.includes('jpeg') || parsed.mime.includes('jpg')
      ? await src.embedJpg(parsed.bytes)
      : await src.embedPng(parsed.bytes);

  const out = await PDFDocument.create();
  const outBg =
    parsed.mime.includes('jpeg') || parsed.mime.includes('jpg')
      ? await out.embedJpg(parsed.bytes)
      : await out.embedPng(parsed.bytes);
  void bgImg;

  const pages = src.getPages();
  for (let i = 0; i < pages.length; i++) {
    const { width, height } = pages[i].getSize();
    const target = out.addPage([width, height]);
    const scale = Math.max(width / outBg.width, height / outBg.height);
    const dw = outBg.width * scale;
    const dh = outBg.height * scale;
    target.drawImage(outBg, {
      x: (width - dw) / 2,
      y: (height - dh) / 2,
      width: dw,
      height: dh,
      opacity: Math.max(0.05, Math.min(1, opacity)),
    });
    if (pages[i].node.Contents()) {
      const [embedded] = await out.embedPages([pages[i]]);
      target.drawPage(embedded, { x: 0, y: 0, width, height });
    }
  }
  return uint8ArrayToBase64(await out.save());
}

export async function getPdfPageSize(
  pdfBase64: string,
  pageNumber1Based: number
): Promise<{ width: number; height: number }> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const idx = Math.max(0, Math.min(total - 1, pageNumber1Based - 1));
  return doc.getPage(idx).getSize();
}

/**
 * Permanently removes content outside each page's active CropBox by rasterizing
 * only the visible cropped viewport onto a fresh page whose MediaBox == CropBox.
 */
export async function removeCroppedContent(pdfBase64: string): Promise<{ pdfBase64: string; croppedCount: number }> {
  const srcDoc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = srcDoc.getPageCount();
  const bytes = base64ToUint8Array(pdfBase64);
  const loadingTask = pdfjsLib.getDocument({ data: bytes });
  const pdf = await loadingTask.promise;
  const out = await PDFDocument.create();
  let croppedCount = 0;

  for (let i = 1; i <= total; i++) {
    const srcPage = srcDoc.getPage(i - 1);
    const mb = srcPage.getMediaBox();
    const cb = srcPage.getCropBox();
    const isCropped =
      Math.abs(mb.x - cb.x) > 0.5 ||
      Math.abs(mb.y - cb.y) > 0.5 ||
      Math.abs(mb.width - cb.width) > 0.5 ||
      Math.abs(mb.height - cb.height) > 0.5;

    if (!isCropped) {
      const [copied] = await out.copyPages(srcDoc, [i - 1]);
      out.addPage(copied);
      continue;
    }

    croppedCount++;
    const pdfjsPage = await pdf.getPage(i);
    const vp1 = pdfjsPage.getViewport({ scale: 1 });
    const vp = pdfjsPage.getViewport({ scale: 2.0 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(vp.width));
    canvas.height = Math.max(1, Math.round(vp.height));
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await pdfjsPage.render({ canvasContext: ctx, viewport: vp, canvas }).promise;
    const pngDataUrl = canvas.toDataURL('image/png');
    const img = await out.embedPng(base64ToUint8Array(pngDataUrl));
    const newPage = out.addPage([vp1.width, vp1.height]);
    newPage.drawImage(img, { x: 0, y: 0, width: vp1.width, height: vp1.height });
  }

  return { pdfBase64: uint8ArrayToBase64(await out.save()), croppedCount };
}

/**
 * Enhances an uploaded camera/scanner image into a crisp grayscale scanned page.
 */
export function enhanceImageAsScanDataUrl(
  dataUrl: string,
  options?: { grayscale?: boolean; contrast?: number; brightness?: number }
): Promise<string> {
  const grayscale = options?.grayscale ?? true;
  const contrast = options?.contrast ?? 1.28;
  const brightness = options?.brightness ?? 1.06;
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, img.naturalWidth || img.width);
      canvas.height = Math.max(1, img.naturalHeight || img.height);
      const ctx = canvas.getContext('2d')!;
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      const filters: string[] = [];
      if (grayscale) filters.push('grayscale(1)');
      filters.push(`contrast(${contrast})`, `brightness(${brightness})`);
      ctx.filter = filters.join(' ');
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      resolve(canvas.toDataURL('image/jpeg', 0.9));
    };
    img.onerror = () => reject(new Error('Failed to load scanned image.'));
    img.src = dataUrl;
  });
}

/**
 * Converts basic RTF content into clean plain text while preserving Unicode/Arabic escapes,
 * paragraphs, line breaks, and tabs and skipping font/color/stylesheet control groups.
 */
export function parseRtfToPlainText(rtf: string): string {
  const skipGroups = new Set([
    'fonttbl',
    'colortbl',
    'stylesheet',
    'info',
    'pict',
    'object',
    'header',
    'footer',
    'headerl',
    'headerr',
    'footerl',
    'footerr',
    'themedata',
    'colorschememapping',
    'latentstyles',
    'rsidtbl',
    'listtable',
    'listoverridetable',
    'revtbl',
    'datastore',
    'xmlnstbl',
  ]);
  const out: string[] = [];
  const stack: Array<{ skip: boolean; uc: number }> = [];
  let skip = false;
  let uc = 1;
  let i = 0;

  while (i < rtf.length) {
    const ch = rtf[i];
    if (ch === '{') {
      stack.push({ skip, uc });
      if (rtf[i + 1] === '\\' && rtf[i + 2] === '*') {
        skip = true;
        i += 3;
      } else {
        i++;
      }
      continue;
    }
    if (ch === '}') {
      const prev = stack.pop();
      if (prev) {
        skip = prev.skip;
        uc = prev.uc;
      }
      i++;
      continue;
    }
    if (ch === '\\') {
      const next = rtf[i + 1];
      if (next === '\\' || next === '{' || next === '}') {
        if (!skip) out.push(next);
        i += 2;
        continue;
      }
      if (next === "'") {
        const hex = rtf.slice(i + 2, i + 4);
        if (/^[0-9a-fA-F]{2}$/.test(hex) && !skip) {
          out.push(String.fromCharCode(parseInt(hex, 16)));
        }
        i += 4;
        continue;
      }
      if (next === '\n' || next === '\r') {
        if (!skip) out.push('\n');
        i += 2;
        continue;
      }
      if (next === '~') {
        if (!skip) out.push(' ');
        i += 2;
        continue;
      }
      if (next === '-') {
        i += 2;
        continue;
      }
      const m = rtf.slice(i + 1).match(/^([a-zA-Z]+)(-?\d+)? ?/);
      if (m) {
        const word = m[1];
        const param = m[2] !== undefined ? parseInt(m[2], 10) : undefined;
        i += 1 + m[0].length;
        if (skipGroups.has(word)) {
          skip = true;
        } else if (word === 'uc' && param !== undefined) {
          uc = Math.max(0, param);
        } else if (!skip) {
          if (word === 'par' || word === 'line' || word === 'page' || word === 'row') {
            out.push('\n');
          } else if (word === 'tab' || word === 'cell') {
            out.push('\t');
          } else if (word === 'u' && param !== undefined) {
            const code = param < 0 ? 65536 + param : param;
            out.push(String.fromCharCode(code));
            let toSkip = uc;
            while (toSkip > 0 && i < rtf.length) {
              if (rtf[i] === '\\' && rtf[i + 1] === "'") {
                i += 4;
              } else if (rtf[i] === '{' || rtf[i] === '}') {
                break;
              } else {
                i++;
              }
              toSkip--;
            }
          } else if (word === 'emdash') {
            out.push('—');
          } else if (word === 'endash') {
            out.push('–');
          } else if (word === 'lquote' || word === 'rquote') {
            out.push("'");
          } else if (word === 'ldblquote' || word === 'rdblquote') {
            out.push('"');
          }
        }
        continue;
      }
      i++;
      continue;
    }
    if (ch === '\r' || ch === '\n') {
      i++;
      continue;
    }
    if (!skip) out.push(ch);
    i++;
  }

  return out.join('').replace(/\n{3,}/g, '\n\n').trim();
}

/**
 * Wraps and paginates plain text (supporting Arabic RTL, French, English) onto crisp A4 PDF pages
 * and inserts them at insertIndex0Based inside the given PDF.
 */
export async function insertTextAsPdfPages(
  pdfBase64: string,
  text: string,
  insertIndex0Based: number,
  options?: { fontSize?: number; title?: string; color?: string }
): Promise<{ pdfBase64: string; insertedPages: number }> {
  const cleanText = text.replace(/\r\n/g, '\n').trim();
  if (!cleanText) {
    throw new Error('Text content is empty.');
  }
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const pageW = 595.28;
  const pageH = 841.89;
  const marginX = 48;
  const marginY = 52;
  const fontSize = Math.max(9, Math.min(22, options?.fontSize ?? 12));
  const color = options?.color ?? '#0F172A';
  const maxWidthPx = pageW - marginX * 2;
  const lineHeight = fontSize * 1.62;
  const titleOffset = options?.title?.trim() ? fontSize * 2.4 : 0;
  const maxLinesFirst = Math.max(6, Math.floor((pageH - marginY * 2 - titleOffset) / lineHeight));
  const maxLinesNext = Math.max(8, Math.floor((pageH - marginY * 2) / lineHeight));

  const scale = 2.0;
  const measureCanvas = document.createElement('canvas');
  const mctx = measureCanvas.getContext('2d')!;
  mctx.font = `${fontSize * scale}px "Cairo", "Noto Sans Arabic", "Segoe UI", system-ui, sans-serif`;
  const limitPx = maxWidthPx * scale;

  const wrapped: string[] = [];
  for (const para of cleanText.split('\n')) {
    if (!para.trim()) {
      wrapped.push('');
      continue;
    }
    const words = para.split(/\s+/);
    let cur = '';
    for (const w of words) {
      const candidate = cur ? `${cur} ${w}` : w;
      if (mctx.measureText(candidate).width > limitPx && cur) {
        wrapped.push(cur);
        cur = w;
      } else {
        cur = candidate;
      }
    }
    if (cur) wrapped.push(cur);
  }

  const pageChunks: string[] = [];
  let cursor = 0;
  while (cursor < wrapped.length) {
    const cap = pageChunks.length === 0 ? maxLinesFirst : maxLinesNext;
    pageChunks.push(wrapped.slice(cursor, cursor + cap).join('\n'));
    cursor += cap;
  }

  const idx = Math.max(0, Math.min(doc.getPageCount(), insertIndex0Based));
  for (let p = 0; p < pageChunks.length; p++) {
    const page = doc.insertPage(idx + p, [pageW, pageH]);
    let topCursor = pageH - marginY;
    if (p === 0 && options?.title?.trim()) {
      const isRtlTitle = hasArabicChars(options.title);
      const tPng = renderTextToPngDataUrl({
        text: options.title.trim(),
        fontSize: Math.min(24, fontSize + 5),
        bold: true,
        color: '#0F172A',
        paddingX: 4,
        paddingY: 4,
        maxWidthPx,
        rtl: isRtlTitle,
        align: isRtlTitle ? 'right' : 'left',
      });
      const tImg = await doc.embedPng(base64ToUint8Array(tPng.dataUrl));
      const tx = isRtlTitle ? pageW - marginX - tPng.widthPt : marginX;
      page.drawImage(tImg, {
        x: Math.max(marginX, tx),
        y: topCursor - tPng.heightPt,
        width: tPng.widthPt,
        height: tPng.heightPt,
      });
      topCursor -= tPng.heightPt + 12;
    }

    const chunkText = pageChunks[p];
    const isRtl = hasArabicChars(chunkText);
    const bodyPng = renderTextToPngDataUrl({
      text: chunkText,
      fontSize,
      color,
      paddingX: 4,
      paddingY: 4,
      maxWidthPx,
      rtl: isRtl,
      align: isRtl ? 'right' : 'left',
      scale: 2.0,
    });
    const bImg = await doc.embedPng(base64ToUint8Array(bodyPng.dataUrl));
    const drawW = Math.min(bodyPng.widthPt, maxWidthPx);
    const drawH = (bodyPng.heightPt / Math.max(1, bodyPng.widthPt)) * drawW;
    const clampedH = Math.min(drawH, topCursor - marginY);
    const finalW = clampedH < drawH ? drawW * (clampedH / drawH) : drawW;
    const bx = isRtl ? pageW - marginX - finalW : marginX;
    page.drawImage(bImg, {
      x: Math.max(marginX, bx),
      y: topCursor - clampedH,
      width: finalW,
      height: clampedH,
    });
  }

  return { pdfBase64: uint8ArrayToBase64(await doc.save()), insertedPages: pageChunks.length };
}

/**
 * Re-renders a PDF from its clean pre-watermark base with all enabled managed watermark items.
 */
export async function rebuildPdfWithWatermarks(
  basePdfBase64: string,
  items: PdfWatermarkItem[]
): Promise<string> {
  const active = items.filter((w) => w.enabled && w.text.trim().length > 0);
  if (!active.length) return basePdfBase64;
  const doc = await PDFDocument.load(base64ToUint8Array(basePdfBase64), { ignoreEncryption: true });
  const pages = doc.getPages();
  for (const wm of active) {
    const rendered = renderTextToPngDataUrl({
      text: wm.text,
      fontSize: wm.fontSize || 42,
      bold: true,
      color: wm.color || '#64748B',
      opacity: Math.max(0.05, Math.min(0.95, wm.opacity ?? 0.24)),
      paddingX: 16,
      paddingY: 10,
    });
    const img = await doc.embedPng(base64ToUint8Array(rendered.dataUrl));
    for (const page of pages) {
      const { width, height } = page.getSize();
      const scale = Math.min((width * 0.8) / rendered.widthPt, 1.4);
      const w = rendered.widthPt * scale;
      const h = rendered.heightPt * scale;
      page.drawImage(img, {
        x: width / 2 - w / 2,
        y: height / 2 - h / 2,
        width: w,
        height: h,
        rotate: degrees(wm.angle ?? 28),
        opacity: 1,
      });
    }
  }
  return uint8ArrayToBase64(await doc.save());
}

// ---------- CONVERT TAB ENGINES: Rasterize, Image/ZIP Export, Enhance Scans, Deskew, Convert Colors ----------

export type ColorConvertMode =
  | 'grayscale'
  | 'bw'
  | 'sepia'
  | 'invert'
  | 'warm'
  | 'muted'
  | 'vivid';

export type ScanEnhancePreset = 'auto' | 'bw' | 'grayscale' | 'color-boost';

async function loadImageFromDataUrl(dataUrl: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Failed to decode rendered page image.'));
    img.src = dataUrl;
  });
}

function clampByte(n: number): number {
  return n < 0 ? 0 : n > 255 ? 255 : Math.round(n);
}

/** Pure pixel-level color transform usable for both live modal previews and PDF export. */
export function applyColorTransformToCanvas(
  canvas: HTMLCanvasElement,
  options: { mode: ColorConvertMode; intensity?: number; threshold?: number }
): void {
  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
  const d = imgData.data;
  const t = Math.max(0, Math.min(1, options.intensity ?? 1));
  const thr = Math.max(20, Math.min(240, options.threshold ?? 165));

  for (let i = 0; i < d.length; i += 4) {
    const r = d[i];
    const g = d[i + 1];
    const b = d[i + 2];
    const lum = 0.299 * r + 0.587 * g + 0.114 * b;
    let nr = r;
    let ng = g;
    let nb = b;

    if (options.mode === 'grayscale') {
      nr = ng = nb = lum;
    } else if (options.mode === 'bw') {
      const v = lum >= thr ? 255 : 0;
      nr = ng = nb = v;
    } else if (options.mode === 'sepia') {
      nr = 0.393 * r + 0.769 * g + 0.189 * b;
      ng = 0.349 * r + 0.686 * g + 0.168 * b;
      nb = 0.272 * r + 0.534 * g + 0.131 * b;
    } else if (options.mode === 'invert') {
      nr = 255 - r;
      ng = 255 - g;
      nb = 255 - b;
    } else if (options.mode === 'warm') {
      nr = r * 1.04 + 6;
      ng = g * 1.0 + 2;
      nb = b * 0.86;
    } else if (options.mode === 'muted') {
      // Soft CMYK-safe print desaturation
      nr = lum + (r - lum) * 0.68;
      ng = lum + (g - lum) * 0.68;
      nb = lum + (b - lum) * 0.68;
    } else if (options.mode === 'vivid') {
      nr = lum + (r - lum) * 1.45;
      ng = lum + (g - lum) * 1.45;
      nb = lum + (b - lum) * 1.45;
    }

    d[i] = clampByte(r + (nr - r) * t);
    d[i + 1] = clampByte(g + (ng - g) * t);
    d[i + 2] = clampByte(b + (nb - b) * t);
  }
  ctx.putImageData(imgData, 0, 0);
}

/** Pure pixel-level document scan enhancement usable for both live previews and PDF export. */
export function applyScanEnhanceToCanvas(
  canvas: HTMLCanvasElement,
  options: {
    preset: ScanEnhancePreset;
    brightness: number; // 0.5 .. 1.6
    contrast: number; // 0.6 .. 2.2
    threshold?: number; // used for bw
  }
): void {
  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
  const d = imgData.data;
  const bFactor = options.brightness;
  const cFactor = options.contrast;
  const thr = options.threshold ?? 175;

  for (let i = 0; i < d.length; i += 4) {
    let r = d[i];
    let g = d[i + 1];
    let b = d[i + 2];

    if (options.preset === 'grayscale') {
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      r = g = b = lum;
    } else if (options.preset === 'auto') {
      // Softly push near-white paper backgrounds to clean white
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      if (lum > 205) {
        const push = Math.min(1, (lum - 205) / 38);
        r = r + (255 - r) * push;
        g = g + (255 - g) * push;
        b = b + (255 - b) * push;
      }
    } else if (options.preset === 'color-boost') {
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      r = lum + (r - lum) * 1.28;
      g = lum + (g - lum) * 1.28;
      b = lum + (b - lum) * 1.28;
    }

    r = (r * bFactor - 128) * cFactor + 128;
    g = (g * bFactor - 128) * cFactor + 128;
    b = (b * bFactor - 128) * cFactor + 128;

    if (options.preset === 'bw') {
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      const v = lum >= thr ? 255 : 0;
      r = g = b = v;
    }

    d[i] = clampByte(r);
    d[i + 1] = clampByte(g);
    d[i + 2] = clampByte(b);
  }
  ctx.putImageData(imgData, 0, 0);
}

/** Rasterizes selected PDF pages permanently into image-backed pages. */
export async function rasterizePdfPages(
  pdfBase64: string,
  pageNumbers1Based: number[],
  options: { scale: number; format: 'png' | 'jpeg'; quality: number }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets = Array.from(new Set(pageNumbers1Based.filter((p) => p >= 1 && p <= total))).sort((a, b) => a - b);

  for (const pNum of targets) {
    const rendered = await renderPageToDataUrl(pdfBase64, pNum, {
      scale: options.scale,
      format: options.format,
      quality: options.quality,
    });
    const idx = pNum - 1;
    const { width, height } = doc.getPage(idx).getSize();
    const embedded =
      options.format === 'png'
        ? await doc.embedPng(base64ToUint8Array(rendered.dataUrl))
        : await doc.embedJpg(base64ToUint8Array(rendered.dataUrl));
    const newPage = doc.insertPage(idx, [width, height]);
    newPage.drawImage(embedded, { x: 0, y: 0, width, height });
    doc.removePage(idx + 1);
  }

  return uint8ArrayToBase64(await doc.save());
}

/** Exports selected PDF pages as a single image or a ZIP archive of PNG/JPG/WEBP images. */
export async function exportPdfPagesToImagesBundle(
  pdfBase64: string,
  baseName: string,
  pageNumbers1Based: number[],
  options: { format: 'png' | 'jpeg' | 'webp'; scale: number; quality: number }
): Promise<{ blob: Blob; filename: string; count: number; isZip: boolean }> {
  const safe = baseName.replace(/\.pdf$/i, '').trim() || 'document';
  const ext = options.format === 'jpeg' ? 'jpg' : options.format;
  const targets = Array.from(new Set(pageNumbers1Based)).sort((a, b) => a - b);
  if (!targets.length) throw new Error('No valid pages selected for image export.');

  const renderPageAsBlob = async (pNum: number): Promise<Blob> => {
    const rendered = await renderPageToDataUrl(pdfBase64, pNum, { scale: options.scale, format: 'png' });
    if (options.format === 'png') {
      const { bytes } = dataUrlToUint8Array(rendered.dataUrl);
      return new Blob([bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer], {
        type: 'image/png',
      });
    }
    const img = await loadImageFromDataUrl(rendered.dataUrl);
    const canvas = document.createElement('canvas');
    canvas.width = img.width;
    canvas.height = img.height;
    const ctx = canvas.getContext('2d')!;
    if (options.format === 'jpeg') {
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
    }
    ctx.drawImage(img, 0, 0);
    return await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob(
        (b) => (b ? resolve(b) : reject(new Error('Image encoding failed.'))),
        `image/${options.format}`,
        options.quality
      );
    });
  };

  if (targets.length === 1) {
    const blob = await renderPageAsBlob(targets[0]);
    return {
      blob,
      filename: `${safe}_p${targets[0]}.${ext}`,
      count: 1,
      isZip: false,
    };
  }

  const zip = new JSZip();
  for (const pNum of targets) {
    const blob = await renderPageAsBlob(pNum);
    zip.file(`${safe}_page_${String(pNum).padStart(3, '0')}.${ext}`, blob);
  }
  const zipBlob = await zip.generateAsync({ type: 'blob' });
  return {
    blob: zipBlob,
    filename: `${safe}_images_${ext}.zip`,
    count: targets.length,
    isZip: true,
  };
}

/** Batch-enhances scanned PDF pages with background whitening, contrast/brightness, grayscale, or crisp B&W. */
export async function enhanceScannedPagesBatch(
  pdfBase64: string,
  pageNumbers1Based: number[],
  options: {
    preset: ScanEnhancePreset;
    brightness: number;
    contrast: number;
    threshold?: number;
    scale?: number;
  }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets = Array.from(new Set(pageNumbers1Based.filter((p) => p >= 1 && p <= total))).sort((a, b) => a - b);

  for (const pNum of targets) {
    const rendered = await renderPageToDataUrl(pdfBase64, pNum, { scale: options.scale ?? 1.85, format: 'png' });
    const img = await loadImageFromDataUrl(rendered.dataUrl);
    const canvas = document.createElement('canvas');
    canvas.width = img.width;
    canvas.height = img.height;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0);
    applyScanEnhanceToCanvas(canvas, options);

    const jpgUrl = canvas.toDataURL('image/jpeg', 0.9);
    const idx = pNum - 1;
    const { width, height } = doc.getPage(idx).getSize();
    const embedded = await doc.embedJpg(base64ToUint8Array(jpgUrl));
    const newPage = doc.insertPage(idx, [width, height]);
    newPage.drawImage(embedded, { x: 0, y: 0, width, height });
    doc.removePage(idx + 1);
  }
  return uint8ArrayToBase64(await doc.save());
}

/** Estimates the skew angle of a page in degrees (-12..+12) via horizontal ink projection variance. */
export async function detectPageSkewAngle(pdfBase64: string, pageNumber1Based: number): Promise<number> {
  const rendered = await renderPageToDataUrl(pdfBase64, pageNumber1Based, { scale: 0.75, format: 'png' });
  const img = await loadImageFromDataUrl(rendered.dataUrl);
  const maxDim = 420;
  const ratio = Math.min(1, maxDim / Math.max(img.width, img.height));
  const w = Math.max(80, Math.round(img.width * ratio));
  const h = Math.max(80, Math.round(img.height * ratio));

  const src = document.createElement('canvas');
  src.width = w;
  src.height = h;
  const sctx = src.getContext('2d')!;
  sctx.fillStyle = '#FFFFFF';
  sctx.fillRect(0, 0, w, h);
  sctx.drawImage(img, 0, 0, w, h);
  const data = sctx.getImageData(0, 0, w, h).data;

  // Binary ink coordinates (sampled lightly for speed)
  const pts: Array<{ x: number; y: number }> = [];
  const cx = w / 2;
  const cy = h / 2;
  for (let y = 0; y < h; y += 2) {
    for (let x = 0; x < w; x += 2) {
      const idx = (y * w + x) * 4;
      const lum = 0.299 * data[idx] + 0.587 * data[idx + 1] + 0.114 * data[idx + 2];
      if (lum < 175) {
        pts.push({ x: x - cx, y: y - cy });
      }
    }
  }
  if (pts.length < 40) return 0;

  let bestAngle = 0;
  let bestScore = -1;
  const bins = new Float32Array(h + 4);
  for (let deg = -12; deg <= 12; deg += 0.5) {
    const rad = (deg * Math.PI) / 180;
    const sin = Math.sin(rad);
    const cos = Math.cos(rad);
    bins.fill(0);
    for (let i = 0; i < pts.length; i++) {
      const p = pts[i];
      const ry = Math.round(p.x * sin + p.y * cos + cy);
      if (ry >= 0 && ry < bins.length) bins[ry] += 1;
    }
    let score = 0;
    for (let i = 1; i < bins.length; i++) {
      const diff = bins[i] - bins[i - 1];
      score += diff * diff;
    }
    if (score > bestScore) {
      bestScore = score;
      bestAngle = deg;
    }
  }
  return Number(bestAngle.toFixed(1));
}

/** Rotates rendered pages by angleDeg onto crisp white canvases to straighten skewed scans. */
export async function deskewPdfPages(
  pdfBase64: string,
  pageNumbers1Based: number[],
  angleDeg: number
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets = Array.from(new Set(pageNumbers1Based.filter((p) => p >= 1 && p <= total))).sort((a, b) => a - b);
  const rad = (angleDeg * Math.PI) / 180;

  for (const pNum of targets) {
    const rendered = await renderPageToDataUrl(pdfBase64, pNum, { scale: 1.85, format: 'png' });
    const img = await loadImageFromDataUrl(rendered.dataUrl);
    const canvas = document.createElement('canvas');
    canvas.width = img.width;
    canvas.height = img.height;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.translate(canvas.width / 2, canvas.height / 2);
    ctx.rotate(rad);
    ctx.drawImage(img, -img.width / 2, -img.height / 2);

    const jpgUrl = canvas.toDataURL('image/jpeg', 0.92);
    const idx = pNum - 1;
    const { width, height } = doc.getPage(idx).getSize();
    const embedded = await doc.embedJpg(base64ToUint8Array(jpgUrl));
    const newPage = doc.insertPage(idx, [width, height]);
    newPage.drawImage(embedded, { x: 0, y: 0, width, height });
    doc.removePage(idx + 1);
  }
  return uint8ArrayToBase64(await doc.save());
}

/** Applies color-space conversions (grayscale, B&W, sepia, invert, warm, muted, vivid) to selected pages. */
export async function convertPdfColors(
  pdfBase64: string,
  pageNumbers1Based: number[],
  options: { mode: ColorConvertMode; intensity: number; threshold: number; scale?: number }
): Promise<string> {
  const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets = Array.from(new Set(pageNumbers1Based.filter((p) => p >= 1 && p <= total))).sort((a, b) => a - b);

  for (const pNum of targets) {
    const rendered = await renderPageToDataUrl(pdfBase64, pNum, { scale: options.scale ?? 1.75, format: 'png' });
    const img = await loadImageFromDataUrl(rendered.dataUrl);
    const canvas = document.createElement('canvas');
    canvas.width = img.width;
    canvas.height = img.height;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0);
    applyColorTransformToCanvas(canvas, options);

    const jpgUrl = canvas.toDataURL('image/jpeg', 0.91);
    const idx = pNum - 1;
    const { width, height } = doc.getPage(idx).getSize();
    const embedded = await doc.embedJpg(base64ToUint8Array(jpgUrl));
    const newPage = doc.insertPage(idx, [width, height]);
    newPage.drawImage(embedded, { x: 0, y: 0, width, height });
    doc.removePage(idx + 1);
  }
  return uint8ArrayToBase64(await doc.save());
}



