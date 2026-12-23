import { PDFDocument } from 'pdf-lib';
import {
  Document as DocxDocument,
  Packer,
  Paragraph,
  HeadingLevel,
  TextRun,
} from 'docx';
import * as XLSX from 'xlsx';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { marked } from 'marked';
import {
  base64ToUint8Array,
  uint8ArrayToBase64,
  extractAllPagesText,
  renderPageToDataUrl,
  hasArabicChars,
  rasterImageToPngDataUrl,
  svgDataUrlToPngDataUrl,
  dataUrlToUint8Array,
} from './pdfEngine';
import { importPptxFile } from './pptxImporter';
import type { PdfBlueprint } from '../../server/smartPdfAi';

export type ConversionStatus = 'Implemented' | 'Experimental' | 'Planned';

export interface ConversionCapability {
  id: string;
  direction: 'from-pdf' | 'to-pdf';
  format: string;
  label: string;
  mime?: string;
  extension: string;
  status: ConversionStatus;
  fidelityNote: string;
}

export const CONVERSION_MATRIX: ConversionCapability[] = [
  // PDF -> Other
  { id: 'pdf-to-docx', direction: 'from-pdf', format: 'docx', label: 'Word (DOCX)', extension: 'docx', status: 'Implemented', fidelityNote: 'Real docx file with headings & paragraphs (+ Smart Writer handoff)' },
  { id: 'pdf-to-xlsx', direction: 'from-pdf', format: 'xlsx', label: 'Excel (XLSX)', extension: 'xlsx', status: 'Implemented', fidelityNote: 'Heuristic table/row extraction into SheetJS workbook (+ Smart Sheets handoff)' },
  { id: 'pdf-to-pptx', direction: 'from-pdf', format: 'pptx', label: 'PowerPoint (PPTX)', extension: 'pptx', status: 'Implemented', fidelityNote: 'Page-per-slide deck via PptxGenJS (+ Smart Slides handoff)' },
  { id: 'pdf-to-csv', direction: 'from-pdf', format: 'csv', label: 'CSV Table', extension: 'csv', status: 'Implemented', fidelityNote: 'UTF-8 BOM CSV with tab/multi-space table parsing' },
  { id: 'pdf-to-txt', direction: 'from-pdf', format: 'txt', label: 'Plain Text (TXT)', extension: 'txt', status: 'Implemented', fidelityNote: 'Full extracted UTF-8 text preserving page markers' },
  { id: 'pdf-to-rtf', direction: 'from-pdf', format: 'rtf', label: 'Rich Text (RTF)', extension: 'rtf', status: 'Implemented', fidelityNote: 'Unicode-escaped RTF compatible with Word & LibreOffice' },
  { id: 'pdf-to-html', direction: 'from-pdf', format: 'html', label: 'HTML Web Page', extension: 'html', status: 'Implemented', fidelityNote: 'Responsive styled HTML with automatic Arabic RTL direction' },
  { id: 'pdf-to-md', direction: 'from-pdf', format: 'md', label: 'Markdown (MD)', extension: 'md', status: 'Implemented', fidelityNote: 'Structured Markdown sections (+ Smart Writer handoff)' },
  { id: 'pdf-to-json', direction: 'from-pdf', format: 'json', label: 'JSON Data', extension: 'json', status: 'Implemented', fidelityNote: 'Page-indexed JSON with detected tables and metadata' },
  { id: 'pdf-to-xml', direction: 'from-pdf', format: 'xml', label: 'XML Document', extension: 'xml', status: 'Implemented', fidelityNote: 'Well-formed XML document schema' },
  { id: 'pdf-to-svg', direction: 'from-pdf', format: 'svg', label: 'SVG Page', extension: 'svg', status: 'Implemented', fidelityNote: 'High-DPI page embedded inside scalable SVG wrapper' },
  { id: 'pdf-to-png', direction: 'from-pdf', format: 'png', label: 'PNG Images (ZIP)', extension: 'zip', status: 'Implemented', fidelityNote: 'Renders all pages at crisp DPI into a single downloadable ZIP' },
  { id: 'pdf-to-jpg', direction: 'from-pdf', format: 'jpg', label: 'JPG Images (ZIP)', extension: 'zip', status: 'Implemented', fidelityNote: 'Compressed JPEG images for every page in ZIP' },
  { id: 'pdf-to-webp', direction: 'from-pdf', format: 'webp', label: 'WEBP Images (ZIP)', extension: 'zip', status: 'Implemented', fidelityNote: 'Modern lightweight WEBP images for all pages in ZIP' },
  { id: 'pdf-to-pdfa', direction: 'from-pdf', format: 'pdfa', label: 'PDF/A-lite Metadata', extension: 'pdf', status: 'Experimental', fidelityNote: 'Adds archival metadata/producer; full ISO 19005 validation requires server/native Ghostscript' },
  { id: 'pdf-to-doc', direction: 'from-pdf', format: 'doc', label: 'Legacy Word (DOC)', extension: 'doc', status: 'Planned', fidelityNote: 'Requires LibreOffice headless server converter' },
  { id: 'pdf-to-odt', direction: 'from-pdf', format: 'odt', label: 'OpenDocument (ODT/ODS/ODP)', extension: 'odt', status: 'Planned', fidelityNote: 'Requires LibreOffice headless server converter' },
  { id: 'pdf-to-epub', direction: 'from-pdf', format: 'epub', label: 'E-Book (EPUB)', extension: 'epub', status: 'Planned', fidelityNote: 'Reflowable EPUB packaging scheduled for next milestone' },

  // Other -> PDF
  { id: 'img-to-pdf', direction: 'to-pdf', format: 'image', label: 'Images (PNG/JPG/WEBP/GIF/BMP)', extension: 'pdf', status: 'Implemented', fidelityNote: 'Multi-image drag-and-drop merge into crisp PDF pages' },
  { id: 'svg-to-pdf', direction: 'to-pdf', format: 'svg', label: 'Vector (SVG)', extension: 'pdf', status: 'Implemented', fidelityNote: 'High-DPI SVG rasterization into PDF' },
  { id: 'docx-to-pdf', direction: 'to-pdf', format: 'docx', label: 'Word (DOCX)', extension: 'pdf', status: 'Implemented', fidelityNote: 'Parses real DOCX via Mammoth & renders RTL-aware pages to PDF' },
  { id: 'xlsx-to-pdf', direction: 'to-pdf', format: 'xlsx', label: 'Excel (XLSX/XLS)', extension: 'pdf', status: 'Implemented', fidelityNote: 'Renders spreadsheet tables cleanly via SheetJS to A4 PDF' },
  { id: 'pptx-to-pdf', direction: 'to-pdf', format: 'pptx', label: 'PowerPoint (PPTX)', extension: 'pdf', status: 'Implemented', fidelityNote: 'Uses Smart Slides PPTX importer to render slides as landscape PDF' },
  { id: 'csv-to-pdf', direction: 'to-pdf', format: 'csv', label: 'CSV Spreadsheet', extension: 'pdf', status: 'Implemented', fidelityNote: 'Formatted multi-page table PDF' },
  { id: 'txt-to-pdf', direction: 'to-pdf', format: 'txt', label: 'Plain Text (TXT)', extension: 'pdf', status: 'Implemented', fidelityNote: 'RTL/Unicode-safe Canvas page rendering' },
  { id: 'md-to-pdf', direction: 'to-pdf', format: 'md', label: 'Markdown (MD)', extension: 'pdf', status: 'Implemented', fidelityNote: 'Styled headings, lists, and code rendered to PDF' },
  { id: 'html-to-pdf', direction: 'to-pdf', format: 'html', label: 'HTML Web File', extension: 'pdf', status: 'Implemented', fidelityNote: 'Clean text/structure extraction to multi-page RTL-safe PDF' },
  { id: 'json-to-pdf', direction: 'to-pdf', format: 'json', label: 'JSON / XML Data', extension: 'pdf', status: 'Implemented', fidelityNote: 'Pretty-printed monospace data pages' },
  { id: 'cad-to-pdf', direction: 'to-pdf', format: 'cad', label: 'CAD / Email (DWG/DXF/EML/MSG)', extension: 'pdf', status: 'Planned', fidelityNote: 'Requires desktop/native server rendering engine' },
];

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function escapeRtf(str: string): string {
  let out = '';
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    const code = str.charCodeAt(i);
    if (ch === '\\' || ch === '{' || ch === '}') out += `\\${ch}`;
    else if (ch === '\n') out += '\\par\n';
    else if (code < 128) out += ch;
    else out += `\\u${code}?`;
  }
  return out;
}

export function detectTablesFromText(text: string): string[][] {
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  const rows: string[][] = [];
  for (const line of lines) {
    // Split on tabs, pipes, or 2+ spaces
    const cells = line.includes('|')
      ? line.split('|').map((c) => c.trim()).filter(Boolean)
      : line.split(/\t| {2,}/).map((c) => c.trim()).filter(Boolean);
    if (cells.length >= 2) {
      rows.push(cells);
    }
  }
  return rows;
}

export interface ConvertFromPdfResult {
  blob: Blob;
  filename: string;
  previewText: string;
  note: string;
}

export async function convertPdfToFormat(
  pdfBase64: string,
  baseTitle: string,
  format: string,
  options?: { qualityScale?: number; pageNumber?: number; rtl?: boolean }
): Promise<ConvertFromPdfResult> {
  const safeName = baseTitle.replace(/\.pdf$/i, '').trim() || 'document';
  const extracted = await extractAllPagesText(pdfBase64);
  const text = extracted.combinedText || '';
  const isRtl = options?.rtl ?? hasArabicChars(text);
  const scale = options?.qualityScale ?? 1.5;

  if (format === 'txt') {
    return {
      blob: new Blob([text], { type: 'text/plain;charset=utf-8' }),
      filename: `${safeName}.txt`,
      previewText: text.slice(0, 1200),
      note: `Exported ${extracted.pageCount} page(s) as UTF-8 text.`,
    };
  }

  if (format === 'md') {
    const md = extracted.pageTexts
      .map((t, i) => `## Page ${i + 1}\n\n${t || '_[No extractable text — consider running OCR]_'}`)
      .join('\n\n---\n\n');
    return {
      blob: new Blob([`# ${safeName}\n\n${md}\n`], { type: 'text/markdown;charset=utf-8' }),
      filename: `${safeName}.md`,
      previewText: md.slice(0, 1200),
      note: `Generated Markdown with ${extracted.pageCount} section(s).`,
    };
  }

  if (format === 'html') {
    const dir = isRtl ? 'rtl' : 'ltr';
    const body = extracted.pageTexts
      .map(
        (t, i) =>
          `<section class="page"><h2>Page ${i + 1}</h2><p>${escapeXml(t).replace(/\n/g, '<br/>') || '<em>No extractable text</em>'}</p></section>`
      )
      .join('\n');
    const html = `<!doctype html><html lang="${isRtl ? 'ar' : 'en'}" dir="${dir}"><head><meta charset="utf-8"><title>${escapeXml(safeName)}</title><style>body{font-family:system-ui,"Cairo",sans-serif;max-width:860px;margin:2rem auto;padding:0 1rem;background:#f8fafc;color:#0f172a;line-height:1.7}.page{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:1.5rem 2rem;margin-bottom:1.25rem;box-shadow:0 1px 3px rgba(0,0,0,.05)}h1{font-size:1.8rem}h2{font-size:1rem;color:#2563eb;border-bottom:1px solid #e2e8f0;padding-bottom:.4rem}</style></head><body><h1>${escapeXml(safeName)}</h1>${body}</body></html>`;
    return {
      blob: new Blob([html], { type: 'text/html;charset=utf-8' }),
      filename: `${safeName}.html`,
      previewText: html.slice(0, 1200),
      note: `Generated styled ${dir.toUpperCase()} HTML document.`,
    };
  }

  if (format === 'rtf') {
    const rtf = `{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}}\\fs22 ${isRtl ? '\\rtlpar ' : ''}\\b ${escapeRtf(safeName)}\\b0\\par\\par ${escapeRtf(text)}}`;
    return {
      blob: new Blob([rtf], { type: 'application/rtf;charset=utf-8' }),
      filename: `${safeName}.rtf`,
      previewText: text.slice(0, 1200),
      note: 'Generated Unicode-safe RTF file.',
    };
  }

  if (format === 'json') {
    const tables = detectTablesFromText(text);
    const payload = {
      title: safeName,
      pageCount: extracted.pageCount,
      languageHint: isRtl ? 'ar/rtl' : 'latin/ltr',
      exportedAt: new Date().toISOString(),
      pages: extracted.pageTexts.map((t, i) => ({ page: i + 1, wordCount: t.split(/\s+/).filter(Boolean).length, text: t })),
      detectedTableRows: tables,
    };
    const json = JSON.stringify(payload, null, 2);
    return {
      blob: new Blob([json], { type: 'application/json;charset=utf-8' }),
      filename: `${safeName}.json`,
      previewText: json.slice(0, 1200),
      note: `Exported ${extracted.pageCount} page(s) and ${tables.length} detected table row(s).`,
    };
  }

  if (format === 'xml') {
    const xml = `<?xml version="1.0" encoding="UTF-8"?>\n<document title="${escapeXml(safeName)}" pageCount="${extracted.pageCount}" dir="${isRtl ? 'rtl' : 'ltr'}">\n${extracted.pageTexts
      .map((t, i) => `  <page number="${i + 1}">${escapeXml(t)}</page>`)
      .join('\n')}\n</document>`;
    return {
      blob: new Blob([xml], { type: 'application/xml;charset=utf-8' }),
      filename: `${safeName}.xml`,
      previewText: xml.slice(0, 1200),
      note: 'Generated well-formed XML file.',
    };
  }

  if (format === 'csv') {
    const detected = detectTablesFromText(text);
    const rows =
      detected.length > 0
        ? detected
        : [['Page', 'Content'], ...extracted.pageTexts.map((t, i) => [String(i + 1), t])];
    const csv = '\uFEFF' + rows.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(',')).join('\r\n');
    return {
      blob: new Blob([csv], { type: 'text/csv;charset=utf-8' }),
      filename: `${safeName}.csv`,
      previewText: csv.slice(0, 1200),
      note: `Exported ${rows.length} CSV row(s) with UTF-8 BOM.`,
    };
  }

  if (format === 'xlsx') {
    const wb = XLSX.utils.book_new();
    const detected = detectTablesFromText(text);
    if (detected.length > 0) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(detected), 'DetectedTables');
    }
    const pageRows = [['Page', 'Word Count', 'Text'], ...extracted.pageTexts.map((t, i) => [i + 1, t.split(/\s+/).filter(Boolean).length, t])];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(pageRows), 'PagesText');
    const arr = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    return {
      blob: new Blob([arr], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
      filename: `${safeName}.xlsx`,
      previewText: `Sheet 1: ${detected.length} table rows | Sheet 2: ${extracted.pageCount} page text rows.`,
      note: 'Exported real Excel XLSX workbook.',
    };
  }

  if (format === 'docx') {
    const children: Paragraph[] = [
      new Paragraph({ text: safeName, heading: HeadingLevel.TITLE, bidirectional: isRtl }),
    ];
    extracted.pageTexts.forEach((t, i) => {
      children.push(
        new Paragraph({
          text: `Page ${i + 1}`,
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 240, after: 100 },
        })
      );
      children.push(
        new Paragraph({
          bidirectional: isRtl,
          children: [new TextRun({ text: t || '[No extractable text]', size: 22 })],
          spacing: { after: 140 },
        })
      );
    });
    const doc = new DocxDocument({ sections: [{ children }] });
    const blob = await Packer.toBlob(doc);
    return {
      blob,
      filename: `${safeName}.docx`,
      previewText: text.slice(0, 1000),
      note: `Exported real DOCX with ${extracted.pageCount} page section(s).`,
    };
  }

  if (format === 'pptx') {
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_16x9';
    extracted.pageTexts.slice(0, 40).forEach((t, i) => {
      const slide = pptx.addSlide();
      slide.background = { color: '0F172A' };
      slide.addText(`${safeName} — Page ${i + 1}`, {
        x: 0.6,
        y: 0.4,
        w: 8.8,
        h: 0.6,
        color: '60A5FA',
        fontSize: 20,
        bold: true,
        rtlMode: isRtl,
      });
      slide.addText((t || '[Image/scanned page — run OCR first]').slice(0, 950), {
        x: 0.6,
        y: 1.2,
        w: 8.8,
        h: 3.9,
        color: 'F1F5F9',
        fontSize: 13,
        valign: 'top',
        rtlMode: isRtl,
      });
    });
    const out = await pptx.write({ outputType: 'blob' });
    return {
      blob: out as Blob,
      filename: `${safeName}.pptx`,
      previewText: `Generated ${Math.min(40, extracted.pageCount)} slide(s).`,
      note: 'Exported real PowerPoint PPTX deck.',
    };
  }

  if (format === 'svg') {
    const pNum = Math.max(1, Math.min(extracted.pageCount, options?.pageNumber ?? 1));
    const rendered = await renderPageToDataUrl(pdfBase64, pNum, { scale, format: 'png' });
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${rendered.width}" height="${rendered.height}" viewBox="0 0 ${rendered.width} ${rendered.height}"><image href="${rendered.dataUrl}" width="${rendered.width}" height="${rendered.height}" /></svg>`;
    return {
      blob: new Blob([svg], { type: 'image/svg+xml;charset=utf-8' }),
      filename: `${safeName}_page_${pNum}.svg`,
      previewText: `SVG page ${pNum} (${rendered.width}×${rendered.height}px)`,
      note: `Exported page ${pNum} wrapped as high-DPI SVG.`,
    };
  }

  if (format === 'png' || format === 'jpg' || format === 'webp') {
    const zip = new JSZip();
    const imgFmt = format === 'jpg' ? 'jpeg' : format;
    const ext = format;
    for (let p = 1; p <= extracted.pageCount; p++) {
      const r = await renderPageToDataUrl(pdfBase64, p, { scale, format: imgFmt as 'png' | 'jpeg' | 'webp', quality: 0.9 });
      zip.file(`${safeName}_page_${String(p).padStart(2, '0')}.${ext}`, r.dataUrl.split(',')[1], { base64: true });
    }
    const blob = await zip.generateAsync({ type: 'blob' });
    return {
      blob,
      filename: `${safeName}_${ext}_pages.zip`,
      previewText: `Bundled ${extracted.pageCount} ${ext.toUpperCase()} image(s) inside ZIP.`,
      note: `Rendered all ${extracted.pageCount} page(s) at ${scale}x DPI.`,
    };
  }

  if (format === 'pdfa') {
    const doc = await PDFDocument.load(base64ToUint8Array(pdfBase64), { ignoreEncryption: true });
    doc.setTitle(doc.getTitle() || safeName);
    doc.setSubject('PDF/A-lite archival metadata copy');
    doc.setKeywords(['PDF/A-lite', 'Archival', 'SmartPDF']);
    doc.setProducer('Smart PDF AI (Experimental PDF/A-lite)');
    doc.setModificationDate(new Date());
    const saved = await doc.save({ useObjectStreams: false });
    const ab = saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
    return {
      blob: new Blob([ab], { type: 'application/pdf' }),
      filename: `${safeName}_pdfa_lite.pdf`,
      previewText: 'Tagged PDF/A-lite metadata copy (not full ISO 19005 validated).',
      note: 'Experimental PDF/A-lite copy saved. Full ISO compliance requires Ghostscript/native validation.',
    };
  }

  throw new Error(`Format "${format}" is not yet implemented in browser runtime.`);
}

// ---------- Canvas Multi-Page RTL-Safe Text / Document Renderer ----------
async function renderLinesToPdfBase64(
  title: string,
  blocks: Array<{ kind: 'h1' | 'h2' | 'p' | 'mono' | 'table'; text?: string; rows?: string[][] }>,
  options?: { landscape?: boolean; accentColor?: string; footer?: string }
): Promise<string> {
  const pageW = options?.landscape ? 842 : 595;
  const pageH = options?.landscape ? 595 : 842;
  const scale = 2;
  const marginX = 42 * scale;
  const marginTop = 44 * scale;
  const marginBottom = 42 * scale;
  const contentW = pageW * scale - marginX * 2;
  const accent = options?.accentColor || '#2563EB';
  const isRtl = hasArabicChars(title + ' ' + blocks.map((b) => b.text || '').join(' ').slice(0, 400));

  const canvases: HTMLCanvasElement[] = [];
  let canvas = document.createElement('canvas');
  canvas.width = pageW * scale;
  canvas.height = pageH * scale;
  let ctx = canvas.getContext('2d')!;
  let y = marginTop;

  const paintPageFrame = (c: CanvasRenderingContext2D) => {
    c.fillStyle = '#FFFFFF';
    c.fillRect(0, 0, pageW * scale, pageH * scale);
    c.fillStyle = accent;
    c.fillRect(0, 0, pageW * scale, 6 * scale);
  };
  paintPageFrame(ctx);

  const newPage = () => {
    canvases.push(canvas);
    canvas = document.createElement('canvas');
    canvas.width = pageW * scale;
    canvas.height = pageH * scale;
    ctx = canvas.getContext('2d')!;
    paintPageFrame(ctx);
    y = marginTop;
  };

  const wrapAndDraw = (text: string, fontSize: number, bold: boolean, color: string, lineMul = 1.45, mono = false, gapAfter = 8) => {
    ctx.font = `${bold ? 'bold ' : ''}${fontSize * scale}px ${mono ? 'ui-monospace, monospace' : '"Cairo", "Noto Sans Arabic", "Segoe UI", system-ui, sans-serif'}`;
    ctx.fillStyle = color;
    ctx.direction = isRtl && !mono ? 'rtl' : 'ltr';
    ctx.textAlign = isRtl && !mono ? 'right' : 'left';
    const x = isRtl && !mono ? pageW * scale - marginX : marginX;
    const lh = fontSize * lineMul * scale;

    for (const para of text.split(/\r?\n/)) {
      const words = para.split(' ');
      let line = '';
      for (const word of words) {
        const test = line ? `${line} ${word}` : word;
        if (ctx.measureText(test).width > contentW && line) {
          if (y + lh > pageH * scale - marginBottom) newPage();
          ctx.fillText(line, x, y);
          y += lh;
          line = word;
        } else {
          line = test;
        }
      }
      if (y + lh > pageH * scale - marginBottom) newPage();
      ctx.fillText(line || ' ', x, y);
      y += lh;
    }
    y += gapAfter * scale;
  };

  wrapAndDraw(title, 20, true, '#0F172A', 1.3, false, 14);
  for (const b of blocks) {
    if (b.kind === 'h1' && b.text) wrapAndDraw(b.text, 16, true, '#0F172A', 1.35, false, 8);
    else if (b.kind === 'h2' && b.text) wrapAndDraw(b.text, 12.5, true, accent, 1.35, false, 5);
    else if (b.kind === 'p' && b.text) wrapAndDraw(b.text, 10.5, false, '#334155', 1.5, false, 8);
    else if (b.kind === 'mono' && b.text) wrapAndDraw(b.text, 8.5, false, '#1E293B', 1.4, true, 6);
    else if (b.kind === 'table' && b.rows && b.rows.length > 0) {
      const colCount = Math.max(1, ...b.rows.map((r) => r.length));
      const colW = contentW / colCount;
      const rowH = 22 * scale;
      for (let ri = 0; ri < Math.min(b.rows.length, 300); ri++) {
        if (y + rowH > pageH * scale - marginBottom) newPage();
        const row = b.rows[ri];
        ctx.fillStyle = ri === 0 ? accent : ri % 2 === 0 ? '#F8FAFC' : '#FFFFFF';
        ctx.fillRect(marginX, y - 4 * scale, contentW, rowH);
        ctx.strokeStyle = '#CBD5E1';
        ctx.lineWidth = scale * 0.6;
        ctx.strokeRect(marginX, y - 4 * scale, contentW, rowH);
        ctx.font = `${ri === 0 ? 'bold ' : ''}${8.5 * scale}px "Cairo", "Segoe UI", system-ui, sans-serif`;
        ctx.fillStyle = ri === 0 ? '#FFFFFF' : '#1E293B';
        ctx.direction = isRtl ? 'rtl' : 'ltr';
        ctx.textAlign = isRtl ? 'right' : 'left';
        for (let ci = 0; ci < colCount; ci++) {
          const val = String(row[ci] ?? '').slice(0, 42);
          const cellX = isRtl ? pageW * scale - marginX - ci * colW - 6 * scale : marginX + ci * colW + 6 * scale;
          ctx.fillText(val, cellX, y + 10 * scale, colW - 12 * scale);
        }
        y += rowH;
      }
      y += 10 * scale;
    }
  }
  canvases.push(canvas);

  const out = await PDFDocument.create();
  for (let i = 0; i < canvases.length; i++) {
    const c = canvases[i];
    const cc = c.getContext('2d')!;
    cc.font = `${8.5 * scale}px system-ui, sans-serif`;
    cc.fillStyle = '#64748B';
    cc.direction = 'ltr';
    cc.textAlign = 'center';
    cc.fillText(`${options?.footer || title}  •  ${i + 1} / ${canvases.length}`, (pageW * scale) / 2, pageH * scale - 18 * scale);

    const jpg = await out.embedJpg(base64ToUint8Array(c.toDataURL('image/jpeg', 0.9)));
    const page = out.addPage([pageW, pageH]);
    page.drawImage(jpg, { x: 0, y: 0, width: pageW, height: pageH });
  }
  return uint8ArrayToBase64(await out.save({ useObjectStreams: true }));
}

// ---------- Convert External Files -> PDF ----------
export async function convertFilesToPdfBase64(files: File[]): Promise<{ pdfBase64: string; summary: string }> {
  if (!files.length) throw new Error('Select at least one file to convert.');
  const pdfParts: string[] = [];
  const names: string[] = [];

  for (const file of files) {
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    names.push(file.name);

    if (ext === 'pdf') {
      const ab = await file.arrayBuffer();
      pdfParts.push(uint8ArrayToBase64(new Uint8Array(ab)));
    } else if (['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'].includes(ext)) {
      const dataUrl = await fileToDataUrl(file);
      const doc = await PDFDocument.create();
      let embedded;
      if (ext === 'jpg' || ext === 'jpeg') {
        embedded = await doc.embedJpg(dataUrlToUint8Array(dataUrl).bytes);
      } else if (ext === 'png') {
        embedded = await doc.embedPng(dataUrlToUint8Array(dataUrl).bytes);
      } else {
        const png = await rasterImageToPngDataUrl(dataUrl);
        embedded = await doc.embedPng(dataUrlToUint8Array(png).bytes);
      }
      const w = Math.min(842, Math.max(200, embedded.width));
      const h = (embedded.height / Math.max(1, embedded.width)) * w;
      const page = doc.addPage([w, h]);
      page.drawImage(embedded, { x: 0, y: 0, width: w, height: h });
      pdfParts.push(uint8ArrayToBase64(await doc.save()));
    } else if (ext === 'svg') {
      const txt = await file.text();
      const png = await svgDataUrlToPngDataUrl(txt, 1400);
      const doc = await PDFDocument.create();
      const embedded = await doc.embedPng(dataUrlToUint8Array(png).bytes);
      const page = doc.addPage([595.28, (embedded.height / Math.max(1, embedded.width)) * 595.28]);
      page.drawImage(embedded, { x: 0, y: 0, width: page.getWidth(), height: page.getHeight() });
      pdfParts.push(uint8ArrayToBase64(await doc.save()));
    } else if (ext === 'docx') {
      const ab = await file.arrayBuffer();
      const res = await mammoth.extractRawText({ arrayBuffer: ab });
      const blocks = res.value
        .split(/\n{2,}/)
        .filter((s) => s.trim())
        .map((p, i) => ({ kind: (i === 0 ? 'h1' : 'p') as 'h1' | 'p', text: p.trim() }));
      pdfParts.push(await renderLinesToPdfBase64(file.name.replace(/\.docx$/i, ''), blocks));
    } else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
      const ab = await file.arrayBuffer();
      const wb = XLSX.read(ab, { type: 'array' });
      const blocks: Array<{ kind: 'h2' | 'table'; text?: string; rows?: string[][] }> = [];
      for (const sn of wb.SheetNames) {
        blocks.push({ kind: 'h2', text: `Sheet: ${sn}` });
        const rows = XLSX.utils.sheet_to_json<string[]>(wb.Sheets[sn], { header: 1 }).map((r) =>
          (r || []).map((c) => String(c ?? ''))
        );
        blocks.push({ kind: 'table', rows });
      }
      pdfParts.push(await renderLinesToPdfBase64(file.name, blocks, { landscape: true }));
    } else if (ext === 'pptx') {
      const ab = await file.arrayBuffer();
      const deck = await importPptxFile(ab);
      const blocks: Array<{ kind: 'h1' | 'h2' | 'p'; text: string }> = [];
      deck.slides.forEach((s, i) => {
        blocks.push({ kind: 'h2', text: `Slide ${i + 1}: ${s.title || 'Untitled'}` });
        if (s.subtitle) blocks.push({ kind: 'p', text: s.subtitle });
        (s.bullets || []).forEach((b) => blocks.push({ kind: 'p', text: `• ${b}` }));
        (s.elements || [])
          .filter((el) => el.kind === 'textbox' && el.text?.trim())
          .forEach((el) => blocks.push({ kind: 'p', text: el.text!.trim() }));
        if (s.notes?.trim()) blocks.push({ kind: 'p', text: `Notes: ${s.notes.trim()}` });
      });
      pdfParts.push(await renderLinesToPdfBase64(file.name.replace(/\.pptx$/i, ''), blocks, { landscape: true }));
    } else if (ext === 'md') {
      const md = await file.text();
      const html = await marked.parse(md);
      const plain = stripHtmlToLines(html);
      pdfParts.push(
        await renderLinesToPdfBase64(
          file.name.replace(/\.md$/i, ''),
          plain.map((p) => ({ kind: p.startsWith('#') ? 'h2' : 'p', text: p.replace(/^#+\s*/, '') }))
        )
      );
    } else if (ext === 'html' || ext === 'htm') {
      const html = await file.text();
      const plain = stripHtmlToLines(html);
      pdfParts.push(await renderLinesToPdfBase64(file.name, plain.map((p) => ({ kind: 'p', text: p }))));
    } else if (ext === 'json' || ext === 'xml') {
      const raw = await file.text();
      const pretty = ext === 'json' ? tryPrettyJson(raw) : raw;
      pdfParts.push(await renderLinesToPdfBase64(file.name, [{ kind: 'mono', text: pretty }]));
    } else if (ext === 'txt' || ext === 'rtf') {
      const raw = await file.text();
      const text = ext === 'rtf' ? raw.replace(/\\[a-z]+\d* ?|[{}]/g, ' ').replace(/\s+/g, ' ').trim() : raw;
      pdfParts.push(await renderLinesToPdfBase64(file.name, [{ kind: 'p', text }]));
    } else {
      throw new Error(`Unsupported file type ".${ext}". See the Conversion Matrix for implemented vs planned formats.`);
    }
  }

  const merged = await PDFDocument.create();
  for (const part of pdfParts) {
    const doc = await PDFDocument.load(base64ToUint8Array(part), { ignoreEncryption: true });
    const copied = await merged.copyPages(doc, doc.getPageIndices());
    copied.forEach((p) => merged.addPage(p));
  }
  const saved = await merged.save({ useObjectStreams: true });
  return {
    pdfBase64: uint8ArrayToBase64(saved),
    summary: `Converted ${names.length} file(s) (${names.join(', ')}) into ${merged.getPageCount()} PDF page(s).`,
  };
}

function tryPrettyJson(raw: string): string {
  try {
    return JSON.stringify(JSON.parse(raw), null, 2);
  } catch {
    return raw;
  }
}

function stripHtmlToLines(html: string): string[] {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const lines: string[] = [];
  doc.body.querySelectorAll('h1,h2,h3,h4,p,li,tr').forEach((el) => {
    const txt = (el.textContent || '').trim();
    if (!txt) return;
    if (/^H[1-4]$/.test(el.tagName)) lines.push(`## ${txt}`);
    else if (el.tagName === 'LI') lines.push(`• ${txt}`);
    else lines.push(txt);
  });
  if (!lines.length && doc.body.textContent?.trim()) {
    lines.push(doc.body.textContent.trim());
  }
  return lines;
}

function fileToDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(new Error(`Failed to read ${file.name}`));
    reader.readAsDataURL(file);
  });
}

// ---------- AI Document Creator -> Real Multi-Page Styled PDF ----------
export async function buildPdfFromBlueprint(bp: PdfBlueprint): Promise<{ pdfBase64: string; pageCount: number; plainText: string }> {
  const scale = 2;
  const pageW = 595;
  const pageH = 842;
  const W = pageW * scale;
  const H = pageH * scale;
  const padX = 48 * scale;
  const isRtl = bp.language === 'ar' || hasArabicChars(bp.title + ' ' + bp.subtitle);
  const accent = bp.accentColor || '#2563EB';

  const pages: HTMLCanvasElement[] = [];
  const makeCanvas = () => {
    const c = document.createElement('canvas');
    c.width = W;
    c.height = H;
    return c;
  };

  // --- Cover Page ---
  {
    const c = makeCanvas();
    const ctx = c.getContext('2d')!;
    const grad = ctx.createLinearGradient(0, 0, W, H);
    grad.addColorStop(0, '#0F172A');
    grad.addColorStop(0.55, '#1E293B');
    grad.addColorStop(1, accent);
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, W, H);

    // Decorative geometric circles
    ctx.save();
    ctx.globalAlpha = 0.14;
    ctx.fillStyle = '#FFFFFF';
    ctx.beginPath();
    ctx.arc(W * 0.85, H * 0.18, 170 * scale, 0, Math.PI * 2);
    ctx.fill();
    ctx.beginPath();
    ctx.arc(W * 0.12, H * 0.86, 220 * scale, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();

    // Accent bar
    ctx.fillStyle = '#FFFFFF';
    const barX = isRtl ? W - padX - 84 * scale : padX;
    ctx.fillRect(barX, 220 * scale, 84 * scale, 6 * scale);

    ctx.direction = isRtl ? 'rtl' : 'ltr';
    ctx.textAlign = isRtl ? 'right' : 'left';
    const tx = isRtl ? W - padX : padX;

    ctx.font = `bold ${11 * scale}px "Cairo", "Segoe UI", system-ui, sans-serif`;
    ctx.fillStyle = 'rgba(255,255,255,0.75)';
    ctx.fillText((bp.templateId || 'PROFESSIONAL REPORT').replace(/_/g, ' ').toUpperCase(), tx, 200 * scale);

    // Wrapped title
    ctx.font = `bold ${30 * scale}px "Cairo", "Noto Sans Arabic", "Segoe UI", system-ui, sans-serif`;
    ctx.fillStyle = '#FFFFFF';
    let ty = 285 * scale;
    ty = drawWrapped(ctx, bp.title, tx, ty, W - padX * 2, 42 * scale);

    if (bp.subtitle) {
      ctx.font = `${15 * scale}px "Cairo", "Noto Sans Arabic", "Segoe UI", system-ui, sans-serif`;
      ctx.fillStyle = 'rgba(241,245,249,0.88)';
      drawWrapped(ctx, bp.subtitle, tx, ty + 18 * scale, W - padX * 2, 24 * scale);
    }

    // KPI strip on cover
    if (bp.kpis && bp.kpis.length > 0) {
      const kpis = bp.kpis.slice(0, 3);
      const cardGap = 14 * scale;
      const cardW = (W - padX * 2 - cardGap * (kpis.length - 1)) / kpis.length;
      const cardY = H - 230 * scale;
      kpis.forEach((k, i) => {
        const cx = padX + i * (cardW + cardGap);
        ctx.fillStyle = 'rgba(255,255,255,0.12)';
        ctx.beginPath();
        ctx.roundRect(cx, cardY, cardW, 92 * scale, 10 * scale);
        ctx.fill();
        ctx.textAlign = 'center';
        ctx.direction = isRtl ? 'rtl' : 'ltr';
        ctx.font = `bold ${22 * scale}px "Cairo", system-ui, sans-serif`;
        ctx.fillStyle = '#FFFFFF';
        ctx.fillText(k.value, cx + cardW / 2, cardY + 42 * scale, cardW - 16 * scale);
        ctx.font = `${10 * scale}px "Cairo", system-ui, sans-serif`;
        ctx.fillStyle = 'rgba(255,255,255,0.82)';
        ctx.fillText(k.label, cx + cardW / 2, cardY + 68 * scale, cardW - 16 * scale);
      });
    }

    ctx.textAlign = isRtl ? 'right' : 'left';
    ctx.font = `${10.5 * scale}px "Cairo", system-ui, sans-serif`;
    ctx.fillStyle = 'rgba(255,255,255,0.72)';
    ctx.fillText(`${bp.author || 'Smart PDF AI'}  •  ${new Date().toLocaleDateString()}`, tx, H - 64 * scale);
    pages.push(c);
  }

  // --- Content Pages ---
  let cur = makeCanvas();
  let ctx = cur.getContext('2d')!;
  const initBodyPage = () => {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, W, H);
    ctx.fillStyle = accent;
    ctx.fillRect(0, 0, W, 5 * scale);
    ctx.direction = isRtl ? 'rtl' : 'ltr';
    ctx.textAlign = isRtl ? 'right' : 'left';
    ctx.font = `${8.5 * scale}px "Cairo", system-ui, sans-serif`;
    ctx.fillStyle = '#94A3B8';
    ctx.fillText(bp.title.slice(0, 64), isRtl ? W - padX : padX, 26 * scale);
    ctx.strokeStyle = '#E2E8F0';
    ctx.lineWidth = scale;
    ctx.beginPath();
    ctx.moveTo(padX, 36 * scale);
    ctx.lineTo(W - padX, 36 * scale);
    ctx.stroke();
  };
  initBodyPage();
  let y = 62 * scale;
  const maxY = H - 56 * scale;
  const tx = isRtl ? W - padX : padX;
  const textW = W - padX * 2;

  const ensureSpace = (neededPx: number) => {
    if (y + neededPx > maxY) {
      pages.push(cur);
      cur = makeCanvas();
      ctx = cur.getContext('2d')!;
      initBodyPage();
      y = 62 * scale;
    }
  };

  // Optional TOC
  if (bp.includeToc !== false && bp.sections.length > 1) {
    ctx.font = `bold ${15 * scale}px "Cairo", system-ui, sans-serif`;
    ctx.fillStyle = accent;
    ctx.direction = isRtl ? 'rtl' : 'ltr';
    ctx.textAlign = isRtl ? 'right' : 'left';
    ctx.fillText(isRtl ? 'جدول المحتويات' : bp.language === 'fr' ? 'Table des matières' : 'Table of Contents', tx, y);
    y += 28 * scale;
    bp.sections.forEach((sec, idx) => {
      ensureSpace(22 * scale);
      ctx.font = `${11 * scale}px "Cairo", system-ui, sans-serif`;
      ctx.fillStyle = '#334155';
      ctx.fillText(`${idx + 1}.  ${sec.heading}`, tx, y);
      y += 20 * scale;
    });
    y += 18 * scale;
  }

  for (let sIdx = 0; sIdx < bp.sections.length; sIdx++) {
    const sec = bp.sections[sIdx];
    ensureSpace(64 * scale);
    ctx.fillStyle = accent;
    ctx.fillRect(isRtl ? W - padX - 4 * scale : padX, y - 14 * scale, 4 * scale, 22 * scale);
    ctx.font = `bold ${15 * scale}px "Cairo", "Noto Sans Arabic", system-ui, sans-serif`;
    ctx.fillStyle = '#0F172A';
    ctx.direction = isRtl ? 'rtl' : 'ltr';
    ctx.textAlign = isRtl ? 'right' : 'left';
    ctx.fillText(`${sIdx + 1}. ${sec.heading}`, isRtl ? W - padX - 12 * scale : padX + 12 * scale, y, textW - 16 * scale);
    y += 28 * scale;

    for (const para of sec.paragraphs || []) {
      ensureSpace(34 * scale);
      ctx.font = `${10.5 * scale}px "Cairo", "Noto Sans Arabic", system-ui, sans-serif`;
      ctx.fillStyle = '#334155';
      ctx.direction = isRtl ? 'rtl' : 'ltr';
      ctx.textAlign = isRtl ? 'right' : 'left';
      y = drawWrapped(ctx, para, tx, y, textW, 17 * scale) + 8 * scale;
    }

    if (sec.bullets && sec.bullets.length > 0) {
      for (const b of sec.bullets) {
        ensureSpace(24 * scale);
        ctx.font = `${10.2 * scale}px "Cairo", system-ui, sans-serif`;
        ctx.fillStyle = '#1E293B';
        ctx.direction = isRtl ? 'rtl' : 'ltr';
        ctx.textAlign = isRtl ? 'right' : 'left';
        y = drawWrapped(ctx, `•  ${b}`, tx, y, textW - 12 * scale, 16 * scale) + 4 * scale;
      }
      y += 6 * scale;
    }

    if (sec.callout) {
      ensureSpace(58 * scale);
      ctx.fillStyle = '#EFF6FF';
      ctx.beginPath();
      ctx.roundRect(padX, y, textW, 46 * scale, 8 * scale);
      ctx.fill();
      ctx.fillStyle = accent;
      ctx.fillRect(isRtl ? W - padX - 4 * scale : padX, y, 4 * scale, 46 * scale);
      ctx.font = `bold ${9.8 * scale}px "Cairo", system-ui, sans-serif`;
      ctx.fillStyle = '#1E3A8A';
      ctx.direction = isRtl ? 'rtl' : 'ltr';
      ctx.textAlign = isRtl ? 'right' : 'left';
      ctx.fillText(sec.callout, isRtl ? W - padX - 14 * scale : padX + 14 * scale, y + 27 * scale, textW - 28 * scale);
      y += 60 * scale;
    }

    if (sec.table && sec.table.headers.length > 0) {
      const allRows = [sec.table.headers, ...sec.table.rows];
      const rowH = 26 * scale;
      ensureSpace(rowH * Math.min(allRows.length, 4) + 18 * scale);
      const colW = textW / sec.table.headers.length;
      for (let ri = 0; ri < allRows.length; ri++) {
        ensureSpace(rowH);
        const row = allRows[ri];
        ctx.fillStyle = ri === 0 ? accent : ri % 2 === 0 ? '#F8FAFC' : '#FFFFFF';
        ctx.fillRect(padX, y, textW, rowH);
        ctx.strokeStyle = '#CBD5E1';
        ctx.lineWidth = 0.7 * scale;
        ctx.strokeRect(padX, y, textW, rowH);
        ctx.font = `${ri === 0 ? 'bold ' : ''}${9 * scale}px "Cairo", system-ui, sans-serif`;
        ctx.fillStyle = ri === 0 ? '#FFFFFF' : '#1E293B';
        ctx.direction = isRtl ? 'rtl' : 'ltr';
        ctx.textAlign = isRtl ? 'right' : 'left';
        for (let ci = 0; ci < sec.table.headers.length; ci++) {
          const val = String(row[ci] ?? '');
          const cx = isRtl ? W - padX - ci * colW - 8 * scale : padX + ci * colW + 8 * scale;
          ctx.fillText(val, cx, y + 17 * scale, colW - 14 * scale);
        }
        y += rowH;
      }
      y += 18 * scale;
    }
    y += 12 * scale;
  }

  // Chart panel
  if (bp.chart && bp.chart.labels.length > 0) {
    ensureSpace(240 * scale);
    ctx.fillStyle = '#F8FAFC';
    ctx.beginPath();
    ctx.roundRect(padX, y, textW, 210 * scale, 10 * scale);
    ctx.fill();
    ctx.strokeStyle = '#E2E8F0';
    ctx.stroke();

    ctx.font = `bold ${12 * scale}px "Cairo", system-ui, sans-serif`;
    ctx.fillStyle = '#0F172A';
    ctx.textAlign = 'center';
    ctx.direction = isRtl ? 'rtl' : 'ltr';
    ctx.fillText(bp.chart.title, W / 2, y + 26 * scale);

    const maxVal = Math.max(1, ...bp.chart.values.map((v) => Math.abs(v)));
    const chartLeft = padX + 42 * scale;
    const chartRight = W - padX - 24 * scale;
    const chartBottom = y + 170 * scale;
    const chartH = 115 * scale;
    const slotW = (chartRight - chartLeft) / bp.chart.labels.length;

    bp.chart.labels.forEach((lbl, idx) => {
      const val = bp.chart!.values[idx] || 0;
      const bh = (Math.max(0, val) / maxVal) * chartH;
      const bx = chartLeft + idx * slotW + slotW * 0.2;
      const bw = slotW * 0.6;
      ctx.fillStyle = idx % 2 === 0 ? accent : '#0EA5E9';
      ctx.beginPath();
      ctx.roundRect(bx, chartBottom - bh, bw, bh, 4 * scale);
      ctx.fill();
      ctx.font = `bold ${8.5 * scale}px system-ui, sans-serif`;
      ctx.fillStyle = '#0F172A';
      ctx.fillText(String(val), bx + bw / 2, chartBottom - bh - 6 * scale);
      ctx.font = `${8.5 * scale}px "Cairo", system-ui, sans-serif`;
      ctx.fillStyle = '#475569';
      ctx.fillText(lbl.slice(0, 12), bx + bw / 2, chartBottom + 16 * scale, slotW * 0.9);
    });
    y += 228 * scale;
  }

  // Mindmap visual panel
  if (bp.mindmap && bp.mindmap.branches.length > 0) {
    ensureSpace(220 * scale);
    ctx.fillStyle = '#0F172A';
    ctx.beginPath();
    ctx.roundRect(padX, y, textW, 200 * scale, 12 * scale);
    ctx.fill();
    const cx = W / 2;
    const cy = y + 100 * scale;
    const branches = bp.mindmap.branches.slice(0, 6);
    const rx = textW * 0.34;
    const ry = 66 * scale;
    branches.forEach((br, idx) => {
      const ang = (Math.PI * 2 * idx) / branches.length - Math.PI / 2;
      const bx = cx + Math.cos(ang) * rx;
      const by = cy + Math.sin(ang) * ry;
      ctx.strokeStyle = accent;
      ctx.lineWidth = 2.5 * scale;
      ctx.beginPath();
      ctx.moveTo(cx, cy);
      ctx.lineTo(bx, by);
      ctx.stroke();

      ctx.fillStyle = '#1E293B';
      ctx.beginPath();
      ctx.roundRect(bx - 64 * scale, by - 16 * scale, 128 * scale, 32 * scale, 8 * scale);
      ctx.fill();
      ctx.strokeStyle = '#60A5FA';
      ctx.lineWidth = scale;
      ctx.stroke();
      ctx.font = `bold ${8.5 * scale}px "Cairo", system-ui, sans-serif`;
      ctx.fillStyle = '#F8FAFC';
      ctx.textAlign = 'center';
      ctx.fillText(br.label.slice(0, 20), bx, by + 3 * scale, 118 * scale);
    });
    ctx.fillStyle = accent;
    ctx.beginPath();
    ctx.roundRect(cx - 72 * scale, cy - 22 * scale, 144 * scale, 44 * scale, 12 * scale);
    ctx.fill();
    ctx.font = `bold ${10 * scale}px "Cairo", system-ui, sans-serif`;
    ctx.fillStyle = '#FFFFFF';
    ctx.textAlign = 'center';
    ctx.fillText(bp.mindmap.root.slice(0, 22), cx, cy + 4 * scale, 132 * scale);
    y += 220 * scale;
  }

  // References
  if (bp.references && bp.references.length > 0) {
    ensureSpace(50 * scale);
    ctx.font = `bold ${12 * scale}px "Cairo", system-ui, sans-serif`;
    ctx.fillStyle = accent;
    ctx.direction = isRtl ? 'rtl' : 'ltr';
    ctx.textAlign = isRtl ? 'right' : 'left';
    ctx.fillText(isRtl ? 'المراجع' : bp.language === 'fr' ? 'Références' : 'References', tx, y);
    y += 20 * scale;
    bp.references.forEach((ref, i) => {
      ensureSpace(18 * scale);
      ctx.font = `${9 * scale}px "Cairo", system-ui, sans-serif`;
      ctx.fillStyle = '#475569';
      y = drawWrapped(ctx, `[${i + 1}] ${ref}`, tx, y, textW, 14 * scale) + 4 * scale;
    });
  }

  pages.push(cur);

  // Stamp page numbers & embed into PDF
  const doc = await PDFDocument.create();
  doc.setTitle(bp.title);
  doc.setAuthor(bp.author || 'Smart PDF AI Studio');
  doc.setSubject(bp.subtitle || '');
  doc.setProducer('Smart PDF AI Document Creator');

  for (let i = 0; i < pages.length; i++) {
    if (i > 0 && bp.includePageNumbers !== false) {
      const pctx = pages[i].getContext('2d')!;
      pctx.font = `${9 * scale}px system-ui, sans-serif`;
      pctx.fillStyle = '#64748B';
      pctx.direction = 'ltr';
      pctx.textAlign = 'center';
      pctx.fillText(`${i + 1} / ${pages.length}`, W / 2, H - 22 * scale);
    }
    const jpg = await doc.embedJpg(base64ToUint8Array(pages[i].toDataURL('image/jpeg', 0.92)));
    const page = doc.addPage([pageW, pageH]);
    page.drawImage(jpg, { x: 0, y: 0, width: pageW, height: pageH });
  }

  const plainText = [
    bp.title,
    bp.subtitle,
    ...bp.sections.map((s) => `${s.heading}\n${s.paragraphs.join('\n')}\n${(s.bullets || []).join('\n')}`),
  ]
    .filter(Boolean)
    .join('\n\n');

  return {
    pdfBase64: uint8ArrayToBase64(await doc.save({ useObjectStreams: true })),
    pageCount: doc.getPageCount(),
    plainText,
  };
}

function drawWrapped(
  ctx: CanvasRenderingContext2D,
  text: string,
  x: number,
  startY: number,
  maxWidth: number,
  lineHeight: number
): number {
  const words = String(text || '').split(/\s+/);
  let line = '';
  let y = startY;
  for (const w of words) {
    const test = line ? `${line} ${w}` : w;
    if (ctx.measureText(test).width > maxWidth && line) {
      ctx.fillText(line, x, y);
      y += lineHeight;
      line = w;
    } else {
      line = test;
    }
  }
  if (line) {
    ctx.fillText(line, x, y);
    y += lineHeight;
  }
  return y;
}
