import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  Header,
  Footer,
  PageNumber,
  WidthType,
  AlignmentType,
  PageBreak,
  ShadingType,
  BorderStyle,
} from 'docx';
import * as mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import { jsPDF } from 'jspdf';
import type {
  DocxContent,
  XlsxContent,
  PptxContent,
  SlideItem,
  SheetTab,
  CellData,
} from '../types/office';
import { evaluateCell, colIndexToLetter } from './formulaEngine';
import { resolveSlideTokens } from '../data/slideTemplates';

function downloadBlob(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export async function exportDocxFile(title: string, content: DocxContent): Promise<void> {
  const parser = new DOMParser();
  const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
  const root = doc.body.firstElementChild;
  const children: Array<Paragraph | Table> = [];
  const isRtl = content.direction === 'rtl';

  const extractRuns = (el: Element): TextRun[] => {
    const runs: TextRun[] = [];
    el.childNodes.forEach((node) => {
      if (node.nodeType === Node.TEXT_NODE) {
        const text = node.textContent || '';
        if (text) runs.push(new TextRun({ text, rightToLeft: isRtl }));
      } else if (node.nodeType === Node.ELEMENT_NODE) {
        const tag = (node as Element).tagName.toLowerCase();
        const text = node.textContent || '';
        runs.push(
          new TextRun({
            text,
            bold: tag === 'strong' || tag === 'b',
            italics: tag === 'em' || tag === 'i',
            underline: tag === 'u' ? {} : undefined,
            strike: tag === 's' || tag === 'del',
            rightToLeft: isRtl,
          })
        );
      }
    });
    return runs.length ? runs : [new TextRun({ text: el.textContent || '', rightToLeft: isRtl })];
  };

  if (root) {
    Array.from(root.children).forEach((el) => {
      const tag = el.tagName.toLowerCase();
      if (tag === 'h1') {
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            bidirectional: isRtl,
            children: extractRuns(el),
            spacing: { after: 200 },
          })
        );
      } else if (tag === 'h2') {
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_2,
            bidirectional: isRtl,
            children: extractRuns(el),
            spacing: { before: 240, after: 120 },
          })
        );
      } else if (tag === 'h3') {
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_3,
            bidirectional: isRtl,
            children: extractRuns(el),
            spacing: { before: 180, after: 100 },
          })
        );
      } else if (tag === 'ul' || tag === 'ol') {
        Array.from(el.querySelectorAll('li')).forEach((li, idx) => {
          children.push(
            new Paragraph({
              bidirectional: isRtl,
              bullet: tag === 'ul' ? { level: 0 } : undefined,
              children: [
                new TextRun({
                  text: tag === 'ol' ? `${idx + 1}. ${li.textContent || ''}` : li.textContent || '',
                  rightToLeft: isRtl,
                }),
              ],
              spacing: { after: 80 },
            })
          );
        });
      } else if (tag === 'table') {
        const rows = Array.from(el.querySelectorAll('tr')).map(
          (tr) =>
            new TableRow({
              children: Array.from(tr.querySelectorAll('th, td')).map(
                (cell) =>
                  new TableCell({
                    width: { size: 2400, type: WidthType.DXA },
                    children: [
                      new Paragraph({
                        bidirectional: isRtl,
                        children: [
                          new TextRun({
                            text: cell.textContent || '',
                            bold: cell.tagName.toLowerCase() === 'th',
                            rightToLeft: isRtl,
                          }),
                        ],
                      }),
                    ],
                  })
              ),
            })
        );
        if (rows.length) {
          children.push(
            new Table({
              rows,
              width: { size: 100, type: WidthType.PERCENTAGE },
            })
          );
        }
      } else if (tag === 'hr') {
        if (el.getAttribute('data-page-break') === 'true') {
          children.push(new Paragraph({ children: [new PageBreak()] }));
        } else {
          children.push(
            new Paragraph({
              border: {
                bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' },
              },
              spacing: { before: 120, after: 120 },
              children: [new TextRun('')],
            })
          );
        }
      } else if (tag === 'blockquote' || el.classList.contains('callout-box')) {
        children.push(
          new Paragraph({
            bidirectional: isRtl,
            indent: { left: 480, right: 240 },
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9', color: 'auto' },
            border: {
              left: isRtl ? undefined : { style: BorderStyle.SINGLE, size: 18, color: '1E3A8A' },
              right: isRtl ? { style: BorderStyle.SINGLE, size: 18, color: '1E3A8A' } : undefined,
            },
            children: extractRuns(el),
            spacing: { before: 120, after: 160 },
          })
        );
      } else {
        children.push(
          new Paragraph({
            bidirectional: isRtl,
            children: extractRuns(el),
            spacing: { after: content.spacingAfter ?? 140 },
          })
        );
      }
    });
  }

  if (children.length === 0) {
    children.push(new Paragraph({ children: [new TextRun(title)] }));
  }

  const marginTwips = content.margins === 'narrow' ? 720 : content.margins === 'wide' ? 1800 : 1440;
  const pageDims: Record<string, { w: number; h: number }> = {
    A4: { w: 11906, h: 16838 },
    A3: { w: 16838, h: 23811 },
    Letter: { w: 12240, h: 15840 },
    Legal: { w: 12240, h: 20160 },
  };
  const chosenSize = pageDims[content.pageSize || 'A4'] || pageDims.A4;
  const isLandscape = content.orientation === 'landscape';

  if (content.footnotes?.length) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_3,
        children: [new TextRun({ text: 'Footnotes', bold: true })],
        spacing: { before: 300, after: 100 },
      })
    );
    for (const fn of content.footnotes) {
      children.push(
        new Paragraph({
          children: [new TextRun({ text: `[${fn.number}] ${fn.text}`, size: 18, color: '475569' })],
          spacing: { after: 60 },
        })
      );
    }
  }

  const wordDoc = new Document({
    creator: content.author || 'SmartOffice+',
    description: content.subject || title,
    sections: [
      {
        properties: {
          page: {
            size: {
              width: isLandscape ? chosenSize.h : chosenSize.w,
              height: isLandscape ? chosenSize.w : chosenSize.h,
            },
            margin: {
              top: marginTwips,
              bottom: marginTwips,
              left: marginTwips,
              right: marginTwips,
            },
          },
        },
        headers: content.headerText
          ? {
              default: new Header({
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: content.headerText, size: 18, color: '64748B' })],
                  }),
                ],
              }),
            }
          : undefined,
        footers:
          content.footerText || content.showPageNumbers
            ? {
                default: new Footer({
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        new TextRun({
                          text: content.footerText ? `${content.footerText}   ` : '',
                          size: 18,
                          color: '64748B',
                        }),
                        ...(content.showPageNumbers
                          ? [
                              new TextRun({ text: 'Page ', size: 18, color: '64748B' }),
                              new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '64748B' }),
                            ]
                          : []),
                      ],
                    }),
                  ],
                }),
              }
            : undefined,
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(wordDoc);
  downloadBlob(blob, `${title.replace(/\.docx$/i, '')}.docx`);
}

export async function importDocxFile(arrayBuffer: ArrayBuffer): Promise<string> {
  const result = await mammoth.convertToHtml({ arrayBuffer });
  return result.value || '<p></p>';
}

export function exportHtmlDocumentFile(title: string, content: DocxContent): void {
  const cleanTitle = title.replace(/\.docx$/i, '');
  const htmlDoc = `<!DOCTYPE html>
<html lang="${content.direction === 'rtl' ? 'ar' : 'en'}" dir="${content.direction}">
<head>
<meta charset="UTF-8" />
<title>${cleanTitle}</title>
<style>
  body { font-family: Georgia, "Noto Sans Arabic", serif; max-width: 820px; margin: 40px auto; padding: 0 24px; line-height: ${content.lineSpacing || '1.5'}; color: #0f172a; }
  table { width: 100%; border-collapse: collapse; margin: 16px 0; }
  th, td { border: 1px solid #cbd5e1; padding: 8px 10px; text-align: start; }
  th { background: #f1f5f9; }
  blockquote, .callout-box { padding: 12px 16px; border-inline-start: 4px solid #1e3a8a; background: #f8fafc; margin: 14px 0; }
</style>
</head>
<body>
${content.html}
</body>
</html>`;
  downloadBlob(new Blob([htmlDoc], { type: 'text/html;charset=utf-8' }), `${cleanTitle}.html`);
}

export function exportMarkdownFile(title: string, html: string): void {
  const parser = new DOMParser();
  const doc = parser.parseFromString(`<div>${html}</div>`, 'text/html');
  const root = doc.body.firstElementChild;
  const lines: string[] = [];
  if (root) {
    Array.from(root.children).forEach((el) => {
      const tag = el.tagName.toLowerCase();
      const txt = (el.textContent || '').trim();
      if (!txt && tag !== 'hr' && tag !== 'table') return;
      if (tag === 'h1') lines.push(`# ${txt}\n`);
      else if (tag === 'h2') lines.push(`## ${txt}\n`);
      else if (tag === 'h3') lines.push(`### ${txt}\n`);
      else if (tag === 'h4') lines.push(`#### ${txt}\n`);
      else if (tag === 'hr') lines.push(`---\n`);
      else if (tag === 'blockquote') lines.push(`> ${txt}\n`);
      else if (tag === 'ul') {
        Array.from(el.querySelectorAll('li')).forEach((li) => lines.push(`- ${(li.textContent || '').trim()}`));
        lines.push('');
      } else if (tag === 'ol') {
        Array.from(el.querySelectorAll('li')).forEach((li, i) => lines.push(`${i + 1}. ${(li.textContent || '').trim()}`));
        lines.push('');
      } else if (tag === 'table') {
        const rows = Array.from(el.querySelectorAll('tr'));
        rows.forEach((tr, idx) => {
          const cells = Array.from(tr.querySelectorAll('th, td')).map((c) => (c.textContent || '').trim().replace(/\|/g, '\\|'));
          lines.push(`| ${cells.join(' | ')} |`);
          if (idx === 0) lines.push(`| ${cells.map(() => '---').join(' | ')} |`);
        });
        lines.push('');
      } else {
        lines.push(`${txt}\n`);
      }
    });
  }
  const md = lines.join('\n').trim() || title;
  downloadBlob(new Blob([md], { type: 'text/markdown;charset=utf-8' }), `${title.replace(/\.docx$/i, '')}.md`);
}

export function exportTxtFile(title: string, plainText: string): void {
  downloadBlob(new Blob([plainText], { type: 'text/plain;charset=utf-8' }), `${title.replace(/\.docx$/i, '')}.txt`);
}

export function exportBibtexFile(
  title: string,
  citations: Array<{ key: string; authors: string; title: string; year: string; source: string; doi?: string; volume?: string; issue?: string; pages?: string }>
): void {
  const entries = citations
    .map((c, idx) => {
      const safeKey = (c.key || `ref${idx + 1}`).replace(/[^a-zA-Z0-9_-]/g, '');
      const cleanDoi = c.doi && !c.doi.includes('VERIFY') ? `  doi = {${c.doi}},\n` : '';
      const cleanVol = c.volume ? `  volume = {${c.volume}},\n` : '';
      const cleanNum = c.issue ? `  number = {${c.issue}},\n` : '';
      const cleanPages = c.pages ? `  pages = {${c.pages}},\n` : '';
      return `@article{${safeKey},\n  author = {${c.authors}},\n  title = {${c.title}},\n  journal = {${c.source}},\n  year = {${c.year}},\n${cleanVol}${cleanNum}${cleanPages}${cleanDoi}}`;
    })
    .join('\n\n');
  downloadBlob(new Blob([entries || '% No citations added yet\n'], { type: 'application/x-bibtex;charset=utf-8' }), `${title.replace(/\.docx$/i, '')}.bib`);
}

export function exportRisFile(
  title: string,
  citations: Array<{ authors: string; title: string; year: string; source: string; doi?: string; volume?: string; issue?: string; pages?: string }>
): void {
  const entries = citations
    .map((c) => {
      const lines = [
        'TY  - JOUR',
        `AU  - ${c.authors}`,
        `TI  - ${c.title}`,
        `JO  - ${c.source}`,
        `PY  - ${c.year}`,
      ];
      if (c.volume) lines.push(`VL  - ${c.volume}`);
      if (c.issue) lines.push(`IS  - ${c.issue}`);
      if (c.pages) lines.push(`SP  - ${c.pages}`);
      if (c.doi && !c.doi.includes('VERIFY')) lines.push(`DO  - ${c.doi}`);
      lines.push('ER  - ');
      return lines.join('\n');
    })
    .join('\n\n');
  downloadBlob(new Blob([entries || ''], { type: 'application/x-research-info-systems;charset=utf-8' }), `${title.replace(/\.docx$/i, '')}.ris`);
}

export function exportTextPdfFile(title: string, plainText: string): void {
  const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(16);
  doc.text(title, 48, 56);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(11);
  const lines = doc.splitTextToSize(plainText || '', 500);
  let y = 90;
  for (const line of lines) {
    if (y > 780) {
      doc.addPage();
      y = 56;
    }
    doc.text(line, 48, y);
    y += 16;
  }
  doc.save(`${title.replace(/\.(docx|md|html|pdf)$/i, '')}.pdf`);
}

export function exportXlsxFile(title: string, content: XlsxContent): void {
  const wb = XLSX.utils.book_new();
  for (const sheet of content.sheets) {
    const aoa: Array<Array<string | number>> = [];
    for (let r = 1; r <= 50; r++) {
      const rowArr: Array<string | number> = [];
      let hasVal = false;
      for (let c = 0; c < 18; c++) {
        const ref = `${colIndexToLetter(c)}${r}`;
        const cell = sheet.cells[ref];
        if (cell && cell.raw !== '') {
          hasVal = true;
          const val = evaluateCell(ref, sheet.cells);
          rowArr.push(val);
        } else {
          rowArr.push('');
        }
      }
      if (hasVal || aoa.length > 0) {
        aoa.push(rowArr);
      }
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa.length ? aoa : [['']]);
    XLSX.utils.book_append_sheet(wb, ws, sheet.name.slice(0, 31) || 'Sheet1');
  }
  XLSX.writeFile(wb, `${title.replace(/\.xlsx$/i, '')}.xlsx`);
}

export function exportCsvFile(title: string, sheet: SheetTab): void {
  const lines: string[] = [];
  for (let r = 1; r <= 50; r++) {
    const rowCells: string[] = [];
    let rowNonEmpty = false;
    for (let c = 0; c < 18; c++) {
      const ref = `${colIndexToLetter(c)}${r}`;
      const val = sheet.cells[ref] ? String(evaluateCell(ref, sheet.cells)) : '';
      if (val !== '') rowNonEmpty = true;
      rowCells.push(`"${val.replace(/"/g, '""')}"`);
    }
    if (rowNonEmpty) lines.push(rowCells.join(','));
  }
  const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8' });
  downloadBlob(blob, `${title.replace(/\.(xlsx|csv)$/i, '')}.csv`);
}

export async function importSpreadsheetFile(file: File): Promise<XlsxContent> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const sheets: SheetTab[] = wb.SheetNames.map((name, idx) => {
    const ws = wb.Sheets[name];
    const aoa = XLSX.utils.sheet_to_json<Array<string | number | boolean | null>>(ws, { header: 1 });
    const cells: Record<string, CellData> = {};
    aoa.slice(0, 80).forEach((row, rIdx) => {
      (row || []).slice(0, 26).forEach((val, cIdx) => {
        if (val !== null && val !== undefined && String(val) !== '') {
          const ref = `${colIndexToLetter(cIdx)}${rIdx + 1}`;
          cells[ref] = {
            raw: String(val),
            bold: rIdx === 0,
            align: typeof val === 'number' ? 'right' : 'left',
          };
        }
      });
    });
    return {
      id: `sheet-${idx + 1}`,
      name,
      cells,
      conditionalRules: [],
    };
  });
  return {
    activeSheetId: sheets[0]?.id || 'sheet-1',
    sheets: sheets.length ? sheets : [{ id: 'sheet-1', name: 'Sheet1', cells: {}, conditionalRules: [] }],
  };
}

export interface ExportCompatibilityItem {
  category: string;
  status: 'Native Editable' | 'Fallback Mapped' | 'Unsupported';
  detail: string;
}

export function auditPptxExportCompatibility(content: PptxContent): ExportCompatibilityItem[] {
  const report: ExportCompatibilityItem[] = [
    {
      category: 'Layouts & Typography',
      status: 'Native Editable',
      detail: `${content.slides.length} slides map to editable PPTX text frames, KPI shapes, tables, and ${content.direction.toUpperCase()} text direction.`,
    },
  ];

  const charts = content.slides.filter((s) => s.layout === 'chart' && s.chartData);
  if (charts.length) {
    const advancedCharts = charts.filter((c) =>
      ['histogram', 'boxplot', 'waterfall', 'funnel', 'heatmap', 'geo', 'financial', 'bubble'].includes(
        c.chartData?.chartType || ''
      )
    );
    if (advancedCharts.length) {
      report.push({
        category: 'Specialized Charts',
        status: 'Fallback Mapped',
        detail: `${advancedCharts.length} statistical/GIS chart(s) export as native OOXML bar/scatter charts to preserve PowerPoint & LibreOffice editability.`,
      });
    } else {
      report.push({
        category: 'Standard Charts',
        status: 'Native Editable',
        detail: `${charts.length} chart(s) export with embedded workbook series data.`,
      });
    }
  }

  const hasFilters = content.slides.some((s) =>
    (s.elements || []).some((e) => e.imageFilter && e.imageFilter !== 'none')
  );
  if (hasFilters) {
    report.push({
      category: 'CSS Image Filters & Masks',
      status: 'Fallback Mapped',
      detail: 'Browser CSS color filters do not have direct OOXML equivalents; images export clean without destructive alteration.',
    });
  }

  const hasAnims = content.slides.some(
    (s) => (s.animation && s.animation !== 'none') || (s.transition && s.transition !== 'none')
  );
  if (hasAnims) {
    report.push({
      category: 'Animations & Transitions',
      status: 'Fallback Mapped',
      detail: 'PptxGenJS does not emit full OOXML <p:timing> animation timelines; transition metadata is preserved in slide speaker notes & JSON.',
    });
  }

  const diagrams = content.slides.reduce(
    (acc, s) => acc + (s.elements || []).filter((e) => e.kind === 'diagram').length,
    0
  );
  if (diagrams > 0) {
    report.push({
      category: 'Smart Diagrams',
      status: 'Native Editable',
      detail: `${diagrams} smart diagram(s) expand into individually editable rounded shapes and labels in PowerPoint.`,
    });
  }

  return report;
}

export function exportThemeJsonFile(title: string, content: PptxContent): void {
  const payload = {
    schema: 'smartoffice-slide-theme/v1',
    name: title,
    presetId: content.presetId || content.theme,
    designTokens: content.designTokens || resolveSlideTokens(content),
    brandKit: content.brandKit || null,
    direction: content.direction,
    aspectRatio: content.aspectRatio || '16:9',
  };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
  downloadBlob(blob, `${title.replace(/\.pptx$/i, '')}_theme.json`);
}

export function exportSlideLibraryFile(title: string, content: PptxContent): void {
  const payload = {
    schema: 'smartoffice-slide-library/v1',
    name: title,
    exportedAt: new Date().toISOString(),
    deck: content,
  };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
  downloadBlob(blob, `${title.replace(/\.pptx$/i, '')}_slide_library.json`);
}

export async function buildPptxBuffer(title: string, content: PptxContent): Promise<ArrayBuffer> {
  const pptx = new PptxGenJS();
  pptx.layout = content.aspectRatio === '4:3' ? 'LAYOUT_4x3' : 'LAYOUT_16x9';
  pptx.title = title;
  pptx.author = 'SmartOffice+ Smart Slides';
  const slideW = 10;
  const slideH = content.aspectRatio === '4:3' ? 7.5 : 5.625;
  const isRtl = content.direction === 'rtl';
  const align: 'left' | 'right' = isRtl ? 'right' : 'left';

  for (let idx = 0; idx < content.slides.length; idx++) {
    const slide = content.slides[idx];
    const tk = resolveSlideTokens(content, slide);
    const bgHex = tk.bgHex.replace('#', '');
    const surfaceHex = tk.surfaceHex.replace('#', '');
    const fgHex = tk.fgHex.replace('#', '');
    const subHex = tk.subHex.replace('#', '');
    const accentHex = tk.accentHex.replace('#', '');
    const accent2Hex = tk.accentSecondaryHex.replace('#', '');
    const fontFace = tk.headingFont.split(',')[0].replace(/['"]/g, '').trim() || 'Calibri';

    const s = pptx.addSlide();
    if (slide.customBgImage) {
      s.background = { data: slide.customBgImage };
    } else if (slide.customBgColor) {
      const m = slide.customBgColor.match(/#([0-9a-fA-F]{3,6})/);
      s.background = { color: m ? m[1] : bgHex };
    } else {
      s.background = { color: bgHex };
    }

    // Top subtle brand bar or brand kit logo if provided
    if (content.brandKit?.logoDataUrl) {
      const lx = content.brandKit.logoPosition === 'top-left' ? 0.5 : 8.7;
      const ly = content.brandKit.logoPosition === 'bottom-right' ? slideH - 0.7 : 0.28;
      s.addImage({ data: content.brandKit.logoDataUrl, x: lx, y: ly, w: 0.75, h: 0.35 });
    }

    if (slide.layout === 'blank') {
      // Free-form / imported PPTX slide: export only explicit elements below
    } else if (slide.layout === 'title' || slide.layout === 'section' || slide.layout === 'closing' || slide.layout === 'full-bleed') {
      if (slide.kicker) {
        s.addText(slide.kicker, {
          x: 0.9,
          y: 1.3,
          w: 8.2,
          h: 0.35,
          fontSize: 12,
          bold: true,
          color: accentHex,
          align: 'center',
          fontFace,
          rtlMode: isRtl,
        });
      }
      s.addText(slide.title, {
        x: 0.8,
        y: 1.8,
        w: 8.4,
        h: 1.5,
        fontSize: slide.layout === 'section' ? 32 : 36,
        bold: true,
        color: fgHex,
        align: 'center',
        fontFace,
        rtlMode: isRtl,
      });
      if (slide.subtitle) {
        s.addText(slide.subtitle, {
          x: 1.2,
          y: 3.45,
          w: 7.6,
          h: 0.9,
          fontSize: 16,
          color: subHex,
          align: 'center',
          fontFace,
          rtlMode: isRtl,
        });
      }
      if (slide.attribution) {
        s.addText(slide.attribution, {
          x: 1.2,
          y: 4.55,
          w: 7.6,
          h: 0.35,
          fontSize: 12,
          color: accent2Hex,
          align: 'center',
          fontFace,
          rtlMode: isRtl,
        });
      }
    } else if (slide.layout === 'big-type') {
      s.addText(slide.title, {
        x: 0.8,
        y: 1.25,
        w: 8.4,
        h: 2.3,
        fontSize: 42,
        bold: true,
        color: accentHex,
        align,
        fontFace,
        rtlMode: isRtl,
      });
      if (slide.subtitle) {
        s.addText(slide.subtitle, {
          x: 0.8,
          y: 3.7,
          w: 8.4,
          h: 1.0,
          fontSize: 18,
          color: fgHex,
          align,
          fontFace,
          rtlMode: isRtl,
        });
      }
    } else if (slide.layout === 'kpi') {
      s.addText(slide.title, { x: 0.6, y: 0.45, w: 8.8, h: 0.65, fontSize: 24, bold: true, color: fgHex, align, fontFace, rtlMode: isRtl });
      if (slide.subtitle) {
        s.addText(slide.subtitle, { x: 0.6, y: 1.1, w: 8.8, h: 0.35, fontSize: 13, color: subHex, align, fontFace, rtlMode: isRtl });
      }
      const kpis = slide.kpis?.length
        ? slide.kpis
        : [
            { label: 'Efficiency', value: '94%', delta: '+12%' },
            { label: 'Throughput', value: '3.4x', delta: '+41%' },
            { label: 'Adoption', value: '82%', delta: '+18 pts' },
          ];
      const cw = (8.8 - (kpis.length - 1) * 0.25) / kpis.length;
      kpis.forEach((k, kIdx) => {
        const kx = 0.6 + kIdx * (cw + 0.25);
        s.addShape(pptx.ShapeType.roundRect, { x: kx, y: 1.85, w: cw, h: 2.4, fill: { color: surfaceHex } });
        s.addText(k.label, { x: kx + 0.15, y: 2.05, w: cw - 0.3, h: 0.4, fontSize: 11, color: subHex, fontFace, rtlMode: isRtl });
        s.addText(k.value, { x: kx + 0.15, y: 2.55, w: cw - 0.3, h: 0.8, fontSize: 28, bold: true, color: accentHex, fontFace });
        if (k.delta) {
          s.addText(k.delta, { x: kx + 0.15, y: 3.55, w: cw - 0.3, h: 0.4, fontSize: 12, color: accent2Hex, fontFace });
        }
      });
    } else if (slide.layout === 'two-col' || slide.layout === 'editorial') {
      s.addText(slide.title, { x: 0.6, y: 0.48, w: 8.8, h: 0.7, fontSize: 24, bold: true, color: fgHex, align, fontFace, rtlMode: isRtl });
      const leftText = (slide.bullets || []).map((b) => `• ${b}`).join('\n');
      const rightText = (slide.rightBullets || []).map((b) => `• ${b}`).join('\n');
      s.addShape(pptx.ShapeType.roundRect, { x: 0.6, y: 1.4, w: 4.25, h: 3.6, fill: { color: surfaceHex } });
      s.addShape(pptx.ShapeType.roundRect, { x: 5.15, y: 1.4, w: 4.25, h: 3.6, fill: { color: surfaceHex } });
      s.addText(leftText, { x: 0.8, y: 1.6, w: 3.85, h: 3.2, fontSize: 14, color: fgHex, valign: 'top', align, fontFace, rtlMode: isRtl });
      s.addText(rightText, { x: 5.35, y: 1.6, w: 3.85, h: 3.2, fontSize: 14, color: fgHex, valign: 'top', align, fontFace, rtlMode: isRtl });
    } else if (slide.layout === 'timeline' || slide.layout === 'process' || slide.layout === 'grid' || slide.layout === 'infographic') {
      s.addText(slide.title, { x: 0.6, y: 0.45, w: 8.8, h: 0.65, fontSize: 24, bold: true, color: fgHex, align, fontFace, rtlMode: isRtl });
      const items = (slide.bullets?.length ? slide.bullets : ['Step 1: Discovery', 'Step 2: Analysis', 'Step 3: Execution']).slice(0, 4);
      const cw = (8.8 - (items.length - 1) * 0.25) / items.length;
      items.forEach((b, bIdx) => {
        const bx = 0.6 + bIdx * (cw + 0.25);
        s.addShape(pptx.ShapeType.roundRect, { x: bx, y: 1.7, w: cw, h: 2.8, fill: { color: surfaceHex } });
        s.addText(`0${bIdx + 1}`, { x: bx + 0.15, y: 1.85, w: cw - 0.3, h: 0.4, fontSize: 18, bold: true, color: accentHex, fontFace });
        s.addText(b, { x: bx + 0.15, y: 2.35, w: cw - 0.3, h: 1.9, fontSize: 13, color: fgHex, valign: 'top', align, fontFace, rtlMode: isRtl });
      });
    } else if (slide.layout === 'table' && slide.tableData?.length) {
      s.addText(slide.title, { x: 0.6, y: 0.5, w: 8.8, h: 0.7, fontSize: 24, bold: true, color: fgHex, align, fontFace, rtlMode: isRtl });
      const rows = slide.tableData.map((r, rIdx) =>
        r.map((cell) => ({
          text: cell,
          options: {
            bold: rIdx === 0,
            color: rIdx === 0 ? 'FFFFFF' : '1E293B',
            fill: { color: rIdx === 0 ? accentHex : rIdx % 2 === 0 ? 'F1F5F9' : 'FFFFFF' },
            fontSize: 12,
          },
        }))
      );
      s.addTable(rows, { x: 0.6, y: 1.4, w: 8.8 });
    } else if (slide.layout === 'chart' && slide.chartData) {
      s.addText(slide.title, { x: 0.6, y: 0.5, w: 8.8, h: 0.7, fontSize: 24, bold: true, color: fgHex, align, fontFace, rtlMode: isRtl });
      const ct = slide.chartData.chartType;
      const chartType =
        ct === 'line'
          ? pptx.ChartType.line
          : ct === 'area'
          ? pptx.ChartType.area
          : ct === 'pie'
          ? pptx.ChartType.pie
          : ct === 'doughnut'
          ? pptx.ChartType.doughnut
          : ct === 'radar'
          ? pptx.ChartType.radar
          : ct === 'scatter'
          ? pptx.ChartType.scatter
          : pptx.ChartType.bar;
      s.addChart(
        chartType,
        [
          {
            name: slide.chartData.seriesName || 'Metric',
            labels: slide.chartData.labels,
            values: slide.chartData.values,
          },
        ],
        {
          x: 0.8,
          y: 1.4,
          w: 8.4,
          h: 3.7,
          barDir: ct === 'bar' ? 'bar' : 'col',
          chartColors: [accentHex, accent2Hex, '16C8F4', '773BFF'],
          valAxisLabelColor: subHex,
          catAxisLabelColor: subHex,
        }
      );
    } else if (slide.layout === 'quote') {
      s.addText(`"${slide.quote || slide.title}"`, {
        x: 1.0,
        y: 1.8,
        w: 8.0,
        h: 2.0,
        fontSize: 24,
        italic: true,
        color: fgHex,
        align: 'center',
        fontFace,
        rtlMode: isRtl,
      });
      if (slide.author) {
        s.addText(`— ${slide.author}`, {
          x: 1.0,
          y: 3.9,
          w: 8.0,
          h: 0.5,
          fontSize: 14,
          color: accentHex,
          align: 'center',
          fontFace,
          rtlMode: isRtl,
        });
      }
    } else {
      // bullets, split-image, map, gallery
      const narrowBullets = slide.layout === 'split-image' || slide.layout === 'map';
      s.addText(slide.title, { x: 0.6, y: 0.5, w: 8.8, h: 0.7, fontSize: 24, bold: true, color: fgHex, align, fontFace, rtlMode: isRtl });
      if (slide.subtitle) {
        s.addText(slide.subtitle, { x: 0.6, y: 1.15, w: 8.8, h: 0.4, fontSize: 13, color: subHex, align, fontFace, rtlMode: isRtl });
      }
      const bullets = (slide.bullets || []).map((b) => `• ${b}`).join('\n');
      s.addText(bullets, {
        x: 0.6,
        y: 1.75,
        w: narrowBullets ? 4.4 : 8.8,
        h: 3.4,
        fontSize: 15,
        color: fgHex,
        valign: 'top',
        align,
        fontFace,
        rtlMode: isRtl,
      });
    }

    // Export custom editable shapes, textboxes, lines, tables, charts, SVG vectors, diagrams & embedded images
    const stripHash = (c?: string): string | undefined => {
      if (!c) return undefined;
      const m = c.match(/#([0-9a-fA-F]{6})/);
      if (m) return m[1];
      const m3 = c.match(/#([0-9a-fA-F]{3})/);
      if (m3) return m3[1].split('').map((ch) => ch + ch).join('');
      return undefined;
    };

    const sortedElements = (slide.elements || []).slice().sort((a, b) => (a.zIndex || 1) - (b.zIndex || 1));
    for (const el of sortedElements) {
      const ex = (el.x / 100) * slideW;
      const ey = (el.y / 100) * slideH;
      const ew = (el.w / 100) * slideW;
      const eh = (el.h / 100) * slideH;
      const elRtl = el.dir ? el.dir === 'rtl' : isRtl;
      const elFill = stripHash(el.fillColor);
      const elText = stripHash(el.textColor) || fgHex;
      const elBorder = stripHash(el.borderColor);
      const ptSize = el.fontSize ? Math.max(8, Math.round((el.fontSize * (slideW / 940)) * 72)) : 14;

      if (el.kind === 'textbox') {
        s.addText(el.text || '', {
          x: ex,
          y: ey,
          w: ew,
          h: eh,
          fontSize: ptSize,
          fontFace: el.fontFamily || fontFace,
          bold: el.fontWeight === '700' || el.fontWeight === '800',
          italic: !!el.textItalic,
          underline: el.textUnderline ? { style: 'sng' } : undefined,
          align: el.align || (elRtl ? 'right' : 'left'),
          valign: el.valign || 'top',
          color: elText,
          fill: elFill ? { color: elFill } : undefined,
          rotate: el.rotation || undefined,
          rtlMode: elRtl,
        });
      } else if (el.kind === 'shape') {
        const shapeMap: Record<string, PptxGenJS.ShapeType> = {
          rect: pptx.ShapeType.rect,
          roundRect: pptx.ShapeType.roundRect,
          circle: pptx.ShapeType.ellipse,
          arrow: pptx.ShapeType.rightArrow,
          diamond: pptx.ShapeType.diamond,
          hexagon: pptx.ShapeType.hexagon,
          triangle: pptx.ShapeType.triangle,
          callout: pptx.ShapeType.wedgeRoundRectCallout,
        };
        s.addShape(shapeMap[el.shapeType || 'roundRect'] || pptx.ShapeType.roundRect, {
          x: ex,
          y: ey,
          w: ew,
          h: eh,
          fill: elFill ? { color: elFill } : undefined,
          line: elBorder && el.borderWidth ? { color: elBorder, width: el.borderWidth } : undefined,
          rotate: el.rotation || undefined,
          flipH: el.flipH || undefined,
          flipV: el.flipV || undefined,
        });
        if (el.text) {
          s.addText(el.text, {
            x: ex,
            y: ey,
            w: ew,
            h: eh,
            align: el.align || 'center',
            valign: el.valign || 'middle',
            fontSize: ptSize,
            fontFace: el.fontFamily || fontFace,
            bold: el.fontWeight === '700' || el.fontWeight === '800',
            italic: !!el.textItalic,
            underline: el.textUnderline ? { style: 'sng' } : undefined,
            color: stripHash(el.textColor) || 'FFFFFF',
            rotate: el.rotation || undefined,
            rtlMode: elRtl,
          });
        }
      } else if (el.kind === 'line') {
        s.addShape(pptx.ShapeType.line, {
          x: ex,
          y: ey,
          w: ew,
          h: eh,
          line: { color: elBorder || accentHex, width: el.borderWidth || 1.5 },
          rotate: el.rotation || undefined,
        });
      } else if (el.kind === 'table' && el.tableData?.length) {
        const rows: PptxGenJS.TableRow[] = el.tableData.map((row, rIdx) =>
          row.map((cell, cIdx) => {
            const cBg = stripHash(el.tableCellColors?.[rIdx]?.[cIdx]);
            const cFg = stripHash(el.tableCellTextColors?.[rIdx]?.[cIdx]);
            return {
              text: cell,
              options: {
                fill: cBg ? { color: cBg } : undefined,
                color: cFg || fgHex,
                bold: rIdx === 0,
                fontSize: 10,
                border: { pt: 0.5, color: 'CBD5E1' },
              },
            };
          })
        );
        s.addTable(rows, { x: ex, y: ey, w: ew, h: eh });
      } else if (el.kind === 'chart' && el.chartData?.labels?.length) {
        const ct =
          el.chartData.chartType === 'line'
            ? pptx.ChartType.line
            : el.chartData.chartType === 'pie'
            ? pptx.ChartType.pie
            : el.chartData.chartType === 'area'
            ? pptx.ChartType.area
            : pptx.ChartType.bar;
        const chartSeries = el.chartData.series?.length
          ? el.chartData.series.map((ser) => ({ name: ser.name, labels: el.chartData!.labels, values: ser.values }))
          : [{ name: el.chartData.seriesName || 'Series', labels: el.chartData.labels, values: el.chartData.values }];
        s.addChart(ct, chartSeries, { x: ex, y: ey, w: ew, h: eh, showTitle: !!el.chartData.title, title: el.chartData.title });
      } else if (el.kind === 'diagram' && el.diagramNodes?.length) {
        const nodes = el.diagramNodes;
        const count = nodes.length;
        const nodeH = Math.min(0.85, (eh - (count - 1) * 0.12) / count);
        nodes.forEach((node, nIdx) => {
          const ny = ey + nIdx * (nodeH + 0.12);
          s.addShape(pptx.ShapeType.roundRect, {
            x: ex,
            y: ny,
            w: ew,
            h: nodeH,
            fill: { color: (node.color || accentHex).replace('#', '') },
          });
          s.addText(node.sub ? `${node.label} — ${node.sub}` : node.label, {
            x: ex + 0.12,
            y: ny,
            w: ew - 0.24,
            h: nodeH,
            align: 'center',
            valign: 'middle',
            fontSize: 11,
            bold: true,
            color: 'FFFFFF',
            rtlMode: elRtl,
          });
        });
      } else if (el.kind === 'svg' && el.svgCode) {
        const encoded = `data:image/svg+xml;base64,${btoa(unescape(encodeURIComponent(el.svgCode)))}`;
        s.addImage({ data: encoded, x: ex, y: ey, w: ew, h: eh });
      } else if (el.kind === 'image' && el.imageDataUrl) {
        s.addImage({
          data: el.imageDataUrl,
          x: ex,
          y: ey,
          w: ew,
          h: eh,
          rotate: el.rotation || undefined,
          flipH: el.flipH || undefined,
          flipV: el.flipV || undefined,
        });
      }
    }

    const footerText = content.masterFooter || content.brandKit?.footerText;
    if (footerText) {
      s.addText(`${footerText}   ·   ${idx + 1}`, {
        x: 0.6,
        y: slideH - 0.36,
        w: 8.8,
        h: 0.26,
        fontSize: 9.5,
        color: subHex,
      });
    }

    const transitionNote =
      slide.transition && slide.transition !== 'none'
        ? `\n[Transition: ${slide.transition} (${slide.transitionDurationMs || 450}ms)]`
        : '';
    if (slide.notes || transitionNote) {
      s.addNotes(`${slide.notes || ''}${transitionNote}`.trim());
    }
  }

  return (await pptx.write({ outputType: 'arraybuffer' })) as ArrayBuffer;
}

export async function exportPptxFile(title: string, content: PptxContent): Promise<void> {
  const buf = await buildPptxBuffer(title, content);
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }),
    `${title.replace(/\.pptx$/i, '')}.pptx`
  );
}

export { importPptxFile } from './pptxImporter';

export function exportSlidesPdfFile(title: string, content: PptxContent): void {
  const doc = new jsPDF({ orientation: 'landscape', unit: 'pt', format: [960, 540] });
  content.slides.forEach((slide, idx) => {
    const tk = resolveSlideTokens(content, slide);
    if (idx > 0) doc.addPage([960, 540], 'landscape');
    doc.setFillColor(tk.bgHex);
    doc.rect(0, 0, 960, 540, 'F');
    doc.setTextColor(tk.fgHex);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(26);
    doc.text(slide.title, 60, 80, { maxWidth: 840 });

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(14);
    doc.setTextColor(tk.subHex);
    const bodyLines = [
      slide.subtitle || '',
      ...(slide.kpis || []).map((k) => `${k.label}: ${k.value} (${k.delta || ''})`),
      ...(slide.bullets || []).map((b) => `• ${b}`),
      ...(slide.rightBullets || []).map((b) => `• ${b}`),
      slide.quote ? `"${slide.quote}"` : '',
    ].filter(Boolean);
    let y = 140;
    for (const line of bodyLines) {
      const wrapped = doc.splitTextToSize(line, 840);
      doc.text(wrapped, 60, y);
      y += wrapped.length * 22 + 8;
    }
    if (content.masterFooter) {
      doc.setFontSize(10);
      doc.text(`${content.masterFooter} · ${idx + 1}`, 60, 512);
    }
  });
  doc.save(`${title.replace(/\.pptx$/i, '')}.pdf`);
}

