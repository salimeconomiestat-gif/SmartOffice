import React, { useRef, useState } from 'react';
import {
  ArrowLeftRight,
  Upload,
  Download,
  Loader2,
  CheckCircle2,
  AlertCircle,
  FileText,
  Table2,
  Presentation,
  History,
  Info,
} from 'lucide-react';
import {
  CONVERSION_MATRIX,
  convertPdfToFormat,
  convertFilesToPdfBase64,
  type ConversionCapability,
} from '../../engines/pdfConverter';
import { extractAllPagesText, triggerBlobDownload } from '../../engines/pdfEngine';

interface PdfConverterHubProps {
  pdfBase64: string;
  fileName: string;
  activePage: number;
  onReplaceActivePdf: (newPdfBase64: string, newName: string, note: string) => Promise<void>;
  onCreateWorkspaceDoc: (type: 'docx' | 'xlsx' | 'pptx' | 'md', title: string, data: unknown) => Promise<void>;
}

interface ConversionLogItem {
  id: string;
  direction: string;
  label: string;
  detail: string;
  timestamp: string;
}

const BADGE: Record<ConversionCapability['status'], string> = {
  Implemented: 'bg-emerald-500/15 text-emerald-300 border-emerald-500/30',
  Experimental: 'bg-amber-500/15 text-amber-300 border-amber-500/30',
  Planned: 'bg-slate-600/20 text-slate-400 border-slate-600/40',
};

export const PdfConverterHub: React.FC<PdfConverterHubProps> = ({
  pdfBase64,
  fileName,
  activePage,
  onReplaceActivePdf,
  onCreateWorkspaceDoc,
}) => {
  const [subMode, setSubMode] = useState<'from-pdf' | 'to-pdf' | 'matrix'>('from-pdf');
  const [qualityScale, setQualityScale] = useState<number>(1.5);
  const [forceRtl, setForceRtl] = useState<boolean>(false);
  const [busyFormat, setBusyFormat] = useState<string | null>(null);
  const [statusMsg, setStatusMsg] = useState<{ kind: 'ok' | 'err'; text: string } | null>(null);
  const [previewText, setPreviewText] = useState<string>('');
  const [history, setHistory] = useState<ConversionLogItem[]>([]);
  const [dragOver, setDragOver] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const fromPdfCaps = CONVERSION_MATRIX.filter((c) => c.direction === 'from-pdf');
  const toPdfCaps = CONVERSION_MATRIX.filter((c) => c.direction === 'to-pdf');

  const logConversion = (direction: string, label: string, detail: string) => {
    setHistory((prev) => [
      { id: crypto.randomUUID(), direction, label, detail, timestamp: new Date().toLocaleTimeString() },
      ...prev.slice(0, 24),
    ]);
  };

  const handleConvertFromPdf = async (cap: ConversionCapability) => {
    if (cap.status === 'Planned') {
      setStatusMsg({ kind: 'err', text: `${cap.label}: ${cap.fidelityNote}` });
      return;
    }
    setBusyFormat(cap.format);
    setStatusMsg(null);
    try {
      const res = await convertPdfToFormat(pdfBase64, fileName, cap.format, {
        qualityScale,
        pageNumber: activePage,
        rtl: forceRtl || undefined,
      });
      triggerBlobDownload(res.blob, res.filename);
      setPreviewText(res.previewText);
      setStatusMsg({ kind: 'ok', text: `${res.filename} downloaded — ${res.note}` });
      logConversion('PDF →', cap.label, res.note);
    } catch (e) {
      setStatusMsg({ kind: 'err', text: e instanceof Error ? e.message : 'Conversion failed.' });
    } finally {
      setBusyFormat(null);
    }
  };

  const handleHandoffToApp = async (target: 'docx' | 'xlsx' | 'pptx' | 'md') => {
    setBusyFormat(`handoff-${target}`);
    setStatusMsg(null);
    try {
      const ext = await extractAllPagesText(pdfBase64);
      const base = fileName.replace(/\.pdf$/i, '') || 'Converted PDF';
      if (target === 'md') {
        const md = ext.pageTexts.map((t, i) => `## Page ${i + 1}\n\n${t}`).join('\n\n');
        await onCreateWorkspaceDoc('md', `${base} (MD)`, { mode: 'markdown', source: `# ${base}\n\n${md}` });
      } else if (target === 'docx') {
        const html = `<h1>${base}</h1>` + ext.pageTexts.map((t, i) => `<h2>Page ${i + 1}</h2><p>${t.replace(/</g, '&lt;')}</p>`).join('');
        await onCreateWorkspaceDoc('docx', `${base} (Writer)`, { html });
      } else if (target === 'xlsx') {
        const cells: Record<string, { raw: string; bold?: boolean }> = {
          A1: { raw: 'Page', bold: true },
          B1: { raw: 'Words', bold: true },
          C1: { raw: 'Extracted Text', bold: true },
        };
        ext.pageTexts.forEach((t, i) => {
          cells[`A${i + 2}`] = { raw: String(i + 1) };
          cells[`B${i + 2}`] = { raw: String(t.split(/\s+/).filter(Boolean).length) };
          cells[`C${i + 2}`] = { raw: t.slice(0, 1000) };
        });
        await onCreateWorkspaceDoc('xlsx', `${base} (Sheets)`, {
          activeSheetIndex: 0,
          sheets: [{ id: 's1', name: 'PdfExtract', cells, charts: [] }],
        });
      } else {
        await onCreateWorkspaceDoc('pptx', `${base} (Slides)`, {
          theme: 'midnight',
          slides: ext.pageTexts.slice(0, 20).map((t, i) => ({
            id: `sl-${i + 1}`,
            layout: i === 0 ? 'title' : 'content',
            title: `${base} — Page ${i + 1}`,
            bullets: t.split(/[.؟!]/).map((s) => s.trim()).filter(Boolean).slice(0, 5),
            notes: t.slice(0, 500),
          })),
        });
      }
      setStatusMsg({ kind: 'ok', text: `Opened "${base}" directly in Smart ${target.toUpperCase()}!` });
      logConversion('Handoff', target.toUpperCase(), `Created workspace ${target.toUpperCase()} document.`);
    } catch (e) {
      setStatusMsg({ kind: 'err', text: e instanceof Error ? e.message : 'Workspace handoff failed.' });
    } finally {
      setBusyFormat(null);
    }
  };

  const handleFilesSelected = async (files: FileList | null) => {
    if (!files || !files.length) return;
    setBusyFormat('to-pdf');
    setStatusMsg(null);
    try {
      const arr = Array.from(files);
      const result = await convertFilesToPdfBase64(arr);
      const outName = arr.length === 1 ? `${arr[0].name.replace(/\.[^.]+$/, '')}.pdf` : `Merged_${arr.length}_files.pdf`;
      await onReplaceActivePdf(result.pdfBase64, outName, result.summary);
      setStatusMsg({ kind: 'ok', text: result.summary });
      setPreviewText(result.summary);
      logConversion('→ PDF', `${arr.length} file(s)`, result.summary);
    } catch (e) {
      setStatusMsg({ kind: 'err', text: e instanceof Error ? e.message : 'File-to-PDF conversion failed.' });
    } finally {
      setBusyFormat(null);
    }
  };

  return (
    <div className="h-full overflow-y-auto bg-[#090F1D] text-slate-100 p-4 space-y-4">
      {/* Header & Tabs */}
      <div className="flex flex-wrap items-center justify-between gap-3 bg-slate-900/70 border border-slate-800 rounded-2xl p-3.5">
        <div className="flex items-center gap-2.5">
          <ArrowLeftRight className="w-5 h-5 text-blue-400" />
          <div>
            <h2 className="text-sm font-bold text-white">All-in-One PDF Converter & Unified Import/Export Center</h2>
            <p className="text-[11px] text-slate-400">
              Real browser-side conversions via pdf-lib, pdfjs-dist, docx, SheetJS, PptxGenJS, Mammoth & JSZip
            </p>
          </div>
        </div>
        <div className="flex items-center gap-1.5">
          {([
            ['from-pdf', 'PDF → Formats'],
            ['to-pdf', 'Files → PDF (Batch)'],
            ['matrix', 'Capability Matrix'],
          ] as const).map(([id, label]) => (
            <button
              key={id}
              onClick={() => setSubMode(id)}
              className={`px-3 py-1.5 rounded-lg text-xs font-medium border transition ${
                subMode === id
                  ? 'bg-blue-600 text-white border-blue-500'
                  : 'bg-slate-950 border-slate-800 text-slate-300 hover:border-slate-600'
              }`}
            >
              {label}
            </button>
          ))}
        </div>
      </div>

      {statusMsg && (
        <div
          className={`rounded-xl border p-3 text-xs flex items-center gap-2 ${
            statusMsg.kind === 'ok'
              ? 'bg-emerald-500/10 border-emerald-500/30 text-emerald-200'
              : 'bg-red-500/10 border-red-500/30 text-red-200'
          }`}
        >
          {statusMsg.kind === 'ok' ? <CheckCircle2 className="w-4 h-4 shrink-0" /> : <AlertCircle className="w-4 h-4 shrink-0" />}
          <span>{statusMsg.text}</span>
        </div>
      )}

      {subMode === 'from-pdf' && (
        <div className="space-y-4">
          {/* Controls */}
          <div className="flex flex-wrap items-center justify-between gap-3 bg-slate-900/50 border border-slate-800 rounded-xl p-3">
            <div className="flex flex-wrap items-center gap-4 text-xs">
              <label className="flex items-center gap-2 text-slate-300">
                Image/SVG DPI Scale:
                <select
                  value={qualityScale}
                  onChange={(e) => setQualityScale(Number(e.target.value))}
                  className="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1 text-xs"
                >
                  <option value={1.0}>Draft (1.0x)</option>
                  <option value={1.5}>Standard (1.5x)</option>
                  <option value={2.0}>High (2.0x)</option>
                  <option value={2.5}>Print (2.5x)</option>
                </select>
              </label>
              <label className="flex items-center gap-2 text-slate-300 cursor-pointer">
                <input
                  type="checkbox"
                  checked={forceRtl}
                  onChange={(e) => setForceRtl(e.target.checked)}
                  className="rounded border-slate-600"
                />
                Force RTL (Arabic) Layout
              </label>
            </div>
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] text-slate-400 mr-1">Open directly in:</span>
              <button
                onClick={() => handleHandoffToApp('docx')}
                disabled={busyFormat !== null}
                className="px-2.5 py-1 rounded-lg bg-blue-600/20 hover:bg-blue-600/35 border border-blue-500/40 text-[11px] text-blue-200 flex items-center gap-1"
              >
                <FileText className="w-3 h-3" /> Smart Writer
              </button>
              <button
                onClick={() => handleHandoffToApp('xlsx')}
                disabled={busyFormat !== null}
                className="px-2.5 py-1 rounded-lg bg-emerald-600/20 hover:bg-emerald-600/35 border border-emerald-500/40 text-[11px] text-emerald-200 flex items-center gap-1"
              >
                <Table2 className="w-3 h-3" /> Smart Sheets
              </button>
              <button
                onClick={() => handleHandoffToApp('pptx')}
                disabled={busyFormat !== null}
                className="px-2.5 py-1 rounded-lg bg-amber-600/20 hover:bg-amber-600/35 border border-amber-500/40 text-[11px] text-amber-200 flex items-center gap-1"
              >
                <Presentation className="w-3 h-3" /> Smart Slides
              </button>
            </div>
          </div>

          {/* Grid */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-3">
            {fromPdfCaps.map((cap) => (
              <div
                key={cap.id}
                className="bg-slate-900/70 border border-slate-800 hover:border-slate-600 rounded-xl p-3 flex flex-col justify-between gap-2.5"
              >
                <div>
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-bold text-white">{cap.label}</span>
                    <span className={`text-[9px] px-1.5 py-0.5 rounded border ${BADGE[cap.status]}`}>{cap.status}</span>
                  </div>
                  <p className="text-[10px] text-slate-400 mt-1">{cap.fidelityNote}</p>
                </div>
                <button
                  onClick={() => handleConvertFromPdf(cap)}
                  disabled={busyFormat !== null || cap.status === 'Planned'}
                  className="w-full py-1.5 rounded-lg bg-slate-800 hover:bg-blue-600 disabled:opacity-45 text-xs font-medium text-white flex items-center justify-center gap-1.5 transition"
                >
                  {busyFormat === cap.format ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Download className="w-3.5 h-3.5" />
                  )}
                  {cap.status === 'Planned' ? 'Planned (Native/Server)' : `Export .${cap.extension}`}
                </button>
              </div>
            ))}
          </div>
        </div>
      )}

      {subMode === 'to-pdf' && (
        <div className="space-y-4">
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOver(false);
              handleFilesSelected(e.dataTransfer.files);
            }}
            className={`border-2 border-dashed rounded-2xl p-8 text-center transition ${
              dragOver ? 'border-blue-400 bg-blue-500/10' : 'border-slate-700 bg-slate-900/50 hover:border-slate-500'
            }`}
          >
            <Upload className="w-9 h-9 text-blue-400 mx-auto mb-3" />
            <h3 className="text-sm font-bold text-white">Drop one or multiple files to convert & merge into PDF</h3>
            <p className="text-xs text-slate-400 mt-1">
              Supports PDF, PNG, JPG, WEBP, GIF, BMP, SVG, DOCX, XLSX, XLS, PPTX, CSV, TXT, MD, HTML, JSON, XML, RTF
            </p>
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".pdf,.png,.jpg,.jpeg,.webp,.gif,.bmp,.svg,.docx,.xlsx,.xls,.pptx,.csv,.txt,.md,.html,.htm,.json,.xml,.rtf"
              className="hidden"
              onChange={(e) => {
                handleFilesSelected(e.target.files);
                e.target.value = '';
              }}
            />
            <button
              onClick={() => fileInputRef.current?.click()}
              disabled={busyFormat === 'to-pdf'}
              className="mt-4 px-5 py-2.5 rounded-xl bg-blue-600 hover:bg-blue-500 disabled:opacity-50 text-xs font-semibold text-white inline-flex items-center gap-2"
            >
              {busyFormat === 'to-pdf' ? <Loader2 className="w-4 h-4 animate-spin" /> : <Upload className="w-4 h-4" />}
              Select Files to Convert to PDF
            </button>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2.5">
            {toPdfCaps.map((cap) => (
              <div key={cap.id} className="bg-slate-900/60 border border-slate-800 rounded-xl p-3">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-white">{cap.label}</span>
                  <span className={`text-[9px] px-1.5 py-0.5 rounded border ${BADGE[cap.status]}`}>{cap.status}</span>
                </div>
                <p className="text-[10px] text-slate-400 mt-1">{cap.fidelityNote}</p>
              </div>
            ))}
          </div>
        </div>
      )}

      {subMode === 'matrix' && (
        <div className="bg-slate-900/70 border border-slate-800 rounded-2xl overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-800 flex items-center gap-2 text-xs text-slate-300">
            <Info className="w-4 h-4 text-blue-400" />
            Honest Conversion Capability Matrix — browser-native engines vs server/desktop-only formats
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead className="bg-slate-950/80 text-slate-400 uppercase text-[10px]">
                <tr>
                  <th className="text-left px-4 py-2.5">Direction</th>
                  <th className="text-left px-4 py-2.5">Format</th>
                  <th className="text-left px-4 py-2.5">Status</th>
                  <th className="text-left px-4 py-2.5">Engine / Fidelity Note</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800">
                {CONVERSION_MATRIX.map((c) => (
                  <tr key={c.id} className="hover:bg-slate-800/30">
                    <td className="px-4 py-2 text-slate-300">{c.direction === 'from-pdf' ? 'PDF →' : '→ PDF'}</td>
                    <td className="px-4 py-2 font-semibold text-white">{c.label}</td>
                    <td className="px-4 py-2">
                      <span className={`text-[10px] px-2 py-0.5 rounded border ${BADGE[c.status]}`}>{c.status}</span>
                    </td>
                    <td className="px-4 py-2 text-slate-400">{c.fidelityNote}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Preview + History */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="bg-slate-900/60 border border-slate-800 rounded-xl p-3">
          <div className="text-xs font-semibold text-slate-200 mb-2">Last Output Preview</div>
          <pre className="text-[11px] text-slate-300 bg-slate-950 border border-slate-800 rounded-lg p-2.5 max-h-40 overflow-auto whitespace-pre-wrap" dir="auto">
            {previewText || 'Run any export or import conversion to preview output details.'}
          </pre>
        </div>
        <div className="bg-slate-900/60 border border-slate-800 rounded-xl p-3">
          <div className="text-xs font-semibold text-slate-200 mb-2 flex items-center gap-1.5">
            <History className="w-3.5 h-3.5 text-blue-400" /> Conversion History ({history.length})
          </div>
          <div className="space-y-1.5 max-h-40 overflow-auto">
            {history.length === 0 ? (
              <div className="text-[11px] text-slate-500">No conversions performed in this session yet.</div>
            ) : (
              history.map((h) => (
                <div key={h.id} className="text-[11px] bg-slate-950 border border-slate-800 rounded-lg px-2.5 py-1.5">
                  <div className="flex justify-between text-slate-200 font-medium">
                    <span>
                      {h.direction} {h.label}
                    </span>
                    <span className="text-slate-500">{h.timestamp}</span>
                  </div>
                  <div className="text-slate-400 text-[10px] truncate">{h.detail}</div>
                </div>
              ))
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
