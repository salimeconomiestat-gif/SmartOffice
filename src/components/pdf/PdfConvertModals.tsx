import React, { useEffect, useRef, useState } from 'react';
import {
  X,
  Camera,
  Trash2,
  ScanLine,
  File,
  Layers,
  Images,
  ScanText,
  Sparkles,
  RotateCw,
  Palette,
  Copy,
  Download,
  Loader2,
  CheckCircle2,
} from 'lucide-react';
import {
  PAGE_SIZE_PRESETS,
  applyColorTransformToCanvas,
  applyScanEnhanceToCanvas,
  detectPageSkewAngle,
  enhanceImageAsScanDataUrl,
  parsePageRange,
  renderPageToDataUrl,
  type ColorConvertMode,
  type ScanEnhancePreset,
} from '../../engines/pdfEngine';
import type { ConvertModalType } from './PdfConvertRibbon';

interface PdfConvertModalsProps {
  modal: ConvertModalType;
  pdfBase64: string;
  pageNumber: number;
  pageCount: number;
  aiModel: string;
  onClose: () => void;
  onScanCaptured: (dataUrls: string[], mode: 'replace' | 'append', autoEnhance: boolean) => Promise<void>;
  onCreateBlank: (presetKey: string, landscape: boolean, pages: number, mode: 'replace' | 'append') => Promise<void>;
  onRasterize: (targets: number[], scale: number, format: 'png' | 'jpeg', quality: number) => Promise<void>;
  onExportImages: (targets: number[], format: 'png' | 'jpeg' | 'webp', scale: number, quality: number) => Promise<void>;
  onSaveOcrText: (text: string, pagesLabel: string) => Promise<void>;
  onEnhanceScans: (
    targets: number[],
    opts: { preset: ScanEnhancePreset; brightness: number; contrast: number; threshold: number }
  ) => Promise<void>;
  onDeskewPages: (targets: number[], angleDeg: number) => Promise<void>;
  onConvertColors: (
    targets: number[],
    opts: { mode: ColorConvertMode; intensity: number; threshold: number }
  ) => Promise<void>;
}

function ScopeSelector({
  scope,
  setScope,
  rangeText,
  setRangeText,
  pageNumber,
  pageCount,
}: {
  scope: 'current' | 'all' | 'range';
  setScope: (s: 'current' | 'all' | 'range') => void;
  rangeText: string;
  setRangeText: (v: string) => void;
  pageNumber: number;
  pageCount: number;
}) {
  return (
    <div className="space-y-1.5">
      <div className="text-[11px] font-semibold text-slate-300">Pages Scope</div>
      <div className="grid grid-cols-3 gap-1.5">
        {([
          ['current', `Current (${pageNumber})`],
          ['all', `All (${pageCount})`],
          ['range', 'Custom Range'],
        ] as const).map(([id, lbl]) => (
          <button
            key={id}
            onClick={() => setScope(id)}
            className={`py-1.5 rounded-lg border text-[11px] font-medium transition ${
              scope === id
                ? 'bg-blue-600/25 border-blue-500 text-blue-100'
                : 'bg-slate-900 border-slate-700 text-slate-300 hover:bg-slate-800'
            }`}
          >
            {lbl}
          </button>
        ))}
      </div>
      {scope === 'range' && (
        <input
          value={rangeText}
          onChange={(e) => setRangeText(e.target.value)}
          placeholder={`e.g. 1-3, 5 (max ${pageCount})`}
          className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white text-xs"
        />
      )}
    </div>
  );
}

function resolveTargets(scope: 'current' | 'all' | 'range', rangeText: string, pageNumber: number, pageCount: number): number[] {
  if (scope === 'current') return [pageNumber];
  if (scope === 'all') return Array.from({ length: Math.max(1, pageCount) }, (_, i) => i + 1);
  return parsePageRange(rangeText, Math.max(1, pageCount));
}

export const PdfConvertModals: React.FC<PdfConvertModalsProps> = ({
  modal,
  pdfBase64,
  pageNumber,
  pageCount,
  aiModel,
  onClose,
  onScanCaptured,
  onCreateBlank,
  onRasterize,
  onExportImages,
  onSaveOcrText,
  onEnhanceScans,
  onDeskewPages,
  onConvertColors,
}) => {
  // Shared scope
  const [scope, setScope] = useState<'current' | 'all' | 'range'>('all');
  const [rangeText, setRangeText] = useState(`1-${Math.max(1, pageCount)}`);
  const [working, setWorking] = useState(false);

  // Camera scan
  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const [camErr, setCamErr] = useState<string | null>(null);
  const [captures, setCaptures] = useState<string[]>([]);
  const [scanAutoEnhance, setScanAutoEnhance] = useState(true);
  const [scanMode, setScanMode] = useState<'replace' | 'append'>('append');

  // Blank PDF
  const [blankPreset, setBlankPreset] = useState('A4');
  const [blankLandscape, setBlankLandscape] = useState(false);
  const [blankPages, setBlankPages] = useState(1);
  const [blankMode, setBlankMode] = useState<'replace' | 'append'>('append');

  // Rasterize
  const [rastDpi, setRastDpi] = useState(150);
  const [rastFmt, setRastFmt] = useState<'png' | 'jpeg'>('jpeg');
  const [rastQuality, setRastQuality] = useState(0.88);

  // Export images
  const [imgFmt, setImgFmt] = useState<'png' | 'jpeg' | 'webp'>('png');
  const [imgScale, setImgScale] = useState(2);
  const [imgQuality, setImgQuality] = useState(0.92);

  // OCR
  const [ocrLang, setOcrLang] = useState<'Arabic + English + French' | 'Arabic' | 'English' | 'French'>('Arabic + English + French');
  const [ocrOutput, setOcrOutput] = useState('');
  const [ocrProgress, setOcrProgress] = useState('');

  // Enhance scans
  const [enhPreset, setEnhPreset] = useState<ScanEnhancePreset>('auto');
  const [enhBrightness, setEnhBrightness] = useState(1.06);
  const [enhContrast, setEnhContrast] = useState(1.25);
  const [enhThreshold, setEnhThreshold] = useState(172);
  const enhCanvasRef = useRef<HTMLCanvasElement>(null);

  // Deskew
  const [deskewAngle, setDeskewAngle] = useState(0);
  const [detectingSkew, setDetectingSkew] = useState(false);
  const [previewBaseUrl, setPreviewBaseUrl] = useState<string | null>(null);

  // Convert colors
  const [colorMode, setColorMode] = useState<ColorConvertMode>('grayscale');
  const [colorIntensity, setColorIntensity] = useState(1);
  const [colorThreshold, setColorThreshold] = useState(165);
  const colorCanvasRef = useRef<HTMLCanvasElement>(null);

  // Reset scope defaults on modal change
  useEffect(() => {
    setRangeText(`1-${Math.max(1, pageCount)}`);
    setWorking(false);
    if (modal === 'ocr') {
      setScope('current');
      setOcrOutput('');
      setOcrProgress('');
    } else if (modal === 'deskew') {
      setScope('current');
      setDeskewAngle(0);
    } else if (modal === 'export-images' || modal === 'rasterize' || modal === 'enhance-scans' || modal === 'convert-colors') {
      setScope('all');
    }
  }, [modal, pageCount]);

  // Camera stream lifecycle
  useEffect(() => {
    if (modal !== 'scan-camera') return;
    let active = true;
    setCamErr(null);
    setCaptures([]);
    navigator.mediaDevices
      ?.getUserMedia({ video: { facingMode: 'environment', width: { ideal: 1280 }, height: { ideal: 720 } } })
      .then((st) => {
        if (!active) {
          st.getTracks().forEach((t) => t.stop());
          return;
        }
        streamRef.current = st;
        if (videoRef.current) videoRef.current.srcObject = st;
      })
      .catch(() => {
        if (active) setCamErr('Camera permission denied or no camera available. You can upload scanned images instead.');
      });
    return () => {
      active = false;
      streamRef.current?.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    };
  }, [modal]);

  // Render preview source image when opening Enhance / Deskew / Convert Colors
  useEffect(() => {
    if (modal !== 'enhance-scans' && modal !== 'deskew' && modal !== 'convert-colors') return;
    if (!pdfBase64) return;
    let cancelled = false;
    setPreviewBaseUrl(null);
    renderPageToDataUrl(pdfBase64, pageNumber, { scale: 0.72, format: 'png' })
      .then((res) => {
        if (!cancelled) setPreviewBaseUrl(res.dataUrl);
      })
      .catch(() => {
        if (!cancelled) setPreviewBaseUrl(null);
      });
    return () => {
      cancelled = true;
    };
  }, [modal, pdfBase64, pageNumber]);

  // Live Enhance preview redraw
  useEffect(() => {
    if (modal !== 'enhance-scans' || !previewBaseUrl || !enhCanvasRef.current) return;
    const img = new Image();
    img.onload = () => {
      const c = enhCanvasRef.current;
      if (!c) return;
      c.width = img.width;
      c.height = img.height;
      const ctx = c.getContext('2d')!;
      ctx.drawImage(img, 0, 0);
      applyScanEnhanceToCanvas(c, {
        preset: enhPreset,
        brightness: enhBrightness,
        contrast: enhContrast,
        threshold: enhThreshold,
      });
    };
    img.src = previewBaseUrl;
  }, [modal, previewBaseUrl, enhPreset, enhBrightness, enhContrast, enhThreshold]);

  // Live Convert Colors preview redraw
  useEffect(() => {
    if (modal !== 'convert-colors' || !previewBaseUrl || !colorCanvasRef.current) return;
    const img = new Image();
    img.onload = () => {
      const c = colorCanvasRef.current;
      if (!c) return;
      c.width = img.width;
      c.height = img.height;
      const ctx = c.getContext('2d')!;
      ctx.drawImage(img, 0, 0);
      applyColorTransformToCanvas(c, {
        mode: colorMode,
        intensity: colorIntensity,
        threshold: colorThreshold,
      });
    };
    img.src = previewBaseUrl;
  }, [modal, previewBaseUrl, colorMode, colorIntensity, colorThreshold]);

  if (!modal) return null;

  const snapCamera = () => {
    const v = videoRef.current;
    if (!v || !v.videoWidth) return;
    const c = document.createElement('canvas');
    c.width = v.videoWidth;
    c.height = v.videoHeight;
    c.getContext('2d')!.drawImage(v, 0, 0);
    const raw = c.toDataURL('image/jpeg', 0.92);
    if (scanAutoEnhance) {
      enhanceImageAsScanDataUrl(raw)
        .then((enh) => setCaptures((prev) => [...prev, enh]))
        .catch(() => setCaptures((prev) => [...prev, raw]));
    } else {
      setCaptures((prev) => [...prev, raw]);
    }
  };

  const runOcrBatch = async () => {
    const targets = resolveTargets(scope, rangeText, pageNumber, pageCount);
    if (!targets.length) return;
    setWorking(true);
    setOcrOutput('');
    const parts: string[] = [];
    try {
      for (let i = 0; i < targets.length; i++) {
        const p = targets[i];
        setOcrProgress(`Scanning page ${p} (${i + 1}/${targets.length})...`);
        const rendered = await renderPageToDataUrl(pdfBase64, p, { scale: 1.9, format: 'png' });
        const resp = await fetch('/api/ai/pdf/ocr', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            imageBase64: rendered.dataUrl.split(',')[1],
            language: ocrLang,
            model: aiModel,
          }),
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || `OCR failed on page ${p}`);
        parts.push(targets.length > 1 ? `--- Page ${p} ---\n${String(data.text || '').trim()}` : String(data.text || '').trim());
      }
      setOcrOutput(parts.join('\n\n'));
      setOcrProgress(`Completed OCR on ${targets.length} page(s).`);
    } catch (e) {
      setOcrProgress(e instanceof Error ? e.message : 'OCR failed.');
    } finally {
      setWorking(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-xl shadow-2xl overflow-hidden text-xs max-h-[90vh] flex flex-col">
        {/* Header */}
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between shrink-0">
          <h3 className="text-sm font-bold text-white flex items-center gap-2">
            {modal === 'scan-camera' && <><ScanLine className="w-4 h-4 text-sky-400" /> Scan Document from Camera</>}
            {modal === 'blank' && <><File className="w-4 h-4 text-slate-200" /> Create Blank PDF Page(s)</>}
            {modal === 'rasterize' && <><Layers className="w-4 h-4 text-cyan-300" /> Rasterize PDF Pages</>}
            {modal === 'export-images' && <><Images className="w-4 h-4 text-emerald-400" /> Export PDF Pages to Image(s)</>}
            {modal === 'ocr' && <><ScanText className="w-4 h-4 text-amber-300" /> OCR Page(s) — Multilingual</>}
            {modal === 'enhance-scans' && <><Sparkles className="w-4 h-4 text-sky-400" /> Enhance Scanned Pages</>}
            {modal === 'deskew' && <><RotateCw className="w-4 h-4 text-indigo-300" /> Deskew Pages</>}
            {modal === 'convert-colors' && <><Palette className="w-4 h-4 text-rose-300" /> Convert Colors</>}
          </h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>

        {/* Body */}
        <div className="p-4 space-y-3 overflow-y-auto flex-1">
          {/* 1. SCAN FROM CAMERA */}
          {modal === 'scan-camera' && (
            <>
              {camErr ? (
                <div className="p-3 rounded-xl bg-rose-950/40 border border-rose-500/40 text-rose-200">{camErr}</div>
              ) : (
                <div className="relative rounded-xl overflow-hidden bg-black border border-slate-700 aspect-video">
                  <video ref={videoRef} autoPlay playsInline muted className="w-full h-full object-cover" />
                  <button
                    onClick={snapCamera}
                    className="absolute bottom-3 left-1/2 -translate-x-1/2 px-4 py-2 rounded-full bg-sky-600 hover:bg-sky-500 text-white font-semibold flex items-center gap-2 shadow-lg"
                  >
                    <Camera className="w-4 h-4" /> Capture Page
                  </button>
                </div>
              )}

              <div className="flex flex-wrap items-center justify-between gap-2">
                <label className="flex items-center gap-2 text-slate-200 cursor-pointer">
                  <input type="checkbox" checked={scanAutoEnhance} onChange={(e) => setScanAutoEnhance(e.target.checked)} />
                  Auto-enhance captured pages (clean paper contrast)
                </label>
                <div className="flex items-center gap-1.5">
                  <label className="px-2.5 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 cursor-pointer text-sky-200">
                    + Upload Image
                    <input
                      type="file"
                      accept="image/*"
                      multiple
                      className="hidden"
                      onChange={async (e) => {
                        const list = Array.from(e.target.files || []);
                        e.target.value = '';
                        for (const f of list) {
                          const raw = await new Promise<string>((res) => {
                            const r = new FileReader();
                            r.onload = () => res(String(r.result));
                            r.readAsDataURL(f);
                          });
                          const out = scanAutoEnhance ? await enhanceImageAsScanDataUrl(raw).catch(() => raw) : raw;
                          setCaptures((prev) => [...prev, out]);
                        }
                      }}
                    />
                  </label>
                  <select
                    value={scanMode}
                    onChange={(e) => setScanMode(e.target.value as 'replace' | 'append')}
                    className="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1 text-white"
                  >
                    <option value="append">Append to current PDF</option>
                    <option value="replace">Create new PDF</option>
                  </select>
                </div>
              </div>

              {captures.length > 0 && (
                <div className="grid grid-cols-4 gap-2 pt-1">
                  {captures.map((src, i) => (
                    <div key={i} className="relative rounded-lg overflow-hidden border border-slate-700 bg-white aspect-[3/4]">
                      <img src={src} alt={`Scan ${i + 1}`} className="w-full h-full object-contain" />
                      <button
                        onClick={() => setCaptures((prev) => prev.filter((_, idx) => idx !== i))}
                        className="absolute top-1 right-1 p-1 rounded bg-black/70 text-rose-300 hover:text-white"
                      >
                        <Trash2 className="w-3 h-3" />
                      </button>
                      <span className="absolute bottom-1 left-1 px-1.5 rounded bg-black/70 text-[10px] text-white">#{i + 1}</span>
                    </div>
                  ))}
                </div>
              )}
            </>
          )}

          {/* 2. BLANK */}
          {modal === 'blank' && (
            <>
              <div className="grid grid-cols-2 gap-3">
                <label className="space-y-1">
                  <span className="text-slate-300 font-semibold">Page Size</span>
                  <select
                    value={blankPreset}
                    onChange={(e) => setBlankPreset(e.target.value)}
                    className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
                  >
                    {Object.entries(PAGE_SIZE_PRESETS).map(([k, v]) => (
                      <option key={k} value={k}>{v.label}</option>
                    ))}
                  </select>
                </label>
                <label className="space-y-1">
                  <span className="text-slate-300 font-semibold">Number of Pages</span>
                  <input
                    type="number"
                    min={1}
                    max={50}
                    value={blankPages}
                    onChange={(e) => setBlankPages(Math.max(1, Math.min(50, Number(e.target.value) || 1)))}
                    className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
                  />
                </label>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <button
                  onClick={() => setBlankLandscape(false)}
                  className={`py-2 rounded-lg border font-medium ${!blankLandscape ? 'bg-blue-600/25 border-blue-500 text-blue-100' : 'bg-slate-900 border-slate-700'}`}
                >
                  Portrait
                </button>
                <button
                  onClick={() => setBlankLandscape(true)}
                  className={`py-2 rounded-lg border font-medium ${blankLandscape ? 'bg-blue-600/25 border-blue-500 text-blue-100' : 'bg-slate-900 border-slate-700'}`}
                >
                  Landscape
                </button>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <button
                  onClick={() => setBlankMode('append')}
                  className={`py-2 rounded-lg border font-medium ${blankMode === 'append' ? 'bg-emerald-600/25 border-emerald-500 text-emerald-100' : 'bg-slate-900 border-slate-700'}`}
                >
                  Append to Current PDF
                </button>
                <button
                  onClick={() => setBlankMode('replace')}
                  className={`py-2 rounded-lg border font-medium ${blankMode === 'replace' ? 'bg-amber-600/25 border-amber-500 text-amber-100' : 'bg-slate-900 border-slate-700'}`}
                >
                  Replace with New Blank PDF
                </button>
              </div>
            </>
          )}

          {/* 3. RASTERIZE PAGES */}
          {modal === 'rasterize' && (
            <>
              <div className="p-2.5 rounded-lg bg-cyan-950/30 border border-cyan-500/30 text-cyan-100 text-[11px]">
                Converts vector text, fonts, and annotations into flat rasterized page images inside the PDF. Useful for secure print distribution or flattening complex layers.
              </div>
              <ScopeSelector scope={scope} setScope={setScope} rangeText={rangeText} setRangeText={setRangeText} pageNumber={pageNumber} pageCount={pageCount} />
              <div className="grid grid-cols-2 gap-3">
                <label className="space-y-1">
                  <span className="text-slate-300 font-semibold">Resolution (DPI)</span>
                  <select
                    value={rastDpi}
                    onChange={(e) => setRastDpi(Number(e.target.value))}
                    className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
                  >
                    <option value={72}>72 DPI (Screen / Smallest)</option>
                    <option value={120}>120 DPI (Compact)</option>
                    <option value={150}>150 DPI (Balanced)</option>
                    <option value={220}>220 DPI (High Quality)</option>
                    <option value={300}>300 DPI (Print Quality)</option>
                  </select>
                </label>
                <label className="space-y-1">
                  <span className="text-slate-300 font-semibold">Image Format</span>
                  <select
                    value={rastFmt}
                    onChange={(e) => setRastFmt(e.target.value as 'png' | 'jpeg')}
                    className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
                  >
                    <option value="jpeg">JPEG (Compact)</option>
                    <option value="png">PNG (Lossless)</option>
                  </select>
                </label>
              </div>
              {rastFmt === 'jpeg' && (
                <label className="block space-y-1">
                  <div className="flex justify-between text-slate-300"><span>JPEG Quality</span><span>{Math.round(rastQuality * 100)}%</span></div>
                  <input type="range" min={0.4} max={1} step={0.05} value={rastQuality} onChange={(e) => setRastQuality(Number(e.target.value))} className="w-full" />
                </label>
              )}
            </>
          )}

          {/* 4. EXPORT TO IMAGES */}
          {modal === 'export-images' && (
            <>
              <ScopeSelector scope={scope} setScope={setScope} rangeText={rangeText} setRangeText={setRangeText} pageNumber={pageNumber} pageCount={pageCount} />
              <div className="grid grid-cols-2 gap-3">
                <label className="space-y-1">
                  <span className="text-slate-300 font-semibold">Image Format</span>
                  <select
                    value={imgFmt}
                    onChange={(e) => setImgFmt(e.target.value as 'png' | 'jpeg' | 'webp')}
                    className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
                  >
                    <option value="png">PNG (Lossless)</option>
                    <option value="jpeg">JPEG (.jpg)</option>
                    <option value="webp">WEBP (Modern)</option>
                  </select>
                </label>
                <label className="space-y-1">
                  <span className="text-slate-300 font-semibold">Scale / Quality</span>
                  <select
                    value={imgScale}
                    onChange={(e) => setImgScale(Number(e.target.value))}
                    className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
                  >
                    <option value={1}>1x (Fast / Standard)</option>
                    <option value={1.5}>1.5x (Clear)</option>
                    <option value={2}>2x (Crisp / Retina)</option>
                    <option value={3}>3x (Ultra Print)</option>
                  </select>
                </label>
              </div>
              {imgFmt !== 'png' && (
                <label className="block space-y-1">
                  <div className="flex justify-between text-slate-300"><span>Compression Quality</span><span>{Math.round(imgQuality * 100)}%</span></div>
                  <input type="range" min={0.5} max={1} step={0.04} value={imgQuality} onChange={(e) => setImgQuality(Number(e.target.value))} className="w-full" />
                </label>
              )}
              <div className="text-[11px] text-slate-400">
                Single page exports directly as an image file. Multiple pages are automatically bundled into a convenient <strong>.zip</strong> archive.
              </div>
            </>
          )}

          {/* 5. OCR PAGE(S) */}
          {modal === 'ocr' && (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <label className="space-y-1">
                  <span className="text-slate-300 font-semibold">Recognition Language</span>
                  <select
                    value={ocrLang}
                    onChange={(e) => setOcrLang(e.target.value as typeof ocrLang)}
                    className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
                  >
                    <option>Arabic + English + French</option>
                    <option>Arabic</option>
                    <option>English</option>
                    <option>French</option>
                  </select>
                </label>
                <div className="flex items-end">
                  <button
                    onClick={runOcrBatch}
                    disabled={working}
                    className="w-full py-2 rounded-lg bg-amber-500 hover:bg-amber-400 disabled:opacity-50 text-slate-950 font-bold flex items-center justify-center gap-1.5"
                  >
                    {working ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <ScanText className="w-3.5 h-3.5" />}
                    Run OCR Now
                  </button>
                </div>
              </div>
              <ScopeSelector scope={scope} setScope={setScope} rangeText={rangeText} setRangeText={setRangeText} pageNumber={pageNumber} pageCount={pageCount} />
              {ocrProgress && (
                <div className="text-[11px] text-amber-200 flex items-center gap-1.5">
                  {working ? <Loader2 className="w-3 h-3 animate-spin" /> : <CheckCircle2 className="w-3 h-3 text-emerald-400" />}
                  {ocrProgress}
                </div>
              )}
              <textarea
                rows={8}
                dir="auto"
                value={ocrOutput}
                onChange={(e) => setOcrOutput(e.target.value)}
                placeholder="Extracted text will appear here (Arabic RTL, English, French supported)..."
                className="w-full bg-slate-950 border border-slate-700 rounded-xl p-2.5 text-slate-100 text-xs"
              />
              {ocrOutput && (
                <div className="flex flex-wrap gap-2">
                  <button
                    onClick={() => navigator.clipboard?.writeText(ocrOutput)}
                    className="px-2.5 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 flex items-center gap-1"
                  >
                    <Copy className="w-3 h-3" /> Copy Text
                  </button>
                  <button
                    onClick={() => {
                      const blob = new Blob([ocrOutput], { type: 'text/plain;charset=utf-8' });
                      const url = URL.createObjectURL(blob);
                      const a = document.createElement('a');
                      a.href = url;
                      a.download = `ocr_pages.txt`;
                      a.click();
                      URL.revokeObjectURL(url);
                    }}
                    className="px-2.5 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 flex items-center gap-1"
                  >
                    <Download className="w-3 h-3" /> Download .txt
                  </button>
                </div>
              )}
            </>
          )}

          {/* 6. ENHANCE SCANS */}
          {modal === 'enhance-scans' && (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 items-start">
                <div className="space-y-2.5">
                  <div className="grid grid-cols-2 gap-1.5">
                    {([
                      ['auto', 'Auto Cleanup'],
                      ['bw', 'Crisp B&W'],
                      ['grayscale', 'Grayscale'],
                      ['color-boost', 'Color Boost'],
                    ] as const).map(([id, lbl]) => (
                      <button
                        key={id}
                        onClick={() => setEnhPreset(id)}
                        className={`py-1.5 rounded-lg border text-[11px] font-medium ${
                          enhPreset === id ? 'bg-sky-600/25 border-sky-400 text-sky-100' : 'bg-slate-900 border-slate-700'
                        }`}
                      >
                        {lbl}
                      </button>
                    ))}
                  </div>
                  <label className="block space-y-1">
                    <div className="flex justify-between text-slate-300"><span>Brightness</span><span>{Math.round(enhBrightness * 100)}%</span></div>
                    <input type="range" min={0.6} max={1.5} step={0.02} value={enhBrightness} onChange={(e) => setEnhBrightness(Number(e.target.value))} className="w-full" />
                  </label>
                  <label className="block space-y-1">
                    <div className="flex justify-between text-slate-300"><span>Contrast</span><span>{Math.round(enhContrast * 100)}%</span></div>
                    <input type="range" min={0.7} max={2.1} step={0.05} value={enhContrast} onChange={(e) => setEnhContrast(Number(e.target.value))} className="w-full" />
                  </label>
                  {enhPreset === 'bw' && (
                    <label className="block space-y-1">
                      <div className="flex justify-between text-slate-300"><span>B&amp;W Threshold</span><span>{enhThreshold}</span></div>
                      <input type="range" min={80} max={235} step={5} value={enhThreshold} onChange={(e) => setEnhThreshold(Number(e.target.value))} className="w-full" />
                    </label>
                  )}
                  <ScopeSelector scope={scope} setScope={setScope} rangeText={rangeText} setRangeText={setRangeText} pageNumber={pageNumber} pageCount={pageCount} />
                </div>
                <div className="rounded-xl bg-slate-950 border border-slate-700 p-2 flex flex-col items-center">
                  <div className="text-[10px] text-slate-400 mb-1">Live Preview (Page {pageNumber})</div>
                  {previewBaseUrl ? (
                    <canvas ref={enhCanvasRef} className="max-h-60 w-auto rounded bg-white shadow" />
                  ) : (
                    <div className="h-48 flex items-center justify-center text-slate-500"><Loader2 className="w-4 h-4 animate-spin" /></div>
                  )}
                </div>
              </div>
            </>
          )}

          {/* 7. DESKEW PAGES */}
          {modal === 'deskew' && (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 items-start">
                <div className="space-y-3">
                  <button
                    disabled={detectingSkew}
                    onClick={async () => {
                      setDetectingSkew(true);
                      try {
                        const angle = await detectPageSkewAngle(pdfBase64, pageNumber);
                        setDeskewAngle(angle);
                      } finally {
                        setDetectingSkew(false);
                      }
                    }}
                    className="w-full py-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-50 text-white font-semibold flex items-center justify-center gap-1.5"
                  >
                    {detectingSkew ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Sparkles className="w-3.5 h-3.5" />}
                    Auto-Detect Skew Angle
                  </button>
                  <label className="block space-y-1">
                    <div className="flex justify-between text-slate-300">
                      <span>Straighten Angle</span>
                      <span className="font-mono text-indigo-300">{deskewAngle > 0 ? `+${deskewAngle}°` : `${deskewAngle}°`}</span>
                    </div>
                    <input
                      type="range"
                      min={-15}
                      max={15}
                      step={0.5}
                      value={deskewAngle}
                      onChange={(e) => setDeskewAngle(Number(e.target.value))}
                      className="w-full"
                    />
                  </label>
                  <div className="flex gap-1.5">
                    {[-5, -2, -1, 0, 1, 2, 5].map((deg) => (
                      <button
                        key={deg}
                        onClick={() => setDeskewAngle(deg)}
                        className="flex-1 py-1 rounded bg-slate-800 hover:bg-slate-700 text-[10px]"
                      >
                        {deg}°
                      </button>
                    ))}
                  </div>
                  <ScopeSelector scope={scope} setScope={setScope} rangeText={rangeText} setRangeText={setRangeText} pageNumber={pageNumber} pageCount={pageCount} />
                </div>
                <div className="rounded-xl bg-slate-950 border border-slate-700 p-2 flex flex-col items-center overflow-hidden">
                  <div className="text-[10px] text-slate-400 mb-1">Alignment Preview (Page {pageNumber})</div>
                  <div className="relative bg-white rounded overflow-hidden flex items-center justify-center max-h-60 w-full">
                    {previewBaseUrl ? (
                      <>
                        <img
                          src={previewBaseUrl}
                          alt="Deskew preview"
                          className="max-h-56 w-auto transition-transform duration-150"
                          style={{ transform: `rotate(${deskewAngle}deg)` }}
                        />
                        <div className="absolute inset-0 pointer-events-none border border-indigo-400/30" style={{ backgroundImage: 'linear-gradient(to bottom, rgba(99,102,241,0.18) 1px, transparent 1px)', backgroundSize: '100% 20px' }} />
                      </>
                    ) : (
                      <div className="h-48 flex items-center justify-center text-slate-500"><Loader2 className="w-4 h-4 animate-spin" /></div>
                    )}
                  </div>
                </div>
              </div>
            </>
          )}

          {/* 8. CONVERT COLORS */}
          {modal === 'convert-colors' && (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 items-start">
                <div className="space-y-2.5">
                  <div className="grid grid-cols-2 gap-1.5">
                    {([
                      ['grayscale', 'Grayscale'],
                      ['bw', 'Black & White'],
                      ['sepia', 'Sepia'],
                      ['invert', 'Invert / Dark'],
                      ['warm', 'Warm Paper'],
                      ['muted', 'CMYK-Safe Mute'],
                      ['vivid', 'Vivid Boost'],
                    ] as const).map(([id, lbl]) => (
                      <button
                        key={id}
                        onClick={() => setColorMode(id)}
                        className={`py-1.5 rounded-lg border text-[11px] font-medium ${
                          colorMode === id ? 'bg-rose-600/25 border-rose-400 text-rose-100' : 'bg-slate-900 border-slate-700'
                        }`}
                      >
                        {lbl}
                      </button>
                    ))}
                  </div>
                  <label className="block space-y-1">
                    <div className="flex justify-between text-slate-300"><span>Intensity</span><span>{Math.round(colorIntensity * 100)}%</span></div>
                    <input type="range" min={0.1} max={1} step={0.05} value={colorIntensity} onChange={(e) => setColorIntensity(Number(e.target.value))} className="w-full" />
                  </label>
                  {colorMode === 'bw' && (
                    <label className="block space-y-1">
                      <div className="flex justify-between text-slate-300"><span>Threshold</span><span>{colorThreshold}</span></div>
                      <input type="range" min={40} max={235} step={5} value={colorThreshold} onChange={(e) => setColorThreshold(Number(e.target.value))} className="w-full" />
                    </label>
                  )}
                  <ScopeSelector scope={scope} setScope={setScope} rangeText={rangeText} setRangeText={setRangeText} pageNumber={pageNumber} pageCount={pageCount} />
                </div>
                <div className="rounded-xl bg-slate-950 border border-slate-700 p-2 flex flex-col items-center">
                  <div className="text-[10px] text-slate-400 mb-1">Live Preview (Page {pageNumber})</div>
                  {previewBaseUrl ? (
                    <canvas ref={colorCanvasRef} className="max-h-60 w-auto rounded bg-white shadow" />
                  ) : (
                    <div className="h-48 flex items-center justify-center text-slate-500"><Loader2 className="w-4 h-4 animate-spin" /></div>
                  )}
                </div>
              </div>
            </>
          )}
        </div>

        {/* Footer */}
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2 shrink-0">
          <button onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200">
            Cancel
          </button>

          {modal === 'scan-camera' && (
            <button
              disabled={!captures.length || working}
              onClick={async () => {
                setWorking(true);
                try {
                  await onScanCaptured(captures, scanMode, false);
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-40 text-white font-semibold"
            >
              Insert {captures.length} Scan(s)
            </button>
          )}

          {modal === 'blank' && (
            <button
              disabled={working}
              onClick={async () => {
                setWorking(true);
                try {
                  await onCreateBlank(blankPreset, blankLandscape, blankPages, blankMode);
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold"
            >
              {blankMode === 'replace' ? 'Create Blank PDF' : 'Append Blank Page(s)'}
            </button>
          )}

          {modal === 'rasterize' && (
            <button
              disabled={working}
              onClick={async () => {
                const targets = resolveTargets(scope, rangeText, pageNumber, pageCount);
                if (!targets.length) return;
                setWorking(true);
                try {
                  await onRasterize(targets, rastDpi / 72, rastFmt, rastQuality);
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-cyan-600 hover:bg-cyan-500 disabled:opacity-40 text-white font-semibold"
            >
              Rasterize Pages
            </button>
          )}

          {modal === 'export-images' && (
            <button
              disabled={working}
              onClick={async () => {
                const targets = resolveTargets(scope, rangeText, pageNumber, pageCount);
                if (!targets.length) return;
                setWorking(true);
                try {
                  await onExportImages(targets, imgFmt, imgScale, imgQuality);
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-40 text-white font-semibold"
            >
              Export Image(s)
            </button>
          )}

          {modal === 'ocr' && (
            <button
              disabled={!ocrOutput.trim() || working}
              onClick={async () => {
                setWorking(true);
                try {
                  await onSaveOcrText(ocrOutput, scope === 'current' ? `p.${pageNumber}` : scope === 'all' ? 'all' : rangeText);
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-40 text-white font-semibold"
            >
              Save OCR to Document Index
            </button>
          )}

          {modal === 'enhance-scans' && (
            <button
              disabled={working}
              onClick={async () => {
                const targets = resolveTargets(scope, rangeText, pageNumber, pageCount);
                if (!targets.length) return;
                setWorking(true);
                try {
                  await onEnhanceScans(targets, {
                    preset: enhPreset,
                    brightness: enhBrightness,
                    contrast: enhContrast,
                    threshold: enhThreshold,
                  });
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-sky-600 hover:bg-sky-500 disabled:opacity-40 text-white font-semibold"
            >
              Apply Scan Enhancement
            </button>
          )}

          {modal === 'deskew' && (
            <button
              disabled={working || deskewAngle === 0}
              onClick={async () => {
                const targets = resolveTargets(scope, rangeText, pageNumber, pageCount);
                if (!targets.length) return;
                setWorking(true);
                try {
                  await onDeskewPages(targets, deskewAngle);
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-40 text-white font-semibold"
            >
              Apply Deskew ({deskewAngle}°)
            </button>
          )}

          {modal === 'convert-colors' && (
            <button
              disabled={working}
              onClick={async () => {
                const targets = resolveTargets(scope, rangeText, pageNumber, pageCount);
                if (!targets.length) return;
                setWorking(true);
                try {
                  await onConvertColors(targets, {
                    mode: colorMode,
                    intensity: colorIntensity,
                    threshold: colorThreshold,
                  });
                  onClose();
                } finally {
                  setWorking(false);
                }
              }}
              className="px-4 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-500 disabled:opacity-40 text-white font-semibold"
            >
              Apply Color Conversion
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
