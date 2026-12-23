import React, { useEffect, useRef, useState } from 'react';
import { X, Upload, Download, Copy, ImagePlus, Link2, BookmarkPlus, Search, Replace, PenTool, Type } from 'lucide-react';
import type { PdfPageObject } from '../../types/office';

// ---------- Sign Document Modal (Draw / Type / Upload) ----------
interface SignModalProps {
  open: boolean;
  onClose: () => void;
  onInsertSignature: (dataUrl: string, flattenImmediately: boolean) => void;
}

export const PdfSignModal: React.FC<SignModalProps> = ({ open, onClose, onInsertSignature }) => {
  const [mode, setMode] = useState<'draw' | 'type' | 'upload'>('draw');
  const [inkColor, setInkColor] = useState('#0F172A');
  const [typedName, setTypedName] = useState('');
  const [uploadedUrl, setUploadedUrl] = useState('');
  const [flattenNow, setFlattenNow] = useState(false);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const drawingRef = useRef(false);
  const fileRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (open && canvasRef.current) {
      const ctx = canvasRef.current.getContext('2d');
      ctx?.clearRect(0, 0, canvasRef.current.width, canvasRef.current.height);
    }
  }, [open, mode]);

  if (!open) return null;

  const generateTypedPng = (): string => {
    const c = document.createElement('canvas');
    c.width = 520;
    c.height = 150;
    const ctx = c.getContext('2d')!;
    ctx.clearRect(0, 0, c.width, c.height);
    ctx.fillStyle = inkColor;
    ctx.font = 'italic 54px "Georgia", "Times New Roman", "Cairo", serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(typedName.trim() || 'Signature', c.width / 2, c.height / 2);
    return c.toDataURL('image/png');
  };

  const handleConfirm = () => {
    let url = '';
    if (mode === 'draw' && canvasRef.current) {
      const ctx = canvasRef.current.getContext('2d')!;
      const pixels = ctx.getImageData(0, 0, canvasRef.current.width, canvasRef.current.height).data;
      const hasInk = pixels.some((v, idx) => idx % 4 === 3 && v > 0);
      if (!hasInk) return;
      url = canvasRef.current.toDataURL('image/png');
    } else if (mode === 'type') {
      if (!typedName.trim()) return;
      url = generateTypedPng();
    } else if (mode === 'upload') {
      if (!uploadedUrl) return;
      url = uploadedUrl;
    }
    if (url) {
      onInsertSignature(url, flattenNow);
      onClose();
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-lg shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white flex items-center gap-2">
            <PenTool className="w-4 h-4 text-rose-400" /> Sign Document
          </h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 space-y-3">
          <div className="grid grid-cols-3 gap-1.5 bg-slate-950 p-1 rounded-xl border border-slate-800">
            {([
              ['draw', PenTool, 'Draw'],
              ['type', Type, 'Type'],
              ['upload', Upload, 'Upload'],
            ] as const).map(([id, Icon, lbl]) => (
              <button
                key={id}
                onClick={() => setMode(id)}
                className={`py-1.5 rounded-lg flex items-center justify-center gap-1.5 font-semibold ${
                  mode === id ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-800'
                }`}
              >
                <Icon className="w-3.5 h-3.5" /> {lbl}
              </button>
            ))}
          </div>

          {mode === 'draw' && (
            <div className="space-y-2">
              <canvas
                ref={canvasRef}
                width={460}
                height={150}
                onMouseDown={(e) => {
                  drawingRef.current = true;
                  const r = e.currentTarget.getBoundingClientRect();
                  const ctx = e.currentTarget.getContext('2d')!;
                  ctx.beginPath();
                  ctx.moveTo((e.clientX - r.left) * (460 / r.width), (e.clientY - r.top) * (150 / r.height));
                }}
                onMouseMove={(e) => {
                  if (!drawingRef.current) return;
                  const r = e.currentTarget.getBoundingClientRect();
                  const ctx = e.currentTarget.getContext('2d')!;
                  ctx.strokeStyle = inkColor;
                  ctx.lineWidth = 3;
                  ctx.lineCap = 'round';
                  ctx.lineTo((e.clientX - r.left) * (460 / r.width), (e.clientY - r.top) * (150 / r.height));
                  ctx.stroke();
                }}
                onMouseUp={() => { drawingRef.current = false; }}
                onMouseLeave={() => { drawingRef.current = false; }}
                className="w-full h-[150px] bg-white rounded-xl border border-slate-600 cursor-crosshair"
              />
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-1.5">
                  <span className="text-slate-400">Ink:</span>
                  {['#0F172A', '#1D4ED8', '#DC2626', '#059669'].map((c) => (
                    <button key={c} onClick={() => setInkColor(c)} className={`w-5 h-5 rounded-full border-2 ${inkColor === c ? 'border-white' : 'border-slate-600'}`} style={{ backgroundColor: c }} />
                  ))}
                </div>
                <button
                  onClick={() => canvasRef.current?.getContext('2d')?.clearRect(0, 0, 460, 150)}
                  className="px-2.5 py-1 rounded-lg bg-slate-800 hover:bg-slate-700"
                >
                  Clear
                </button>
              </div>
            </div>
          )}

          {mode === 'type' && (
            <div className="space-y-2">
              <input
                value={typedName}
                onChange={(e) => setTypedName(e.target.value)}
                placeholder="Type your name or signature (AR / EN / FR)..."
                className="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-sm text-white"
                dir="auto"
              />
              <div className="h-24 rounded-xl bg-white flex items-center justify-center border border-slate-600 text-3xl italic font-serif px-3 truncate" style={{ color: inkColor }} dir="auto">
                {typedName || 'Your Signature'}
              </div>
              <div className="flex items-center gap-1.5">
                <span className="text-slate-400">Ink:</span>
                {['#0F172A', '#1D4ED8', '#DC2626', '#059669'].map((c) => (
                  <button key={c} onClick={() => setInkColor(c)} className={`w-5 h-5 rounded-full border-2 ${inkColor === c ? 'border-white' : 'border-slate-600'}`} style={{ backgroundColor: c }} />
                ))}
              </div>
            </div>
          )}

          {mode === 'upload' && (
            <div className="space-y-2">
              <input
                ref={fileRef}
                type="file"
                accept="image/*"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (!f) return;
                  const r = new FileReader();
                  r.onload = () => setUploadedUrl(String(r.result));
                  r.readAsDataURL(f);
                  e.target.value = '';
                }}
              />
              <button onClick={() => fileRef.current?.click()} className="w-full py-6 rounded-xl border-2 border-dashed border-slate-700 hover:border-blue-500 bg-slate-950 flex flex-col items-center gap-1.5 text-slate-300">
                <Upload className="w-5 h-5 text-blue-400" />
                <span>Click to upload signature image (PNG / JPG)</span>
              </button>
              {uploadedUrl && (
                <div className="bg-white rounded-xl p-2 flex items-center justify-center max-h-28 overflow-hidden">
                  <img src={uploadedUrl} alt="Uploaded signature" className="max-h-24 object-contain" />
                </div>
              )}
            </div>
          )}

          <label className="flex items-center gap-2 text-slate-300 pt-1">
            <input type="checkbox" checked={flattenNow} onChange={(e) => setFlattenNow(e.target.checked)} />
            <span>Embed permanently right away (otherwise place as movable/resizable signature first)</span>
          </label>
          <p className="text-[10px] text-amber-300/80">
            Visual handwritten/image signature embedded into PDF. Cryptographic PKI certificate signing is Planned.
          </p>
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2">
          <button onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700">Cancel</button>
          <button onClick={handleConfirm} className="px-4 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-500 text-white font-semibold">Place Signature</button>
        </div>
      </div>
    </div>
  );
};

// ---------- Create / Edit Link Modal ----------
interface LinkModalProps {
  open: boolean;
  pageCount: number;
  initial?: Partial<PdfPageObject> | null;
  onClose: () => void;
  onSave: (data: { linkType: 'url' | 'page'; linkTarget: string; label: string; visibleBorder: boolean }) => void;
}

export const PdfLinkModal: React.FC<LinkModalProps> = ({ open, pageCount, initial, onClose, onSave }) => {
  const [linkType, setLinkType] = useState<'url' | 'page'>('url');
  const [url, setUrl] = useState('https://');
  const [pageTarget, setPageTarget] = useState('1');
  const [label, setLabel] = useState('');
  const [visibleBorder, setVisibleBorder] = useState(true);

  useEffect(() => {
    if (open) {
      setLinkType(initial?.linkType || 'url');
      setUrl(initial?.linkType === 'url' ? initial.linkTarget || 'https://' : 'https://');
      setPageTarget(initial?.linkType === 'page' ? initial.linkTarget || '1' : '1');
      setLabel(initial?.text || '');
      setVisibleBorder(initial?.borderColor !== '');
    }
  }, [open, initial]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white flex items-center gap-2">
            <Link2 className="w-4 h-4 text-sky-400" /> {initial?.id ? 'Edit Link' : 'Create Clickable PDF Link'}
          </h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 space-y-3">
          <div className="grid grid-cols-2 gap-1.5">
            <button onClick={() => setLinkType('url')} className={`py-1.5 rounded-lg border font-semibold ${linkType === 'url' ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700'}`}>Web URL / Email</button>
            <button onClick={() => setLinkType('page')} className={`py-1.5 rounded-lg border font-semibold ${linkType === 'page' ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700'}`}>Jump to Page</button>
          </div>
          {linkType === 'url' ? (
            <input value={url} onChange={(e) => setUrl(e.target.value)} placeholder="https://example.com or mailto:a@b.com" className="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-white" />
          ) : (
            <label className="block space-y-1 text-slate-300">
              <span>Target Page (1–{pageCount})</span>
              <input type="number" min={1} max={pageCount} value={pageTarget} onChange={(e) => setPageTarget(e.target.value)} className="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-white" />
            </label>
          )}
          <input value={label} onChange={(e) => setLabel(e.target.value)} placeholder="Optional display label..." className="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-white" dir="auto" />
          <label className="flex items-center gap-2 text-slate-300">
            <input type="checkbox" checked={visibleBorder} onChange={(e) => setVisibleBorder(e.target.checked)} />
            <span>Show subtle clickable link border</span>
          </label>
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2">
          <button onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700">Cancel</button>
          <button
            onClick={() => {
              const target = linkType === 'url' ? url.trim() : String(Math.max(1, Math.min(pageCount, parseInt(pageTarget, 10) || 1)));
              if (!target) return;
              onSave({ linkType, linkTarget: target, label: label.trim(), visibleBorder });
              onClose();
            }}
            className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold"
          >
            Save Link
          </button>
        </div>
      </div>
    </div>
  );
};

// ---------- Snapshot Preview / Actions Modal ----------
interface SnapshotModalProps {
  dataUrl: string | null;
  onClose: () => void;
  onCopyClipboard: () => void;
  onDownload: () => void;
  onInsertOntoPage: () => void;
}

export const PdfSnapshotModal: React.FC<SnapshotModalProps> = ({
  dataUrl,
  onClose,
  onCopyClipboard,
  onDownload,
  onInsertOntoPage,
}) => {
  if (!dataUrl) return null;
  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-lg shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white">Snapshot Captured</h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 flex items-center justify-center bg-slate-950/70 max-h-[340px] overflow-auto">
          <img src={dataUrl} alt="Snapshot preview" className="max-w-full max-h-[300px] rounded border border-slate-700 bg-white shadow" />
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex flex-wrap justify-end gap-2">
          <button onClick={onCopyClipboard} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 flex items-center gap-1.5"><Copy className="w-3.5 h-3.5" /> Copy Image</button>
          <button onClick={onDownload} className="px-3 py-1.5 rounded-lg bg-blue-600/25 border border-blue-500/40 text-blue-200 hover:bg-blue-600/40 flex items-center gap-1.5"><Download className="w-3.5 h-3.5" /> Download PNG</button>
          <button onClick={onInsertOntoPage} className="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-semibold flex items-center gap-1.5"><ImagePlus className="w-3.5 h-3.5" /> Insert as Object</button>
        </div>
      </div>
    </div>
  );
};

// ---------- Find & Replace Modal ----------
interface FindReplaceModalProps {
  open: boolean;
  pageNumber: number;
  initialFind: string;
  onClose: () => void;
  onFindJump: (query: string) => void;
  onReplaceOnPage: (findText: string, replaceText: string) => void;
}

export const PdfFindReplaceModal: React.FC<FindReplaceModalProps> = ({
  open,
  pageNumber,
  initialFind,
  onClose,
  onFindJump,
  onReplaceOnPage,
}) => {
  const [findStr, setFindStr] = useState(initialFind);
  const [replaceStr, setReplaceStr] = useState('');

  useEffect(() => {
    if (open) setFindStr(initialFind);
  }, [open, initialFind]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white flex items-center gap-2">
            <Replace className="w-4 h-4 text-amber-400" /> Find &amp; Replace Text
          </h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 space-y-3">
          <label className="block space-y-1 text-slate-300">
            <span>Find Text</span>
            <input value={findStr} onChange={(e) => setFindStr(e.target.value)} placeholder="Search term..." className="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-white" dir="auto" />
          </label>
          <label className="block space-y-1 text-slate-300">
            <span>Replace With</span>
            <input value={replaceStr} onChange={(e) => setReplaceStr(e.target.value)} placeholder="Replacement text..." className="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-white" dir="auto" />
          </label>
          <p className="text-[10px] text-slate-400 leading-relaxed">
            Replaces matching occurrences inside editable text objects and places clean white-masked replacement text overlays over matching PDF text on page {pageNumber}.
          </p>
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2">
          <button onClick={() => { if (findStr.trim()) { onFindJump(findStr.trim()); onClose(); } }} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 flex items-center gap-1.5"><Search className="w-3.5 h-3.5" /> Find Next</button>
          <button
            onClick={() => {
              if (!findStr.trim()) return;
              onReplaceOnPage(findStr.trim(), replaceStr);
              onClose();
            }}
            className="px-4 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-500 text-white font-semibold"
          >
            Replace Matches
          </button>
        </div>
      </div>
    </div>
  );
};

// ---------- Add Bookmark Modal ----------
interface BookmarkModalProps {
  open: boolean;
  pageNumber: number;
  onClose: () => void;
  onAdd: (title: string) => void;
}

export const PdfBookmarkModal: React.FC<BookmarkModalProps> = ({ open, pageNumber, onClose, onAdd }) => {
  const [title, setTitle] = useState('');
  useEffect(() => {
    if (open) setTitle(`Page ${pageNumber}`);
  }, [open, pageNumber]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-sm shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white flex items-center gap-2">
            <BookmarkPlus className="w-4 h-4 text-sky-400" /> Add Bookmark (Page {pageNumber})
          </h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4">
          <input
            autoFocus
            value={title}
            onChange={(e) => setTitle(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && title.trim()) {
                onAdd(title.trim());
                onClose();
              }
            }}
            placeholder="Bookmark title..."
            className="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-white"
            dir="auto"
          />
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2">
          <button onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700">Cancel</button>
          <button
            onClick={() => {
              if (!title.trim()) return;
              onAdd(title.trim());
              onClose();
            }}
            className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold"
          >
            Add Bookmark
          </button>
        </div>
      </div>
    </div>
  );
};
