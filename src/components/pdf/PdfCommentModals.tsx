import React, { useMemo, useRef, useState } from 'react';
import { X, Mic, Square, Upload, Box, Copy, Download, Volume2 } from 'lucide-react';
import type { PdfAnnotation, PdfPageObject } from '../../types/office';
import type { CommentStyleConfig, MeasureUnit } from './PdfCommentRibbon';

/* ---------- SOUND NOTE MODAL (Upload audio OR Record live via MediaRecorder) ---------- */
export const PdfSoundModal: React.FC<{
  open: boolean;
  onClose: () => void;
  onInsertSound: (audioDataUrl: string, name: string) => void;
}> = ({ open, onClose, onInsertSound }) => {
  const [recording, setRecording] = useState(false);
  const [audioUrl, setAudioUrl] = useState<string | null>(null);
  const [audioName, setAudioName] = useState('Voice Note');
  const [error, setError] = useState<string | null>(null);
  const recRef = useRef<MediaRecorder | null>(null);
  const chunksRef = useRef<Blob[]>([]);

  if (!open) return null;

  const startRecording = async () => {
    setError(null);
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
      const mr = new MediaRecorder(stream);
      chunksRef.current = [];
      mr.ondataavailable = (e) => {
        if (e.data.size > 0) chunksRef.current.push(e.data);
      };
      mr.onstop = () => {
        const blob = new Blob(chunksRef.current, { type: mr.mimeType || 'audio/webm' });
        const reader = new FileReader();
        reader.onload = () => setAudioUrl(String(reader.result));
        reader.readAsDataURL(blob);
        stream.getTracks().forEach((t) => t.stop());
      };
      mr.start();
      recRef.current = mr;
      setRecording(true);
    } catch {
      setError('Microphone permission denied or unavailable. You can upload an audio file instead.');
    }
  };

  const stopRecording = () => {
    recRef.current?.stop();
    setRecording(false);
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white flex items-center gap-2"><Volume2 className="w-4 h-4 text-sky-400" /> Add Sound Annotation</h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 space-y-3">
          <input
            value={audioName}
            onChange={(e) => setAudioName(e.target.value)}
            placeholder="Audio note label..."
            className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
          />
          <div className="grid grid-cols-2 gap-2">
            {!recording ? (
              <button onClick={startRecording} className="py-2 rounded-lg bg-rose-600 hover:bg-rose-500 text-white font-semibold flex items-center justify-center gap-1.5">
                <Mic className="w-3.5 h-3.5" /> Record Audio
              </button>
            ) : (
              <button onClick={stopRecording} className="py-2 rounded-lg bg-amber-600 hover:bg-amber-500 text-white font-semibold flex items-center justify-center gap-1.5 animate-pulse">
                <Square className="w-3.5 h-3.5" /> Stop Recording
              </button>
            )}
            <label className="py-2 rounded-lg bg-slate-800 hover:bg-slate-700 text-sky-200 font-semibold flex items-center justify-center gap-1.5 cursor-pointer">
              <Upload className="w-3.5 h-3.5" /> Upload Audio
              <input
                type="file"
                accept="audio/*"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  e.target.value = '';
                  if (!f) return;
                  setAudioName(f.name);
                  const r = new FileReader();
                  r.onload = () => setAudioUrl(String(r.result));
                  r.readAsDataURL(f);
                }}
              />
            </label>
          </div>
          {error && <div className="text-[11px] text-rose-300 bg-rose-950/40 border border-rose-500/40 rounded-lg p-2">{error}</div>}
          {audioUrl && <audio controls src={audioUrl} className="w-full" />}
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2">
          <button onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-800">Cancel</button>
          <button
            disabled={!audioUrl}
            onClick={() => {
              if (!audioUrl) return;
              onInsertSound(audioUrl, audioName.trim() || 'Voice Note');
              setAudioUrl(null);
              onClose();
            }}
            className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-40 text-white font-semibold"
          >
            Place Sound Pin
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------- ADD 3D OBJECT ANNOTATION MODAL ---------- */
export const PdfAdd3dModal: React.FC<{
  open: boolean;
  onClose: () => void;
  onInsert3d: (shape: 'cube' | 'sphere' | 'pyramid' | 'cylinder' | 'torus', label: string, fileName?: string) => void;
}> = ({ open, onClose, onInsert3d }) => {
  const [shape, setShape] = useState<'cube' | 'sphere' | 'pyramid' | 'cylinder' | 'torus'>('cube');
  const [label, setLabel] = useState('3D Annotation');
  const [fileName, setFileName] = useState('');

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white flex items-center gap-2"><Box className="w-4 h-4 text-sky-400" /> Add 3D Object</h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 space-y-3">
          <div className="grid grid-cols-5 gap-1.5">
            {(['cube', 'sphere', 'pyramid', 'cylinder', 'torus'] as const).map((s) => (
              <button
                key={s}
                onClick={() => setShape(s)}
                className={`py-2 rounded-lg border capitalize font-semibold text-[10px] ${
                  shape === s ? 'bg-blue-600 border-blue-400 text-white' : 'bg-slate-900 border-slate-700 text-slate-300'
                }`}
              >
                {s}
              </button>
            ))}
          </div>
          <input
            value={label}
            onChange={(e) => setLabel(e.target.value)}
            placeholder="3D object label..."
            className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
          />
          <label className="flex items-center justify-center gap-2 py-2 rounded-lg border border-dashed border-slate-600 hover:border-blue-400 cursor-pointer text-slate-300">
            <Upload className="w-3.5 h-3.5 text-sky-400" />
            <span>{fileName || 'Optional: attach .glb / .gltf / .obj filename'}</span>
            <input
              type="file"
              accept=".glb,.gltf,.obj,.stl,.u3d"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                e.target.value = '';
                if (!f) return;
                setFileName(f.name);
                setLabel(f.name.replace(/\.[^.]+$/, ''));
              }}
            />
          </label>
          <p className="text-[10px] text-slate-400">
            Places an interactive isometric 3D preview badge on the page. Native Acrobat U3D/PRC embedded 3D streams require desktop viewers.
          </p>
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end gap-2">
          <button onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-800">Cancel</button>
          <button
            onClick={() => {
              onInsert3d(shape, label.trim() || '3D Object', fileName || undefined);
              setFileName('');
              onClose();
            }}
            className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold"
          >
            Insert 3D Badge
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------- SUMMARIZE COMMENTS MODAL ---------- */
export const PdfCommentsSummaryModal: React.FC<{
  open: boolean;
  fileName: string;
  objects: PdfPageObject[];
  annotations: PdfAnnotation[];
  onClose: () => void;
  onJumpTo: (page: number, id?: string) => void;
}> = ({ open, fileName, objects, annotations, onClose, onJumpTo }) => {
  const summaryText = useMemo(() => {
    const lines: string[] = [`Comments Summary — ${fileName}`, `Total objects: ${objects.length} • Margin notes: ${annotations.length}`, ''];
    const byPage = new Map<number, string[]>();
    objects.forEach((o) => {
      const arr = byPage.get(o.page) || [];
      arr.push(`  - [${o.kind.toUpperCase()}] ${o.text || o.measureValue || o.attachmentName || o.audioName || o.model3dFileName || '(visual markup)'}`);
      byPage.set(o.page, arr);
    });
    annotations.forEach((a) => {
      const arr = byPage.get(a.page) || [];
      arr.push(`  - [MARGIN NOTE] ${a.text}`);
      byPage.set(a.page, arr);
    });
    Array.from(byPage.keys())
      .sort((a, b) => a - b)
      .forEach((p) => {
        lines.push(`Page ${p}:`);
        lines.push(...(byPage.get(p) || []));
        lines.push('');
      });
    return lines.join('\n');
  }, [fileName, objects, annotations]);

  if (!open) return null;

  const downloadSummary = () => {
    const blob = new Blob([summaryText], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${fileName.replace(/\.pdf$/i, '')}_comments_summary.txt`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-lg shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white">Summarize Comments ({objects.length + annotations.length})</h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 max-h-80 overflow-y-auto space-y-2">
          {objects.length === 0 && annotations.length === 0 ? (
            <div className="text-center text-slate-400 py-8">No comments or annotations yet.</div>
          ) : (
            <>
              {objects.map((o) => (
                <button
                  key={o.id}
                  onClick={() => {
                    onJumpTo(o.page, o.id);
                    onClose();
                  }}
                  className="w-full text-left p-2 rounded-lg bg-slate-950 border border-slate-800 hover:border-blue-500 flex items-center justify-between gap-2"
                >
                  <div className="min-w-0">
                    <div className="text-[10px] uppercase text-sky-400 font-semibold">{o.kind}</div>
                    <div className="text-slate-200 truncate" dir="auto">
                      {o.text || o.measureValue || o.attachmentName || o.audioName || o.model3dFileName || 'Visual annotation'}
                    </div>
                  </div>
                  <span className="text-[10px] font-mono text-slate-400 shrink-0">p.{o.page}</span>
                </button>
              ))}
              {annotations.map((a) => (
                <button
                  key={a.id}
                  onClick={() => {
                    onJumpTo(a.page);
                    onClose();
                  }}
                  className="w-full text-left p-2 rounded-lg bg-slate-950 border border-slate-800 hover:border-amber-500 flex items-center justify-between gap-2"
                >
                  <div className="min-w-0">
                    <div className="text-[10px] uppercase text-amber-400 font-semibold">Margin Note</div>
                    <div className="text-slate-200 truncate" dir="auto">{a.text}</div>
                  </div>
                  <span className="text-[10px] font-mono text-slate-400 shrink-0">p.{a.page}</span>
                </button>
              ))}
            </>
          )}
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex items-center justify-end gap-2">
          <button
            onClick={() => navigator.clipboard?.writeText(summaryText)}
            className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 flex items-center gap-1.5"
          >
            <Copy className="w-3.5 h-3.5" /> Copy Text
          </button>
          <button
            onClick={downloadSummary}
            className="px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold flex items-center gap-1.5"
          >
            <Download className="w-3.5 h-3.5" /> Export .TXT
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------- COMMENT STYLES MODAL ---------- */
export const PdfCommentStylesModal: React.FC<{
  open: boolean;
  styleConfig: CommentStyleConfig;
  onChange: (next: CommentStyleConfig) => void;
  onClose: () => void;
}> = ({ open, styleConfig, onChange, onClose }) => {
  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-sm shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white">Default Comment Styles</h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>
        <div className="p-4 space-y-3">
          <label className="block space-y-1 text-slate-300">
            <span>Author Name</span>
            <input
              value={styleConfig.author}
              onChange={(e) => onChange({ ...styleConfig, author: e.target.value })}
              className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 text-white"
            />
          </label>
          <div className="grid grid-cols-2 gap-3">
            <label className="text-slate-300">
              Stroke Color
              <input
                type="color"
                value={styleConfig.strokeColor}
                onChange={(e) => onChange({ ...styleConfig, strokeColor: e.target.value })}
                className="w-full h-8 mt-0.5 rounded bg-transparent border border-slate-700"
              />
            </label>
            <label className="text-slate-300">
              Fill Color
              <div className="flex items-center gap-1.5 mt-0.5">
                <input
                  type="color"
                  value={styleConfig.fillColor || '#ffffff'}
                  onChange={(e) => onChange({ ...styleConfig, fillColor: e.target.value })}
                  className="flex-1 h-8 rounded bg-transparent border border-slate-700"
                />
                <button
                  type="button"
                  onClick={() => onChange({ ...styleConfig, fillColor: '' })}
                  className="px-2 py-1.5 rounded bg-slate-800 text-[10px]"
                >
                  None
                </button>
              </div>
            </label>
          </div>
          <div className="grid grid-cols-2 gap-3">
            <label className="text-slate-300">
              Line Width ({styleConfig.borderWidth}px)
              <input
                type="range"
                min={1}
                max={8}
                step={0.5}
                value={styleConfig.borderWidth}
                onChange={(e) => onChange({ ...styleConfig, borderWidth: Number(e.target.value) })}
                className="w-full accent-blue-500 mt-1"
              />
            </label>
            <label className="text-slate-300">
              Opacity ({Math.round(styleConfig.opacity * 100)}%)
              <input
                type="range"
                min={20}
                max={100}
                value={Math.round(styleConfig.opacity * 100)}
                onChange={(e) => onChange({ ...styleConfig, opacity: Number(e.target.value) / 100 })}
                className="w-full accent-blue-500 mt-1"
              />
            </label>
          </div>
          <label className="block space-y-1 text-slate-300">
            <span>Measurement Unit</span>
            <select
              value={styleConfig.measureUnit}
              onChange={(e) => onChange({ ...styleConfig, measureUnit: e.target.value as MeasureUnit })}
              className="w-full bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
            >
              <option value="mm">Millimeters (mm)</option>
              <option value="cm">Centimeters (cm)</option>
              <option value="in">Inches (in)</option>
              <option value="pt">Points (pt)</option>
            </select>
          </label>
        </div>
        <div className="px-4 py-3 border-t border-slate-800 flex justify-end">
          <button onClick={onClose} className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold">Done</button>
        </div>
      </div>
    </div>
  );
};
