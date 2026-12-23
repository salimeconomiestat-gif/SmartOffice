import React from 'react';
import { X, ShieldCheck, AlertTriangle, CheckCircle2, Info, Wrench } from 'lucide-react';
import type { PdfQualityReport, QcIssue } from '../../engines/pdfEngine';

interface PdfQualityModalProps {
  open: boolean;
  report: PdfQualityReport | null;
  loading: boolean;
  onClose: () => void;
  onAutoFix: (action: NonNullable<QcIssue['fixAction']>) => Promise<void>;
}

export const PdfQualityModal: React.FC<PdfQualityModalProps> = ({ open, report, loading, onClose, onAutoFix }) => {
  if (!open) return null;

  const scoreColor =
    !report ? 'text-slate-400' : report.score >= 85 ? 'text-emerald-400' : report.score >= 65 ? 'text-amber-400' : 'text-red-400';

  return (
    <div className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="w-full max-w-2xl max-h-[85vh] bg-[#0B1222] border border-slate-700 rounded-2xl shadow-2xl flex flex-col overflow-hidden text-slate-100">
        <div className="px-5 py-3.5 border-b border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <ShieldCheck className="w-5 h-5 text-emerald-400" />
            <h2 className="text-sm font-bold text-white">PDF Quality Control & Readiness Report</h2>
          </div>
          <button onClick={onClose} className="p-1.5 rounded-lg hover:bg-slate-800 text-slate-400">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-4">
          {loading || !report ? (
            <div className="py-12 text-center text-xs text-slate-400">Analyzing document integrity, pages, RTL text, metadata & forms...</div>
          ) : (
            <>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <div className="bg-slate-900 border border-slate-800 rounded-xl p-3 text-center">
                  <div className={`text-2xl font-black ${scoreColor}`}>{report.score}</div>
                  <div className="text-[10px] text-slate-400 uppercase mt-0.5">QC Score</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 rounded-xl p-3 text-center">
                  <div className="text-xl font-bold text-white">{report.pageCount}</div>
                  <div className="text-[10px] text-slate-400 uppercase mt-0.5">Pages</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 rounded-xl p-3 text-center">
                  <div className="text-xl font-bold text-white">{(report.fileSizeBytes / 1024).toFixed(0)} KB</div>
                  <div className="text-[10px] text-slate-400 uppercase mt-0.5">Size</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 rounded-xl p-3 text-center">
                  <div className="text-xl font-bold text-white">{report.formFieldCount}</div>
                  <div className="text-[10px] text-slate-400 uppercase mt-0.5">Form Fields</div>
                </div>
              </div>

              <div className="space-y-2">
                {report.issues.map((issue) => (
                  <div
                    key={issue.id}
                    className="bg-slate-900/70 border border-slate-800 rounded-xl p-3 flex items-start justify-between gap-3"
                  >
                    <div className="flex items-start gap-2.5">
                      {issue.severity === 'pass' ? (
                        <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0 mt-0.5" />
                      ) : issue.severity === 'warning' || issue.severity === 'error' ? (
                        <AlertTriangle className="w-4 h-4 text-amber-400 shrink-0 mt-0.5" />
                      ) : (
                        <Info className="w-4 h-4 text-blue-400 shrink-0 mt-0.5" />
                      )}
                      <div>
                        <div className="text-xs font-semibold text-white">
                          {issue.title} <span className="text-[10px] text-slate-500 font-normal">• {issue.category}</span>
                        </div>
                        <div className="text-[11px] text-slate-400 mt-0.5">{issue.detail}</div>
                      </div>
                    </div>
                    {issue.fixAction && (
                      <button
                        onClick={() => onAutoFix(issue.fixAction!)}
                        className="px-2.5 py-1 rounded-lg bg-blue-600/20 hover:bg-blue-600/40 border border-blue-500/40 text-[10px] text-blue-200 flex items-center gap-1 shrink-0"
                      >
                        <Wrench className="w-3 h-3" /> Fix
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </>
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-800 flex justify-end">
          <button onClick={onClose} className="px-4 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-xs text-white">
            Close Report
          </button>
        </div>
      </div>
    </div>
  );
};
