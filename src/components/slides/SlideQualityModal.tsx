import React from 'react';
import { AlertTriangle, CheckCircle2, Info, X, Wand2 } from 'lucide-react';
import type { SlideQualityIssue, SlideQualityReport } from '../../engines/slideQualityEngine';

interface SlideQualityModalProps {
  open: boolean;
  report: SlideQualityReport | null;
  onClose: () => void;
  onJumpToSlide: (slideIndex: number) => void;
  onApplyFix: (issue: SlideQualityIssue) => void;
}

export const SlideQualityModal: React.FC<SlideQualityModalProps> = ({
  open,
  report,
  onClose,
  onJumpToSlide,
  onApplyFix,
}) => {
  if (!open || !report) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/60 flex items-center justify-center p-4">
      <div className="w-full max-w-3xl max-h-[82vh] rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xl flex flex-col overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <div>
            <h3 className="text-sm font-bold text-slate-900 dark:text-white">
              Smart Slide Quality Assistant
            </h3>
            <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
              {report.slideCount} slides · {report.totalWords} total words · Est. delivery ~{report.estimatedMinutes} min @ 130 WPM
            </p>
          </div>
          <button type="button" onClick={onClose} className="p-1.5 text-slate-400 hover:text-slate-900 dark:hover:text-white">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-5 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800 text-[11px] text-slate-600 dark:text-slate-400">
          {report.summaryNote}
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-3">
          {report.issues.map((issue) => (
            <div
              key={issue.id}
              className="p-3.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 flex items-start justify-between gap-4"
            >
              <div className="flex items-start gap-3 min-w-0">
                {issue.severity === 'warning' ? (
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                ) : issue.severity === 'pass' ? (
                  <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                ) : (
                  <Info className="w-4 h-4 text-blue-600 shrink-0 mt-0.5" />
                )}
                <div className="min-w-0 space-y-1">
                  <div className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                    {issue.dimension}
                    {issue.slideIndex >= 0 ? ` · Slide ${issue.slideIndex + 1}` : ' · Deck Level'}
                  </div>
                  <p className="text-xs text-slate-700 dark:text-slate-300">{issue.message}</p>
                  <p className="text-[11px] text-slate-500">Suggested fix: {issue.suggestion}</p>
                </div>
              </div>

              <div className="flex items-center gap-2 shrink-0">
                {issue.slideIndex >= 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      onJumpToSlide(issue.slideIndex);
                      onClose();
                    }}
                    className="px-2.5 py-1 text-[11px] font-medium rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                  >
                    Inspect
                  </button>
                )}
                {issue.fixKind && (
                  <button
                    type="button"
                    onClick={() => onApplyFix(issue)}
                    className="px-2.5 py-1 text-[11px] font-medium rounded bg-blue-600 text-white hover:bg-blue-500 flex items-center gap-1 whitespace-nowrap"
                  >
                    <Wand2 className="w-3 h-3" />
                    Auto-Fix
                  </button>
                )}
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
