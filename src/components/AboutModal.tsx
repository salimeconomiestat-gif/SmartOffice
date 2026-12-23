import React from 'react';
import { X } from 'lucide-react';
import { SmartIcon, SmartOfficeSymbol } from './SmartIcons';

interface AboutModalProps {
  open: boolean;
  onClose: () => void;
  onOpenBrandStudio: () => void;
  onReplaySplash: () => void;
}

export const AboutModal: React.FC<AboutModalProps> = ({
  open,
  onClose,
  onOpenBrandStudio,
  onReplaySplash,
}) => {
  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label="About SmartOffice+"
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-lg rounded-xl bg-white dark:bg-[#07152F] border border-slate-200 dark:border-slate-800 shadow-2xl overflow-hidden text-slate-900 dark:text-slate-100"
      >
        <div className="px-6 py-5 bg-[#07152F] text-white flex items-start justify-between gap-4 border-b border-slate-800">
          <div className="flex items-center gap-3.5">
            <SmartOfficeSymbol className="w-12 h-12 shrink-0" uid="about-sym" />
            <div>
              <div className="text-2xl font-bold tracking-tight">
                <span className="text-white">Smart</span>
                <span className="text-[#F5B942]">Office+</span>
              </div>
              <div className="text-xs text-slate-300 mt-0.5">Work Smarter. Create More. Achieve Greater.</div>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded text-slate-400 hover:text-white hover:bg-slate-800"
            aria-label="Close About dialog"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-6 space-y-5 text-xs">
          <p className="text-sm font-medium text-slate-800 dark:text-slate-200">
            The Next-Generation Intelligent Office Suite.
          </p>
          <p className="text-slate-600 dark:text-slate-300 leading-relaxed">
            SmartOffice+ unifies Smart Writer (DOCX), Smart Sheets (XLSX + 60+ formulas + econometrics), Smart Slides
            (PPTX), Smart PDF, SQLite Database Studio, Academic Research Studio, Spatial GIS Development Lab, and a
            verifiable local-first AI Agent into a single cohesive platform.
          </p>

          <div className="grid grid-cols-2 gap-3 pt-1">
            <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 flex items-start gap-2.5">
              <SmartIcon name="security" className="w-4 h-4 text-[#1677FF] shrink-0 mt-0.5" />
              <div>
                <div className="font-semibold text-slate-900 dark:text-white">Local-First Privacy</div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400">
                  SQLite FTS5 storage &amp; Offline AI toggle
                </div>
              </div>
            </div>
            <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 flex items-start gap-2.5">
              <SmartIcon name="econometrics" className="w-4 h-4 text-[#773BFF] shrink-0 mt-0.5" />
              <div>
                <div className="font-semibold text-slate-900 dark:text-white">Deterministic Math</div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400">
                  OLS/HC1, Granger, ARIMA &amp; GIS Lab
                </div>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <div className="space-y-0.5">
              <div className="text-xs font-semibold text-slate-800 dark:text-slate-100">
                Developed by Slimani Salim
              </div>
              <div className="font-mono-tabular text-[11px] text-slate-500 dark:text-slate-400">
                Edition: Desktop Studio Web · Open Workspace
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onReplaySplash();
                }}
                className="px-3 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium whitespace-nowrap"
              >
                Replay Startup
              </button>
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenBrandStudio();
                }}
                className="px-3 py-1.5 rounded-md bg-[#1677FF] hover:bg-blue-500 text-white font-medium whitespace-nowrap"
              >
                Open Brand Center
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
