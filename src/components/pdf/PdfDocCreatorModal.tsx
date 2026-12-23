import React, { useState } from 'react';
import { X, Sparkles, Loader2, FilePlus2, AlertCircle, CheckCircle2 } from 'lucide-react';
import type { PdfBlueprint } from '../../../server/smartPdfAi';
import { buildPdfFromBlueprint } from '../../engines/pdfConverter';

interface PdfDocCreatorModalProps {
  open: boolean;
  initialPrompt?: string;
  sourceText?: string;
  aiModel: string;
  onClose: () => void;
  onCreatedPdf: (pdfBase64: string, title: string, pageCount: number, plainText: string) => Promise<void>;
}

const TEMPLATES = [
  { id: 'executive_report', label: 'Executive Report', accent: '#2563EB' },
  { id: 'economic_report', label: 'Economic Report', accent: '#0EA5E9' },
  { id: 'academic_research', label: 'Academic Research', accent: '#4F46E5' },
  { id: 'financial_report', label: 'Financial Report', accent: '#059669' },
  { id: 'business_plan', label: 'Business Plan', accent: '#7C3AED' },
  { id: 'technical_spec', label: 'Technical Report', accent: '#0F766E' },
  { id: 'policy_brief', label: 'Policy Brief', accent: '#B45309' },
  { id: 'annual_report', label: 'Annual Report', accent: '#1D4ED8' },
  { id: 'cv_resume', label: 'Modern CV / Resume', accent: '#334155' },
  { id: 'invoice_quote', label: 'Invoice / Proposal', accent: '#0369A1' },
  { id: 'contract_draft', label: 'Contract Draft', accent: '#475569' },
  { id: 'ebook_guide', label: 'E-Book / Training Guide', accent: '#9333EA' },
];

export const PdfDocCreatorModal: React.FC<PdfDocCreatorModalProps> = ({
  open,
  initialPrompt,
  sourceText,
  aiModel,
  onClose,
  onCreatedPdf,
}) => {
  const [templateId, setTemplateId] = useState('executive_report');
  const [language, setLanguage] = useState<'ar' | 'en' | 'fr'>('en');
  const [pageTarget, setPageTarget] = useState(5);
  const [prompt, setPrompt] = useState(initialPrompt || '');
  const [useSourceText, setUseSourceText] = useState(false);
  const [generating, setGenerating] = useState(false);
  const [building, setBuilding] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [blueprint, setBlueprint] = useState<PdfBlueprint | null>(null);

  React.useEffect(() => {
    if (open && initialPrompt) setPrompt(initialPrompt);
  }, [open, initialPrompt]);

  if (!open) return null;

  const handleGenerateBlueprint = async () => {
    if (!prompt.trim()) {
      setError('Please enter a topic or description for the PDF you want to create.');
      return;
    }
    setGenerating(true);
    setError(null);
    setBlueprint(null);
    try {
      const resp = await fetch('/api/pdf-ai/create-document', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: prompt.trim(),
          templateId,
          language,
          pageTarget,
          sourceText: useSourceText ? sourceText : undefined,
          model: aiModel,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || `Server error ${resp.status}`);
      const tpl = TEMPLATES.find((t) => t.id === templateId);
      setBlueprint({
        ...(data.blueprint as PdfBlueprint),
        accentColor: (data.blueprint as PdfBlueprint).accentColor || tpl?.accent || '#2563EB',
      });
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to generate document blueprint.');
    } finally {
      setGenerating(false);
    }
  };

  const handleBuildPdf = async () => {
    if (!blueprint) return;
    setBuilding(true);
    setError(null);
    try {
      const built = await buildPdfFromBlueprint(blueprint);
      await onCreatedPdf(built.pdfBase64, blueprint.title, built.pageCount, built.plainText);
      onClose();
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to render PDF pages.');
    } finally {
      setBuilding(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="w-full max-w-4xl max-h-[90vh] bg-[#0B1222] border border-slate-700 rounded-2xl shadow-2xl flex flex-col overflow-hidden text-slate-100">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <Sparkles className="w-5 h-5 text-blue-400" />
            <div>
              <h2 className="text-sm font-bold text-white">AI Document Creator — Prompt to Publication PDF</h2>
              <p className="text-[11px] text-slate-400">Cover, TOC, KPIs, sections, tables, charts, mind map & references (Arabic RTL / EN / FR)</p>
            </div>
          </div>
          <button onClick={onClose} className="p-1.5 rounded-lg hover:bg-slate-800 text-slate-400 hover:text-white">
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 space-y-4">
          {/* Templates */}
          <div>
            <div className="text-[11px] font-semibold text-slate-400 uppercase mb-2">Choose Template (12)</div>
            <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 gap-2">
              {TEMPLATES.map((tpl) => (
                <button
                  key={tpl.id}
                  onClick={() => setTemplateId(tpl.id)}
                  className={`text-left px-3 py-2 rounded-xl border text-xs transition ${
                    templateId === tpl.id
                      ? 'bg-blue-600/20 border-blue-500 text-white'
                      : 'bg-slate-900/70 border-slate-800 text-slate-300 hover:border-slate-600'
                  }`}
                >
                  <span className="inline-block w-2 h-2 rounded-full mr-1.5" style={{ backgroundColor: tpl.accent }} />
                  {tpl.label}
                </button>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <label className="text-xs">
              <span className="text-slate-400">Language</span>
              <select
                value={language}
                onChange={(e) => setLanguage(e.target.value as 'ar' | 'en' | 'fr')}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              >
                <option value="en">English (LTR)</option>
                <option value="ar">Arabic — العربية (RTL)</option>
                <option value="fr">French — Français (LTR)</option>
              </select>
            </label>
            <label className="text-xs">
              <span className="text-slate-400">Target Length (pages)</span>
              <input
                type="number"
                min={2}
                max={20}
                value={pageTarget}
                onChange={(e) => setPageTarget(Number(e.target.value) || 5)}
                className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5"
              />
            </label>
            <label className="flex items-center gap-2 text-xs text-slate-300 pt-5 cursor-pointer">
              <input
                type="checkbox"
                checked={useSourceText}
                onChange={(e) => setUseSourceText(e.target.checked)}
                disabled={!sourceText?.trim()}
              />
              Include active PDF text as source
            </label>
          </div>

          <div>
            <label className="text-xs text-slate-400">Describe the PDF you want to generate</label>
            <textarea
              rows={3}
              value={prompt}
              onChange={(e) => setPrompt(e.target.value)}
              placeholder="e.g. Create an analytical economic report on solar hydrogen export potential in North Africa with KPIs, investment comparison table, risk matrix, and strategic roadmap..."
              className="w-full mt-1 bg-slate-950 border border-slate-700 rounded-xl p-3 text-xs text-white placeholder:text-slate-500 focus:outline-none focus:border-blue-500"
              dir="auto"
            />
          </div>

          <div className="flex justify-end">
            <button
              onClick={handleGenerateBlueprint}
              disabled={generating}
              className="px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 disabled:opacity-50 text-xs font-semibold text-white flex items-center gap-2"
            >
              {generating ? <Loader2 className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />}
              {blueprint ? 'Regenerate Blueprint' : 'Generate AI Blueprint'}
            </button>
          </div>

          {error && (
            <div className="bg-red-500/10 border border-red-500/30 rounded-xl p-3 text-xs text-red-200 flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0" /> {error}
            </div>
          )}

          {/* Blueprint Preview */}
          {blueprint && (
            <div className="bg-slate-900/70 border border-emerald-500/30 rounded-2xl p-4 space-y-3" dir={blueprint.language === 'ar' ? 'rtl' : 'ltr'}>
              <div className="flex items-center gap-2 text-emerald-300 text-xs font-semibold">
                <CheckCircle2 className="w-4 h-4" /> Blueprint ready — review or edit title before building PDF
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                <input
                  value={blueprint.title}
                  onChange={(e) => setBlueprint({ ...blueprint, title: e.target.value })}
                  className="bg-slate-950 border border-slate-700 rounded-lg px-3 py-1.5 text-sm font-bold text-white"
                />
                <input
                  value={blueprint.subtitle}
                  onChange={(e) => setBlueprint({ ...blueprint, subtitle: e.target.value })}
                  className="bg-slate-950 border border-slate-700 rounded-lg px-3 py-1.5 text-xs text-slate-200"
                />
              </div>
              <div className="flex flex-wrap gap-2 text-[11px]">
                <span className="px-2 py-0.5 rounded bg-slate-800 text-slate-200">{blueprint.sections.length} sections</span>
                <span className="px-2 py-0.5 rounded bg-slate-800 text-slate-200">{blueprint.kpis?.length || 0} KPIs</span>
                <span className="px-2 py-0.5 rounded bg-slate-800 text-slate-200">{blueprint.chart ? '1 chart' : '0 charts'}</span>
                <span className="px-2 py-0.5 rounded bg-slate-800 text-slate-200">{blueprint.mindmap ? '1 mind map' : '0 mind maps'}</span>
                <span className="px-2 py-0.5 rounded bg-slate-800 text-slate-200">{blueprint.references?.length || 0} references</span>
              </div>
              <ul className="space-y-1 text-xs text-slate-300 max-h-44 overflow-y-auto">
                {blueprint.sections.map((s, i) => (
                  <li key={i} className="bg-slate-950/60 border border-slate-800 rounded-lg px-3 py-1.5">
                    <strong>{i + 1}. {s.heading}</strong>
                    <span className="text-slate-400"> — {s.paragraphs.length} paragraph(s){s.table ? ', 1 table' : ''}{s.bullets?.length ? `, ${s.bullets.length} bullets` : ''}</span>
                  </li>
                ))}
              </ul>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-slate-800 flex items-center justify-between">
          <button onClick={onClose} className="px-3.5 py-1.5 rounded-lg text-xs text-slate-300 hover:bg-slate-800">
            Cancel
          </button>
          <button
            onClick={handleBuildPdf}
            disabled={!blueprint || building}
            className="px-5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 text-xs font-semibold text-white flex items-center gap-2"
          >
            {building ? <Loader2 className="w-4 h-4 animate-spin" /> : <FilePlus2 className="w-4 h-4" />}
            Build & Open Styled PDF
          </button>
        </div>
      </div>
    </div>
  );
};
