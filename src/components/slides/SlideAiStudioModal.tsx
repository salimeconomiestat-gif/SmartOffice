import React, { useMemo, useState } from 'react';
import {
  X,
  Presentation,
  Image as ImageIcon,
  Network,
  LayoutGrid,
  BarChart3,
  Palette,
  BookOpen,
  Cpu,
  Sparkles,
  Loader2,
  CheckCircle2,
  AlertTriangle,
  Globe,
} from 'lucide-react';
import type {
  DocumentSummary,
  PptxContent,
  SlideAgentJob,
  SlideAiWorkflowId,
  SlideChartType,
  SlideDesignConceptProposal,
  SlideDiagramKind,
  SlideGeneratedAsset,
  SlideGenerationSettings,
  SlideItem,
} from '../../types/office';
import { SLIDE_PRESETS } from '../../data/slideTemplates';
import { ALL_CHART_TYPES } from './SlideChartRenderer';
import { SlideAiModelCenterPanel } from './SlideAiModelCenterPanel';
import { SlideImageStudioPanel } from './SlideImageStudioPanel';
import type { SlideQualityReport } from '../../engines/slideQualityEngine';
import type { ExportCompatibilityItem } from '../../engines/officeExport';

export type AiStudioSection =
  | 'presentation'
  | 'images'
  | 'diagrams'
  | 'infographics'
  | 'charts'
  | 'redesign'
  | 'research'
  | 'models';

interface SlideAiStudioModalProps {
  open: boolean;
  initialSection?: AiStudioSection;
  currentTitle: string;
  currentDeck: PptxContent;
  activeSlide?: SlideItem;
  documents: DocumentSummary[];
  onClose: () => void;
  onApproveDeck: (deck: PptxContent, suggestedTitle?: string) => void;
  onInsertSlide: (slide: SlideItem) => void;
  onInsertDiagram: (kind: SlideDiagramKind, labels: string[]) => void;
  onInsertGeneratedAsset: (asset: SlideGeneratedAsset) => void;
  onApplyGeneratedBackground: (asset: SlideGeneratedAsset) => void;
  onApplyPreset: (presetId: string) => void;
  onRunRedesign: (styleName: string, presetId: string) => Promise<void>;
  onLinkExcelChart: (docId: string, chartType: SlideChartType) => void;
}

const WORKFLOW_OPTIONS: Array<{ id: SlideAiWorkflowId; label: string; desc: string }> = [
  { id: 'topic_to_slides', label: 'A. Topic to Presentation', desc: 'Generate complete editable deck from a short prompt' },
  { id: 'doc_to_slides', label: 'B. Document to Slides (DOCX/PDF)', desc: 'Extract structured sections from selected workspace docs' },
  { id: 'excel_to_slides', label: 'C. Excel to Presentation', desc: 'Auto-build KPI cards & linked charts from Smart Sheets' },
  { id: 'research_to_slides', label: 'D. Research to Presentation', desc: 'Academic slides grounded in saved citations' },
  { id: 'redesign_pptx', label: 'E. Presentation Redesign', desc: 'Refresh visual identity while preserving original data' },
  { id: 'image_rich_deck', label: 'F. Image-Rich Presentation', desc: 'Attach generated local CC0 visual assets across slides' },
  { id: 'executive_pitch', label: 'G. Executive Pitch Deck', desc: 'Investor & boardroom narrative with concise KPIs' },
  { id: 'academic_defense', label: 'H. Academic Defense', desc: 'Thesis, methodology, findings, limitations & Q&A' },
  { id: 'multilingual_deck', label: 'I. Multilingual Deck (AR/EN/FR/ES)', desc: 'Native RTL/LTR direction with preserved technical terms' },
  { id: 'data_storytelling', label: 'J. Data Storytelling', desc: 'Transform quantitative series into narrative exhibits' },
];

const NAV_ITEMS: Array<{ id: AiStudioSection; label: string; icon: React.ReactNode }> = [
  { id: 'presentation', label: 'AI Presentation', icon: <Presentation className="w-4 h-4" /> },
  { id: 'images', label: 'AI Image Generator', icon: <ImageIcon className="w-4 h-4" /> },
  { id: 'diagrams', label: 'AI Diagram Generator', icon: <Network className="w-4 h-4" /> },
  { id: 'infographics', label: 'AI Infographics', icon: <LayoutGrid className="w-4 h-4" /> },
  { id: 'charts', label: 'AI Charts', icon: <BarChart3 className="w-4 h-4" /> },
  { id: 'redesign', label: 'AI Redesign', icon: <Palette className="w-4 h-4" /> },
  { id: 'research', label: 'AI Research', icon: <BookOpen className="w-4 h-4" /> },
  { id: 'models', label: 'AI Models', icon: <Cpu className="w-4 h-4" /> },
];

export const SlideAiStudioModal: React.FC<SlideAiStudioModalProps> = ({
  open,
  initialSection = 'presentation',
  currentTitle,
  currentDeck,
  activeSlide,
  documents,
  onClose,
  onApproveDeck,
  onInsertSlide,
  onInsertDiagram,
  onInsertGeneratedAsset,
  onApplyGeneratedBackground,
  onApplyPreset,
  onRunRedesign,
  onLinkExcelChart,
}) => {
  const [section, setSection] = useState<AiStudioSection>(initialSection);

  // Generation Settings
  const [settings, setSettings] = useState<SlideGenerationSettings>({
    prompt:
      'Create a professional 12-slide presentation about artificial intelligence in economic decision-making in Algeria with quantitative indicators, GIS focus, citations, and speaker notes.',
    workflowId: 'topic_to_slides',
    generationMode: 'complete',
    visualStyle: 'Corporate Premium',
    language: 'Arabic',
    slideCount: 12,
    audience: 'Policymakers, Economists & Executives',
    complexity: 'academic',
    durationMinutes: 20,
    textDensity: 'balanced',
    citationStyle: 'APA',
    executionMode: 'local_only',
    includeImages: true,
    includeCharts: true,
    includeDiagrams: true,
    includeReferences: true,
    includeGlossary: true,
    includeQuiz: false,
    sourceDocIds: [],
  });

  const [busy, setBusy] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [toastMsg, setToastMsg] = useState<string | null>(null);

  // Preview & Approval state after multi-agent run
  const [previewResult, setPreviewResult] = useState<{
    job: SlideAgentJob;
    title: string;
    deck: PptxContent;
    concepts: SlideDesignConceptProposal[];
    qualityReport: SlideQualityReport;
    compatibilityReport: ExportCompatibilityItem[];
  } | null>(null);

  // Diagram Studio
  const [diagramKind, setDiagramKind] = useState<SlideDiagramKind>('flowchart');
  const [diagramText, setDiagramText] = useState('Data Collection\nEconometric Cleaning\nAI Forecast Modeling\nPolicy Review\nExecutive Decision');

  // Infographics Studio
  const [infoTitle, setInfoTitle] = useState('Strategic Impact Overview');
  const [infoLayout, setInfoLayout] = useState<'kpi' | 'grid' | 'timeline' | 'infographic'>('kpi');
  const [infoText, setInfoText] = useState('Adoption Rate | 84.2% | +14 pts\nProcessing Speed | 3.6x | Faster\nData Coverage | 96% | Verified\nCost Reduction | -38% | Local AI');

  // Charts Studio
  const [chartType, setChartType] = useState<SlideChartType>('column');
  const [chartTitle, setChartTitle] = useState('Regional Economic Index');
  const [chartCsv, setChartCsv] = useState('Algiers, 82, 74\nOran, 76, 68\nConstantine, 71, 65\nSetif, 69, 60\nAnnaba, 66, 58');
  const [selectedXlsxId, setSelectedXlsxId] = useState('');

  // Translation & Redesign
  const [translateLang, setTranslateLang] = useState<'English' | 'Arabic' | 'French' | 'Spanish'>('Arabic');
  const [translateUseCloud, setTranslateUseCloud] = useState(false);

  const xlsxDocs = useMemo(() => documents.filter((d) => d.type === 'xlsx'), [documents]);
  const textDocs = useMemo(() => documents.filter((d) => d.type !== 'pptx'), [documents]);

  if (!open) return null;

  const handleGenerateDeck = async (e: React.FormEvent) => {
    e.preventDefault();
    setBusy(true);
    setErrorMsg(null);
    setPreviewResult(null);
    try {
      const res = await fetch('/api/slides-ai/generate-deck', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(settings),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Multi-agent presentation failed');
      setPreviewResult({
        job: data.job,
        title: data.title,
        deck: data.deck,
        concepts: data.concepts || [],
        qualityReport: data.qualityReport,
        compatibilityReport: data.compatibilityReport || [],
      });
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Generation error');
    } finally {
      setBusy(false);
    }
  };

  const handleTranslateDeck = async () => {
    setBusy(true);
    setErrorMsg(null);
    setToastMsg(null);
    try {
      const res = await fetch('/api/slides-ai/translate-deck', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          deck: currentDeck,
          targetLanguage: translateLang,
          useCloud: translateUseCloud,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Translation failed');
      onApproveDeck(data.deck);
      setToastMsg(data.summary);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Translation error');
    } finally {
      setBusy(false);
    }
  };

  const handleInsertCsvChart = () => {
    const rows = chartCsv
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean)
      .map((l) => l.split(',').map((c) => c.trim()));
    const labels = rows.map((r) => r[0] || 'Item');
    const values = rows.map((r) => Number(r[1]) || 0);
    const secondaryValues = rows.some((r) => r[2] !== undefined)
      ? rows.map((r) => Number(r[2]) || 0)
      : undefined;

    onInsertSlide({
      id: `ai-chart-${Date.now()}`,
      layout: 'chart',
      title: chartTitle,
      subtitle: `Editable ${chartType.toUpperCase()} visualization created in AI Studio`,
      chartData: {
        title: chartTitle,
        seriesName: 'Series 1',
        chartType,
        labels,
        values,
        secondaryValues,
      },
      notes: 'Generated from structured data rows in AI Charts Studio.',
    });
    setToastMsg(`Inserted "${chartTitle}" (${chartType}) slide.`);
  };

  const handleInsertInfographic = () => {
    const lines = infoText.split('\n').map((l) => l.trim()).filter(Boolean);
    if (infoLayout === 'kpi') {
      const kpis = lines.map((line) => {
        const parts = line.split('|').map((p) => p.trim());
        return { label: parts[0] || 'Metric', value: parts[1] || '0', delta: parts[2] || '' };
      });
      onInsertSlide({
        id: `ai-kpi-${Date.now()}`,
        layout: 'kpi',
        title: infoTitle,
        subtitle: 'Structured executive indicator dashboard',
        kpis,
        notes: 'Update individual KPI values directly on the canvas.',
      });
    } else {
      onInsertSlide({
        id: `ai-info-${Date.now()}`,
        layout: infoLayout,
        title: infoTitle,
        subtitle: 'Auto-balanced editable layout',
        bullets: lines,
        notes: 'Generated via AI Infographics Builder.',
      });
    }
    setToastMsg(`Inserted "${infoTitle}" infographic slide.`);
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/70 backdrop-blur-xs flex items-center justify-center p-3 md:p-6">
      <div className="w-full max-w-6xl h-[90vh] rounded-xl bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 shadow-2xl flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-900">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-blue-600 text-white flex items-center justify-center shrink-0">
              <Sparkles className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-bold text-slate-900 dark:text-white truncate">
                Smart Slides AI Studio — Autonomous Multi-Agent Platform
              </h2>
              <p className="text-[11px] text-slate-500 dark:text-slate-400 truncate">
                Free Local Open-Source Core (Zero-GPU Vector Art &amp; Ollama/ComfyUI Ready) · Optional Cloud Hybrid
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-500"
            aria-label="Close AI Studio"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 flex min-h-0 overflow-hidden">
          {/* Sidebar Navigation (8 sections) */}
          <aside className="w-52 border-e border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-900/40 p-2.5 space-y-1 overflow-y-auto shrink-0">
            {NAV_ITEMS.map((item) => (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  setSection(item.id);
                  setErrorMsg(null);
                  setToastMsg(null);
                }}
                className={`w-full px-3 py-2 rounded-md text-xs font-medium flex items-center gap-2.5 text-start transition-colors whitespace-nowrap ${
                  section === item.id
                    ? 'bg-blue-600 text-white'
                    : 'text-slate-700 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800'
                }`}
              >
                {item.icon}
                <span className="truncate">{item.label}</span>
              </button>
            ))}
          </aside>

          {/* Main Workspace Area */}
          <div className="flex-1 overflow-y-auto p-5 space-y-5">
            {toastMsg && (
              <div className="px-3 py-2 rounded border border-emerald-200 dark:border-emerald-900 bg-emerald-50 dark:bg-emerald-950/30 text-emerald-800 dark:text-emerald-300 text-xs flex items-center justify-between gap-2">
                <span>{toastMsg}</span>
                <button type="button" onClick={() => setToastMsg(null)}><X className="w-3.5 h-3.5" /></button>
              </div>
            )}
            {errorMsg && (
              <div className="px-3 py-2 rounded border border-rose-200 dark:border-rose-900 bg-rose-50 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 text-xs">
                {errorMsg}
              </div>
            )}

            {/* 1. AI PRESENTATION */}
            {section === 'presentation' && (
              <div className="space-y-5 text-xs">
                <form onSubmit={handleGenerateDeck} className="space-y-4">
                  <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
                    <div className="lg:col-span-2 space-y-3">
                      <div>
                        <label className="block font-semibold text-slate-800 dark:text-slate-200 mb-1">
                          Prompt, Topic, or Research Question
                        </label>
                        <textarea
                          rows={3}
                          value={settings.prompt}
                          onChange={(e) => setSettings((s) => ({ ...s, prompt: e.target.value }))}
                          className="w-full p-3 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 outline-none resize-none"
                          placeholder="e.g., Create a 30-slide Arabic academic presentation about AI in economic decision-making in Algeria..."
                        />
                      </div>

                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Generation Mode</span>
                          <select
                            value={settings.generationMode}
                            onChange={(e) => setSettings((s) => ({ ...s, generationMode: e.target.value as SlideGenerationSettings['generationMode'] }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                          >
                            <option value="complete">Complete Presentation</option>
                            <option value="images_only">Images Focus</option>
                            <option value="diagrams_infographics">Diagrams &amp; Infographics</option>
                            <option value="redesign">Redesign Existing</option>
                          </select>
                        </label>

                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Visual Style</span>
                          <select
                            value={settings.visualStyle}
                            onChange={(e) => setSettings((s) => ({ ...s, visualStyle: e.target.value as SlideGenerationSettings['visualStyle'] }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                          >
                            <option value="Corporate Premium">Corporate Premium</option>
                            <option value="Academic & Scientific">Academic &amp; Scientific</option>
                            <option value="Futuristic & Technology">Futuristic &amp; Technology</option>
                            <option value="Photorealistic">Photorealistic</option>
                            <option value="Minimalist">Minimalist</option>
                          </select>
                        </label>

                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Language</span>
                          <select
                            value={settings.language}
                            onChange={(e) => setSettings((s) => ({ ...s, language: e.target.value as SlideGenerationSettings['language'] }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                          >
                            <option value="Arabic">العربية (RTL)</option>
                            <option value="English">English (LTR)</option>
                            <option value="French">Français (LTR)</option>
                            <option value="Spanish">Español (LTR)</option>
                          </select>
                        </label>

                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Slide Count (3–40)</span>
                          <input
                            type="number"
                            min={3}
                            max={40}
                            value={settings.slideCount}
                            onChange={(e) => setSettings((s) => ({ ...s, slideCount: Number(e.target.value) }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 font-mono-tabular"
                          />
                        </label>
                      </div>

                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Workflow (A–J)</span>
                          <select
                            value={settings.workflowId}
                            onChange={(e) => setSettings((s) => ({ ...s, workflowId: e.target.value as SlideAiWorkflowId }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                          >
                            {WORKFLOW_OPTIONS.map((w) => (
                              <option key={w.id} value={w.id}>{w.label}</option>
                            ))}
                          </select>
                        </label>

                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Complexity</span>
                          <select
                            value={settings.complexity}
                            onChange={(e) => setSettings((s) => ({ ...s, complexity: e.target.value as SlideGenerationSettings['complexity'] }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                          >
                            <option value="executive">Executive Brief</option>
                            <option value="intermediate">Intermediate</option>
                            <option value="academic">Academic / Thesis</option>
                          </select>
                        </label>

                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Citation Style</span>
                          <select
                            value={settings.citationStyle}
                            onChange={(e) => setSettings((s) => ({ ...s, citationStyle: e.target.value as SlideGenerationSettings['citationStyle'] }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                          >
                            <option value="APA">APA</option>
                            <option value="IEEE">IEEE</option>
                            <option value="MLA">MLA</option>
                            <option value="Chicago">Chicago</option>
                            <option value="None">None</option>
                          </select>
                        </label>

                        <label className="space-y-1">
                          <span className="text-[11px] text-slate-500">Execution Mode</span>
                          <select
                            value={settings.executionMode}
                            onChange={(e) => setSettings((s) => ({ ...s, executionMode: e.target.value as SlideGenerationSettings['executionMode'] }))}
                            className="w-full h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                          >
                            <option value="local_only">Local Free Only ($0)</option>
                            <option value="cloud_hybrid">Cloud Hybrid (Optional)</option>
                            <option value="auto">Auto (Local + Cloud)</option>
                          </select>
                        </label>
                      </div>
                    </div>

                    {/* Right Column: Source Docs & Component Toggles */}
                    <div className="p-3.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 space-y-3">
                      <div className="font-semibold text-slate-800 dark:text-slate-100">
                        Included Agents &amp; Elements
                      </div>
                      <div className="grid grid-cols-2 gap-1.5 text-[11px]">
                        {[
                          { key: 'includeImages', label: 'Visual Assets' },
                          { key: 'includeCharts', label: 'Editable Charts' },
                          { key: 'includeDiagrams', label: 'Smart Diagrams' },
                          { key: 'includeReferences', label: 'References Slide' },
                          { key: 'includeGlossary', label: 'Glossary & Limits' },
                          { key: 'includeQuiz', label: 'Interactive Quiz' },
                        ].map((opt) => (
                          <label key={opt.key} className="flex items-center gap-1.5 cursor-pointer">
                            <input
                              type="checkbox"
                              checked={Boolean(settings[opt.key as keyof SlideGenerationSettings])}
                              onChange={(e) => setSettings((s) => ({ ...s, [opt.key]: e.target.checked }))}
                            />
                            {opt.label}
                          </label>
                        ))}
                      </div>

                      <div className="space-y-1">
                        <div className="font-semibold text-slate-800 dark:text-slate-100">
                          Source Files (DOCX, PDF, XLSX)
                        </div>
                        <div className="max-h-24 overflow-y-auto space-y-1 border border-slate-200 dark:border-slate-700 rounded bg-white dark:bg-slate-950 p-2">
                          {textDocs.length === 0 ? (
                            <div className="text-[10px] text-slate-400">No source files in workspace yet.</div>
                          ) : (
                            textDocs.map((doc) => {
                              const checked = settings.sourceDocIds.includes(doc.id);
                              return (
                                <label key={doc.id} className="flex items-center gap-1.5 text-[11px] cursor-pointer truncate">
                                  <input
                                    type="checkbox"
                                    checked={checked}
                                    onChange={(e) =>
                                      setSettings((s) => ({
                                        ...s,
                                        sourceDocIds: e.target.checked
                                          ? [...s.sourceDocIds, doc.id]
                                          : s.sourceDocIds.filter((id) => id !== doc.id),
                                      }))
                                    }
                                  />
                                  <span className="truncate">{doc.title} ({doc.type.toUpperCase()})</span>
                                </label>
                              );
                            })
                          )}
                        </div>
                      </div>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
                    <div className="text-[11px] text-slate-500">
                      Every slide uses native editable OOXML elements (text boxes, shapes, charts, diagrams, notes) — never flat slide screenshots.
                    </div>
                    <button
                      type="submit"
                      disabled={busy}
                      className="px-5 py-2.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold flex items-center gap-2 whitespace-nowrap disabled:opacity-50"
                    >
                      {busy ? <Loader2 className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />}
                      {busy ? 'Coordinating 11 Agents...' : 'Generate Presentation Preview'}
                    </button>
                  </div>
                </form>

                {/* Preview & Approval Panel */}
                {previewResult && (
                  <div className="p-4 rounded-lg border-2 border-blue-500 bg-blue-50/30 dark:bg-blue-950/20 space-y-4">
                    <div className="flex flex-wrap items-center justify-between gap-3">
                      <div>
                        <div className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
                          <CheckCircle2 className="w-4 h-4 text-emerald-600" />
                          Approval Preview Ready — {previewResult.title}
                        </div>
                        <div className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                          {previewResult.deck.slides.length} slides · {previewResult.deck.direction.toUpperCase()} · {previewResult.job.estimatedCostNote} · Quality Checks: {previewResult.qualityReport.issues.length}
                        </div>
                      </div>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => {
                            onApproveDeck(previewResult.deck, previewResult.title);
                            onClose();
                          }}
                          className="px-4 py-2 rounded-md bg-blue-600 hover:bg-blue-500 text-white font-semibold"
                        >
                          Approve &amp; Load Deck
                        </button>
                        <button
                          type="button"
                          onClick={() => setPreviewResult(null)}
                          className="px-3 py-2 rounded-md border border-slate-300 dark:border-slate-700"
                        >
                          Discard
                        </button>
                      </div>
                    </div>

                    {previewResult.job.warnings.length > 0 && (
                      <div className="p-2.5 rounded bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-900 text-[11px] text-amber-800 dark:text-amber-300 space-y-1">
                        {previewResult.job.warnings.map((w, idx) => (
                          <div key={idx} className="flex items-start gap-1.5">
                            <AlertTriangle className="w-3.5 h-3.5 shrink-0 mt-0.5" />
                            <span>{w}</span>
                          </div>
                        ))}
                      </div>
                    )}

                    {/* 3 Alternative Design Concepts */}
                    <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5">
                      {previewResult.concepts.map((c, idx) => (
                        <button
                          key={idx}
                          type="button"
                          onClick={() =>
                            setPreviewResult((prev) =>
                              prev ? { ...prev, deck: { ...prev.deck, presetId: c.presetId, theme: c.presetId } } : null
                            )
                          }
                          className={`p-2.5 rounded border text-start bg-white dark:bg-slate-950 ${
                            previewResult.deck.presetId === c.presetId
                              ? 'border-blue-600 ring-1 ring-blue-500'
                              : 'border-slate-200 dark:border-slate-800'
                          }`}
                        >
                          <div className="font-semibold flex items-center gap-2">
                            <span className="w-2.5 h-2.5 rounded-xs" style={{ backgroundColor: c.accentHex }} />
                            {c.name}
                          </div>
                          <div className="text-[10px] text-slate-500 mt-1">{c.rationale}</div>
                        </button>
                      ))}
                    </div>

                    {/* Multi-Agent Execution Breakdown */}
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-1.5">
                      {previewResult.job.steps.map((step, i) => (
                        <div key={i} className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-[11px]">
                          <div className="font-semibold flex justify-between gap-2">
                            <span className="truncate">{step.agentName}</span>
                            <span className="font-mono-tabular text-[10px] text-emerald-600 shrink-0">{step.durationMs}ms</span>
                          </div>
                          <div className="text-[10px] text-slate-500 truncate mt-0.5">{step.detail}</div>
                        </div>
                      ))}
                    </div>

                    {/* Slide Outline Preview */}
                    <div className="max-h-48 overflow-y-auto grid grid-cols-2 sm:grid-cols-4 gap-2">
                      {previewResult.deck.slides.map((s, idx) => (
                        <div key={s.id} className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-[11px]">
                          <div className="text-[10px] text-slate-400 font-mono-tabular">#{idx + 1} · {s.layout}</div>
                          <div className="font-semibold truncate mt-0.5">{s.title}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            )}

            {/* 2. AI IMAGE GENERATOR */}
            {section === 'images' && (
              <SlideImageStudioPanel
                activeSlide={activeSlide}
                onInsertAssetIntoSlide={(asset) => {
                  onInsertGeneratedAsset(asset);
                  setToastMsg(`Inserted generated asset (${asset.modelName}) into active slide.`);
                }}
                onApplyAssetBackground={(asset) => {
                  onApplyGeneratedBackground(asset);
                  setToastMsg('Applied generated asset as active slide background.');
                }}
              />
            )}

            {/* 3. AI DIAGRAM GENERATOR */}
            {section === 'diagrams' && (
              <div className="space-y-4 text-xs max-w-2xl">
                <div className="font-semibold text-slate-900 dark:text-white">
                  Smart Text-to-Diagram Generator (Editable Vector Nodes)
                </div>
                <select
                  value={diagramKind}
                  onChange={(e) => setDiagramKind(e.target.value as SlideDiagramKind)}
                  className="h-9 px-3 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                >
                  <option value="flowchart">Flowchart</option>
                  <option value="orgchart">Organization Chart</option>
                  <option value="mindmap">Mind Map</option>
                  <option value="timeline">Timeline Roadmap</option>
                  <option value="process">Process Steps</option>
                  <option value="gis">Geographic / GIS Corridor</option>
                </select>
                <textarea
                  rows={6}
                  value={diagramText}
                  onChange={(e) => setDiagramText(e.target.value)}
                  placeholder="Enter one node label per line..."
                  className="w-full p-3 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                />
                <button
                  type="button"
                  onClick={() => {
                    const labels = diagramText.split('\n').map((l) => l.trim()).filter(Boolean);
                    onInsertDiagram(diagramKind, labels);
                    setToastMsg(`Inserted editable ${diagramKind} diagram with ${labels.length} nodes.`);
                  }}
                  className="px-4 py-2 rounded bg-blue-600 text-white font-semibold"
                >
                  Insert Diagram into Active Slide
                </button>
              </div>
            )}

            {/* 4. AI INFOGRAPHICS */}
            {section === 'infographics' && (
              <div className="space-y-4 text-xs max-w-2xl">
                <div className="font-semibold text-slate-900 dark:text-white">
                  Instant Editable Infographic &amp; KPI Slide Builder
                </div>
                <input
                  type="text"
                  value={infoTitle}
                  onChange={(e) => setInfoTitle(e.target.value)}
                  className="w-full h-9 px-3 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                />
                <select
                  value={infoLayout}
                  onChange={(e) => setInfoLayout(e.target.value as typeof infoLayout)}
                  className="h-9 px-3 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900"
                >
                  <option value="kpi">KPI Dashboard Cards (Label | Value | Delta)</option>
                  <option value="grid">Bento Grid Infographic</option>
                  <option value="timeline">Timeline Infographic</option>
                  <option value="infographic">Structured Infographic Storytelling</option>
                </select>
                <textarea
                  rows={5}
                  value={infoText}
                  onChange={(e) => setInfoText(e.target.value)}
                  className="w-full p-3 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 font-mono"
                />
                <button
                  type="button"
                  onClick={handleInsertInfographic}
                  className="px-4 py-2 rounded bg-blue-600 text-white font-semibold"
                >
                  Add Infographic Slide
                </button>
              </div>
            )}

            {/* 5. AI CHARTS */}
            {section === 'charts' && (
              <div className="space-y-5 text-xs max-w-3xl">
                <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 space-y-3">
                  <div className="font-semibold text-slate-900 dark:text-white">
                    Option A: Link Live Smart Sheets Workbook
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <select
                      value={selectedXlsxId}
                      onChange={(e) => setSelectedXlsxId(e.target.value)}
                      className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
                    >
                      <option value="">Select spreadsheet...</option>
                      {xlsxDocs.map((d) => <option key={d.id} value={d.id}>{d.title}</option>)}
                    </select>
                    <select
                      value={chartType}
                      onChange={(e) => setChartType(e.target.value as SlideChartType)}
                      className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
                    >
                      {ALL_CHART_TYPES.map((ct) => <option key={ct.id} value={ct.id}>{ct.label}</option>)}
                    </select>
                    <button
                      type="button"
                      disabled={!selectedXlsxId}
                      onClick={() => {
                        if (selectedXlsxId) {
                          onLinkExcelChart(selectedXlsxId, chartType);
                          setToastMsg('Linked live spreadsheet data into chart slide.');
                        }
                      }}
                      className="h-8 px-3 rounded bg-emerald-600 text-white font-medium disabled:opacity-50"
                    >
                      Create Linked Chart
                    </button>
                  </div>
                </div>

                <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 space-y-3">
                  <div className="font-semibold text-slate-900 dark:text-white">
                    Option B: Paste Structured CSV Rows (Label, Value1, Value2)
                  </div>
                  <input
                    type="text"
                    value={chartTitle}
                    onChange={(e) => setChartTitle(e.target.value)}
                    className="w-full h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
                  />
                  <textarea
                    rows={5}
                    value={chartCsv}
                    onChange={(e) => setChartCsv(e.target.value)}
                    className="w-full p-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono"
                  />
                  <button
                    type="button"
                    onClick={handleInsertCsvChart}
                    className="px-4 py-2 rounded bg-blue-600 text-white font-semibold"
                  >
                    Insert Editable {chartType.toUpperCase()} Chart Slide
                  </button>
                </div>
              </div>
            )}

            {/* 6. AI REDESIGN & TRANSLATION */}
            {section === 'redesign' && (
              <div className="space-y-5 text-xs">
                <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 space-y-3">
                  <div className="font-semibold text-slate-900 dark:text-white flex items-center gap-2">
                    <Globe className="w-4 h-4 text-blue-600" />
                    Smart Translation &amp; RTL/LTR Agent ({currentTitle})
                  </div>
                  <div className="flex flex-wrap items-center gap-3">
                    <select
                      value={translateLang}
                      onChange={(e) => setTranslateLang(e.target.value as typeof translateLang)}
                      className="h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
                    >
                      <option value="Arabic">Arabic (RTL)</option>
                      <option value="English">English (LTR)</option>
                      <option value="French">French (LTR)</option>
                      <option value="Spanish">Spanish (LTR)</option>
                    </select>
                    <label className="flex items-center gap-1.5 cursor-pointer">
                      <input type="checkbox" checked={translateUseCloud} onChange={(e) => setTranslateUseCloud(e.target.checked)} />
                      Use Cloud Hybrid for full text translation
                    </label>
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => void handleTranslateDeck()}
                      className="h-8 px-4 rounded bg-blue-600 text-white font-semibold"
                    >
                      {busy ? 'Translating...' : 'Apply Language & Direction'}
                    </button>
                  </div>
                </div>

                <div className="space-y-2">
                  <div className="font-semibold text-slate-900 dark:text-white">
                    One-Click Visual Preset Transfer (Preserves All Content &amp; Data)
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
                    {SLIDE_PRESETS.slice(0, 9).map((p) => (
                      <div key={p.id} className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 flex flex-col justify-between gap-2">
                        <div>
                          <div className="font-semibold flex items-center gap-2">
                            <span className="w-3 h-3 rounded-xs shrink-0" style={{ backgroundColor: p.tokens.accentHex }} />
                            {p.name}
                          </div>
                          <div className="text-[11px] text-slate-500 mt-1">{p.tagline}</div>
                        </div>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => {
                              onApplyPreset(p.id);
                              setToastMsg(`Applied "${p.name}" preset while preserving all text & data.`);
                            }}
                            className="flex-1 h-7 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800"
                          >
                            Apply Colors
                          </button>
                          <button
                            type="button"
                            onClick={() => void onRunRedesign(p.name, p.id)}
                            className="flex-1 h-7 rounded bg-blue-600 text-white"
                          >
                            AI Redesign
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            )}

            {/* 7. AI RESEARCH */}
            {section === 'research' && (
              <div className="space-y-4 text-xs">
                <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 space-y-2">
                  <div className="font-semibold text-slate-900 dark:text-white">
                    Smart Research Agent — Source Grounding &amp; Attribution Guard
                  </div>
                  <p className="text-slate-600 dark:text-slate-300">
                    The Research Agent reads your local workspace DOCX, PDF, and XLSX files along with verified Research Reference Library entries. It never fabricates DOIs, authors, or empirical statistics.
                  </p>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  {textDocs.map((doc) => (
                    <div key={doc.id} className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 flex items-center justify-between gap-3">
                      <div className="min-w-0">
                        <div className="font-semibold truncate">{doc.title}</div>
                        <div className="text-[11px] text-slate-500 font-mono-tabular">
                          {doc.type.toUpperCase()} · {doc.wordCount} words
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => {
                          setSettings((s) => ({
                            ...s,
                            sourceDocIds: s.sourceDocIds.includes(doc.id) ? s.sourceDocIds : [...s.sourceDocIds, doc.id],
                            workflowId: doc.type === 'xlsx' ? 'excel_to_slides' : 'doc_to_slides',
                            prompt: `Create a structured presentation synthesizing "${doc.title}" with key insights, evidence, and speaker notes.`,
                          }));
                          setSection('presentation');
                        }}
                        className="px-2.5 py-1.5 rounded bg-blue-600 text-white whitespace-nowrap shrink-0"
                      >
                        Turn into Slides
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* 8. AI MODELS & AGENTS */}
            {section === 'models' && (
              <SlideAiModelCenterPanel onStatusToast={(msg) => setToastMsg(msg)} />
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
