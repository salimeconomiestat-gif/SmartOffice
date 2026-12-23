import { GoogleGenAI, Type, ThinkingLevel } from '@google/genai';
import { logAiUsage } from './db.ts';
import {
  resolvePrimaryFreeModel,
  runWithFreeModelFallback,
  type AiTaskKey,
  type FreeModelId,
} from './aiModelRegistry.ts';
import type { AiAgentMode, PptxContent, SlideItem, SlideLayoutType } from '../src/types/office.ts';

export type AllowedModel = FreeModelId;
export type ThinkingDepth = 'low' | 'medium' | 'high';

function getClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is not configured in environment secrets.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

function resolveModel(model?: string, task: AiTaskKey = 'chat'): AllowedModel {
  return resolvePrimaryFreeModel(model, task);
}

// Automatically falls back across healthy free-tier Gemini models on transient 503/429/timeout spikes.
async function generateWithFallback(
  ai: GoogleGenAI,
  requestedModel: string | undefined,
  task: AiTaskKey,
  req: Omit<Parameters<GoogleGenAI['models']['generateContent']>[0], 'model'>
): Promise<ReturnType<GoogleGenAI['models']['generateContent']>> {
  const { result } = await runWithFreeModelFallback(
    requestedModel,
    task,
    (candidateModel) =>
      ai.models.generateContent({
        ...req,
        model: candidateModel,
      }),
    { timeoutMs: 40000 }
  );
  return result;
}

function resolveThinkingLevel(depth?: string): ThinkingLevel {
  if (depth === 'low') return ThinkingLevel.LOW;
  if (depth === 'high') return ThinkingLevel.HIGH;
  return ThinkingLevel.MEDIUM;
}

function recordUsage(
  model: string,
  task: string,
  usageMetadata?: { promptTokenCount?: number; candidatesTokenCount?: number }
): void {
  logAiUsage({
    model,
    task,
    inputTokens: usageMetadata?.promptTokenCount ?? 0,
    outputTokens: usageMetadata?.candidatesTokenCount ?? 0,
  });
}

const MODE_INSTRUCTIONS: Record<AiAgentMode, string> = {
  chat: 'General AI productivity assistant across all office formats.',
  document: 'Document Mode: specialize in structured academic/executive prose, semantic HTML formatting, editing, and proofreading.',
  spreadsheet: 'Spreadsheet Mode: specialize in Excel formulas, financial models, and structured cell updates.',
  presentation: 'Presentation Mode: specialize in crisp slide narratives, tables, chart specifications, and speaker notes.',
  research: 'Research Mode: synthesize evidence across sources, check gaps/contradictions, and NEVER fabricate references or DOIs.',
  datascience: 'Data Science Mode: analyze statistical distributions, econometric diagnostics, and recommend quantitative tests without inventing computed p-values.',
  pdf: 'PDF Mode: extract entities, dates, clauses, obligations, and structured insights from PDF documents.',
  automation: 'Automation Mode: design repeatable multi-step office pipelines and clean transformation logic.',
  coding: 'Coding Mode: write accurate Excel formulas, SQL queries, or sandboxed JavaScript data transforms.',
  workflow: 'Workflow Mode: coordinate cross-application actions (e.g. turn spreadsheets or notes into new Word reports, Slide decks, or Kanban tasks).',
};

export async function runAiAssistantChat(params: {
  prompt: string;
  mode?: AiAgentMode;
  model?: string;
  thinkingDepth?: ThinkingDepth;
  offlineOnly?: boolean;
  activeDocTitle?: string;
  activeDocType?: string;
  activeDocContext?: string;
  extraContexts?: Array<{ title: string; type: string; text: string }>;
  history?: Array<{ role: 'user' | 'assistant'; text: string }>;
}): Promise<{
  reply: string;
  steps: string[];
  offlineMode: boolean;
  sources: string[];
  proposedAction?: {
    type:
      | 'replace_docx'
      | 'append_docx'
      | 'update_cells'
      | 'replace_slides'
      | 'update_markdown'
      | 'create_docx'
      | 'create_pptx'
      | 'create_tasks';
    summary: string;
    payload: unknown;
  };
}> {
  const mode: AiAgentMode = params.mode || 'chat';
  const sources = [
    ...(params.activeDocTitle ? [`${params.activeDocTitle} (${params.activeDocType || 'doc'})`] : []),
    ...(params.extraContexts || []).map((c) => `${c.title} (${c.type})`),
  ];

  if (params.offlineOnly) {
    const rawContext = `${params.activeDocContext || ''}\n${(params.extraContexts || []).map((c) => c.text).join('\n')}`;
    const cleanText = rawContext.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    const keywords = params.prompt
      .toLowerCase()
      .replace(/[^\p{L}\p{N}\s]/gu, ' ')
      .split(/\s+/)
      .filter((w) => w.length > 2);
    const sentences = cleanText.split(/(?<=[.!?])\s+/).filter(Boolean);
    const matched = sentences
      .map((s) => ({
        s,
        score: keywords.reduce((acc, kw) => (s.toLowerCase().includes(kw) ? acc + 1 : acc), 0),
      }))
      .sort((a, b) => b.score - a.score)
      .slice(0, 4)
      .map((x) => x.s);

    const nums = cleanText.match(/[-+]?\d+(?:[.,]\d+)?%?/g) || [];
    const wordCount = cleanText ? cleanText.split(/\s+/).length : 0;

    const replyParts = [
      `[Offline Deterministic Engine — Mode: ${mode.toUpperCase()}]`,
      sources.length ? `Inspected local sources: ${sources.join(', ')} (${wordCount} words indexed).` : 'Inspected local SQLite workspace.',
      matched.length ? `Relevant extracted statements:\n• ${matched.join('\n• ')}` : 'No direct keyword sentences matched in the active buffer.',
      nums.length ? `Detected numeric tokens: ${nums.slice(0, 10).join(', ')}` : '',
      'Note: Cloud Gemini synthesis is disabled while Offline Private AI mode is active. Switch to Cloud Hybrid mode for generative rewriting.',
    ].filter(Boolean);

    return {
      reply: replyParts.join('\n\n'),
      steps: [
        `Offline privacy guard enabled (zero external network calls)`,
        `Tokenized ${keywords.length} query term(s) against ${sources.length || 1} local source(s)`,
        `Extracted ${matched.length} grounded evidence excerpt(s) deterministically`,
      ],
      offlineMode: true,
      sources: sources.length ? sources : ['Local SQLite Workspace'],
    };
  }

  const ai = getClient();
  const model = resolveModel(params.model);
  const thinkingLevel = resolveThinkingLevel(params.thinkingDepth);

  const contextBlocks: string[] = [];
  if (params.activeDocTitle && params.activeDocContext !== undefined) {
    contextBlocks.push(
      `[ACTIVE DOCUMENT]\nTitle: ${params.activeDocTitle}\nType: ${params.activeDocType}\nContent:\n${params.activeDocContext.slice(0, 18000)}`
    );
  }
  if (params.extraContexts?.length) {
    for (const ctx of params.extraContexts) {
      contextBlocks.push(
        `[ATTACHED CONTEXT: ${ctx.title} (${ctx.type})]\n${ctx.text.slice(0, 8000)}`
      );
    }
  }

  const historyText = (params.history || [])
    .slice(-8)
    .map((m) => `${m.role === 'user' ? 'User' : 'Assistant'}: ${m.text}`)
    .join('\n');

  const systemInstruction = `You are the autonomous multi-step AI Agent inside SmartOffice+ (The Next-Generation Intelligent Office Suite).
Active Agent Mode: ${mode.toUpperCase()} — ${MODE_INSTRUCTIONS[mode]}
Ground every answer strictly in the provided document context when present. Never fabricate citations or statistical outputs.
Respond in JSON matching the schema, including a concise array "steps" (2-4 bulleted agent reasoning steps taken).
When the user asks to create, transform, populate, or build deliverables, populate "proposedAction" fields:
- Active editor mutations:
  * "replace_docx" or "append_docx" -> set htmlPayload (semantic HTML)
  * "update_cells" -> set cellsPayload ([{ cellRef, raw }])
  * "replace_slides" -> set slidesPayload ([SlideItem])
  * "update_markdown" -> set markdownPayload (string)
- Cross-document / multi-app creations:
  * "create_docx" -> set newDocTitle + htmlPayload (creates a brand-new Word report in workspace)
  * "create_pptx" -> set newDocTitle + slidesPayload (creates a brand-new Slide deck in workspace)
  * "create_tasks" -> set tasksPayload ([{ title, description, priority }]) (adds Kanban tasks)
If only answering questions without writing deliverables, set actionType = "none".
Match the user's language (English, French, or Arabic).`;

  const userPrompt = [
    contextBlocks.join('\n\n---\n\n'),
    historyText ? `[RECENT CONVERSATION]\n${historyText}` : '',
    `[USER REQUEST]\n${params.prompt}`,
  ]
    .filter(Boolean)
    .join('\n\n');

  const response = await generateWithFallback(ai, params.model, 'chat', {

    contents: userPrompt,
    config: {
      systemInstruction,
      thinkingConfig: { thinkingLevel },
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          reply: { type: Type.STRING },
          steps: { type: Type.ARRAY, items: { type: Type.STRING } },
          actionType: {
            type: Type.STRING,
            description:
              'none | replace_docx | append_docx | update_cells | replace_slides | update_markdown | create_docx | create_pptx | create_tasks',
          },
          actionSummary: { type: Type.STRING },
          newDocTitle: { type: Type.STRING },
          htmlPayload: { type: Type.STRING },
          cellsPayload: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                cellRef: { type: Type.STRING },
                raw: { type: Type.STRING },
              },
            },
          },
          slidesPayload: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                layout: { type: Type.STRING },
                title: { type: Type.STRING },
                subtitle: { type: Type.STRING },
                bullets: { type: Type.ARRAY, items: { type: Type.STRING } },
                rightBullets: { type: Type.ARRAY, items: { type: Type.STRING } },
                quote: { type: Type.STRING },
                author: { type: Type.STRING },
                notes: { type: Type.STRING },
              },
            },
          },
          markdownPayload: { type: Type.STRING },
          tasksPayload: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                title: { type: Type.STRING },
                description: { type: Type.STRING },
                priority: { type: Type.STRING },
              },
            },
          },
        },
        required: ['reply', 'steps', 'actionType'],
      },
    },
  });

  recordUsage(model, `agent_${mode}`, response.usageMetadata);

  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    reply: string;
    steps?: string[];
    actionType?: string;
    actionSummary?: string;
    newDocTitle?: string;
    htmlPayload?: string;
    cellsPayload?: Array<{ cellRef: string; raw: string }>;
    slidesPayload?: Array<Partial<SlideItem>>;
    markdownPayload?: string;
    tasksPayload?: Array<{ title: string; description?: string; priority?: string }>;
  };

  let proposedAction:
    | {
        type:
          | 'replace_docx'
          | 'append_docx'
          | 'update_cells'
          | 'replace_slides'
          | 'update_markdown'
          | 'create_docx'
          | 'create_pptx'
          | 'create_tasks';
        summary: string;
        payload: unknown;
      }
    | undefined;

  if ((parsed.actionType === 'replace_docx' || parsed.actionType === 'append_docx') && parsed.htmlPayload) {
    proposedAction = {
      type: parsed.actionType,
      summary: parsed.actionSummary || 'Update document content',
      payload: parsed.htmlPayload,
    };
  } else if (parsed.actionType === 'create_docx' && parsed.htmlPayload) {
    proposedAction = {
      type: 'create_docx',
      summary: parsed.actionSummary || `Create Word document "${parsed.newDocTitle || 'AI Report'}"`,
      payload: { title: parsed.newDocTitle || 'AI Generated Report', html: parsed.htmlPayload },
    };
  } else if (parsed.actionType === 'update_cells' && parsed.cellsPayload?.length) {
    proposedAction = {
      type: 'update_cells',
      summary: parsed.actionSummary || `Update ${parsed.cellsPayload.length} spreadsheet cells`,
      payload: parsed.cellsPayload,
    };
  } else if (parsed.actionType === 'replace_slides' && parsed.slidesPayload?.length) {
    proposedAction = {
      type: 'replace_slides',
      summary: parsed.actionSummary || `Generate ${parsed.slidesPayload.length} editable slides`,
      payload: parsed.slidesPayload.map((s, idx) => ({
        id: `slide-ai-${Date.now()}-${idx}`,
        layout: (s.layout as SlideItem['layout']) || (idx === 0 ? 'title' : 'bullets'),
        title: s.title || `Slide ${idx + 1}`,
        subtitle: s.subtitle,
        bullets: s.bullets || [],
        rightBullets: s.rightBullets,
        quote: s.quote,
        author: s.author,
        notes: s.notes || '',
      })),
    };
  } else if (parsed.actionType === 'create_pptx' && parsed.slidesPayload?.length) {
    proposedAction = {
      type: 'create_pptx',
      summary: parsed.actionSummary || `Create slide deck "${parsed.newDocTitle || 'AI Presentation'}"`,
      payload: {
        title: parsed.newDocTitle || 'AI Generated Presentation',
        slides: parsed.slidesPayload.map((s, idx) => ({
          id: `slide-ai-${Date.now()}-${idx}`,
          layout: (s.layout as SlideItem['layout']) || (idx === 0 ? 'title' : 'bullets'),
          title: s.title || `Slide ${idx + 1}`,
          subtitle: s.subtitle,
          bullets: s.bullets || [],
          rightBullets: s.rightBullets,
          quote: s.quote,
          author: s.author,
          notes: s.notes || '',
        })),
      },
    };
  } else if (parsed.actionType === 'update_markdown' && parsed.markdownPayload) {
    proposedAction = {
      type: 'update_markdown',
      summary: parsed.actionSummary || 'Update Markdown / HTML source',
      payload: parsed.markdownPayload,
    };
  } else if (parsed.actionType === 'create_tasks' && parsed.tasksPayload?.length) {
    proposedAction = {
      type: 'create_tasks',
      summary: parsed.actionSummary || `Create ${parsed.tasksPayload.length} workspace tasks`,
      payload: parsed.tasksPayload,
    };
  }

  return {
    reply: parsed.reply || 'Completed.',
    steps: parsed.steps?.length ? parsed.steps : ['Inspected active context', 'Synthesized response'],
    offlineMode: false,
    sources: sources.length ? sources : ['Workspace Context'],
    proposedAction,
  };
}

export async function generateDocumentHtml(params: {
  prompt: string;
  language?: string;
  model?: string;
}): Promise<{ title: string; html: string; direction: 'ltr' | 'rtl' }> {
  const ai = getClient();
  const model = resolveModel(params.model);
  const lang = params.language || 'English';

  const response = await generateWithFallback(ai, params.model, 'writer_generate', {

    contents: `Create a comprehensive, well-structured office document in ${lang} for the following request:\n\n${params.prompt}`,
    config: {
      systemInstruction:
        'Generate a formal, publication-ready office document. Return clean semantic HTML inside bodyHtml using <h1>, <h2>, <p>, <ul>, <li>, and <table> elements. Set direction to "rtl" if Arabic, otherwise "ltr".',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          direction: { type: Type.STRING, description: 'ltr or rtl' },
          bodyHtml: { type: Type.STRING },
        },
        required: ['title', 'direction', 'bodyHtml'],
      },
    },
  });

  recordUsage(model, 'generate_docx', response.usageMetadata);
  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    title: string;
    direction: string;
    bodyHtml: string;
  };
  return {
    title: parsed.title || 'Generated Document',
    direction: parsed.direction === 'rtl' ? 'rtl' : 'ltr',
    html: parsed.bodyHtml || '<p></p>',
  };
}

export async function transformDocumentHtml(params: {
  html: string;
  operation:
    | 'proofread'
    | 'translate_en'
    | 'translate_fr'
    | 'translate_ar'
    | 'executive_polish'
    | 'academic_rewrite'
    | 'expand_text'
    | 'shorten_text'
    | 'executive_summary';
  model?: string;
}): Promise<{ html: string; direction: 'ltr' | 'rtl'; notes: string }> {
  const ai = getClient();
  const model = resolveModel(params.model);

  const instructionMap: Record<string, string> = {
    proofread: 'Fix grammar, spelling, punctuation, and clarity while preserving HTML tags and tables verbatim.',
    translate_en: 'Translate all visible text into natural professional English while preserving HTML structure and tags.',
    translate_fr: 'Translate all visible text into natural professional French while preserving HTML structure and tags.',
    translate_ar:
      'Translate all visible text into natural Modern Standard Arabic while preserving HTML structure and tags. Set direction to "rtl".',
    executive_polish:
      'Tighten phrasing into crisp executive prose, clarify headings, and preserve all factual figures and HTML tables.',
    academic_rewrite:
      'Rewrite prose into rigorous peer-reviewed academic tone with formal hedging and structured topic sentences while keeping HTML tags and quantitative figures intact.',
    expand_text:
      'Expand sections with deeper analytical detail, clearer transitions, and structured sub-points while preserving existing facts and HTML formatting.',
    shorten_text:
      'Condense the document by ~40% into high-signal prose while preserving core findings, headings, and data tables.',
    executive_summary:
      'Prepend a crisp <h2>Executive Summary</h2> and <p>Keywords: ...</p> block at the top of the existing HTML while keeping the rest of the document intact.',
  };

  const response = await generateWithFallback(ai, params.model, 'writer_transform', {

    contents: `${instructionMap[params.operation] || instructionMap.proofread}\n\nHTML Document:\n${params.html}`,
    config: {
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          html: { type: Type.STRING },
          direction: { type: Type.STRING },
          notes: { type: Type.STRING },
        },
        required: ['html', 'direction', 'notes'],
      },
    },
  });

  recordUsage(model, `docx_${params.operation}`, response.usageMetadata);
  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    html: string;
    direction: string;
    notes: string;
  };
  return {
    html: parsed.html || params.html,
    direction: parsed.direction === 'rtl' ? 'rtl' : 'ltr',
    notes: parsed.notes || 'Transformation applied.',
  };
}

export async function generateSpreadsheetAnalysis(params: {
  prompt: string;
  sheetSnapshot: string;
  model?: string;
}): Promise<{
  summary: string;
  cellUpdates: Array<{ cellRef: string; raw: string }>;
}> {
  const ai = getClient();
  const model = resolveModel(params.model);

  const response = await generateWithFallback(ai, params.model, 'sheets_analysis', {

    contents: `Spreadsheet Snapshot:\n${params.sheetSnapshot}\n\nUser Instruction:\n${params.prompt}`,
    config: {
      systemInstruction:
        'You are a quantitative spreadsheet analyst. Supported formulas: =SUM(), =AVERAGE(), =MIN(), =MAX(), =COUNT(), =IF(), =IFS(), =COUNTIF(), =SUMIF(), =VLOOKUP(), =HLOOKUP(), =XLOOKUP(), =INDEX(), =MATCH(), =ROUND(), =MEDIAN(), =STDEV.S(), =CORREL(), =PMT(), =NPV(), =IRR(), =DATEDIF(). Return concise insights in "summary" and optional exact cell updates/formulas in "cellUpdates".',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          summary: { type: Type.STRING },
          cellUpdates: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                cellRef: { type: Type.STRING },
                raw: { type: Type.STRING },
              },
              required: ['cellRef', 'raw'],
            },
          },
        },
        required: ['summary', 'cellUpdates'],
      },
    },
  });

  recordUsage(model, 'sheet_analysis', response.usageMetadata);
  return JSON.parse((response.text ?? '{}').trim()) as {
    summary: string;
    cellUpdates: Array<{ cellRef: string; raw: string }>;
  };
}

export async function generatePresentationDeck(params: {
  prompt: string;
  slideCount?: number;
  language?: string;
  sourceDocumentText?: string;
  preferredPresetId?: string;
  model?: string;
}): Promise<{
  title: string;
  recommendedPresetId: string;
  recommendedFontPair: string;
  direction: 'ltr' | 'rtl';
  slides: SlideItem[];
}> {
  const ai = getClient();
  const model = resolveModel(params.model);
  const count = Math.min(Math.max(params.slideCount || 8, 3), 30);
  const lang = params.language || 'English';

  const sourceBlock = params.sourceDocumentText
    ? `\n\nSource Material to Transform:\n${params.sourceDocumentText.slice(0, 16000)}`
    : '';

  const response = await generateWithFallback(ai, params.model, 'slides_deck', {

    contents: `Create a ${count}-slide world-class professional presentation in ${lang} about:\n${params.prompt}${sourceBlock}`,
    config: {
      systemInstruction:
        'You are the SmartOffice+ AI Presentation Designer. Generate editable slides with balanced visual storytelling and zero overcrowded slides. Mix layouts deliberately from: "title" (slide 1), "section", "kpi" (include 3-4 kpis), "two-col", "split-image", "big-type", "timeline", "process", "map", "chart" (set chartType from column/bar/line/area/pie/doughnut/scatter/waterfall/funnel/radar/geo/financial + realistic numeric labels/values), "table" (header + rows), "quote", and "closing". Choose recommendedPresetId from: smartoffice-signature, midnight-technology, royal-blue-corporate, black-gold-executive, academic-white, scientific-blue, modern-gradient, minimalist-editorial, economic-intelligence, gis-spatial-intelligence, startup-innovation, luxury-business, creative-studio, global-conference, future-vision. Include speaker notes on every slide. Set direction to "rtl" if Arabic.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          recommendedPresetId: { type: Type.STRING },
          recommendedFontPair: { type: Type.STRING },
          direction: { type: Type.STRING },
          slides: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                layout: { type: Type.STRING },
                kicker: { type: Type.STRING },
                title: { type: Type.STRING },
                subtitle: { type: Type.STRING },
                bullets: { type: Type.ARRAY, items: { type: Type.STRING } },
                rightBullets: { type: Type.ARRAY, items: { type: Type.STRING } },
                quote: { type: Type.STRING },
                author: { type: Type.STRING },
                kpis: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      label: { type: Type.STRING },
                      value: { type: Type.STRING },
                      delta: { type: Type.STRING },
                    },
                  },
                },
                tableRows: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                  },
                },
                chartType: { type: Type.STRING },
                chartTitle: { type: Type.STRING },
                chartLabels: { type: Type.ARRAY, items: { type: Type.STRING } },
                chartValues: { type: Type.ARRAY, items: { type: Type.NUMBER } },
                diagramKind: { type: Type.STRING },
                diagramLabels: { type: Type.ARRAY, items: { type: Type.STRING } },
                notes: { type: Type.STRING },
              },
              required: ['layout', 'title', 'notes'],
            },
          },
        },
        required: ['title', 'direction', 'slides'],
      },
    },
  });

  recordUsage(model, 'generate_pptx', response.usageMetadata);
  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    title: string;
    recommendedPresetId?: string;
    recommendedFontPair?: string;
    direction: string;
    slides: Array<{
      layout: string;
      kicker?: string;
      title: string;
      subtitle?: string;
      bullets?: string[];
      rightBullets?: string[];
      quote?: string;
      author?: string;
      kpis?: Array<{ label: string; value: string; delta?: string }>;
      tableRows?: string[][];
      chartType?: string;
      chartTitle?: string;
      chartLabels?: string[];
      chartValues?: number[];
      diagramKind?: string;
      diagramLabels?: string[];
      notes: string;
    }>;
  };

  const validLayouts: SlideLayoutType[] = [
    'title', 'section', 'bullets', 'two-col', 'split-image', 'full-bleed', 'big-type',
    'editorial', 'grid', 'timeline', 'kpi', 'process', 'map', 'infographic', 'gallery',
    'chart', 'table', 'quote', 'closing',
  ];

  const slides: SlideItem[] = (parsed.slides || []).map((s, idx) => ({
    id: `slide-${Date.now()}-${idx}`,
    layout: (validLayouts.includes(s.layout as SlideLayoutType)
      ? s.layout
      : idx === 0
      ? 'title'
      : 'bullets') as SlideLayoutType,
    kicker: s.kicker,
    title: s.title,
    subtitle: s.subtitle,
    bullets: s.bullets,
    rightBullets: s.rightBullets,
    quote: s.quote,
    author: s.author,
    kpis: s.kpis,
    tableData: s.tableRows,
    chartData:
      s.chartLabels?.length && s.chartValues?.length
        ? {
            title: s.chartTitle || s.title,
            seriesName: 'Value',
            chartType: (s.chartType as NonNullable<SlideItem['chartData']>['chartType']) || 'column',
            labels: s.chartLabels,
            values: s.chartValues,
          }
        : undefined,
    elements:
      s.diagramLabels?.length
        ? [
            {
              id: `el-diag-${Date.now()}-${idx}`,
              kind: 'diagram',
              diagramKind: (s.diagramKind as 'flowchart' | 'orgchart' | 'mindmap' | 'timeline' | 'process' | 'gis') || 'process',
              x: 52,
              y: 26,
              w: 42,
              h: 58,
              fillColor: '#1677FF',
              textColor: '#FFFFFF',
              diagramNodes: s.diagramLabels.slice(0, 5).map((lbl, nIdx) => ({
                id: `dn-${idx}-${nIdx}`,
                label: lbl,
                parentId: nIdx > 0 ? `dn-${idx}-${nIdx - 1}` : undefined,
                color: ['#1677FF', '#773BFF', '#16C8F4', '#10B981', '#F5B942'][nIdx % 5],
              })),
            },
          ]
        : undefined,
    transition: 'fade',
    notes: s.notes || '',
  }));

  return {
    title: parsed.title || 'AI Generated Presentation',
    recommendedPresetId: params.preferredPresetId || parsed.recommendedPresetId || 'smartoffice-signature',
    recommendedFontPair: parsed.recommendedFontPair || 'Plus Jakarta Sans + Source Serif 4',
    direction: parsed.direction === 'rtl' ? 'rtl' : 'ltr',
    slides,
  };
}

export async function generateSlideDesignConcepts(params: {
  deckTitle: string;
  deckSummary: string;
  goalStyle?: string;
  model?: string;
}): Promise<{
  concepts: Array<{
    name: string;
    presetId: string;
    rationale: string;
    typographyPairing: string;
    accentHex: string;
    recommendedLayouts: string[];
  }>;
}> {
  const ai = getClient();
  const model = resolveModel(params.model);

  const response = await generateWithFallback(ai, params.model, 'slides_design', {

    contents: `Propose 3 distinct visual design concepts for this presentation:\nTitle: ${params.deckTitle}\nTarget Style / Audience: ${params.goalStyle || 'Executive & Analytical'}\nContent Summary:\n${params.deckSummary.slice(0, 6000)}`,
    config: {
      systemInstruction:
        'Return exactly 3 contrasting presentation design concepts. Choose each presetId from: smartoffice-signature, midnight-technology, royal-blue-corporate, black-gold-executive, academic-white, scientific-blue, modern-gradient, minimalist-editorial, economic-intelligence, gis-spatial-intelligence, startup-innovation, luxury-business, creative-studio, global-conference, future-vision.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          concepts: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                name: { type: Type.STRING },
                presetId: { type: Type.STRING },
                rationale: { type: Type.STRING },
                typographyPairing: { type: Type.STRING },
                accentHex: { type: Type.STRING },
                recommendedLayouts: { type: Type.ARRAY, items: { type: Type.STRING } },
              },
              required: ['name', 'presetId', 'rationale', 'typographyPairing', 'accentHex', 'recommendedLayouts'],
            },
          },
        },
        required: ['concepts'],
      },
    },
  });

  recordUsage(model, 'pptx_concepts', response.usageMetadata);
  return JSON.parse((response.text ?? '{"concepts":[]}').trim());
}

export async function redesignPresentationDeck(params: {
  deck: PptxContent;
  targetStyle: string;
  presetId: string;
  preserveContent: boolean;
  model?: string;
}): Promise<{
  summary: string;
  presetId: string;
  slides: SlideItem[];
}> {
  const ai = getClient();
  const model = resolveModel(params.model);
  const compactSlides = params.deck.slides.map((s, i) => ({
    index: i,
    layout: s.layout,
    title: s.title,
    subtitle: s.subtitle,
    bullets: s.bullets,
    rightBullets: s.rightBullets,
    quote: s.quote,
    kpis: s.kpis,
    hasChart: Boolean(s.chartData),
    hasTable: Boolean(s.tableData?.length),
  }));

  const response = await generateWithFallback(ai, params.model, 'slides_design', {

    contents: `Redesign the slide layouts and visual structure for this deck in the style "${params.targetStyle}" (preset: ${params.presetId}).\nStrict rule: ${
      params.preserveContent
        ? 'PRESERVE EVERY ORIGINAL TITLE, FACT, NUMBER, BULLET MEANING, AND DATA POINT VERBATIM — only optimize layout types, balance dense bullets into two-col/process/kpi/timeline where helpful, and refine phrasing clarity without altering facts.'
        : 'Modernize layouts and sharpen executive copy while retaining core data.'
    }\n\nExisting Slides:\n${JSON.stringify(compactSlides)}`,
    config: {
      systemInstruction:
        'Return redesigned layout assignments and balanced slide structure matching input slide count or cleanly splitting overcrowded slides. Keep chartData and tableData intact by returning them or preserving index order.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          summary: { type: Type.STRING },
          slides: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                sourceIndex: { type: Type.INTEGER },
                layout: { type: Type.STRING },
                kicker: { type: Type.STRING },
                title: { type: Type.STRING },
                subtitle: { type: Type.STRING },
                bullets: { type: Type.ARRAY, items: { type: Type.STRING } },
                rightBullets: { type: Type.ARRAY, items: { type: Type.STRING } },
              },
              required: ['sourceIndex', 'layout', 'title'],
            },
          },
        },
        required: ['summary', 'slides'],
      },
    },
  });

  recordUsage(model, 'pptx_redesign', response.usageMetadata);
  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    summary: string;
    slides: Array<{
      sourceIndex: number;
      layout: string;
      kicker?: string;
      title: string;
      subtitle?: string;
      bullets?: string[];
      rightBullets?: string[];
    }>;
  };

  const validLayouts: SlideLayoutType[] = [
    'title', 'section', 'bullets', 'two-col', 'split-image', 'full-bleed', 'big-type',
    'editorial', 'grid', 'timeline', 'kpi', 'process', 'map', 'infographic', 'gallery',
    'chart', 'table', 'quote', 'closing',
  ];

  const redesigned: SlideItem[] = (parsed.slides || []).map((item, idx) => {
    const orig = params.deck.slides[item.sourceIndex] || params.deck.slides[idx] || params.deck.slides[0];
    return {
      ...orig,
      id: `slide-re-${Date.now()}-${idx}`,
      layout: (validLayouts.includes(item.layout as SlideLayoutType) ? item.layout : orig.layout) as SlideLayoutType,
      kicker: item.kicker ?? orig.kicker,
      title: params.preserveContent ? orig.title : item.title || orig.title,
      subtitle: params.preserveContent ? orig.subtitle : item.subtitle ?? orig.subtitle,
      bullets: params.preserveContent ? orig.bullets : item.bullets ?? orig.bullets,
      rightBullets: params.preserveContent ? orig.rightBullets : item.rightBullets ?? orig.rightBullets,
    };
  });

  return {
    summary: parsed.summary || `Applied ${params.targetStyle} design structure`,
    presetId: params.presetId,
    slides: redesigned.length ? redesigned : params.deck.slides,
  };
}

export async function regenerateSingleSlide(params: {
  slide: SlideItem;
  instruction: string;
  action: 'regenerate' | 'paragraph_to_diagram' | 'generate_svg_illustration' | 'balance_layout';
  model?: string;
}): Promise<{ slide: SlideItem; summary: string }> {
  const ai = getClient();
  const model = resolveModel(params.model);

  if (params.action === 'generate_svg_illustration') {
    const response = await generateWithFallback(ai, params.model, 'slides_single', {

      contents: `Generate a clean, geometric, presentation-ready vector SVG illustration (viewBox="0 0 320 220") representing this slide:\nTitle: ${params.slide.title}\nContext: ${params.slide.subtitle || ''} ${(params.slide.bullets || []).join('; ')}\nExtra prompt: ${params.instruction}`,
      config: {
        systemInstruction:
          'Return valid, clean <svg viewBox="0 0 320 220" xmlns="http://www.w3.org/2000/svg"> markup using flat geometric shapes, gradients, and crisp lines (#1677FF, #16C8F4, #773BFF, #F5B942). No <script> tags or external URLs.',
        responseMimeType: 'application/json',
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            svgCode: { type: Type.STRING },
            summary: { type: Type.STRING },
          },
          required: ['svgCode', 'summary'],
        },
      },
    });
    recordUsage(model, 'pptx_svg_illustration', response.usageMetadata);
    const parsed = JSON.parse((response.text ?? '{}').trim()) as { svgCode: string; summary: string };
    const safeSvg = (parsed.svgCode || '').replace(/<script[\s\S]*?<\/script>/gi, '');
    return {
      summary: parsed.summary || 'Generated custom SVG illustration',
      slide: {
        ...params.slide,
        layout: params.slide.layout === 'bullets' ? 'split-image' : params.slide.layout,
        elements: [
          ...(params.slide.elements || []),
          {
            id: `el-svg-${Date.now()}`,
            kind: 'svg',
            x: 54,
            y: 26,
            w: 40,
            h: 56,
            svgCode: safeSvg,
          },
        ],
      },
    };
  }

  const response = await generateWithFallback(ai, params.model, 'slides_single', {

    contents: `Action: ${params.action}\nInstruction: ${params.instruction}\nCurrent Slide JSON:\n${JSON.stringify(params.slide)}`,
    config: {
      systemInstruction:
        params.action === 'paragraph_to_diagram'
          ? 'Convert the slide text/bullets into a clear editable smart diagram. Populate diagramKind (flowchart/orgchart/mindmap/timeline/process/gis) and 3-5 concise diagramNodes.'
          : 'Improve this single slide without altering the rest of the deck. Keep facts grounded, pick an optimal layout, and balance text density cleanly.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          summary: { type: Type.STRING },
          layout: { type: Type.STRING },
          kicker: { type: Type.STRING },
          title: { type: Type.STRING },
          subtitle: { type: Type.STRING },
          bullets: { type: Type.ARRAY, items: { type: Type.STRING } },
          rightBullets: { type: Type.ARRAY, items: { type: Type.STRING } },
          diagramKind: { type: Type.STRING },
          diagramNodes: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                id: { type: Type.STRING },
                label: { type: Type.STRING },
                sub: { type: Type.STRING },
                color: { type: Type.STRING },
              },
            },
          },
          notes: { type: Type.STRING },
        },
        required: ['summary', 'layout', 'title'],
      },
    },
  });

  recordUsage(model, 'pptx_single_slide', response.usageMetadata);
  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    summary: string;
    layout: string;
    kicker?: string;
    title: string;
    subtitle?: string;
    bullets?: string[];
    rightBullets?: string[];
    diagramKind?: string;
    diagramNodes?: Array<{ id: string; label: string; sub?: string; color?: string }>;
    notes?: string;
  };

  const nextSlide: SlideItem = {
    ...params.slide,
    layout: (parsed.layout as SlideLayoutType) || params.slide.layout,
    kicker: parsed.kicker ?? params.slide.kicker,
    title: parsed.title || params.slide.title,
    subtitle: parsed.subtitle ?? params.slide.subtitle,
    bullets: parsed.bullets ?? params.slide.bullets,
    rightBullets: parsed.rightBullets ?? params.slide.rightBullets,
    notes: parsed.notes ?? params.slide.notes,
  };

  if (parsed.diagramNodes?.length) {
    nextSlide.layout = 'split-image';
    nextSlide.elements = [
      ...(params.slide.elements || []).filter((e) => e.kind !== 'diagram'),
      {
        id: `el-diag-${Date.now()}`,
        kind: 'diagram',
        diagramKind: (parsed.diagramKind as 'flowchart' | 'orgchart' | 'mindmap' | 'timeline' | 'process' | 'gis') || 'process',
        x: 52,
        y: 25,
        w: 42,
        h: 60,
        diagramNodes: parsed.diagramNodes.map((n, i) => ({
          id: n.id || `dn-${i}`,
          label: n.label,
          sub: n.sub,
          parentId: i > 0 ? parsed.diagramNodes![i - 1].id || `dn-${i - 1}` : undefined,
          color: n.color || ['#1677FF', '#773BFF', '#16C8F4', '#10B981', '#F5B942'][i % 5],
        })),
      },
    ];
  }

  return { slide: nextSlide, summary: parsed.summary || 'Slide updated' };
}

export async function performImageOcr(params: {
  imageBase64: string;
  language?: string;
  model?: string;
}): Promise<{ text: string; detectedLanguage: string }> {
  const ai = getClient();
  const model = resolveModel(params.model);
  const cleanBase64 = params.imageBase64.replace(/^data:image\/[a-zA-Z]+;base64,/, '');
  const langHint = params.language || 'Arabic, French, and English';

  const response = await generateWithFallback(ai, params.model, 'pdf_ocr', {

    contents: {
      parts: [
        {
          inlineData: {
            mimeType: 'image/png',
            data: cleanBase64,
          },
        },
        {
          text: `Perform exact optical character recognition (OCR) on this scanned document page. Primary expected languages: ${langHint}. Preserve headings, paragraphs, bullet lists, and Markdown tables where tables appear. Return JSON.`,
        },
      ],
    },
    config: {
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          text: { type: Type.STRING },
          detectedLanguage: { type: Type.STRING },
        },
        required: ['text', 'detectedLanguage'],
      },
    },
  });

  recordUsage(model, 'pdf_ocr', response.usageMetadata);
  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    text: string;
    detectedLanguage: string;
  };
  return {
    text: parsed.text || '',
    detectedLanguage: parsed.detectedLanguage || 'Unknown',
  };
}

export async function compareDocumentsText(params: {
  docATitle: string;
  docAText: string;
  docBTitle: string;
  docBText: string;
  model?: string;
}): Promise<{ summary: string; keyDifferences: string[] }> {
  const ai = getClient();
  const model = resolveModel(params.model);

  const response = await generateWithFallback(ai, params.model, 'writer_compare', {

    contents: `Compare these two documents thoroughly:\n\n[DOCUMENT A: ${params.docATitle}]\n${params.docAText.slice(0, 12000)}\n\n[DOCUMENT B: ${params.docBTitle}]\n${params.docBText.slice(0, 12000)}`,
    config: {
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          summary: { type: Type.STRING },
          keyDifferences: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: ['summary', 'keyDifferences'],
      },
    },
  });

  recordUsage(model, 'docx_compare', response.usageMetadata);
  return JSON.parse((response.text ?? '{}').trim()) as {
    summary: string;
    keyDifferences: string[];
  };
}

// ---------- Enterprise AI Endpoints: SQL, Research, Tasks, Knowledge RAG, BI ----------

export async function generateSqlFromPrompt(params: {
  prompt: string;
  schemaSummary: string;
  target: 'workspace_ro' | 'sandbox_rw';
  model?: string;
}): Promise<{ sql: string; explanation: string }> {
  const ai = getClient();
  const model = resolveModel(params.model);
  const rwRule =
    params.target === 'workspace_ro'
      ? 'This target is READ-ONLY. Generate ONLY SELECT / WITH / PRAGMA queries.'
      : 'This target is a full READ/WRITE SQLite sandbox.';

  const response = await generateWithFallback(ai, params.model, 'sql_generate', {

    contents: `SQLite Schema:\n${params.schemaSummary}\n\nRequest:\n${params.prompt}`,
    config: {
      systemInstruction: `Convert natural language into valid SQLite SQL. ${rwRule} Return JSON with "sql" and "explanation".`,
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          sql: { type: Type.STRING },
          explanation: { type: Type.STRING },
        },
        required: ['sql', 'explanation'],
      },
    },
  });
  recordUsage(model, 'ai_sql', response.usageMetadata);
  return JSON.parse((response.text ?? '{}').trim()) as { sql: string; explanation: string };
}

export async function synthesizeResearchLiterature(params: {
  topic: string;
  referencesText: string;
  workspaceDocsText: string;
  model?: string;
}): Promise<{ synthesisHtml: string; researchGaps: string[]; hypotheses: string[] }> {
  const ai = getClient();
  const model = resolveModel(params.model);

  const response = await generateWithFallback(ai, params.model, 'research_synthesis', {

    contents: `Research Topic / Question:\n${params.topic}\n\nVerified Reference Library:\n${params.referencesText}\n\nWorkspace PDFs & Docs:\n${params.workspaceDocsText.slice(0, 10000)}`,
    config: {
      systemInstruction:
        'You are an academic research synthesis assistant. Cite ONLY the provided verified reference citation keys (e.g., [Brynjolfsson2025]) and workspace documents. NEVER invent or fabricate citations, DOIs, or statistics. Clearly distinguish verified source statements from analytical synthesis. Return clean HTML for synthesisHtml.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          synthesisHtml: { type: Type.STRING },
          researchGaps: { type: Type.ARRAY, items: { type: Type.STRING } },
          hypotheses: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: ['synthesisHtml', 'researchGaps', 'hypotheses'],
      },
    },
  });
  recordUsage(model, 'research_synthesis', response.usageMetadata);
  return JSON.parse((response.text ?? '{}').trim()) as {
    synthesisHtml: string;
    researchGaps: string[];
    hypotheses: string[];
  };
}

export async function extractTasksFromMeetingNotes(params: {
  notes: string;
  model?: string;
}): Promise<{ summary: string; tasks: Array<{ title: string; description: string; priority: 'low' | 'medium' | 'high'; dueDate: string }> }> {
  const ai = getClient();
  const model = resolveModel(params.model);

  const response = await generateWithFallback(ai, params.model, 'meeting_tasks', {

    contents: `Meeting Notes:\n${params.notes}`,
    config: {
      systemInstruction: 'Summarize the meeting concisely and extract concrete, assignable action items with priority (low|medium|high) and ISO date if mentioned.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          summary: { type: Type.STRING },
          tasks: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                title: { type: Type.STRING },
                description: { type: Type.STRING },
                priority: { type: Type.STRING },
                dueDate: { type: Type.STRING },
              },
              required: ['title', 'description', 'priority', 'dueDate'],
            },
          },
        },
        required: ['summary', 'tasks'],
      },
    },
  });
  recordUsage(model, 'extract_tasks', response.usageMetadata);
  return JSON.parse((response.text ?? '{}').trim()) as {
    summary: string;
    tasks: Array<{ title: string; description: string; priority: 'low' | 'medium' | 'high'; dueDate: string }>;
  };
}

export async function answerKnowledgeRag(params: {
  question: string;
  chunks: Array<{ docId: string; title: string; type: string; chunk: string }>;
  model?: string;
  offlineOnly?: boolean;
}): Promise<{ answer: string; citations: Array<{ docId: string; title: string; quote: string }>; offlineMode: boolean }> {
  if (params.offlineOnly) {
    const top = params.chunks.slice(0, 3);
    const answer = top.length
      ? `Offline SQLite FTS5 & chunk retrieval matched ${params.chunks.length} relevant excerpt(s) across ${new Set(top.map((c) => c.title)).size} document(s):\n\n` +
        top.map((c, idx) => `${idx + 1}. From "${c.title}": "${c.chunk.slice(0, 220)}..."`).join('\n\n')
      : 'Offline SQLite retrieval found no matching document chunks for this query.';
    return {
      answer,
      citations: top.map((c) => ({
        docId: c.docId,
        title: c.title,
        quote: c.chunk.slice(0, 180),
      })),
      offlineMode: true,
    };
  }

  const ai = getClient();
  const model = resolveModel(params.model);

  const formattedChunks = params.chunks
    .map((c, idx) => `[Chunk ${idx + 1} | ID: ${c.docId} | File: ${c.title} (${c.type})]\n${c.chunk}`)
    .join('\n\n---\n\n');

  const response = await generateWithFallback(ai, params.model, 'rag_qa', {

    contents: `Question:\n${params.question}\n\nRetrieved Workspace Chunks:\n${formattedChunks}`,
    config: {
      systemInstruction:
        'Answer strictly using the retrieved chunks. If the chunks do not contain the answer, state what is missing. Always return exact source citations referencing the provided docId and title.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          answer: { type: Type.STRING },
          citations: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                docId: { type: Type.STRING },
                title: { type: Type.STRING },
                quote: { type: Type.STRING },
              },
              required: ['docId', 'title', 'quote'],
            },
          },
        },
        required: ['answer', 'citations'],
      },
    },
  });
  recordUsage(model, 'knowledge_rag', response.usageMetadata);
  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    answer: string;
    citations: Array<{ docId: string; title: string; quote: string }>;
  };
  return { ...parsed, offlineMode: false };
}

export async function generateBiBriefing(params: {
  kpiSummary: string;
  model?: string;
}): Promise<{ executiveBrief: string; anomalies: string[]; recommendations: string[] }> {
  const ai = getClient();
  const model = resolveModel(params.model);

  const response = await generateWithFallback(ai, params.model, 'bi_briefing', {

    contents: `Computed BI Metrics & Series:\n${params.kpiSummary}`,
    config: {
      systemInstruction:
        'Provide an executive Business Intelligence briefing grounded strictly in the provided calculated KPIs. Identify notable variances or anomalies and give 3 actionable management recommendations.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          executiveBrief: { type: Type.STRING },
          anomalies: { type: Type.ARRAY, items: { type: Type.STRING } },
          recommendations: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: ['executiveBrief', 'anomalies', 'recommendations'],
      },
    },
  });
  recordUsage(model, 'bi_briefing', response.usageMetadata);
  return JSON.parse((response.text ?? '{}').trim()) as {
    executiveBrief: string;
    anomalies: string[];
    recommendations: string[];
  };
}

