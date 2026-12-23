import { GoogleGenAI } from '@google/genai';
import { runWithFreeModelFallback, resolvePrimaryFreeModel, type AiTaskKey } from './aiModelRegistry.ts';

export type PdfAgentStatus = 'Implemented' | 'Experimental' | 'Planned';

export type PdfAgentCategory =
  | 'Analysis'
  | 'Editing'
  | 'Conversion'
  | 'Creation'
  | 'Design'
  | 'Visuals'
  | 'Security & Forms'
  | 'Quality & Export';

export interface SmartPdfAgentDef {
  id: string;
  index: number;
  name: string;
  arabicName: string;
  category: PdfAgentCategory;
  status: PdfAgentStatus;
  engine: string;
  description: string;
  actionType: 'ai_text' | 'ai_json_tables' | 'ai_json_mindmap' | 'ai_json_chart' | 'ai_json_diagram' | 'ai_doc_blueprint' | 'tool_redirect';
  targetTab?: 'home' | 'edit' | 'organize' | 'forms' | 'convert' | 'agents' | 'visuals' | 'ocr';
  samplePrompt: string;
}

export const SMART_PDF_AGENTS: SmartPdfAgentDef[] = [
  {
    id: 'pdf-reader',
    index: 1,
    name: 'PDF Reader Agent',
    arabicName: 'وكيل قراءة وتحليل المستندات',
    category: 'Analysis',
    status: 'Implemented',
    engine: 'pdfjs-dist + Gemini Interactions',
    description: 'Deep document reading, structural overview, key facts, entities, and Q&A over extracted PDF text.',
    actionType: 'ai_text',
    samplePrompt: 'Analyze this document and list its core thesis, sections, key figures, dates, and entities.',
  },
  {
    id: 'pdf-editor',
    index: 2,
    name: 'PDF Editor Agent',
    arabicName: 'وكيل تحرير النصوص والعناصر',
    category: 'Editing',
    status: 'Implemented',
    engine: 'pdf-lib + RTL Canvas Engine',
    description: 'Rewrites, polishes, and prepares text replacements, stamps, callouts, and annotations ready to embed on pages.',
    actionType: 'ai_text',
    targetTab: 'edit',
    samplePrompt: 'Draft a concise executive correction note or improved paragraph to place on the active page.',
  },
  {
    id: 'pdf-conversion',
    index: 3,
    name: 'PDF Conversion Agent',
    arabicName: 'وكيل التحويل بين الصيغ',
    category: 'Conversion',
    status: 'Implemented',
    engine: 'pdf-lib / docx / xlsx / pptxgenjs / mammoth',
    description: 'Plans optimal format conversion fidelity (PDF ↔ DOCX, XLSX, PPTX, CSV, TXT, RTF, HTML, MD, JSON, XML, SVG, PNG/JPG/WEBP).',
    actionType: 'ai_text',
    targetTab: 'convert',
    samplePrompt: 'Recommend the best conversion format and settings to preserve tables, RTL Arabic text, and layout.',
  },
  {
    id: 'pdf-creation',
    index: 4,
    name: 'PDF Creation Agent',
    arabicName: 'وكيل إنشاء ملفات PDF',
    category: 'Creation',
    status: 'Implemented',
    engine: 'Gemini Blueprint + RTL HTML/Canvas PDF Builder',
    description: 'Creates complete multi-page structured PDF documents from a natural-language brief with cover, TOC, tables, and charts.',
    actionType: 'ai_doc_blueprint',
    samplePrompt: 'Generate a professional 5-section economic briefing on renewable energy investment in North Africa.',
  },
  {
    id: 'pdf-design',
    index: 5,
    name: 'PDF Design Agent',
    arabicName: 'وكيل تحسين التصميم والتنسيق',
    category: 'Design',
    status: 'Implemented',
    engine: 'Gemini Design Critic + Typography System',
    description: 'Audits hierarchy, whitespace, margins, headers/footers, color contrast, RTL alignment, and cover composition.',
    actionType: 'ai_text',
    targetTab: 'edit',
    samplePrompt: 'Propose typography pairing, margin scale, color palette, and layout upgrades for this document.',
  },
  {
    id: 'pdf-image',
    index: 6,
    name: 'PDF Image Agent',
    arabicName: 'وكيل توليد الصور والرسوم الفنية وإدراجها',
    category: 'Visuals',
    status: 'Implemented',
    engine: 'Procedural SVG Cover & Graphic Studio + Image Embed',
    description: 'Generates editable SVG covers, geometric patterns, frames, icons, and prepares art-direction prompts (paid raster image models require separate billing setup).',
    actionType: 'tool_redirect',
    targetTab: 'visuals',
    samplePrompt: 'Open Visual Lab to generate custom SVG covers, patterns, dividers, or insert local PNG/JPG/WEBP artwork.',
  },
  {
    id: 'pdf-ocr',
    index: 7,
    name: 'PDF OCR Agent',
    arabicName: 'وكيل التعرف الضوئي على النصوص',
    category: 'Analysis',
    status: 'Implemented',
    engine: 'POST /api/ai/pdf/ocr (Multilingual AR/FR/EN)',
    description: 'Extracts text from scanned PDF pages and images in Arabic, French, and English with searchable layer embedding.',
    actionType: 'tool_redirect',
    targetTab: 'ocr',
    samplePrompt: 'Run multilingual OCR on the active scanned page and build a searchable text copy.',
  },
  {
    id: 'pdf-translation',
    index: 8,
    name: 'PDF Translation Agent',
    arabicName: 'وكيل ترجمة المستندات',
    category: 'Analysis',
    status: 'Implemented',
    engine: 'Gemini Multilingual Translation',
    description: 'Translates document text accurately across Arabic (RTL), English, and French while preserving headings, terminology, and numbers.',
    actionType: 'ai_text',
    samplePrompt: 'Translate the document text into formal Modern Standard Arabic preserving all numbers, headings, and tables.',
  },
  {
    id: 'pdf-summarization',
    index: 9,
    name: 'PDF Summarization Agent',
    arabicName: 'وكيل تلخيص المستندات',
    category: 'Analysis',
    status: 'Implemented',
    engine: 'Gemini Summarizer',
    description: 'Produces executive summaries, bullet takeaways, action items, and bilingual abstracts from lengthy PDFs.',
    actionType: 'ai_text',
    samplePrompt: 'Produce a crisp executive summary, 5 key findings, and actionable recommendations.',
  },
  {
    id: 'pdf-tables',
    index: 10,
    name: 'PDF Tables Agent',
    arabicName: 'وكيل استخراج وإنشاء الجداول',
    category: 'Analysis',
    status: 'Implemented',
    engine: 'Gemini Structured JSON Table Extractor + SheetJS',
    description: 'Extracts structured tables from raw PDF text into clean JSON ready to export as CSV, XLSX, or Smart Sheets.',
    actionType: 'ai_json_tables',
    samplePrompt: 'Extract every numeric or structured table from this document into clean columns and rows.',
  },
  {
    id: 'pdf-charts',
    index: 11,
    name: 'PDF Charts Agent',
    arabicName: 'وكيل إنشاء المنحنيات والرسوم البيانية',
    category: 'Visuals',
    status: 'Implemented',
    engine: 'Gemini Chart Spec + Interactive SVG Chart Engine',
    description: 'Identifies quantitative series in the PDF and outputs ready-to-render chart data for column, line, pie, bar, radar, and scatter charts.',
    actionType: 'ai_json_chart',
    targetTab: 'visuals',
    samplePrompt: 'Extract key numeric metrics from this document into a chart specification (bar, line, or pie).',
  },
  {
    id: 'pdf-diagrams',
    index: 12,
    name: 'PDF Diagrams Agent',
    arabicName: 'وكيل إنشاء المخططات والرسوم التوضيحية',
    category: 'Visuals',
    status: 'Implemented',
    engine: 'Gemini Flow Spec + Editable SVG Diagram Engine',
    description: 'Converts textual processes, policies, or architectures into flowcharts, timelines, org charts, and process diagrams.',
    actionType: 'ai_json_diagram',
    targetTab: 'visuals',
    samplePrompt: 'Convert the main workflow or argument in this document into a 6-step process diagram.',
  },
  {
    id: 'pdf-mindmap',
    index: 13,
    name: 'PDF Mind Map Agent',
    arabicName: 'وكيل إنشاء الخرائط الذهنية',
    category: 'Visuals',
    status: 'Implemented',
    engine: 'Gemini Hierarchy + Radial/Tree Mind Map Engine',
    description: 'Transforms any document or topic into a structured editable hierarchical or radial Mind Map embeddable in PDF.',
    actionType: 'ai_json_mindmap',
    targetTab: 'visuals',
    samplePrompt: 'Build a hierarchical Mind Map summarizing the core topic, main branches, and sub-points.',
  },
  {
    id: 'pdf-infographics',
    index: 14,
    name: 'PDF Infographics Agent',
    arabicName: 'وكيل تصميم الإنفوغرافيك',
    category: 'Design',
    status: 'Implemented',
    engine: 'Gemini Infographic Blueprint + Visual Lab',
    description: 'Structures KPI highlights, visual hierarchy, callouts, icons, and narrative sections for one-page PDF infographics.',
    actionType: 'ai_text',
    targetTab: 'visuals',
    samplePrompt: 'Design a one-page vertical infographic layout with 4 hero KPIs, 3 key takeaways, and visual section copy.',
  },
  {
    id: 'pdf-formatting',
    index: 15,
    name: 'PDF Formatting Agent',
    arabicName: 'وكيل تنسيق الصفحات والخطوط',
    category: 'Design',
    status: 'Implemented',
    engine: 'pdf-lib Page Resizer + Headers/Footers/Borders',
    description: 'Recommends standardized page sizing (A4/A3/A5/Letter), margins, running headers/footers, pagination, and RTL typography.',
    actionType: 'ai_text',
    targetTab: 'organize',
    samplePrompt: 'Suggest standardized page formatting, header/footer labels, and numbering rules for publication.',
  },
  {
    id: 'pdf-repair',
    index: 16,
    name: 'PDF Repair Agent',
    arabicName: 'وكيل إصلاح الملفات التالفة',
    category: 'Quality & Export',
    status: 'Experimental',
    engine: 'pdf-lib Tolerant Reload & Stream Rebuild',
    description: 'Attempts to recover damaged cross-reference tables or malformed objects by reloading with tolerant parsing and re-serializing.',
    actionType: 'tool_redirect',
    targetTab: 'organize',
    samplePrompt: 'Use the Repair PDF button in the top bar or Organize tab to rebuild xref and object streams.',
  },
  {
    id: 'pdf-compression',
    index: 17,
    name: 'PDF Compression Agent',
    arabicName: 'وكيل ضغط الملفات وتحسين الحجم',
    category: 'Quality & Export',
    status: 'Implemented',
    engine: 'Object Stream Packing + JPEG Raster Downsampling',
    description: 'Reduces file size via object streams or multi-level JPEG page optimization (Low / Medium / High / Print).',
    actionType: 'tool_redirect',
    targetTab: 'organize',
    samplePrompt: 'Use the Compress tool to compare stream-only vs raster JPEG compression ratios.',
  },
  {
    id: 'pdf-security',
    index: 18,
    name: 'PDF Security Agent',
    arabicName: 'وكيل حماية وتشفير الملفات',
    category: 'Security & Forms',
    status: 'Experimental',
    engine: 'Flattened Redaction (Live) • AES-256 / PKI (Planned Native)',
    description: 'Performs permanent flattened redaction and metadata sanitization today; cryptographic AES-256 password encryption and PKI signatures require the native Rust lopdf engine.',
    actionType: 'ai_text',
    targetTab: 'forms',
    samplePrompt: 'Audit this document text for sensitive personal, financial, or confidential data that should be redacted.',
  },
  {
    id: 'pdf-forms',
    index: 19,
    name: 'PDF Forms Agent',
    arabicName: 'وكيل إنشاء وتعبئة النماذج التفاعلية',
    category: 'Security & Forms',
    status: 'Implemented',
    engine: 'pdf-lib AcroForm Engine',
    description: 'Designs and manages real interactive AcroForm fields (Text, CheckBox, Dropdown, Radio) with fill, flatten, and JSON/CSV/XLSX export.',
    actionType: 'ai_text',
    targetTab: 'forms',
    samplePrompt: 'Propose an interactive form schema (field names, types, options, validation) based on this document.',
  },
  {
    id: 'pdf-accessibility',
    index: 20,
    name: 'PDF Accessibility Agent',
    arabicName: 'وكيل تحسين إمكانية الوصول',
    category: 'Quality & Export',
    status: 'Implemented',
    engine: 'WCAG / Metadata / Reading-Order Audit',
    description: 'Checks document title, language, headings, alt-text suggestions, reading order, and RTL tagging readiness.',
    actionType: 'ai_text',
    samplePrompt: 'Run an accessibility review and generate concise alt-text descriptions and reading-order fixes.',
  },
  {
    id: 'pdf-qc',
    index: 21,
    name: 'PDF Quality Control Agent',
    arabicName: 'وكيل مراجعة جودة المستندات',
    category: 'Quality & Export',
    status: 'Implemented',
    engine: 'Local QC Auditor + Gemini Proofreader',
    description: 'Proofreads spelling, grammar, consistency, numeric integrity, blank/duplicate pages, and publication readiness.',
    actionType: 'ai_text',
    samplePrompt: 'Perform a rigorous proofreading and factual consistency check across the document.',
  },
  {
    id: 'pdf-export',
    index: 22,
    name: 'PDF Export Agent',
    arabicName: 'وكيل التصدير بجميع الصيغ',
    category: 'Conversion',
    status: 'Implemented',
    engine: 'Unified Export Center + SmartOffice+ Handoff',
    description: 'Recommends optimal export targets (PDF, DOCX, XLSX, PPTX, HTML, MD, CSV, JSON, PNG ZIP) and cross-app handoffs.',
    actionType: 'tool_redirect',
    targetTab: 'convert',
    samplePrompt: 'Open Convert & Export Hub to batch export pages or convert into SmartOffice+ formats.',
  },
  {
    id: 'pdf-import',
    index: 23,
    name: 'PDF Import Agent',
    arabicName: 'وكيل استيراد مختلف أنواع الملفات',
    category: 'Conversion',
    status: 'Implemented',
    engine: 'Unified Multi-Format Importer',
    description: 'Ingests PDF, Images, SVG, DOCX, XLSX, PPTX, CSV, TXT, MD, HTML, JSON, XML directly into PDF documents.',
    actionType: 'tool_redirect',
    targetTab: 'convert',
    samplePrompt: 'Open Convert & Export Hub to merge or convert external files into PDF.',
  },
  {
    id: 'pdf-presentation',
    index: 24,
    name: 'PDF Presentation Agent',
    arabicName: 'وكيل تحويل PDF إلى عروض تقديمية',
    category: 'Creation',
    status: 'Implemented',
    engine: 'Gemini Deck Outline + pptxgenjs / Smart Slides',
    description: 'Distills dense PDF reports into crisp slide-by-slide outlines ready to export as PPTX or open in Smart Slides.',
    actionType: 'ai_text',
    samplePrompt: 'Convert this document into a 6-slide executive presentation outline with concise bullets and speaker notes.',
  },
  {
    id: 'pdf-research',
    index: 25,
    name: 'PDF Research Agent',
    arabicName: 'وكيل البحث العلمي وتحليل المراجع',
    category: 'Analysis',
    status: 'Implemented',
    engine: 'Gemini Academic Analyzer',
    description: 'Evaluates methodology, citations, limitations, research gaps, hypotheses, and generates APA/IEEE citation entries.',
    actionType: 'ai_text',
    samplePrompt: 'Extract methodology, findings, limitations, research gaps, and draft formal APA-style references.',
  },
  {
    id: 'pdf-automation',
    index: 26,
    name: 'PDF Document Automation Agent',
    arabicName: 'وكيل أتمتة المستندات وسير العمل',
    category: 'Quality & Export',
    status: 'Implemented',
    engine: 'Workflow Planner + Batch Converter Engine',
    description: 'Designs repeatable multi-step document pipelines (OCR → Clean → QC → Watermark → Compress → Export).',
    actionType: 'ai_text',
    samplePrompt: 'Design a repeatable 6-step automation pipeline for processing incoming scanned contracts or reports.',
  },
];

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is not configured in server environment secrets.');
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

function extractJsonObject(raw: string): unknown {
  const fenced = raw.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : raw.trim();
  const objMatch = candidate.match(/\{[\s\S]*\}/);
  if (!objMatch) {
    throw new Error('Model response did not contain valid JSON.');
  }
  return JSON.parse(objMatch[0]);
}

async function createInteractionWithFallback(
  ai: GoogleGenAI,
  requestedModel: string | undefined,
  task: AiTaskKey,
  systemInstruction: string,
  input: string
): Promise<{ text: string; usedModel: string }> {
  const { result, usedModel } = await runWithFreeModelFallback(
    requestedModel,
    task,
    async (model) => {
      const interaction = await ai.interactions.create({
        model,
        system_instruction: systemInstruction,
        input,
        store: false,
      });
      const text = (interaction.output_text || '').trim();
      if (!text) throw new Error('AI returned an empty response.');
      return text;
    },
    { timeoutMs: 40000 }
  );
  return { text: result, usedModel };
}

function resolveModel(requested?: string, task: AiTaskKey = 'pdf_agent'): string {
  return resolvePrimaryFreeModel(requested, task);
}

export interface AgentRunResult {
  agentId: string;
  agentName: string;
  model: string;
  text: string;
  structuredData?: unknown;
  outputKind: 'text' | 'tables' | 'chart' | 'diagram' | 'mindmap' | 'blueprint';
  generatedAt: string;
}

export async function runSmartPdfAgent(params: {
  agentId: string;
  prompt: string;
  documentText: string;
  fileName: string;
  pageCount: number;
  targetLanguage?: string;
  model?: string;
}): Promise<AgentRunResult> {
  const agent = SMART_PDF_AGENTS.find((a) => a.id === params.agentId);
  if (!agent) {
    throw new Error(`Unknown Smart PDF agent: ${params.agentId}`);
  }

  const ai = getGeminiClient();
  const model = resolveModel(params.model, 'pdf_agent');
  const clippedDoc = (params.documentText || '').slice(0, 28000);
  const userPrompt = (params.prompt || agent.samplePrompt).trim().slice(0, 3000);
  const langInstruction = params.targetLanguage
    ? `Respond in ${params.targetLanguage} unless explicitly instructed otherwise.`
    : 'Respond in the same language as the user prompt (Arabic, English, or French).';

  let systemInstruction = `You are "${agent.name}" (${agent.arabicName}) inside Smart PDF AI.
Role: ${agent.description}
Rules:
- Be accurate, structured, and grounded ONLY in the supplied PDF text when referencing facts from the document.
- If the document text is empty or scanned, state that clearly and suggest running OCR or pasting text.
- Never fabricate citations, measurements, or hidden document contents.
- ${langInstruction}`;

  let outputKind: AgentRunResult['outputKind'] = 'text';
  let formatSuffix = '';

  if (agent.actionType === 'ai_json_tables') {
    outputKind = 'tables';
    formatSuffix = `\nReturn ONLY valid JSON matching:
{"summary":"string","tables":[{"title":"string","headers":["Col1","Col2"],"rows":[["val1","val2"]]}]}`;
  } else if (agent.actionType === 'ai_json_chart') {
    outputKind = 'chart';
    formatSuffix = `\nReturn ONLY valid JSON matching:
{"title":"string","chartType":"column|bar|line|area|pie|donut|radar","labels":["A","B","C"],"series":[{"name":"Metric","values":[10,20,30]}],"insight":"string"}`;
  } else if (agent.actionType === 'ai_json_diagram') {
    outputKind = 'diagram';
    formatSuffix = `\nReturn ONLY valid JSON matching:
{"title":"string","diagramType":"flowchart|process|timeline|orgchart|venn|fishbone|network","nodes":[{"id":"n1","label":"Step 1","subtitle":"Short detail"}],"edges":[{"from":"n1","to":"n2","label":""}],"summary":"string"}`;
  } else if (agent.actionType === 'ai_json_mindmap') {
    outputKind = 'mindmap';
    formatSuffix = `\nReturn ONLY valid JSON matching:
{"title":"string","root":{"label":"Central Topic","children":[{"label":"Branch 1","children":[{"label":"Sub-item 1A"},{"label":"Sub-item 1B"}]},{"label":"Branch 2","children":[{"label":"Sub-item 2A"}]}]}}`;
  } else if (agent.actionType === 'ai_doc_blueprint') {
    outputKind = 'blueprint';
    formatSuffix = `\nReturn ONLY valid JSON matching:
{"title":"string","subtitle":"string","author":"Smart PDF AI","language":"ar|en|fr","accentColor":"#2563EB","kpis":[{"label":"KPI","value":"123","note":"context"}],"sections":[{"heading":"string","paragraphs":["..."],"bullets":["..."],"table":{"headers":["H1","H2"],"rows":[["R1C1","R1C2"]]}}],"chart":{"title":"string","chartType":"column","labels":["A","B","C"],"values":[10,20,30]},"references":["ref 1"]}`;
  }

  const input = `Document Metadata:
- File Name: ${params.fileName || 'Untitled.pdf'}
- Pages: ${params.pageCount || 0}

User Instruction:
${userPrompt}
${formatSuffix}

Extracted Document Text (may be truncated):
"""
${clippedDoc || '[No text extracted yet — document may be empty or scanned.]'}
"""`;

  const { text, usedModel } = await createInteractionWithFallback(
    ai,
    params.model || 'auto',
    'pdf_agent',
    systemInstruction,
    input
  );

  let structuredData: unknown = undefined;
  if (outputKind !== 'text') {
    try {
      structuredData = extractJsonObject(text);
    } catch {
      // Keep raw text so user still sees the model output honestly without crashing
      outputKind = 'text';
    }
  }

  return {
    agentId: agent.id,
    agentName: agent.name,
    model: usedModel,
    text,
    structuredData,
    outputKind,
    generatedAt: new Date().toISOString(),
  };
}

export interface PdfBlueprint {
  title: string;
  subtitle: string;
  author: string;
  language: 'ar' | 'en' | 'fr';
  templateId?: string;
  accentColor: string;
  includeToc?: boolean;
  includePageNumbers?: boolean;
  kpis?: Array<{ label: string; value: string; note?: string }>;
  sections: Array<{
    heading: string;
    paragraphs: string[];
    bullets?: string[];
    callout?: string;
    table?: { headers: string[]; rows: string[][] };
  }>;
  chart?: {
    title: string;
    chartType: 'column' | 'bar' | 'line' | 'pie';
    labels: string[];
    values: number[];
  };
  mindmap?: {
    root: string;
    branches: Array<{ label: string; children: string[] }>;
  };
  references?: string[];
}

export async function createSmartPdfBlueprint(params: {
  prompt: string;
  templateId: string;
  language: 'ar' | 'en' | 'fr';
  pageTarget?: number;
  sourceText?: string;
  model?: string;
}): Promise<{ blueprint: PdfBlueprint; model: string }> {
  const ai = getGeminiClient();
  const model = resolveModel(params.model, 'pdf_creator');
  const langLabel =
    params.language === 'ar'
      ? 'Modern Standard Arabic (with natural RTL phrasing)'
      : params.language === 'fr'
        ? 'Formal French'
        : 'Clear Professional English';

  const pages = Math.max(2, Math.min(20, Number(params.pageTarget) || 5));
  const contextSnippet = params.sourceText ? `\nOptional Source Context:\n"""${params.sourceText.slice(0, 12000)}"""` : '';

  const systemInstruction = `You are a publication-grade Document Architect for Smart PDF AI.
Design a rich, well-structured, realistic multi-section PDF document blueprint in ${langLabel}.
Template Type: ${params.templateId}. Target Length: approximately ${pages} pages.
Return ONLY valid JSON with no markdown commentary outside JSON.
Clearly label any illustrative sample KPIs or projections as illustrative estimates.`;

  const input = `Topic / Prompt: ${params.prompt.trim().slice(0, 3000)}
${contextSnippet}

Return JSON strictly matching this shape:
{
  "title": "Document Title",
  "subtitle": "Concise subtitle",
  "author": "Smart PDF AI Studio",
  "language": "${params.language}",
  "accentColor": "#2563EB",
  "includeToc": true,
  "includePageNumbers": true,
  "kpis": [
    { "label": "KPI 1", "value": "42%", "note": "Illustrative benchmark" },
    { "label": "KPI 2", "value": "$1.8B", "note": "Projected" },
    { "label": "KPI 3", "value": "2030", "note": "Target horizon" }
  ],
  "sections": [
    {
      "heading": "Section Heading",
      "paragraphs": ["Detailed paragraph 1...", "Detailed paragraph 2..."],
      "bullets": ["Point 1", "Point 2", "Point 3"],
      "callout": "Key highlight or strategic note",
      "table": { "headers": ["Column A", "Column B", "Column C"], "rows": [["Row 1", "Val", "Note"], ["Row 2", "Val", "Note"]] }
    }
  ],
  "chart": {
    "title": "Chart Title",
    "chartType": "column",
    "labels": ["Q1", "Q2", "Q3", "Q4"],
    "values": [24, 38, 52, 67]
  },
  "mindmap": {
    "root": "Main Topic",
    "branches": [
      { "label": "Branch 1", "children": ["Idea A", "Idea B"] },
      { "label": "Branch 2", "children": ["Idea C", "Idea D"] },
      { "label": "Branch 3", "children": ["Idea E", "Idea F"] }
    ]
  },
  "references": ["Reference 1", "Reference 2"]
}
Generate 4 to 6 substantial sections with realistic prose, at least 2 structured tables, 3 KPIs, 1 chart, 1 mindmap, and references.`;

  const { text, usedModel } = await createInteractionWithFallback(ai, model === 'gemini-helium' && (!params.model || params.model === 'auto') ? 'auto' : params.model, 'pdf_creator', systemInstruction, input);

  const parsed = extractJsonObject(text) as Partial<PdfBlueprint>;
  if (!parsed || !parsed.title || !Array.isArray(parsed.sections) || parsed.sections.length === 0) {
    throw new Error('Generated blueprint was missing required title or sections.');
  }

  return {
    model: usedModel,
    blueprint: {
      title: String(parsed.title),
      subtitle: String(parsed.subtitle || ''),
      author: String(parsed.author || 'Smart PDF AI Studio'),
      language: parsed.language === 'ar' || parsed.language === 'fr' || parsed.language === 'en' ? parsed.language : params.language,
      templateId: params.templateId,
      accentColor: /^#[0-9a-fA-F]{6}$/.test(String(parsed.accentColor || '')) ? String(parsed.accentColor) : '#2563EB',
      includeToc: parsed.includeToc !== false,
      includePageNumbers: parsed.includePageNumbers !== false,
      kpis: Array.isArray(parsed.kpis) ? parsed.kpis.slice(0, 6) : [],
      sections: parsed.sections.slice(0, 12).map((s) => ({
        heading: String(s.heading || 'Section'),
        paragraphs: Array.isArray(s.paragraphs) ? s.paragraphs.map(String) : [],
        bullets: Array.isArray(s.bullets) ? s.bullets.map(String) : undefined,
        callout: s.callout ? String(s.callout) : undefined,
        table:
          s.table && Array.isArray(s.table.headers) && Array.isArray(s.table.rows)
            ? {
                headers: s.table.headers.map(String),
                rows: s.table.rows.map((r) => (Array.isArray(r) ? r.map(String) : [String(r)])),
              }
            : undefined,
      })),
      chart:
        parsed.chart && Array.isArray(parsed.chart.labels) && Array.isArray(parsed.chart.values)
          ? {
              title: String(parsed.chart.title || 'Key Metrics'),
              chartType:
                parsed.chart.chartType === 'bar' ||
                parsed.chart.chartType === 'line' ||
                parsed.chart.chartType === 'pie'
                  ? parsed.chart.chartType
                  : 'column',
              labels: parsed.chart.labels.map(String),
              values: parsed.chart.values.map((v) => Number(v) || 0),
            }
          : undefined,
      mindmap:
        parsed.mindmap && parsed.mindmap.root && Array.isArray(parsed.mindmap.branches)
          ? {
              root: String(parsed.mindmap.root),
              branches: parsed.mindmap.branches.slice(0, 6).map((b) => ({
                label: String(b.label || 'Branch'),
                children: Array.isArray(b.children) ? b.children.slice(0, 5).map(String) : [],
              })),
            }
          : undefined,
      references: Array.isArray(parsed.references) ? parsed.references.map(String) : [],
    },
  };
}
