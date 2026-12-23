export type DocModuleType = 'docx' | 'xlsx' | 'pptx' | 'pdf' | 'md';

export type UiLocale = 'en' | 'fr' | 'ar' | 'es' | 'zh' | 'de';

export interface DocxComment {
  id: string;
  author: string;
  quote: string;
  text: string;
  resolved: boolean;
  createdAt: string;
}

export interface DocxCitation {
  id: string;
  key: string;
  authors: string;
  title: string;
  year: string;
  source: string;
  doi?: string;
  volume?: string;
  issue?: string;
  pages?: string;
  indexedIn?: string;
}

export interface DocxFootnote {
  id: string;
  number: number;
  text: string;
}

export type DocxPageTheme =
  | 'classic'
  | 'academic-navy'
  | 'oxford-burgundy'
  | 'sage-research'
  | 'slate-modern'
  | 'executive-gold'
  | 'minimal-ink';

export interface DocxContent {
  html: string;
  headerText: string;
  footerText: string;
  showPageNumbers: boolean;
  margins: 'normal' | 'narrow' | 'moderate' | 'wide' | 'mirrored';
  customMarginsCm?: { top: number; bottom: number; left: number; right: number };
  direction: 'ltr' | 'rtl';
  pageSize?: 'A4' | 'A3' | 'Letter' | 'Legal' | 'A5' | 'B5';
  orientation?: 'portrait' | 'landscape';
  columns?: 1 | 2 | 3;
  columnPreset?: 'one' | 'two' | 'three' | 'left' | 'right';
  lineNumbers?: 'none' | 'continuous' | 'section';
  hyphenation?: 'none' | 'auto';
  watermark?: string;
  watermarkOpacity?: number;
  pageBorder?: boolean;
  pageBorderStyle?: 'none' | 'thin' | 'double' | 'shadow' | 'accent';
  pageBorderColor?: string;
  pageColor?: string;
  pageTheme?: DocxPageTheme;
  styleSet?: string;
  colorPalette?: string;
  visualEffects?: 'classic' | 'soft-shadow' | 'crisp-border' | 'rounded-cards' | 'flat-print';
  lineSpacing?: '1.0' | '1.15' | '1.5' | '2.0';
  spacingAfter?: number;
  fontFamily?: 'serif' | 'sans' | 'mono';
  fontVariant?: string;
  showRuler?: boolean;
  showFormattingMarks?: boolean;
  targetDatabase?: string;
  isProtected?: boolean;
  trackChanges?: boolean;
  comments?: DocxComment[];
  citations?: DocxCitation[];
  footnotes?: DocxFootnote[];
  author?: string;
  subject?: string;
}

export interface CellData {
  raw: string;
  format?: 'general' | 'number' | 'currency' | 'percent' | 'date';
  decimals?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: 'left' | 'center' | 'right';
  valign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  textColor?: string;
  bgColor?: string;
  border?: boolean;
  fontSize?: number;
  fontFamily?: string;
  validationList?: string[];
  note?: string;
  colSpan?: number;
}

export interface ConditionalRule {
  id: string;
  range: string;
  operator: 'gt' | 'lt' | 'eq' | 'contains';
  value: string;
  tone: 'positive' | 'warning' | 'negative';
}

export type ExcelChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'waterfall';

export interface SheetChartConfig {
  type: ExcelChartType;
  title: string;
  labelCol: number;
  valueCols: number[];
  startRow: number;
  endRow: number;
  showLegend?: boolean;
  showDataLabels?: boolean;
}

export interface NamedRange {
  name: string;
  range: string;
}

export interface SheetTab {
  id: string;
  name: string;
  cells: Record<string, CellData>;
  conditionalRules: ConditionalRule[];
  chart?: SheetChartConfig;
  freezeRow?: number;
  freezeCol?: number;
  isProtected?: boolean;
  showGridlines?: boolean;
  colWidths?: Record<number, number>;
}

export interface XlsxContent {
  activeSheetId: string;
  sheets: SheetTab[];
  namedRanges?: NamedRange[];
  isWorkbookProtected?: boolean;
}

export type SlideLayoutType =
  | 'title'
  | 'section'
  | 'bullets'
  | 'two-col'
  | 'split-image'
  | 'full-bleed'
  | 'big-type'
  | 'editorial'
  | 'grid'
  | 'timeline'
  | 'kpi'
  | 'process'
  | 'map'
  | 'infographic'
  | 'gallery'
  | 'chart'
  | 'table'
  | 'quote'
  | 'closing'
  | 'blank';

export type SlideTransitionType = 'none' | 'fade' | 'slide' | 'zoom' | 'morph';
export type SlideAnimationType = 'none' | 'fadeIn' | 'riseUp' | 'zoomIn' | 'slideLeft' | 'pulse' | 'exitFade';
export type SlideAnimationTrigger = 'onLoad' | 'onClick' | 'withPrevious' | 'afterPrevious';

export type SlideChartType =
  | 'column'
  | 'bar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'scatter'
  | 'bubble'
  | 'histogram'
  | 'boxplot'
  | 'waterfall'
  | 'funnel'
  | 'radar'
  | 'heatmap'
  | 'geo'
  | 'financial';

export interface SlideChartSeries {
  name: string;
  values: number[];
  color?: string;
}

export interface SlideChartData {
  title: string;
  seriesName: string;
  chartType?: SlideChartType;
  labels: string[];
  values: number[];
  secondaryValues?: number[];
  series?: SlideChartSeries[];
  sourceSheetDocId?: string;
  sourceSheetName?: string;
}

export type SlideShapeType =
  | 'rect'
  | 'roundRect'
  | 'circle'
  | 'arrow'
  | 'diamond'
  | 'hexagon'
  | 'triangle'
  | 'callout';

export type SlideDiagramKind = 'flowchart' | 'orgchart' | 'mindmap' | 'timeline' | 'process' | 'gis';

export interface SlideDiagramNode {
  id: string;
  label: string;
  sub?: string;
  parentId?: string;
  color?: string;
  metric?: string;
}

export interface SlideElement {
  id: string;
  kind: 'textbox' | 'shape' | 'image' | 'svg' | 'diagram' | 'table' | 'chart' | 'line';
  shapeType?: SlideShapeType;
  x: number; // percentage 0..100
  y: number; // percentage 0..100
  w: number; // percentage 1..100
  h: number; // percentage 0.5..100
  zIndex?: number;
  opacity?: number;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  shadow?: boolean;
  gradientBg?: string;
  borderWidth?: number;
  borderColor?: string;
  borderStyle?: 'solid' | 'dashed' | 'dotted';
  borderRadius?: number;
  groupId?: string;
  locked?: boolean;
  text?: string;
  textItalic?: boolean;
  textUnderline?: boolean;
  valign?: 'top' | 'middle' | 'bottom';
  dir?: 'ltr' | 'rtl';
  imageDataUrl?: string;
  imageFit?: 'cover' | 'contain' | 'fill';
  svgCode?: string;
  maskShape?: 'none' | 'circle' | 'rounded' | 'hex';
  imageFilter?: 'none' | 'grayscale' | 'contrast' | 'warm' | 'cool' | 'blur';
  cropPosition?: 'center' | 'top' | 'bottom' | 'left' | 'right';
  diagramKind?: SlideDiagramKind;
  diagramNodes?: SlideDiagramNode[];
  tableData?: string[][];
  tableCellColors?: string[][];
  tableCellTextColors?: string[][];
  chartData?: SlideChartData;
  fillColor?: string;
  textColor?: string;
  fontSize?: number;
  fontFamily?: string;
  fontWeight?: '400' | '500' | '600' | '700' | '800';
  letterSpacing?: string;
  lineHeight?: string;
  align?: 'left' | 'center' | 'right';
  animation?: SlideAnimationType;
  animationTrigger?: SlideAnimationTrigger;
  animationDelayMs?: number;
  animationDurationMs?: number;
}

export interface SlideKpiItem {
  label: string;
  value: string;
  delta?: string;
}

export interface SlideItem {
  id: string;
  layout: SlideLayoutType;
  title: string;
  subtitle?: string;
  kicker?: string;
  bullets?: string[];
  rightBullets?: string[];
  quote?: string;
  author?: string;
  kpis?: SlideKpiItem[];
  tableData?: string[][];
  chartData?: SlideChartData;
  elements?: SlideElement[];
  transition?: SlideTransitionType;
  transitionDurationMs?: number;
  animation?: SlideAnimationType;
  animationDurationMs?: number;
  customBgColor?: string;
  customBgGradient?: string;
  customBgImage?: string;
  accentColorOverride?: string;
  sectionThemePresetId?: string;
  backgroundPattern?: 'none' | 'grid' | 'dots' | 'waves' | 'mesh' | 'orbital';
  autoFitTypography?: boolean;
  attribution?: string;
  sectionTag?: string;
  quizQuestion?: {
    prompt: string;
    options: string[];
    answerIndex: number;
  };
  linkedSlideIndex?: number;
  citations?: string[];
  notes: string;
}

export type SlideTheme = 'slate' | 'ivory' | 'cobalt' | 'emerald' | 'obsidian' | string;

export interface SlideDesignTokens {
  id: string;
  name: string;
  bgHex: string;
  surfaceHex: string;
  fgHex: string;
  subHex: string;
  accentHex: string;
  accentSecondaryHex: string;
  borderHex: string;
  isDark: boolean;
  headingFont: string;
  bodyFont: string;
  monoFont: string;
  headingWeight: '600' | '700' | '800';
  letterSpacing: string;
  lineHeight: string;
  cardRadius: number;
  bgPattern: 'none' | 'grid' | 'dots' | 'waves' | 'mesh' | 'orbital';
  gradientCss?: string;
}

export interface SlideBrandKit {
  id: string;
  name: string;
  organization: string;
  primaryHex: string;
  secondaryHex: string;
  accentHex: string;
  bgHex: string;
  fgHex: string;
  headingFont: string;
  bodyFont: string;
  logoDataUrl?: string;
  logoPosition?: 'top-left' | 'top-right' | 'bottom-right';
  footerText?: string;
  isSystem?: boolean;
  createdAt: string;
}

export interface SlideUserTemplate {
  id: string;
  name: string;
  category: string;
  industry: string;
  style: string;
  scope: 'my_design' | 'organization';
  presetId: string;
  deck: PptxContent;
  createdAt: string;
}

export interface PptxContent {
  theme: SlideTheme;
  presetId?: string;
  designTokens?: SlideDesignTokens;
  brandKit?: SlideBrandKit;
  direction: 'ltr' | 'rtl';
  aspectRatio?: '16:9' | '4:3';
  marginPx?: number;
  masterHeader?: string;
  masterFooter?: string;
  slides: SlideItem[];
}

// ============================================================================
// SMART SLIDES AI — MULTI-AGENT, MODEL CENTER, IMAGE STUDIO & HARDWARE
// ============================================================================

export type SlideAiAgentId =
  | 'presentation'
  | 'research'
  | 'content'
  | 'image'
  | 'design'
  | 'charts'
  | 'diagram'
  | 'animation'
  | 'translation'
  | 'quality'
  | 'export';

export type SlideAiProviderCategory = 'free_local_oss' | 'free_tier_cloud' | 'paid_cloud';

export type SlideAiProviderAdapter =
  | 'ollama'
  | 'llamacpp'
  | 'openai_local'
  | 'comfyui'
  | 'diffusers'
  | 'sdxl'
  | 'flux_schnell'
  | 'procedural_svg'
  | 'gemini_cloud';

export interface SlideAiProviderProfile {
  id: string;
  adapter: SlideAiProviderAdapter;
  name: string;
  kind: 'llm' | 'image';
  category: SlideAiProviderCategory;
  license: string;
  hardwareRequirement: string;
  endpointUrl: string;
  defaultModel: string;
  supportedModels: string[];
  pricingNote: string;
  privacyNote: string;
  enabled: boolean;
  status: 'untested' | 'connected' | 'offline' | 'error';
  lastMessage?: string;
  lastCheckedAt?: string;
}

export interface SlideAiAgentSetting {
  id: SlideAiAgentId;
  name: string;
  role: string;
  kind: 'llm' | 'image' | 'hybrid' | 'engine';
  enabled: boolean;
  preferredProviderId: string;
  status: 'idle' | 'running' | 'completed' | 'error' | 'cancelled';
  lastTask?: string;
  lastUpdatedAt?: string;
}

export interface SlideHardwareProfile {
  platform: string;
  arch: string;
  cpuModel: string;
  cpuCores: number;
  totalRamGb: number;
  freeRamGb: number;
  gpuStatus: string;
  recommendedProfile: 'low_memory' | 'balanced' | 'gpu_accelerated';
  recommendedLlm: string;
  recommendedImageEngine: string;
  quantizationHint: string;
  disclosure: string;
  detectedAt: string;
}

export type SlideImageStylePreset =
  | 'photorealistic'
  | 'cinematic'
  | 'scientific'
  | 'corporate'
  | 'editorial'
  | 'minimalist'
  | '3d_render'
  | 'flat_vector'
  | 'infographic'
  | 'architectural'
  | 'geographic_gis'
  | 'background';

export interface SlideGeneratedAsset {
  id: string;
  prompt: string;
  negativePrompt?: string;
  stylePreset: SlideImageStylePreset;
  aspectRatio: '16:9' | '4:3' | '1:1' | '3:4';
  resolution: string;
  seed: number;
  providerId: string;
  modelName: string;
  assetKind: 'svg' | 'raster';
  dataUrl: string;
  svgCode?: string;
  license: string;
  attribution: string;
  isFavorite: boolean;
  createdAt: string;
}

export type SlideAiWorkflowId =
  | 'topic_to_slides'
  | 'doc_to_slides'
  | 'excel_to_slides'
  | 'research_to_slides'
  | 'redesign_pptx'
  | 'image_rich_deck'
  | 'executive_pitch'
  | 'academic_defense'
  | 'multilingual_deck'
  | 'data_storytelling';

export interface SlideGenerationSettings {
  prompt: string;
  workflowId: SlideAiWorkflowId;
  generationMode: 'complete' | 'images_only' | 'diagrams_infographics' | 'redesign';
  visualStyle:
    | 'Photorealistic'
    | 'Academic & Scientific'
    | 'Futuristic & Technology'
    | 'Minimalist'
    | 'Corporate Premium';
  language: 'English' | 'Arabic' | 'French' | 'Spanish';
  slideCount: number;
  audience: string;
  complexity: 'executive' | 'intermediate' | 'academic';
  durationMinutes: number;
  textDensity: 'concise' | 'balanced' | 'detailed';
  citationStyle: 'APA' | 'IEEE' | 'MLA' | 'Chicago' | 'None';
  executionMode: 'local_only' | 'cloud_hybrid' | 'auto';
  includeImages: boolean;
  includeCharts: boolean;
  includeDiagrams: boolean;
  includeReferences: boolean;
  includeGlossary: boolean;
  includeQuiz: boolean;
  sourceDocIds: string[];
  preferredPresetId?: string;
}

export interface SlideAgentStepLog {
  agentId: SlideAiAgentId;
  agentName: string;
  status: 'completed' | 'skipped' | 'warning' | 'error';
  providerUsed: string;
  durationMs: number;
  detail: string;
}

export interface SlideAgentJob {
  id: string;
  title: string;
  workflowId: SlideAiWorkflowId;
  executionMode: 'local_only' | 'cloud_hybrid' | 'auto';
  status: 'running' | 'completed' | 'cancelled' | 'error';
  progressPct: number;
  slideCount: number;
  generatedAssetsCount: number;
  estimatedCostNote: string;
  steps: SlideAgentStepLog[];
  warnings: string[];
  createdAt: string;
  finishedAt?: string;
}

export interface SlideDesignConceptProposal {
  name: string;
  presetId: string;
  rationale: string;
  typographyPairing: string;
  accentHex: string;
  recommendedLayouts: string[];
}

export interface PdfAnnotation {
  id: string;
  page: number;
  text: string;
  kind?: 'note' | 'highlight' | 'stamp' | 'text' | 'signature' | 'underline' | 'strikeout' | 'drawing' | 'shape' | 'image';
  x?: number;
  y?: number;
  color: 'amber' | 'blue' | 'emerald' | 'red';
  imageDataUrl?: string;
  createdAt: string;
}

export interface PdfHistoryItem {
  id: string;
  action: string;
  detail: string;
  timestamp: string;
}

export interface PdfBookmark {
  id: string;
  title: string;
  page: number;
}

export type PdfPageObjectKind =
  | 'text'
  | 'typewriter'
  | 'callout'
  | 'image'
  | 'highlight'
  | 'underline'
  | 'strikeout'
  | 'insert-text'
  | 'replace-text'
  | 'note'
  | 'attachment'
  | 'sound'
  | 'line'
  | 'arrow'
  | 'rect'
  | 'oval'
  | 'cloud'
  | 'polyline'
  | 'polygon'
  | 'pencil'
  | 'distance'
  | 'perimeter'
  | 'area'
  | 'model3d'
  | 'stamp'
  | 'link'
  | 'signature';

export interface PdfPageObject {
  id: string;
  page: number;
  kind: PdfPageObjectKind;
  x: number; // ratio 0..1 from left
  y: number; // ratio 0..1 from top
  w: number; // ratio 0..1 of page width
  h: number; // ratio 0..1 of page height
  rotation?: number; // degrees
  opacity?: number; // 0..1
  zIndex?: number;
  locked?: boolean;
  // Text / typewriter / stamp / note props
  text?: string;
  fontSize?: number; // pt
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: 'left' | 'center' | 'right';
  dir?: 'ltr' | 'rtl';
  color?: string; // hex
  bgColor?: string; // hex or empty for transparent
  borderColor?: string; // hex or empty
  borderWidth?: number; // px/pt
  // Image / signature props
  imageDataUrl?: string;
  flipH?: boolean;
  flipV?: boolean;
  aspectLock?: boolean;
  // Arrow props (relative inside bounding box 0..1)
  x2?: number;
  y2?: number;
  // Link props
  linkType?: 'url' | 'page';
  linkTarget?: string; // URL string or 1-based page number string
  // Vector path / multi-point shapes / pencil (normalized 0..1 page coordinates)
  points?: Array<{ x: number; y: number }>;
  // Callout target tip (normalized 0..1 page coordinates)
  targetX?: number;
  targetY?: number;
  // Attachment / Sound / 3D / Measurement metadata
  attachmentName?: string;
  attachmentMime?: string;
  attachmentSize?: number;
  attachmentDataUrl?: string;
  audioDataUrl?: string;
  audioName?: string;
  model3dShape?: 'cube' | 'sphere' | 'pyramid' | 'cylinder' | 'torus';
  model3dFileName?: string;
  measureValue?: string;
  author?: string;
  // Meta
  maskOriginal?: boolean; // covers underlying PDF text cleanly when editing PDF text
  createdAt: string;
}

export interface PdfWatermarkItem {
  id: string;
  text: string;
  color: string;
  opacity: number; // 0.05..0.95
  angle: number; // degrees
  fontSize: number; // pt
  enabled: boolean;
  createdAt: string;
}

export interface PdfContent {
  pdfBase64: string;
  fileName: string;
  pageCount: number;
  extractedText: string;
  annotations: PdfAnnotation[];
  history?: PdfHistoryItem[];
  bookmarks?: PdfBookmark[];
  pageObjects?: PdfPageObject[];
  watermarks?: PdfWatermarkItem[];
  watermarkBasePdfBase64?: string;
}

export interface MdContent {
  mode: 'markdown' | 'html';
  source: string;
}

export type DocumentContent = DocxContent | XlsxContent | PptxContent | PdfContent | MdContent;

export interface WorkspaceDocument {
  id: string;
  title: string;
  type: DocModuleType;
  folder: string;
  isFavorite: boolean;
  content: DocumentContent;
  plainText: string;
  wordCount: number;
  updatedAt: string;
  createdAt: string;
}

export interface DocumentSummary {
  id: string;
  title: string;
  type: DocModuleType;
  folder: string;
  isFavorite: boolean;
  wordCount: number;
  snippet?: string;
  updatedAt: string;
  createdAt: string;
}

export interface DocumentVersion {
  id: number;
  documentId: string;
  summary: string;
  content: DocumentContent;
  createdAt: string;
}

export interface AiUsageLog {
  id: number;
  model: string;
  task: string;
  inputTokens: number;
  outputTokens: number;
  estimatedCostUsd: number;
  createdAt: string;
}

export type AiAgentMode =
  | 'chat'
  | 'document'
  | 'spreadsheet'
  | 'presentation'
  | 'research'
  | 'datascience'
  | 'pdf'
  | 'automation'
  | 'coding'
  | 'workflow';

export interface AiProposedAction {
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

export interface AiChatMessage {
  id: string;
  role: 'user' | 'assistant';
  text: string;
  mode?: AiAgentMode;
  model?: string;
  offlineMode?: boolean;
  sources?: string[];
  provenanceId?: number;
  steps?: string[];
  proposedAction?: AiProposedAction;
  applied?: boolean;
  createdAt: string;
}

export interface ResearchReference {
  id: string;
  citationKey: string;
  title: string;
  authors: string;
  year: string;
  journal: string;
  doi: string;
  abstract: string;
  tags: string;
  createdAt: string;
}

export type TaskStatus = 'todo' | 'in_progress' | 'review' | 'done';
export type TaskPriority = 'low' | 'medium' | 'high';

export interface WorkspaceTask {
  id: string;
  title: string;
  description: string;
  status: TaskStatus;
  priority: TaskPriority;
  dueDate: string;
  linkedDocId: string;
  createdAt: string;
}

export interface WorkflowStep {
  id: string;
  kind: 'search_docs' | 'run_formula_audit' | 'extract_tasks' | 'ai_report_docx' | 'js_transform';
  label: string;
  config: Record<string, string>;
}

export interface WorkflowDefinition {
  id: string;
  name: string;
  description: string;
  triggerType: 'manual' | 'on_import' | 'scheduled';
  steps: WorkflowStep[];
  lastRunAt: string | null;
  createdAt: string;
}

export interface WorkflowLog {
  id: number;
  workflowId: string;
  workflowName: string;
  status: 'success' | 'error';
  outputSummary: string;
  executedAt: string;
}

export interface SqlQueryHistoryItem {
  id: number;
  databaseTarget: 'workspace_ro' | 'sandbox_rw';
  sqlText: string;
  rowCount: number;
  durationMs: number;
  executedAt: string;
}

export interface AiAgentLogEntry {
  id: number;
  mode: AiAgentMode;
  prompt: string;
  stepsSummary: string;
  status: 'completed' | 'rolled_back' | 'error';
  createdAt: string;
}

export interface DiagramNode {
  id: string;
  kind: 'process' | 'decision' | 'database' | 'entity' | 'actor' | 'note';
  label: string;
  x: number;
  y: number;
  w: number;
  h: number;
  color: string;
}

export interface DiagramEdge {
  id: string;
  from: string;
  to: string;
  label?: string;
}

export interface ProvenanceRecord {
  id: number;
  sourceType: 'flagship_pipeline' | 'ai_agent' | 'knowledge_rag' | 'econometrics';
  sourceRef: string;
  targetDocId: string;
  calculationSummary: string;
  modelUsed: string;
  confidenceNote: string;
  offlineMode: boolean;
  createdAt: string;
}

export type IntelNodeKind = 'document' | 'spreadsheet' | 'presentation' | 'pdf' | 'markdown' | 'citation' | 'task' | 'provenance';

export interface IntelGraphNode {
  id: string;
  kind: IntelNodeKind;
  label: string;
  subtitle: string;
  docId?: string;
  excerpt?: string;
  x: number;
  y: number;
}

export interface IntelGraphEdge {
  id: string;
  from: string;
  to: string;
  relation: string;
}

export interface DocumentIntelligenceGraph {
  nodes: IntelGraphNode[];
  edges: IntelGraphEdge[];
  stats: {
    documents: number;
    citations: number;
    tasks: number;
    provenanceRecords: number;
    edges: number;
  };
}

export interface FlagshipPipelineResult {
  status: 'completed';
  offlineMode: boolean;
  durationMs: number;
  metricsSummary: string;
  steps: Array<{ step: string; detail: string; ms: number }>;
  createdDocs: Array<{ id: string; title: string; type: DocModuleType }>;
  provenanceId: number;
}

export interface RegionalDevIndicator {
  id: string;
  regionCode: string;
  regionName: string;
  corridor: 'North' | 'West' | 'East' | 'Highlands' | 'South';
  gdpGrowthPct: number;
  unemploymentPct: number;
  inflationPct: number;
  publicInvestmentM: number;
  digitalIndex: number;
  populationM: number;
  lat: number;
  lon: number;
  mapX: number;
  mapY: number;
  updatedAt: string;
}

export interface PolicySimulationInput {
  investmentDeltaPct: number;
  taxRateDeltaPct: number;
  digitalSpendDeltaPct: number;
  horizonYears: number;
}

export interface ScenarioTrajectory {
  year: number;
  optimisticGdp: number;
  baselineGdp: number;
  pessimisticGdp: number;
  projectedUnemployment: number;
  projectedInflation: number;
}

export interface PolicySimulationResult {
  inputs: PolicySimulationInput;
  equations: string[];
  assumptions: string[];
  limitations: string[];
  regionalSummary: Array<{
    id: string;
    regionName: string;
    corridor: string;
    baseScore: number;
    gapToLeading: number;
    simulatedGrowthPct: number;
    projectedUnemploymentPct: number;
  }>;
  trajectory: ScenarioTrajectory[];
  nationalAvgGrowth: number;
  nationalGapStdDev: number;
}

export interface ContradictionAlert {
  id: string;
  severity: 'warning' | 'info';
  category: 'numeric_drift' | 'stale_deliverable' | 'citation_gap';
  sourceTitle: string;
  targetTitle: string;
  sourceDocId?: string;
  targetDocId?: string;
  description: string;
}
