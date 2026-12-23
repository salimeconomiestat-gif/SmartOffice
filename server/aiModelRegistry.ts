export type FreeModelId = 'gemini-helium' | 'gemini-4-hydrogen' | 'gemini-3.5-flash-lite';
export type SelectableAiModel = 'auto' | FreeModelId;

export type AiTaskKey =
  | 'chat'
  | 'writer_generate'
  | 'writer_transform'
  | 'writer_compare'
  | 'sheets_analysis'
  | 'sheets_dataset'
  | 'sheets_interpret'
  | 'slides_deck'
  | 'slides_design'
  | 'slides_single'
  | 'pdf_agent'
  | 'pdf_creator'
  | 'pdf_ocr'
  | 'sql_generate'
  | 'research_synthesis'
  | 'meeting_tasks'
  | 'rag_qa'
  | 'bi_briefing'
  | 'fast_proofread'
  | 'writer_academic'
  | 'writer_academic_audit';

export interface FreeModelMeta {
  id: FreeModelId;
  label: string;
  arabicLabel: string;
  tier: 'free';
  strengths: string;
  bestFor: string[];
  speedRank: 'fast' | 'ultra-fast' | 'balanced';
  ratePer1kInputUsd: number;
  ratePer1kOutputUsd: number;
}

export const FREE_GEMINI_MODELS: FreeModelMeta[] = [
  {
    id: 'gemini-helium',
    label: 'Gemini Helium (4 Flash)',
    arabicLabel: 'الأفضل والمتوازن مجاناً',
    tier: 'free',
    strengths: 'Best all-round free model for multilingual Arabic/French/English prose, PDF agents, Writer, Slides, Research, OCR, and structured JSON.',
    bestFor: ['Writer', 'PDF AI (26 Agents)', 'Slides', 'Translation', 'Summarization', 'Research', 'OCR', 'BI Briefings'],
    speedRank: 'fast',
    ratePer1kInputUsd: 0.0002,
    ratePer1kOutputUsd: 0.0008,
  },
  {
    id: 'gemini-3.5-flash-lite',
    label: 'Gemini Flash Lite',
    arabicLabel: 'الأسرع والأخف مجاناً',
    tier: 'free',
    strengths: 'Lowest latency & highest free-tier throughput; ideal for instant edits, proofreading, short replies, SQL drafts, and automatic failover.',
    bestFor: ['Quick Edits', 'Proofreading', 'Chat', 'SQL Drafts', 'Fast OCR Fallback', 'Failover Backup'],
    speedRank: 'ultra-fast',
    ratePer1kInputUsd: 0.0001,
    ratePer1kOutputUsd: 0.0004,
  },
  {
    id: 'gemini-4-hydrogen',
    label: 'Gemini 4 Hydrogen',
    arabicLabel: 'استدلال وتحليل عميق مجاناً',
    tier: 'free',
    strengths: 'Strong free reasoning model for econometrics, multi-step synthesis, complex decks, and technical reports (auto-fails over during 503 peaks).',
    bestFor: ['Econometrics', 'Complex Analysis', 'Academic Synthesis', 'Multi-Section Reports', 'Structured Planning'],
    speedRank: 'balanced',
    ratePer1kInputUsd: 0.0003,
    ratePer1kOutputUsd: 0.0012,
  },
];

export interface SpecializedFreeModelMeta {
  id: string;
  label: string;
  surface: string;
  purpose: string;
}

export const SPECIALIZED_FREE_MODELS: SpecializedFreeModelMeta[] = [
  { id: 'gemini-embedding-2', label: 'Gemini Embedding 2', surface: 'Embeddings API', purpose: 'Semantic search & vector indexing across documents' },
  { id: 'gemini-decision-2', label: 'Gemini Decision 2', surface: 'Decisions API', purpose: 'Calibrated yes/no checks, rubric scoring & classification' },
  { id: 'gemini-3.5-transcribe', label: 'Gemini 3.5 Transcribe', surface: 'Audio Transcription (v1beta)', purpose: 'Meeting audio & voice notes to text' },
  { id: 'gemini-3.8-flash-lite-tts', label: 'Gemini Flash Lite TTS', surface: 'Text-to-Speech (v1beta)', purpose: 'Document reading & accessibility audio narration' },
];

// Task-aware optimal free-tier model order (prioritizes live healthy quality + speed)
export const TASK_MODEL_PROFILES: Record<AiTaskKey, FreeModelId[]> = {
  chat: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
  writer_generate: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  writer_transform: ['gemini-3.5-flash-lite', 'gemini-helium', 'gemini-4-hydrogen'],
  writer_compare: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  sheets_analysis: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  sheets_dataset: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
  sheets_interpret: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  slides_deck: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  slides_design: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
  slides_single: ['gemini-3.5-flash-lite', 'gemini-helium', 'gemini-4-hydrogen'],
  pdf_agent: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
  pdf_creator: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  pdf_ocr: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
  sql_generate: ['gemini-3.5-flash-lite', 'gemini-helium', 'gemini-4-hydrogen'],
  research_synthesis: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  meeting_tasks: ['gemini-3.5-flash-lite', 'gemini-helium', 'gemini-4-hydrogen'],
  rag_qa: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
  bi_briefing: ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'],
  fast_proofread: ['gemini-3.5-flash-lite', 'gemini-helium', 'gemini-4-hydrogen'],
  writer_academic: ['gemini-helium', 'gemini-4-hydrogen', 'gemini-3.5-flash-lite'],
  writer_academic_audit: ['gemini-4-hydrogen', 'gemini-helium', 'gemini-3.5-flash-lite'],
};

const FREE_IDS: FreeModelId[] = ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'];
const COOLDOWN_MS = 3 * 60 * 1000; // 3 minutes skip after transient 503/429/timeout
const cooldownUntil = new Map<FreeModelId, number>();

export function isFreeModelId(value?: string): value is FreeModelId {
  return value === 'gemini-helium' || value === 'gemini-4-hydrogen' || value === 'gemini-3.5-flash-lite';
}

export function isTransientAiError(err: unknown): boolean {
  const msg = err instanceof Error ? err.message : String(err);
  return /\b(503|429|504|502|UNAVAILABLE|RESOURCE_EXHAUSTED|DEADLINE_EXCEEDED|high demand|overloaded|timeout|timed out)\b/i.test(
    msg
  );
}

export function markModelCooldown(model: FreeModelId): void {
  cooldownUntil.set(model, Date.now() + COOLDOWN_MS);
}

export function clearModelCooldown(model: FreeModelId): void {
  cooldownUntil.delete(model);
}

export function getModelHealthSnapshot(): Array<{ id: FreeModelId; coolingDown: boolean; retryInSec: number }> {
  const now = Date.now();
  return FREE_IDS.map((id) => {
    const until = cooldownUntil.get(id) || 0;
    const diff = Math.max(0, until - now);
    return { id, coolingDown: diff > 0, retryInSec: Math.ceil(diff / 1000) };
  });
}

export function resolvePrimaryFreeModel(requested: string | undefined, task: AiTaskKey = 'chat'): FreeModelId {
  if (isFreeModelId(requested)) return requested;
  return TASK_MODEL_PROFILES[task]?.[0] || 'gemini-helium';
}

export function resolveModelChain(requested: string | undefined, task: AiTaskKey = 'chat'): FreeModelId[] {
  const baseOrder = TASK_MODEL_PROFILES[task] || ['gemini-helium', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'];
  const ordered: FreeModelId[] = isFreeModelId(requested)
    ? [requested, ...baseOrder.filter((m) => m !== requested)]
    : [...baseOrder];

  const now = Date.now();
  const healthy = ordered.filter((m) => (cooldownUntil.get(m) || 0) <= now);
  const cooling = ordered.filter((m) => (cooldownUntil.get(m) || 0) > now);
  // Always try healthy models first; keep cooling models at the end as last resort
  return [...healthy, ...cooling];
}

export async function runWithFreeModelFallback<T>(
  requested: string | undefined,
  task: AiTaskKey,
  fn: (model: FreeModelId) => Promise<T>,
  options?: { timeoutMs?: number }
): Promise<{ result: T; usedModel: FreeModelId }> {
  const chain = resolveModelChain(requested, task);
  const timeoutMs = options?.timeoutMs ?? 35000;
  let lastError: unknown;

  for (let i = 0; i < chain.length; i++) {
    const candidate = chain[i];
    try {
      const result = await withTimeout(fn(candidate), timeoutMs, `Model ${candidate} timed out after ${Math.round(timeoutMs / 1000)}s`);
      clearModelCooldown(candidate);
      return { result, usedModel: candidate };
    } catch (err) {
      lastError = err;
      const transient = isTransientAiError(err);
      if (transient) {
        markModelCooldown(candidate);
      }
      if (!transient || i === chain.length - 1) {
        throw err;
      }
    }
  }
  throw lastError instanceof Error ? lastError : new Error('All free AI models failed for this task.');
}

function withTimeout<T>(promise: Promise<T>, ms: number, message: string): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(message)), ms);
    promise
      .then((val) => {
        clearTimeout(timer);
        resolve(val);
      })
      .catch((err) => {
        clearTimeout(timer);
        reject(err);
      });
  });
}

export function getRateForModel(model: string): { input: number; output: number } {
  const found = FREE_GEMINI_MODELS.find((m) => m.id === model);
  if (found) return { input: found.ratePer1kInputUsd, output: found.ratePer1kOutputUsd };
  return { input: 0.0002, output: 0.0008 };
}
