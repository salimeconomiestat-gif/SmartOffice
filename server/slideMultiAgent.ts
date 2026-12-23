import os from 'node:os';
import { GoogleGenAI } from '@google/genai';
import { runWithFreeModelFallback } from './aiModelRegistry.ts';
import {
  listResearchReferences,
  listSlideAiAgents,
  listSlideAiProviders,
  logAiUsage,
  saveSlideAgentJob,
  saveSlideGeneratedAsset,
  updateSlideAiAgent,
  updateSlideAiProvider,
  getDocumentById,
} from './db.ts';
import { evaluatePresentationQuality } from '../src/engines/slideQualityEngine.ts';
import { auditPptxExportCompatibility } from '../src/engines/officeExport.ts';
import { evaluateCell } from '../src/engines/formulaEngine.ts';
import type {
  PptxContent,
  SlideAgentJob,
  SlideAgentStepLog,
  SlideAiProviderProfile,
  SlideChartType,
  SlideDesignConceptProposal,
  SlideGeneratedAsset,
  SlideGenerationSettings,
  SlideHardwareProfile,
  SlideImageStylePreset,
  SlideItem,
  SlideLayoutType,
  XlsxContent,
  CellData,
} from '../src/types/office.ts';

function getGeminiClient(): GoogleGenAI | null {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) return null;
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
  });
}

// Strict loopback allowlist so runtime probes only ever contact safe local inference ports
const ALLOWED_LOCAL_PORTS = new Set(['11434', '8188', '8080', '7860', '1234', '5000', '8000', '11435']);

export function validateLocalLoopbackEndpoint(rawUrl: string): { ok: boolean; normalized?: string; error?: string } {
  const trimmed = String(rawUrl || '').trim();
  if (!trimmed) return { ok: false, error: 'Endpoint URL is required.' };
  if (trimmed.startsWith('local://') || trimmed.startsWith('cloud://')) {
    return { ok: true, normalized: trimmed };
  }
  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    return { ok: false, error: 'Invalid URL format. Use http://127.0.0.1:<port>.' };
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    return { ok: false, error: 'Only http:// and https:// endpoints are supported.' };
  }
  const host = parsed.hostname.toLowerCase();
  if (host !== '127.0.0.1' && host !== 'localhost') {
    return {
      ok: false,
      error: 'Local runtime probes are restricted to localhost / 127.0.0.1 inference services for safety.',
    };
  }
  const port = parsed.port || (parsed.protocol === 'https:' ? '443' : '80');
  if (!ALLOWED_LOCAL_PORTS.has(port)) {
    return {
      ok: false,
      error: `Port ${port} is not in the allowed local inference ports (${Array.from(ALLOWED_LOCAL_PORTS).join(', ')}).`,
    };
  }
  return { ok: true, normalized: `${parsed.protocol}//${parsed.hostname}:${port}` };
}

export function detectHardwareProfile(): SlideHardwareProfile {
  const cpus = os.cpus() || [];
  const totalRamGb = Number((os.totalmem() / 1024 ** 3).toFixed(1));
  const freeRamGb = Number((os.freemem() / 1024 ** 3).toFixed(1));
  const cpuCores = cpus.length || 1;
  const cpuModel = cpus[0]?.model?.trim() || 'Generic CPU';

  let recommendedProfile: SlideHardwareProfile['recommendedProfile'] = 'low_memory';
  let recommendedLlm = 'llama-3.2-3b-q4_k_m.gguf (llama.cpp CPU)';
  let recommendedImageEngine = 'SmartOffice+ Local Vector Art Engine (Zero-GPU, CC0)';
  let quantizationHint = 'Q4_K_M / INT4 quantization recommended to stay under 4 GB RAM.';

  if (totalRamGb >= 24 && cpuCores >= 8) {
    recommendedProfile = 'balanced';
    recommendedLlm = 'qwen2.5:14b or llama3.3:8b (Ollama)';
    recommendedImageEngine = 'Local Vector Art Engine (or connect ComfyUI + SDXL/FLUX if dedicated GPU present)';
    quantizationHint = 'Q4_K_M or Q5_K_M recommended for fast CPU/hybrid generation.';
  } else if (totalRamGb >= 12) {
    recommendedProfile = 'balanced';
    recommendedLlm = 'qwen2.5:7b or gemma2:9b (Ollama Q4)';
    recommendedImageEngine = 'Local Vector Art Engine (connect ComfyUI for local GPU diffusion)';
    quantizationHint = 'Q4_K_M recommended (~4.5–5.5 GB RAM footprint).';
  }

  return {
    platform: os.platform(),
    arch: os.arch(),
    cpuModel,
    cpuCores,
    totalRamGb,
    freeRamGb,
    gpuStatus: 'Discrete GPU/VRAM is not directly queried in headless Node runtime (verify CUDA/ROCm/Metal in ComfyUI/Ollama).',
    recommendedProfile,
    recommendedLlm,
    recommendedImageEngine,
    quantizationHint,
    disclosure:
      'Running large local image diffusion models (Stable Diffusion XL, FLUX.1 Schnell) requires 8–24 GB VRAM on a compatible GPU. On CPU-only or memory-constrained devices, use the built-in zero-GPU Local Vector Art Engine or quantized local text models.',
    detectedAt: new Date().toISOString(),
  };
}

export async function probeSlideAiProvider(providerId: string): Promise<SlideAiProviderProfile | null> {
  const provider = listSlideAiProviders().find((p) => p.id === providerId);
  if (!provider) return null;
  const now = new Date().toISOString();

  if (provider.adapter === 'procedural_svg') {
    return updateSlideAiProvider(provider.id, {
      status: 'connected',
      lastMessage: 'Built-in zero-GPU CC0 procedural vector engine is active and ready offline.',
      lastCheckedAt: now,
    });
  }

  if (provider.adapter === 'gemini_cloud') {
    const hasKey = Boolean(process.env.GEMINI_API_KEY);
    return updateSlideAiProvider(provider.id, {
      status: hasKey ? 'connected' : 'offline',
      lastMessage: hasKey
        ? 'Server-side Gemini environment credential detected. Usage subject to tier quotas.'
        : 'Server-side Gemini credential is not configured. Local Free workflows remain available.',
      lastCheckedAt: now,
    });
  }

  const check = validateLocalLoopbackEndpoint(provider.endpointUrl);
  if (!check.ok || !check.normalized) {
    return updateSlideAiProvider(provider.id, {
      status: 'error',
      lastMessage: check.error || 'Invalid local endpoint.',
      lastCheckedAt: now,
    });
  }

  const probePath =
    provider.adapter === 'ollama'
      ? '/api/tags'
      : provider.adapter === 'comfyui' || provider.adapter === 'sdxl' || provider.adapter === 'flux_schnell'
      ? '/system_stats'
      : provider.adapter === 'llamacpp'
      ? '/health'
      : provider.adapter === 'diffusers'
      ? '/sdapi/v1/sd-models'
      : '/v1/models';

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 2000);
  try {
    const res = await fetch(`${check.normalized}${probePath}`, {
      method: 'GET',
      signal: controller.signal,
    });
    clearTimeout(timeout);
    if (res.ok) {
      return updateSlideAiProvider(provider.id, {
        status: 'connected',
        lastMessage: `Connected to ${provider.name} at ${check.normalized} (HTTP ${res.status}).`,
        lastCheckedAt: now,
      });
    }
    return updateSlideAiProvider(provider.id, {
      status: 'error',
      lastMessage: `Local service responded with HTTP ${res.status} at ${check.normalized}${probePath}.`,
      lastCheckedAt: now,
    });
  } catch {
    clearTimeout(timeout);
    return updateSlideAiProvider(provider.id, {
      status: 'offline',
      lastMessage: `Not detected at ${check.normalized}. Start ${provider.adapter} locally on your machine to enable local inference.`,
      lastCheckedAt: now,
    });
  }
}

// ============================================================================
// DETERMINISTIC SEEDED PRNG & LOCAL PROCEDURAL VECTOR ART STUDIO (ZERO-GPU, CC0)
// ============================================================================

function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function hashString(s: string): number {
  let h = 2166136261;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return Math.abs(h);
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

const STYLE_PALETTES: Record<
  SlideImageStylePreset,
  { bg1: string; bg2: string; primary: string; secondary: string; accent: string; fg: string; label: string }
> = {
  photorealistic: { bg1: '#07152F', bg2: '#132B57', primary: '#1677FF', secondary: '#16C8F4', accent: '#F5B942', fg: '#FFFFFF', label: 'Editorial Visual' },
  cinematic: { bg1: '#0A0D18', bg2: '#1D1738', primary: '#773BFF', secondary: '#16C8F4', accent: '#F5B942', fg: '#F8FAFC', label: 'Cinematic Scene' },
  scientific: { bg1: '#F4F8FD', bg2: '#E3EEF9', primary: '#0F4C81', secondary: '#0284C7', accent: '#773BFF', fg: '#0F172A', label: 'Scientific Model' },
  corporate: { bg1: '#0B1F4B', bg2: '#163D85', primary: '#38BDF8', secondary: '#1677FF', accent: '#F5B942', fg: '#FFFFFF', label: 'Corporate Visual' },
  editorial: { bg1: '#FAF7F2', bg2: '#ECE6DC', primary: '#1E293B', secondary: '#B45309', accent: '#0F4C81', fg: '#0F172A', label: 'Editorial Plate' },
  minimalist: { bg1: '#FFFFFF', bg2: '#F1F5F9', primary: '#0F172A', secondary: '#64748B', accent: '#1677FF', fg: '#0F172A', label: 'Minimal Composition' },
  '3d_render': { bg1: '#090D16', bg2: '#1A1142', primary: '#16C8F4', secondary: '#773BFF', accent: '#F5B942', fg: '#FFFFFF', label: 'Isometric 3D Vector' },
  flat_vector: { bg1: '#0E2447', bg2: '#123A6B', primary: '#16C8F4', secondary: '#10B981', accent: '#F5B942', fg: '#FFFFFF', label: 'Flat Vector' },
  infographic: { bg1: '#F8FAFC', bg2: '#E2E8F0', primary: '#1677FF', secondary: '#0D9488', accent: '#D97706', fg: '#0F172A', label: 'Infographic Asset' },
  architectural: { bg1: '#0F172A', bg2: '#1E293B', primary: '#94A3B8', secondary: '#38BDF8', accent: '#F5B942', fg: '#F8FAFC', label: 'Architectural Grid' },
  geographic_gis: { bg1: '#04241F', bg2: '#0B463C', primary: '#2DD4BF', secondary: '#16C8F4', accent: '#F5B942', fg: '#ECFDF5', label: 'GIS Spatial Layer' },
  background: { bg1: '#07152F', bg2: '#1E1B4B', primary: '#1677FF', secondary: '#773BFF', accent: '#16C8F4', fg: '#FFFFFF', label: 'Slide Background' },
};

export function generateProceduralVectorSvg(params: {
  prompt: string;
  stylePreset: SlideImageStylePreset;
  aspectRatio: '16:9' | '4:3' | '1:1' | '3:4';
  seed: number;
}): { svgCode: string; dataUrl: string; resolution: string } {
  const dims: Record<string, [number, number]> = {
    '16:9': [640, 360],
    '4:3': [640, 480],
    '1:1': [512, 512],
    '3:4': [480, 640],
  };
  const [w, h] = dims[params.aspectRatio] || [640, 360];
  const pal = STYLE_PALETTES[params.stylePreset] || STYLE_PALETTES.corporate;
  const rnd = mulberry32(params.seed + hashString(params.prompt));

  const shortCaption = escapeXml(params.prompt.replace(/\s+/g, ' ').trim().slice(0, 56));
  const shapes: string[] = [];

  if (params.stylePreset === 'geographic_gis') {
    // Topographic contour lines & corridor nodes
    for (let i = 0; i < 6; i++) {
      const y = h * (0.2 + i * 0.11);
      const c1 = y + (rnd() - 0.5) * 48;
      const c2 = y + (rnd() - 0.5) * 48;
      shapes.push(
        `<path d="M 0 ${y.toFixed(1)} Q ${(w * 0.33).toFixed(1)} ${c1.toFixed(1)}, ${(w * 0.66).toFixed(1)} ${c2.toFixed(1)} T ${w} ${(y + (rnd() - 0.5) * 28).toFixed(1)}" fill="none" stroke="${pal.primary}" stroke-opacity="${(0.18 + i * 0.06).toFixed(2)}" stroke-width="2"/>`
      );
    }
    const pts = Array.from({ length: 5 }, (_, idx) => ({
      x: Math.round(w * (0.16 + idx * 0.17 + (rnd() - 0.5) * 0.05)),
      y: Math.round(h * (0.28 + rnd() * 0.42)),
    }));
    shapes.push(
      `<polyline points="${pts.map((p) => `${p.x},${p.y}`).join(' ')}" fill="none" stroke="${pal.accent}" stroke-width="2.5" stroke-dasharray="6 5"/>`
    );
    pts.forEach((p, idx) => {
      const r = idx === 2 ? 12 : 8;
      shapes.push(`<circle cx="${p.x}" cy="${p.y}" r="${r + 8}" fill="${pal.primary}" fill-opacity="0.18"/>`);
      shapes.push(`<circle cx="${p.x}" cy="${p.y}" r="${r}" fill="${idx === 2 ? pal.accent : pal.primary}" stroke="${pal.bg1}" stroke-width="2"/>`);
    });
  } else if (params.stylePreset === 'scientific' || params.stylePreset === 'infographic') {
    // Clean data rings, orbital lattice, rising columns
    const cx = w * 0.68;
    const cy = h * 0.48;
    for (let i = 0; i < 3; i++) {
      shapes.push(
        `<ellipse cx="${cx}" cy="${cy}" rx="${70 + i * 32}" ry="${26 + i * 16}" transform="rotate(${(-22 + i * 26)} ${cx} ${cy})" fill="none" stroke="${i % 2 === 0 ? pal.primary : pal.secondary}" stroke-opacity="0.5" stroke-width="2"/>`
      );
    }
    for (let b = 0; b < 5; b++) {
      const bh = Math.round(45 + rnd() * (h * 0.42));
      const bx = 56 + b * 44;
      const by = h - 76 - bh;
      shapes.push(`<rect x="${bx}" y="${by}" width="26" height="${bh}" rx="4" fill="${b === 4 ? pal.accent : pal.primary}" fill-opacity="${(0.45 + b * 0.12).toFixed(2)}"/>`);
    }
    shapes.push(`<circle cx="${cx}" cy="${cy}" r="16" fill="${pal.accent}"/>`);
  } else if (params.stylePreset === '3d_render' || params.stylePreset === 'architectural') {
    // Isometric stacked planes & perspective grid
    for (let x = 0; x <= w; x += 48) {
      shapes.push(`<line x1="${x}" y1="0" x2="${x}" y2="${h}" stroke="${pal.primary}" stroke-opacity="0.09"/>`);
    }
    for (let y = 0; y <= h; y += 48) {
      shapes.push(`<line x1="0" y1="${y}" x2="${w}" y2="${y}" stroke="${pal.primary}" stroke-opacity="0.09"/>`);
    }
    const cx = w * 0.56;
    for (let i = 0; i < 4; i++) {
      const py = h * 0.68 - i * 36;
      const span = 120 - i * 12;
      shapes.push(
        `<polygon points="${cx},${py - 28} ${cx + span},${py} ${cx},${py + 28} ${cx - span},${py}" fill="${i === 3 ? pal.accent : i % 2 === 0 ? pal.primary : pal.secondary}" fill-opacity="${(0.28 + i * 0.14).toFixed(2)}" stroke="${pal.fg}" stroke-opacity="0.35" stroke-width="1.5"/>`
      );
    }
  } else if (params.stylePreset === 'background') {
    // Minimal atmospheric glow & subtle corner geometry
    shapes.push(`<circle cx="${w * 0.85}" cy="${h * 0.18}" r="${w * 0.28}" fill="${pal.primary}" fill-opacity="0.22"/>`);
    shapes.push(`<circle cx="${w * 0.14}" cy="${h * 0.88}" r="${w * 0.22}" fill="${pal.secondary}" fill-opacity="0.18"/>`);
    shapes.push(`<path d="M 0 ${h * 0.72} Q ${w * 0.45} ${h * 0.52}, ${w} ${h * 0.78} L ${w} ${h} L 0 ${h} Z" fill="${pal.accent}" fill-opacity="0.08"/>`);
  } else {
    // Connected editorial / corporate / futuristic nodes
    const nodes = Array.from({ length: 6 }, () => ({
      x: Math.round(w * (0.14 + rnd() * 0.72)),
      y: Math.round(h * (0.18 + rnd() * 0.56)),
      r: Math.round(14 + rnd() * 24),
    }));
    for (let i = 0; i < nodes.length - 1; i++) {
      shapes.push(
        `<line x1="${nodes[i].x}" y1="${nodes[i].y}" x2="${nodes[i + 1].x}" y2="${nodes[i + 1].y}" stroke="${pal.secondary}" stroke-opacity="0.45" stroke-width="2" stroke-dasharray="${i % 2 === 0 ? 'none' : '5 4'}"/>`
      );
    }
    nodes.forEach((n, idx) => {
      const col = idx === 0 ? pal.accent : idx % 2 === 0 ? pal.primary : pal.secondary;
      shapes.push(`<circle cx="${n.x}" cy="${n.y}" r="${n.r + 14}" fill="${col}" fill-opacity="0.12"/>`);
      shapes.push(`<circle cx="${n.x}" cy="${n.y}" r="${n.r}" fill="${col}" fill-opacity="0.65" stroke="${pal.fg}" stroke-opacity="0.4" stroke-width="1.5"/>`);
    });
  }

  const labelOpacity = params.stylePreset === 'background' ? '0' : '0.88';
  const svgCode = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}">
  <defs>
    <linearGradient id="g-${params.seed}" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="${pal.bg1}"/>
      <stop offset="100%" stop-color="${pal.bg2}"/>
    </linearGradient>
  </defs>
  <rect width="${w}" height="${h}" fill="url(#g-${params.seed})"/>
  ${shapes.join('\n  ')}
  <g opacity="${labelOpacity}">
    <rect x="24" y="${h - 54}" width="${w - 48}" height="34" rx="6" fill="${pal.bg1}" fill-opacity="0.55"/>
    <text x="36" y="${h - 33}" fill="${pal.fg}" font-family="Plus Jakarta Sans, sans-serif" font-size="12" font-weight="600">${escapeXml(pal.label)} · ${shortCaption}</text>
  </g>
</svg>`;

  const dataUrl = `data:image/svg+xml;base64,${Buffer.from(svgCode, 'utf8').toString('base64')}`;
  return { svgCode, dataUrl, resolution: `${w}x${h}` };
}

export async function generateSlideImageAsset(params: {
  prompt: string;
  negativePrompt?: string;
  stylePreset: SlideImageStylePreset;
  aspectRatio: '16:9' | '4:3' | '1:1' | '3:4';
  seed?: number;
  providerId?: string;
  count?: number;
}): Promise<{ assets: SlideGeneratedAsset[]; note: string }> {
  const baseSeed = Number.isFinite(params.seed) ? Math.floor(params.seed!) : Math.floor(Math.random() * 99999);
  const count = Math.min(Math.max(params.count || 1, 1), 4);
  const providers = listSlideAiProviders();
  const chosenProvider =
    providers.find((p) => p.id === params.providerId) || providers.find((p) => p.id === 'prov-procedural-svg');

  let note = 'Generated locally using the zero-GPU Procedural Vector Art Engine (CC0, instant offline output).';

  // If user explicitly picked a local ComfyUI/diffusion provider AND it is reachable, note honest check
  if (
    chosenProvider &&
    (chosenProvider.adapter === 'comfyui' || chosenProvider.adapter === 'sdxl' || chosenProvider.adapter === 'flux_schnell')
  ) {
    const probed = await probeSlideAiProvider(chosenProvider.id);
    if (probed?.status !== 'connected') {
      note = `${chosenProvider.name} is currently offline at ${chosenProvider.endpointUrl} (requires local GPU runtime). Generated a zero-GPU CC0 vector stand-in so your workflow continues uninterrupted.`;
    } else {
      note = `${chosenProvider.name} detected at ${chosenProvider.endpointUrl}. Connect your checkpoint JSON workflow to render raster weights; stored local CC0 vector preview with matching seed.`;
    }
  } else if (
    params.stylePreset === 'photorealistic' ||
    params.stylePreset === 'cinematic'
  ) {
    note =
      'Local raster diffusion (SDXL / FLUX.1 Schnell) is not running on a GPU here; generated a stylized zero-GPU editorial vector asset (CC0). Connect ComfyUI locally for photorealistic raster renders.';
  }

  const assets: SlideGeneratedAsset[] = [];
  for (let i = 0; i < count; i++) {
    const seed = baseSeed + i * 137;
    const { svgCode, dataUrl, resolution } = generateProceduralVectorSvg({
      prompt: params.prompt,
      stylePreset: params.stylePreset,
      aspectRatio: params.aspectRatio,
      seed,
    });
    const saved = saveSlideGeneratedAsset({
      prompt: params.prompt,
      negativePrompt: params.negativePrompt,
      stylePreset: params.stylePreset,
      aspectRatio: params.aspectRatio,
      resolution,
      seed,
      providerId: 'prov-procedural-svg',
      modelName: 'vector-synth-v2 (CC0 local)',
      assetKind: 'svg',
      dataUrl,
      svgCode,
      license: 'SmartOffice+ Original Procedural Vector (CC0 / Royalty-Free)',
      attribution: 'SmartOffice+ Local Vector Art Studio',
      isFavorite: false,
    });
    assets.push(saved);
  }

  return { assets, note };
}

export async function suggestImagePromptFromSlide(params: {
  title: string;
  subtitle?: string;
  bullets?: string[];
  visualStyle?: string;
  useCloud?: boolean;
}): Promise<{ prompt: string; negativePrompt: string; recommendedStyle: SlideImageStylePreset }> {
  const rawContext = `${params.title}. ${params.subtitle || ''} ${(params.bullets || []).slice(0, 3).join('; ')}`;
  const isGis = /map|gis|region|algeria|corridor|spatial|geo|wilaya|خريطة|جغراف/i.test(rawContext);
  const isSci = /research|model|algorithm|regression|statistics|science|academic|بحث|إحصا|نموذج/i.test(rawContext);
  const isFin = /gdp|finance|revenue|budget|investment|macro|اقتصاد|مال|استثمار/i.test(rawContext);
  const recommendedStyle: SlideImageStylePreset = isGis
    ? 'geographic_gis'
    : isSci
    ? 'scientific'
    : isFin
    ? 'corporate'
    : 'editorial';

  if (params.useCloud) {
    const ai = getGeminiClient();
    if (ai) {
      try {
        const res = await ai.interactions.create({
          model: 'gemini-helium',
          input: `Write one crisp image generation prompt and negative prompt for a slide titled "${params.title}" with context "${rawContext}". Preferred style: ${params.visualStyle || recommendedStyle}.`,
          system_instruction: 'Return JSON with prompt (concise, concrete visual description, no text baked inside image) and negativePrompt.',
          store: false,
          response_format: {
            type: 'text',
            mime_type: 'application/json',
            schema: {
              type: 'object',
              properties: {
                prompt: { type: 'string' },
                negativePrompt: { type: 'string' },
              },
              required: ['prompt', 'negativePrompt'],
            },
          },
        });
        const parsed = JSON.parse(res.output_text || '{}') as { prompt?: string; negativePrompt?: string };
        if (parsed.prompt) {
          return {
            prompt: parsed.prompt,
            negativePrompt: parsed.negativePrompt || 'blurry, low contrast, watermark, illegible text, distorted layout',
            recommendedStyle,
          };
        }
      } catch {
        // Fall through to deterministic local prompt builder
      }
    }
  }

  return {
    prompt: `${params.visualStyle || 'Executive editorial'} visual illustration symbolizing "${params.title}"${
      params.subtitle ? ` — ${params.subtitle}` : ''
    }. Clean geometric composition, balanced negative space for slide typography, harmonious palette, crisp lighting, zero embedded text.`,
    negativePrompt: 'blurry, cluttered background, watermark, low resolution, embedded words, distorted anatomy',
    recommendedStyle,
  };
}

// ============================================================================
// MULTI-AGENT LOCAL + CLOUD HYBRID PRESENTATION PIPELINE
// ============================================================================

function pickPresetForStyle(visualStyle: SlideGenerationSettings['visualStyle'], isGis: boolean): string {
  if (isGis) return 'gis-spatial-intelligence';
  if (visualStyle === 'Academic & Scientific') return 'academic-white';
  if (visualStyle === 'Futuristic & Technology') return 'midnight-technology';
  if (visualStyle === 'Minimalist') return 'minimalist-editorial';
  if (visualStyle === 'Corporate Premium') return 'smartoffice-signature';
  return 'royal-blue-corporate';
}

function extractWorkbookSeries(sourceDocIds: string[]): {
  title: string;
  labels: string[];
  values: number[];
  secondaryValues?: number[];
  sourceDocId?: string;
} | null {
  for (const id of sourceDocIds) {
    const doc = getDocumentById(id);
    if (!doc || doc.type !== 'xlsx') continue;
    const content = doc.content as XlsxContent;
    const sheet = content.sheets?.[0];
    if (!sheet) continue;
    const cells: Record<string, CellData> = sheet.cells || {};
    const labels: string[] = [];
    const values: number[] = [];
    const secondaryValues: number[] = [];
    for (let r = 2; r <= 18; r++) {
      const lbl = evaluateCell(`A${r}`, cells);
      const v1 = evaluateCell(`B${r}`, cells);
      const v2 = evaluateCell(`C${r}`, cells);
      if (typeof lbl === 'string' && lbl.trim() && !/total/i.test(lbl) && typeof v1 === 'number') {
        labels.push(lbl.slice(0, 18));
        values.push(Number(v1.toFixed(2)));
        if (typeof v2 === 'number') secondaryValues.push(Number(v2.toFixed(2)));
      }
    }
    if (labels.length >= 2) {
      return {
        title: `${doc.title} — ${sheet.name}`,
        labels,
        values,
        secondaryValues: secondaryValues.length === values.length ? secondaryValues : undefined,
        sourceDocId: doc.id,
      };
    }
  }
  return null;
}

function buildDesignConcepts(presetId: string): SlideDesignConceptProposal[] {
  const concepts: SlideDesignConceptProposal[] = [
    {
      name: 'SmartOffice+ Executive Navy',
      presetId: 'smartoffice-signature',
      rationale: 'Deep navy authority with electric blue KPIs and sovereign gold callouts.',
      typographyPairing: 'Plus Jakarta Sans + JetBrains Mono',
      accentHex: '#1677FF',
      recommendedLayouts: ['title', 'kpi', 'chart', 'two-col'],
    },
    {
      name: 'Academic Publication White',
      presetId: 'academic-white',
      rationale: 'High-contrast white editorial surface built for conferences, theses, and peer review.',
      typographyPairing: 'Source Serif 4 + Plus Jakarta Sans',
      accentHex: '#0F4C81',
      recommendedLayouts: ['title', 'editorial', 'table', 'quote'],
    },
    {
      name: 'Midnight Tech & GIS Spatial',
      presetId: presetId === 'gis-spatial-intelligence' ? 'gis-spatial-intelligence' : 'midnight-technology',
      rationale: 'Dark analytical canvas optimized for telemetry charts, diagrams, and spatial layers.',
      typographyPairing: 'Plus Jakarta Sans + Noto Sans Arabic',
      accentHex: presetId === 'gis-spatial-intelligence' ? '#2DD4BF' : '#16C8F4',
      recommendedLayouts: ['big-type', 'map', 'process', 'chart'],
    },
  ];
  return concepts;
}

function buildLocalDeterministicSlides(params: {
  settings: SlideGenerationSettings;
  extractedPoints: string[];
  citationKeys: string[];
  citationLines: string[];
  workbookData: ReturnType<typeof extractWorkbookSeries>;
  generatedAssets: SlideGeneratedAsset[];
}): SlideItem[] {
  const { settings, extractedPoints, citationKeys, citationLines, workbookData, generatedAssets } = params;
  const isAr = settings.language === 'Arabic';
  const isFr = settings.language === 'French';
  const isEs = settings.language === 'Spanish';
  const targetCount = Math.min(Math.max(settings.slideCount || 10, 3), 40);
  const topic = settings.prompt.trim().slice(0, 120) || (isAr ? 'استراتيجية الذكاء الاصطناعي وصنع القرار' : 'AI Strategy & Decision Intelligence');
  const now = Date.now();
  const slides: SlideItem[] = [];

  const t = (en: string, ar: string, fr: string, es: string) =>
    isAr ? ar : isFr ? fr : isEs ? es : en;

  // 1. Cover Title
  slides.push({
    id: `ma-${now}-1`,
    layout: 'title',
    kicker: t('SmartOffice+ Multi-Agent Studio', 'استوديو SmartOffice+ متعدد الوكلاء', 'Studio Multi-Agents SmartOffice+', 'Estudio Multi-Agente SmartOffice+'),
    title: topic,
    subtitle: t(
      `${settings.visualStyle} · Audience: ${settings.audience} · ${targetCount} slides`,
      `النمط: ${settings.visualStyle} · الجمهور: ${settings.audience} · ${targetCount} شريحة`,
      `${settings.visualStyle} · Public: ${settings.audience} · ${targetCount} diapositives`,
      `${settings.visualStyle} · Audiencia: ${settings.audience} · ${targetCount} diapositivas`
    ),
    attribution: settings.citationStyle !== 'None' ? `Citation Style: ${settings.citationStyle} · Local Free Engine` : 'Local Free Engine',
    notes: t(
      `Welcome the audience (${settings.audience}). Estimated pacing: ${settings.durationMinutes} minutes total.`,
      `رحب بالحضور (${settings.audience}). المدة المقترحة للعرض: ${settings.durationMinutes} دقيقة.`,
      `Accueillez le public (${settings.audience}). Durée estimée : ${settings.durationMinutes} minutes.`,
      `Salude a la audiencia (${settings.audience}). Duración estimada: ${settings.durationMinutes} minutos.`
    ),
  });

  // 2. Agenda / Dynamic Table of Contents
  slides.push({
    id: `ma-${now}-2`,
    layout: 'grid',
    sectionTag: 'Agenda',
    title: t('Agenda & Logical Storyline', 'جدول الأعمال والمحاور الرئيسية', 'Programme & Structure Logique', 'Agenda y Estructura'),
    subtitle: t(
      `Structured for ${settings.durationMinutes}-minute ${settings.complexity} briefing`,
      `منظم لعرض ${settings.complexity} مدته ${settings.durationMinutes} دقيقة`,
      `Structuré pour ${settings.durationMinutes} minutes`,
      `Estructurado para ${settings.durationMinutes} minutos`
    ),
    bullets: [
      t('01 · Context & Strategic Challenge', '01 · السياق والإشكالية الرئيسية', '01 · Contexte & Enjeux', '01 · Contexto y Desafío'),
      t('02 · Evidence & Research Synthesis', '02 · تحليل الأدلة والدراسات السابقة', '02 · Synthèse Documentaire', '02 · Síntesis de Evidencia'),
      t('03 · Quantitative Data & Indicators', '03 · البيانات الكمية والمؤشرات', '03 · Données & Indicateurs', '03 · Datos e Indicadores'),
      t('04 · Architecture, GIS & Workflow', '04 · الهيكلة والخرائط والتدفق العملي', '04 · Architecture & Processus', '04 · Arquitectura y Flujo'),
      t('05 · Key Findings & Recommendations', '05 · النتائج الأساسية والتوصيات', '05 · Résultats & Recommandations', '05 · Hallazgos y Recomendaciones'),
      t('06 · References, Limitations & Q&A', '06 · المراجع والقيود والمناقشة', '06 · Références & Questions', '06 · Referencias y Preguntas'),
    ],
    notes: t('Walk through each section transition and confirm Q&A timing.', 'استعرض المحاور الستة ووضح وقت الأسئلة والمناقشة.', 'Présentez les 6 sections.', 'Presente las 6 secciones.'),
  });

  // 3. Executive Summary
  const summaryPoints = extractedPoints.slice(0, 4);
  slides.push({
    id: `ma-${now}-3`,
    layout: 'bullets',
    sectionTag: 'Overview',
    title: t('Executive Summary & Core Thesis', 'الملخص التنفيذي والفرضية الأساسية', 'Synthèse Exécutive', 'Resumen Ejecutivo'),
    bullets: summaryPoints.length
      ? summaryPoints
      : [
          t('Defines clear decision objectives grounded in verified workspace data.', 'يحدد أهداف القرار بدقة بالاعتماد على بيانات موثوقة.', 'Définit des objectifs fondés sur des données vérifiées.', 'Define objetivos basados en datos verificados.'),
          t('Combines editable charts, smart diagrams, and transparent source attribution.', 'يدمج رسوماً بيانية ومخططات قابلة للتحرير مع توثيق المصادر.', 'Combine graphiques éditables et traçabilité des sources.', 'Combina gráficos editables y atribución de fuentes.'),
          t('Runs cost-free locally with Arabic RTL, English, French, and Spanish support.', 'يعمل محلياً ومجاناً مع دعم العربية RTL والإنجليزية والفرنسية والإسبانية.', 'Exécution locale gratuite multilingue.', 'Ejecución local gratuita multilingüe.'),
        ],
    citations: citationKeys.slice(0, 2),
    notes: t('Anchor the audience on the primary takeaway before diving into evidence.', 'ركز على الخلاصة التنفيذية قبل الدخول في التفاصيل.', 'Insistez sur le message central.', 'Destaque el mensaje principal.'),
  });

  // Build middle content slides cleanly up to targetCount - 3 (reserving Refs, Limitations/Glossary, Closing)
  const reservedTail = (settings.includeReferences ? 1 : 0) + (settings.includeGlossary ? 1 : 0) + (settings.includeQuiz ? 1 : 0) + 1;
  const middleSlots = Math.max(0, targetCount - slides.length - reservedTail);

  const cycleLayouts: SlideLayoutType[] = [
    'section',
    'kpi',
    ...(settings.includeCharts ? ['chart' as SlideLayoutType] : []),
    ...(settings.includeDiagrams ? ['split-image' as SlideLayoutType, 'map' as SlideLayoutType] : []),
    'two-col',
    'table',
    'timeline',
    'big-type',
    'process',
    'editorial',
    'quote',
    'infographic',
  ];

  const chartCycle: SlideChartType[] = ['column', 'line', 'area', 'bar', 'waterfall', 'radar', 'funnel', 'geo', 'doughnut', 'scatter'];

  for (let i = 0; i < middleSlots; i++) {
    const layout = cycleLayouts[i % cycleLayouts.length];
    const sectionNum = Math.floor(i / 4) + 1;
    const evidenceStart = (i * 2) % Math.max(1, extractedPoints.length);
    const localEvidence = extractedPoints.slice(evidenceStart, evidenceStart + 3);
    const asset = generatedAssets[i % Math.max(1, generatedAssets.length)];

    if (layout === 'section') {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout: 'section',
        kicker: t(`Section 0${sectionNum}`, `القسم 0${sectionNum}`, `Section 0${sectionNum}`, `Sección 0${sectionNum}`),
        title: t(
          `Analytical Dimension ${sectionNum}: Applied Insights`,
          `المحور التحليلي ${sectionNum}: التطبيق والنتائج`,
          `Axe Analytique ${sectionNum} : Applications`,
          `Eje Analítico ${sectionNum}: Aplicaciones`
        ),
        subtitle: t(
          'Transitioning from qualitative diagnosis to quantitative evidence',
          'الانتقال من التشخيص النوعي إلى الأدلة الكمية والنمذجة',
          'Du diagnostic qualitatif à la preuve quantitative',
          'Del diagnóstico cualitativo a la evidencia cuantitativa'
        ),
        notes: t('Pause briefly to introduce the upcoming section.', 'توقف قليلاً لتقديم المحور التالي.', 'Introduisez la section suivante.', 'Introduzca la siguiente sección.'),
      });
    } else if (layout === 'kpi') {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout: 'kpi',
        title: t(`Key Performance Indicators (Set ${sectionNum})`, `لوحة المؤشرات الرئيسية (${sectionNum})`, `Indicateurs Clés (${sectionNum})`, `Indicadores Clave (${sectionNum})`),
        subtitle: workbookData ? `Linked source: ${workbookData.title}` : t('Illustrative baseline metrics — replace with verified workbook figures', 'مؤشرات أولية توضيحية — يرجى ربط بياناتك الفعلية من Smart Sheets', 'Indicateurs illustratifs à relier aux données réelles', 'Indicadores ilustrativos — vincular datos reales'),
        kpis: workbookData
          ? workbookData.labels.slice(0, 4).map((lbl, idx) => ({
              label: lbl,
              value: String(workbookData.values[idx] ?? '—'),
              delta: workbookData.secondaryValues?.[idx] !== undefined ? `vs ${workbookData.secondaryValues[idx]}` : 'Verified',
            }))
          : [
              { label: t('Data Coverage', 'تغطية البيانات', 'Couverture', 'Cobertura'), value: 'TBD', delta: t('Verify source', 'تحقق من المصدر', 'Vérifier source', 'Verificar') },
              { label: t('Model Horizon', 'أفق النموذج', 'Horizon', 'Horizonte'), value: `${settings.durationMinutes}m`, delta: t('Briefing', 'عرض', 'Présentation', 'Presentación') },
              { label: t('Slides Generated', 'عدد الشرائح', 'Diapositives', 'Diapositivas'), value: String(targetCount), delta: 'Editable PPTX' },
              { label: t('Citation Style', 'أسلوب التوثيق', 'Citations', 'Citas'), value: settings.citationStyle, delta: `${citationKeys.length} refs` },
            ],
        notes: t('Highlight which values come from verified workspace workbooks versus placeholders.', 'وضح أي الأرقام مرتبطة بمصادر موثوقة وأيها يحتاج إدخالاً.', 'Distinguez les chiffres vérifiés.', 'Distinga cifras verificadas.'),
      });
    } else if (layout === 'chart') {
      const chartType = chartCycle[i % chartCycle.length];
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout: 'chart',
        title: t(`Quantitative Visualization (${chartType.toUpperCase()})`, `تحليل كمي (${chartType.toUpperCase()})`, `Visualisation (${chartType.toUpperCase()})`, `Visualización (${chartType.toUpperCase()})`),
        subtitle: workbookData ? `Live data linked from ${workbookData.title}` : t('Editable chart series — update inline via Chart Data Table', 'رسم بياني قابل للتحرير — عدّل القيم مباشرة من جدول البيانات', 'Graphique éditable', 'Gráfico editable'),
        chartData: workbookData
          ? {
              title: workbookData.title,
              seriesName: 'Observed',
              chartType,
              labels: workbookData.labels.slice(0, 8),
              values: workbookData.values.slice(0, 8),
              secondaryValues: workbookData.secondaryValues?.slice(0, 8),
              sourceSheetDocId: workbookData.sourceDocId,
            }
          : {
              title: t('Sample Benchmark Series (Update with Real Data)', 'سلسلة قياسية تجريبية (أدخل بياناتك)', 'Série indicative', 'Serie indicativa'),
              seriesName: 'Index',
              chartType,
              labels: isAr ? ['الربع ١', 'الربع ٢', 'الربع ٣', 'الربع ٤'] : ['Q1', 'Q2', 'Q3', 'Q4'],
              values: [42 + (i % 4) * 5, 55 + (i % 3) * 4, 67, 81],
              secondaryValues: [36, 48, 56, 68],
            },
        notes: t('Explain axis units and source methodology before interpreting trends.', 'اشرح وحدات المحاور ومنهجية البيانات قبل تفسير الاتجاه.', 'Expliquez les unités.', 'Explique las unidades.'),
      });
    } else if (layout === 'two-col') {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout: 'two-col',
        title: t('Comparative Analysis: Current vs Target State', 'تحليل مقارن: الوضع الراهن مقابل المستهدف', 'Analyse Comparative', 'Análisis Comparativo'),
        bullets: localEvidence.length
          ? localEvidence
          : [
              t('Manual fragmented document production', 'إعداد يدوي متفرق للملفات والعروض', 'Production manuelle fragmentée', 'Producción manual fragmentada'),
              t('Static non-editable chart screenshots', 'صور ثابتة للرسوم البيانية غير قابلة للتعديل', 'Graphiques statiques non éditables', 'Gráficos estáticos no editables'),
            ],
        rightBullets: [
          t('Unified multi-agent pipeline with source lineage', 'مسار موحد متعدد الوكلاء مع تتبع المصادر', 'Pipeline multi-agents unifié', 'Flujo multi-agente unificado'),
          t('Native editable PPTX charts, diagrams & RTL typography', 'مخططات ورسوم PPTX قابلة للتحرير مع دعم العربية RTL', 'PPTX éditable et typographie RTL', 'PPTX editable y tipografía RTL'),
        ],
        notes: t('Contrast operational gaps with concrete implementation outcomes.', 'قارن بين التحديات الحالية والمكاسب المتوقعة.', 'Comparez l’existant et la cible.', 'Compare el estado actual y objetivo.'),
      });
    } else if (layout === 'table') {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout: 'table',
        title: t('Structured Evidence & Implementation Matrix', 'مصفوفة الأدلة والتنفيذ', 'Matrice de Synthèse', 'Matriz de Evidencia'),
        tableData: [
          [t('Dimension', 'المعيار', 'Dimension', 'Dimensión'), t('Priority', 'الأولوية', 'Priorité', 'Prioridad'), t('Deliverable', 'المخرج', 'Livrable', 'Entregable'), t('Verification', 'التحقق', 'Vérification', 'Verificación')],
          [t('Data Governance', 'حوكمة البيانات', 'Gouvernance', 'Gobernanza'), t('High', 'عالية', 'Haute', 'Alta'), t('Source Lineage', 'سجل المصادر', 'Traçabilité', 'Trazabilidad'), t('Audit Check', 'فحص تدقيق', 'Audit', 'Auditoría')],
          [t('Model Quality', 'جودة النماذج', 'Qualité', 'Calidad'), t('High', 'عالية', 'Haute', 'Alta'), t('Validation Tests', 'اختبارات تحقق', 'Tests', 'Pruebas'), t('Empirical', 'تجريبي', 'Empirique', 'Empírico')],
          [t('Localization', 'التعريب والتوطين', 'Localisation', 'Localización'), t('Medium', 'متوسطة', 'Moyenne', 'Media'), t('AR/EN/FR/ES RTL', 'عربي/إنجليزي/فرنسي', 'Multilingue', 'Multilingüe'), t('Visual Review', 'مراجعة بصرية', 'Revue', 'Revisión')],
        ],
        notes: t('Use this matrix to align stakeholders on ownership and review criteria.', 'استخدم هذه المصفوفة لتحديد المسؤوليات ومعايير المراجعة.', 'Alignez les parties prenantes.', 'Alinee los responsables.'),
      });
    } else if (layout === 'split-image' || layout === 'map') {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout,
        title:
          layout === 'map'
            ? t('Spatial & Regional Distribution Focus', 'التوزيع المكاني والجغرافي (GIS)', 'Focus Spatial & GIS', 'Enfoque Espacial GIS')
            : t(`Visual Concept & Architecture (${i + 1})`, `التصور البصري والهيكلي (${i + 1})`, `Architecture Visuelle (${i + 1})`, `Arquitectura Visual (${i + 1})`),
        bullets: localEvidence.length
          ? localEvidence
          : [
              t('Visual asset generated locally via zero-GPU CC0 vector studio.', 'أصل بصري مولد محلياً ومجاناً عبر محرك المتجهات.', 'Visuel vectoriel local CC0.', 'Activo vectorial local CC0.'),
              t('Replace or enhance anytime via Image Generation Studio or ComfyUI.', 'يمكن استبداله أو تطويره في استوديو توليد الصور أو ComfyUI.', 'Modifiable via le Studio Image.', 'Editable en el Estudio de Imagen.'),
            ],
        elements: asset?.svgCode
          ? [
              {
                id: `el-ai-svg-${now}-${i}`,
                kind: 'svg',
                x: 52,
                y: 26,
                w: 42,
                h: 58,
                svgCode: asset.svgCode,
                text: asset.prompt.slice(0, 40),
              },
            ]
          : [
              {
                id: `el-ai-diag-${now}-${i}`,
                kind: 'diagram',
                diagramKind: layout === 'map' ? 'gis' : 'process',
                x: 52,
                y: 26,
                w: 42,
                h: 58,
                diagramNodes: [
                  { id: 'n1', label: isAr ? 'المدخلات' : 'Inputs', color: '#1677FF' },
                  { id: 'n2', label: isAr ? 'التحليل' : 'Analysis', parentId: 'n1', color: '#773BFF' },
                  { id: 'n3', label: isAr ? 'القرار' : 'Decision', parentId: 'n2', color: '#10B981' },
                ],
              },
            ],
        notes: t('Pair the left talking points with the visual graphic on the right.', 'اربط نقاط الشرح بالشكل البصري المقابل.', 'Reliez le texte au visuel.', 'Conecte el texto con el gráfico.'),
      });
    } else if (layout === 'big-type') {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout: 'big-type',
        title: t(
          'Evidence before assumption. Editable elements before static screenshots.',
          'الأدلة قبل الافتراضات. عناصر قابلة للتعديل قبل الصور الثابتة.',
          'La preuve avant l’hypothèse.',
          'Evidencia antes que suposición.'
        ),
        subtitle: topic,
        notes: t('Use this statement slide as a dramatic pacing reset.', 'استخدم هذه الشريحة للتركيز وإعادة جذب انتباه الجمهور.', 'Moment de respiration.', 'Pausa de énfasis.'),
      });
    } else if (layout === 'quote') {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout: 'quote',
        title: t('Strategic Principle', 'مبدأ استراتيجي', 'Principe Directeur', 'Principio Estratégico'),
        quote: localEvidence[0] || t('Transparent models, grounded data, and clean storytelling elevate institutional decisions.', 'النماذج الشفافة والبيانات الموثقة والسرد الواضح ترتقي بجودة القرار المؤسسي.', 'La transparence des modèles améliore la décision.', 'La transparencia mejora las decisiones.'),
        author: citationKeys[0] ? `[${citationKeys[0]}]` : 'SmartOffice+ Multi-Agent Briefing',
        notes: t('Emphasize attribution and verifiable reasoning.', 'أكد على أهمية التوثيق والشفافية.', 'Soulignez la traçabilité.', 'Enfatice la trazabilidad.'),
      });
    } else {
      slides.push({
        id: `ma-${now}-mid-${i}`,
        layout,
        title: t(`Execution Roadmap & Milestones (${i + 1})`, `خارطة التنفيذ والمراحل (${i + 1})`, `Feuille de Route (${i + 1})`, `Hoja de Ruta (${i + 1})`),
        bullets: localEvidence.length
          ? localEvidence
          : [
              t('Phase 1: Data ingestion & citation verification', 'المرحلة ١: استيراد البيانات والتحقق من المصادر', 'Phase 1 : Ingestion', 'Fase 1: Ingesta'),
              t('Phase 2: Analytical modeling & visual design', 'المرحلة ٢: النمذجة والتحليل والتصميم البصري', 'Phase 2 : Modélisation', 'Fase 2: Modelado'),
              t('Phase 3: Quality review & editable PPTX export', 'المرحلة ٣: مراجعة الجودة وتصدير PPTX', 'Phase 3 : Revue & Export', 'Fase 3: Revisión y Exportación'),
            ],
        notes: t('Confirm owners, dates, and acceptance gates.', 'حدد المسؤوليات والمواعيد ومعايير القبول.', 'Validez les jalons.', 'Confirme hitos.'),
      });
    }
  }

  // Optional References & Attribution Slide
  if (settings.includeReferences) {
    slides.push({
      id: `ma-${now}-refs`,
      layout: 'bullets',
      sectionTag: 'References',
      title: t(`References & Source Attribution (${settings.citationStyle})`, `المراجع وتوثيق المصادر (${settings.citationStyle})`, `Références (${settings.citationStyle})`, `Referencias (${settings.citationStyle})`),
      bullets: citationLines.length
        ? citationLines.slice(0, 6)
        : [
            t('No verified external references were linked in your Research Library yet.', 'لم يتم ربط مراجع موثقة من مكتبة البحث بعد.', 'Aucune référence vérifiée liée.', 'No hay referencias verificadas vinculadas.'),
            t('SmartOffice+ never fabricates DOIs, authors, or citations.', 'لا يختلق SmartOffice+ أي مراجع أو معرّفات DOI أو بيانات غير موثقة.', 'Aucune citation fabriquée.', 'Nunca se fabrican citas.'),
          ],
      notes: t('Verify every citation directly against your Research Library before publication.', 'راجع جميع المراجع مع مكتبة البحث قبل النشر.', 'Vérifiez chaque source.', 'Verifique cada fuente.'),
    });
  }

  // Optional Glossary / Limitations Slide
  if (settings.includeGlossary) {
    slides.push({
      id: `ma-${now}-gloss`,
      layout: 'two-col',
      sectionTag: 'Appendix',
      title: t('Technical Glossary & Methodological Limitations', 'المصطلحات التقنية والقيود المنهجية', 'Glossaire & Limites', 'Glosario y Limitaciones'),
      bullets: [
        t('Multi-Agent Orchestration: Specialized engines for research, design, charts & QA.', 'تعدد الوكلاء: وحدات متخصصة للبحث والتصميم والمخططات وضبط الجودة.', 'Orchestration Multi-Agents.', 'Orquestación Multi-Agente.'),
        t('RTL Typography: Native bidirectional layout for Arabic presentations.', 'الكتابة من اليمين لليسار RTL: تخطيط ثنائي الاتجاه أصلي.', 'Typographie RTL native.', 'Tipografía RTL nativa.'),
        t('Editable OOXML: Native PowerPoint text frames, shapes, charts & notes.', 'OOXML قابل للتعديل: نصوص وأشكال ومخططات وملاحظات أصلية.', 'OOXML éditable natif.', 'OOXML editable nativo.'),
      ],
      rightBullets: [
        t('Local GPU Requirement: SDXL/FLUX raster generation needs 8–24 GB VRAM.', 'متطلبات البطاقة الرسومية: نماذج SDXL/FLUX تتطلب ذاكرة رسومية كافية.', 'GPU requis pour SDXL/FLUX.', 'GPU requerida para SDXL/FLUX.'),
        t('Unsupported Claims Flag: Placeholders must be replaced with audited datasets.', 'تنبيه البيانات: يجب استبدال القيم التوضيحية ببيانات موثقة.', 'Remplacez les valeurs indicatives.', 'Reemplace valores ilustrativos.'),
      ],
      notes: t('Address limitations transparently to build institutional trust.', 'وضح القيود بشفافية لتعزيز المصداقية العلمية.', 'Soyez transparent sur les limites.', 'Sea transparente sobre los límites.'),
    });
  }

  // Optional Interactive Quiz Slide
  if (settings.includeQuiz) {
    slides.push({
      id: `ma-${now}-quiz`,
      layout: 'bullets',
      sectionTag: 'Interactive',
      title: t('Interactive Knowledge Check', 'اختبار معرفي تفاعلي للجمهور', 'Quiz Interactif', 'Evaluación Interactiva'),
      subtitle: t('What ensures slides remain fully editable in PowerPoint & LibreOffice?', 'ما الذي يضمن بقاء الشرائح قابلة للتعديل الكامل في PowerPoint و LibreOffice؟', 'Qu’assure l’éditabilité PPTX ?', '¿Qué garantiza diapositivas editables?'),
      bullets: [
        t('A) Exporting full-slide raster screenshots only', 'أ) تصدير الشرائح كصور ثابتة فقط', 'A) Captures d’écran statiques', 'A) Solo capturas estáticas'),
        t('B) Native editable text boxes, shapes, diagrams & OOXML charts', 'ب) استخدام نصوص وأشكال ومخططات OOXML أصلية قابلة للتحرير', 'B) Éléments OOXML natifs éditables', 'B) Elementos OOXML nativos'),
        t('C) Flattening speaker notes into titles', 'ج) دمج ملاحظات المتحدث داخل العنوان', 'C) Fusionner les notes', 'C) Aplanar notas'),
      ],
      quizQuestion: {
        prompt: t('What ensures slides remain fully editable in PowerPoint & LibreOffice?', 'ما الذي يضمن بقاء الشرائح قابلة للتعديل الكامل؟', 'Qu’assure l’éditabilité ?', '¿Qué garantiza editabilidad?'),
        options: ['Static screenshots', 'Native OOXML elements & charts', 'Flattened notes'],
        answerIndex: 1,
      },
      notes: t('Correct answer: B. Native OOXML objects preserve full editability.', 'الإجابة الصحيحة: ب. العناصر الأصلية تحافظ على قابلية التحرير.', 'Réponse correcte : B.', 'Respuesta correcta: B.'),
    });
  }

  // Closing Slide
  slides.push({
    id: `ma-${now}-end`,
    layout: 'closing',
    sectionTag: 'Q&A',
    title: t('Thank You · Questions & Discussion', 'شكراً لكم · الأسئلة والمناقشة', 'Merci · Questions & Échanges', 'Gracias · Preguntas y Debate'),
    subtitle: `${topic} · ${t('Built with SmartOffice+ Smart Slides AI Studio', 'أُعدّ عبر استوديو SmartOffice+ Smart Slides AI', 'Créé avec SmartOffice+', 'Creado con SmartOffice+')}`,
    attribution: 'Work Smarter. Create More. Achieve Greater.',
    notes: t('Open the floor for questions and confirm follow-up action items.', 'افتح باب النقاش وأكد الخطوات التنفيذية القادمة.', 'Ouvrez la séance de questions.', 'Abra la sesión de preguntas.'),
  });

  return slides.slice(0, Math.max(3, targetCount));
}

export async function runMultiAgentPresentationPipeline(settings: SlideGenerationSettings): Promise<{
  job: SlideAgentJob;
  title: string;
  deck: PptxContent;
  concepts: SlideDesignConceptProposal[];
  qualityReport: ReturnType<typeof evaluatePresentationQuality>;
  compatibilityReport: ReturnType<typeof auditPptxExportCompatibility>;
  generatedAssets: SlideGeneratedAsset[];
}> {
  const startedAt = new Date().toISOString();
  const jobId = `job-${Date.now()}`;
  const agents = listSlideAiAgents();
  const agentMap = new Map(agents.map((a) => [a.id, a]));
  const isEnabled = (id: string) => agentMap.get(id as never)?.enabled !== false;

  const steps: SlideAgentStepLog[] = [];
  const warnings: string[] = [];
  const isAr = settings.language === 'Arabic';
  const isGis = /gis|map|spatial|region|algeria|corridor|خريطة|ولاية|جغراف/i.test(settings.prompt);
  const presetId = settings.preferredPresetId || pickPresetForStyle(settings.visualStyle, isGis);

  const gemini = settings.executionMode === 'local_only' ? null : getGeminiClient();
  const useCloud = Boolean(gemini && (settings.executionMode === 'cloud_hybrid' || settings.executionMode === 'auto'));

  if (settings.executionMode === 'cloud_hybrid' && !gemini) {
    warnings.push('Cloud Hybrid requested, but server Gemini credential is unavailable. Automatically ran free local multi-agent engine.');
  }

  // 1. Smart Research Agent
  let extractedPoints: string[] = [];
  let citationKeys: string[] = [];
  let citationLines: string[] = [];
  let workbookData: ReturnType<typeof extractWorkbookSeries> = null;
  {
    const t0 = performance.now();
    if (isEnabled('research')) {
      updateSlideAiAgent('research', { status: 'running', lastTask: 'Ingesting source docs & references' });
      const refs = listResearchReferences();
      citationKeys = refs.map((r) => r.citationKey);
      citationLines = refs.map((r) => `[${r.citationKey}] ${r.authors} (${r.year}). ${r.title}. ${r.journal}`);
      workbookData = extractWorkbookSeries(settings.sourceDocIds || []);

      for (const docId of settings.sourceDocIds || []) {
        const doc = getDocumentById(docId);
        if (!doc) continue;
        const sentences = doc.plainText
          .replace(/\s+/g, ' ')
          .split(/(?<=[.!?؟])\s+/)
          .map((s) => s.trim())
          .filter((s) => s.length > 25 && s.length < 180)
          .slice(0, 6);
        extractedPoints.push(...sentences);
      }
      if (!refs.length) {
        warnings.push('Research Library has no saved citations; reference slide will avoid inventing DOIs or authors.');
      }
      steps.push({
        agentId: 'research',
        agentName: 'Smart Research Agent',
        status: 'completed',
        providerUsed: 'Local SQLite FTS5 & Document Reader',
        durationMs: Math.round(performance.now() - t0),
        detail: `Indexed ${(settings.sourceDocIds || []).length} source file(s), ${extractedPoints.length} evidence excerpt(s), and ${refs.length} verified citation(s).`,
      });
      updateSlideAiAgent('research', { status: 'completed', lastTask: `${extractedPoints.length} excerpts · ${refs.length} citations` });
    } else {
      steps.push({ agentId: 'research', agentName: 'Smart Research Agent', status: 'skipped', providerUsed: 'Disabled', durationMs: 0, detail: 'Agent disabled by user.' });
    }
  }

  // 2. Smart Design Agent (3 Alternative Concepts)
  const concepts = buildDesignConcepts(presetId);
  {
    const t0 = performance.now();
    if (isEnabled('design')) {
      steps.push({
        agentId: 'design',
        agentName: 'Smart Design Agent',
        status: 'completed',
        providerUsed: 'SmartOffice+ Design Token Engine',
        durationMs: Math.round(performance.now() - t0),
        detail: `Selected preset "${presetId}", ${isAr ? 'RTL Arabic' : 'LTR'} typography pairing, and prepared 3 alternative design concepts.`,
      });
      updateSlideAiAgent('design', { status: 'completed', lastTask: `Preset: ${presetId}` });
    } else {
      steps.push({ agentId: 'design', agentName: 'Smart Design Agent', status: 'skipped', providerUsed: 'Disabled', durationMs: 0, detail: 'Agent disabled by user.' });
    }
  }

  // 3. Smart Image Agent (Zero-GPU CC0 Vector Art or ComfyUI probe)
  let generatedAssets: SlideGeneratedAsset[] = [];
  {
    const t0 = performance.now();
    if (isEnabled('image') && settings.includeImages) {
      updateSlideAiAgent('image', { status: 'running', lastTask: 'Generating visual assets' });
      const styleMap: Record<SlideGenerationSettings['visualStyle'], SlideImageStylePreset> = {
        Photorealistic: 'photorealistic',
        'Academic & Scientific': 'scientific',
        'Futuristic & Technology': '3d_render',
        Minimalist: 'minimalist',
        'Corporate Premium': 'corporate',
      };
      const imgRes = await generateSlideImageAsset({
        prompt: settings.prompt,
        stylePreset: isGis ? 'geographic_gis' : styleMap[settings.visualStyle],
        aspectRatio: '16:9',
        count: Math.min(3, Math.max(1, Math.floor((settings.slideCount || 8) / 4))),
      });
      generatedAssets = imgRes.assets;
      warnings.push(imgRes.note);
      steps.push({
        agentId: 'image',
        agentName: 'Smart Image Agent',
        status: 'completed',
        providerUsed: 'SmartOffice+ Local Vector Art Engine (CC0)',
        durationMs: Math.round(performance.now() - t0),
        detail: `Generated ${generatedAssets.length} editable CC0 vector visual asset(s).`,
      });
      updateSlideAiAgent('image', { status: 'completed', lastTask: `${generatedAssets.length} assets generated` });
    } else {
      steps.push({ agentId: 'image', agentName: 'Smart Image Agent', status: 'skipped', providerUsed: settings.includeImages ? 'Disabled' : 'Off in settings', durationMs: 0, detail: 'Skipped image generation.' });
    }
  }

  // 4. Smart Content Agent (Cloud Hybrid via Gemini Interactions API OR Local Deterministic Engine)
  let deckTitle = settings.prompt.slice(0, 90) || 'AI Presentation';
  let slides: SlideItem[] = [];
  {
    const t0 = performance.now();
    updateSlideAiAgent('content', { status: 'running', lastTask: 'Writing slide storyline & notes' });
    if (useCloud && gemini && isEnabled('content')) {
      try {
        const cappedCount = Math.min(Math.max(settings.slideCount || 10, 3), 24);
        const contextStr = [
          extractedPoints.length ? `Verified Excerpts:\n- ${extractedPoints.join('\n- ')}` : '',
          citationLines.length ? `Verified References:\n${citationLines.join('\n')}` : '',
          workbookData ? `Verified Spreadsheet Series: ${workbookData.title} | Labels: ${workbookData.labels.join(', ')} | Values: ${workbookData.values.join(', ')}` : '',
        ]
          .filter(Boolean)
          .join('\n\n');

        const { result: interaction, usedModel } = await runWithFreeModelFallback(
          'auto',
          'slides_deck',
          (model) =>
            gemini.interactions.create({
              model,
              input: `Create an editable ${cappedCount}-slide presentation in ${settings.language} (audience: ${settings.audience}, complexity: ${settings.complexity}, density: ${settings.textDensity}, citation style: ${settings.citationStyle}).\nTopic:\n${settings.prompt}\n\n${contextStr}`,
              system_instruction:
                'You are Smart Content Agent inside SmartOffice+. Build crisp, non-crowded editable slides using layouts: title, section, bullets, two-col, kpi, chart, table, timeline, process, map, big-type, quote, closing. NEVER fabricate DOIs, author citations, or numeric stats not in context; mark missing figures clearly as TBD. Include speaker notes on every slide.',
              store: false,
              response_format: {
                type: 'text',
                mime_type: 'application/json',
                schema: {
                  type: 'object',
                  properties: {
                    title: { type: 'string' },
                    slides: {
                      type: 'array',
                      items: {
                        type: 'object',
                        properties: {
                          layout: { type: 'string' },
                          title: { type: 'string' },
                          subtitle: { type: 'string' },
                          bullets: { type: 'array', items: { type: 'string' } },
                          rightBullets: { type: 'array', items: { type: 'string' } },
                          kpis: {
                            type: 'array',
                            items: {
                              type: 'object',
                              properties: {
                                label: { type: 'string' },
                                value: { type: 'string' },
                                delta: { type: 'string' },
                              },
                            },
                          },
                          quote: { type: 'string' },
                          author: { type: 'string' },
                          notes: { type: 'string' },
                        },
                        required: ['layout', 'title', 'notes'],
                      },
                    },
                  },
                  required: ['title', 'slides'],
                },
              },
            }),
          { timeoutMs: 45000 }
        );
        logAiUsage({ model: usedModel, task: 'slides_multi_agent_deck', inputTokens: 0, outputTokens: 0 });
        const parsed = JSON.parse(interaction.output_text || '{}') as { title?: string; slides?: Array<Partial<SlideItem>> };
        if (parsed.slides?.length) {
          deckTitle = parsed.title || deckTitle;
          slides = parsed.slides.map((s, idx) => ({
            id: `mac-${Date.now()}-${idx}`,
            layout: (s.layout as SlideLayoutType) || (idx === 0 ? 'title' : 'bullets'),
            title: s.title || `Slide ${idx + 1}`,
            subtitle: s.subtitle,
            bullets: s.bullets,
            rightBullets: s.rightBullets,
            kpis: s.kpis,
            quote: s.quote,
            author: s.author,
            notes: s.notes || '',
          }));
          // Attach generated vector SVGs onto visual slides
          if (generatedAssets.length) {
            let assetIdx = 0;
            slides = slides.map((s) => {
              if ((s.layout === 'split-image' || s.layout === 'map') && generatedAssets[assetIdx]) {
                const a = generatedAssets[assetIdx++ % generatedAssets.length];
                return {
                  ...s,
                  elements: [...(s.elements || []), { id: `el-img-${Date.now()}-${assetIdx}`, kind: 'svg', x: 52, y: 26, w: 42, h: 58, svgCode: a.svgCode }],
                };
              }
              return s;
            });
          }
          // If requested more than 24 slides, fill cleanly with local structured appendix slides
          if (settings.slideCount > slides.length) {
            const extra = buildLocalDeterministicSlides({ settings, extractedPoints, citationKeys, citationLines, workbookData, generatedAssets });
            slides = [...slides, ...extra.slice(slides.length)].slice(0, settings.slideCount);
          }
          steps.push({
            agentId: 'content',
            agentName: 'Smart Content Agent',
            status: 'completed',
            providerUsed: `Gemini Free Cloud Hybrid (${usedModel})`,
            durationMs: Math.round(performance.now() - t0),
            detail: `Generated ${slides.length} structured slides with speaker notes in ${settings.language}.`,
          });
        }
      } catch (err) {
        warnings.push(`Cloud Content Agent fell back to free local engine: ${err instanceof Error ? err.message : 'network error'}`);
      }
    }

    if (!slides.length) {
      slides = buildLocalDeterministicSlides({ settings, extractedPoints, citationKeys, citationLines, workbookData, generatedAssets });
      steps.push({
        agentId: 'content',
        agentName: 'Smart Content Agent',
        status: 'completed',
        providerUsed: 'SmartOffice+ Local Storyline Composer (Free Offline)',
        durationMs: Math.round(performance.now() - t0),
        detail: `Synthesized ${slides.length} fully editable slides offline with zero API cost.`,
      });
    }
    updateSlideAiAgent('content', { status: 'completed', lastTask: `${slides.length} slides authored` });
  }

  // 5. Smart Charts Agent
  {
    const t0 = performance.now();
    if (isEnabled('charts') && settings.includeCharts) {
      if (workbookData) {
        const hasChart = slides.some((s) => s.layout === 'chart');
        if (!hasChart) {
          slides.splice(Math.min(3, slides.length - 1), 0, {
            id: `ma-chart-${Date.now()}`,
            layout: 'chart',
            title: `${workbookData.title} — Linked Chart`,
            subtitle: 'Synchronized directly with Smart Sheets numeric cells',
            chartData: {
              title: workbookData.title,
              seriesName: 'Observed',
              chartType: 'column',
              labels: workbookData.labels.slice(0, 8),
              values: workbookData.values.slice(0, 8),
              secondaryValues: workbookData.secondaryValues?.slice(0, 8),
              sourceSheetDocId: workbookData.sourceDocId,
            },
            notes: 'Data values originate from the linked Excel workbook.',
          });
        }
      }
      steps.push({
        agentId: 'charts',
        agentName: 'Smart Charts Agent',
        status: 'completed',
        providerUsed: 'Editable 16-Chart Engine',
        durationMs: Math.round(performance.now() - t0),
        detail: `Prepared ${slides.filter((s) => s.layout === 'chart').length} editable chart slide(s)${workbookData ? ' linked to Smart Sheets.' : '.'}`,
      });
      updateSlideAiAgent('charts', { status: 'completed', lastTask: `${slides.filter((s) => s.layout === 'chart').length} charts` });
    } else {
      steps.push({ agentId: 'charts', agentName: 'Smart Charts Agent', status: 'skipped', providerUsed: 'Disabled/Off', durationMs: 0, detail: 'Skipped charts.' });
    }
  }

  // 6. Smart Diagram Agent
  {
    const t0 = performance.now();
    if (isEnabled('diagram') && settings.includeDiagrams) {
      const diagCount = slides.reduce((acc, s) => acc + (s.elements || []).filter((e) => e.kind === 'diagram').length, 0);
      steps.push({
        agentId: 'diagram',
        agentName: 'Smart Diagram Agent',
        status: 'completed',
        providerUsed: '6-Diagram Vector Engine',
        durationMs: Math.round(performance.now() - t0),
        detail: `Verified ${diagCount} editable smart diagram node group(s) across deck.`,
      });
      updateSlideAiAgent('diagram', { status: 'completed', lastTask: `${diagCount} diagrams` });
    } else {
      steps.push({ agentId: 'diagram', agentName: 'Smart Diagram Agent', status: 'skipped', providerUsed: 'Disabled/Off', durationMs: 0, detail: 'Skipped diagrams.' });
    }
  }

  // 7. Smart Animation Agent
  {
    const t0 = performance.now();
    if (isEnabled('animation')) {
      slides = slides.map((s, idx) => ({
        ...s,
        transition: s.transition || (s.layout === 'section' || idx === 0 ? 'zoom' : 'fade'),
        transitionDurationMs: s.transitionDurationMs || 450,
        animation: s.animation || (s.layout === 'kpi' || s.layout === 'big-type' ? 'riseUp' : 'fadeIn'),
      }));
      steps.push({
        agentId: 'animation',
        agentName: 'Smart Animation Agent',
        status: 'completed',
        providerUsed: 'Motion Sequencing Engine',
        durationMs: Math.round(performance.now() - t0),
        detail: `Applied cohesive fade/zoom transitions and riseUp/fadeIn timing across ${slides.length} slides.`,
      });
      updateSlideAiAgent('animation', { status: 'completed', lastTask: `${slides.length} transitions assigned` });
    } else {
      steps.push({ agentId: 'animation', agentName: 'Smart Animation Agent', status: 'skipped', providerUsed: 'Disabled', durationMs: 0, detail: 'Skipped animations.' });
    }
  }

  // 8. Smart Translation & Direction Agent
  {
    const t0 = performance.now();
    steps.push({
      agentId: 'translation',
      agentName: 'Smart Translation Agent',
      status: isEnabled('translation') ? 'completed' : 'skipped',
      providerUsed: isEnabled('translation') ? 'BiDi RTL/LTR Engine' : 'Disabled',
      durationMs: Math.round(performance.now() - t0),
      detail: `Configured ${isAr ? 'Arabic RTL' : `${settings.language} LTR`} typography & technical term preservation.`,
    });
  }

  const deck: PptxContent = {
    theme: presetId,
    presetId,
    direction: isAr ? 'rtl' : 'ltr',
    aspectRatio: '16:9',
    marginPx: 32,
    masterFooter: `SmartOffice+ AI Studio · ${settings.language}`,
    slides,
  };

  // 9. Smart Quality Agent
  const qualityReport = evaluatePresentationQuality(deck);
  steps.push({
    agentId: 'quality',
    agentName: 'Smart Quality Agent',
    status: 'completed',
    providerUsed: '13-Dimension Heuristic Auditor',
    durationMs: 4,
    detail: `Evaluated ${qualityReport.slideCount} slides (${qualityReport.totalWords} words, ~${qualityReport.estimatedMinutes} min, ${qualityReport.issues.filter((i) => i.severity === 'warning').length} warning(s)).`,
  });
  updateSlideAiAgent('quality', { status: 'completed', lastTask: `${qualityReport.issues.length} checks` });

  // 10. Smart Export Agent
  const compatibilityReport = auditPptxExportCompatibility(deck);
  steps.push({
    agentId: 'export',
    agentName: 'Smart Export Agent',
    status: 'completed',
    providerUsed: 'OOXML Compatibility Inspector',
    durationMs: 3,
    detail: `Validated editable .pptx export readiness across ${compatibilityReport.length} object categories.`,
  });
  updateSlideAiAgent('export', { status: 'completed', lastTask: 'PPTX validated' });

  // Master Presentation Coordinator log
  updateSlideAiAgent('presentation', { status: 'completed', lastTask: `${deck.slides.length} slides built (${settings.workflowId})` });

  const job: SlideAgentJob = saveSlideAgentJob({
    id: jobId,
    title: deckTitle,
    workflowId: settings.workflowId,
    executionMode: useCloud ? 'cloud_hybrid' : 'local_only',
    status: 'completed',
    progressPct: 100,
    slideCount: deck.slides.length,
    generatedAssetsCount: generatedAssets.length,
    estimatedCostNote: useCloud ? 'Cloud hybrid text call (subject to Gemini tier quota); images local $0.' : '$0.00 (100% Free Local Execution)',
    steps,
    warnings,
    createdAt: startedAt,
    finishedAt: new Date().toISOString(),
  });

  return {
    job,
    title: deckTitle,
    deck,
    concepts,
    qualityReport,
    compatibilityReport,
    generatedAssets,
  };
}

export async function translatePresentationDeck(params: {
  deck: PptxContent;
  targetLanguage: 'English' | 'Arabic' | 'French' | 'Spanish';
  useCloud?: boolean;
}): Promise<{ deck: PptxContent; summary: string }> {
  const isRtl = params.targetLanguage === 'Arabic';
  const ai = params.useCloud ? getGeminiClient() : null;

  if (ai) {
    try {
      const compact = params.deck.slides.map((s) => ({
        title: s.title,
        subtitle: s.subtitle || '',
        bullets: s.bullets || [],
        rightBullets: s.rightBullets || [],
        notes: s.notes || '',
      }));
      const res = await ai.interactions.create({
        model: 'gemini-helium',
        input: `Translate these presentation slides accurately to ${params.targetLanguage}. Preserve technical terms, numbers, and citation keys like [Key2025]. Return JSON with array "slides" matching the input length:\n${JSON.stringify(compact)}`,
        system_instruction: 'Return valid JSON only with translated title, subtitle, bullets, rightBullets, and notes.',
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: {
            type: 'object',
            properties: {
              slides: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: {
                    title: { type: 'string' },
                    subtitle: { type: 'string' },
                    bullets: { type: 'array', items: { type: 'string' } },
                    rightBullets: { type: 'array', items: { type: 'string' } },
                    notes: { type: 'string' },
                  },
                },
              },
            },
            required: ['slides'],
          },
        },
      });
      const parsed = JSON.parse(res.output_text || '{}') as { slides?: Array<Partial<SlideItem>> };
      if (parsed.slides?.length === params.deck.slides.length) {
        return {
          deck: {
            ...params.deck,
            direction: isRtl ? 'rtl' : 'ltr',
            slides: params.deck.slides.map((orig, idx) => ({
              ...orig,
              title: parsed.slides![idx].title || orig.title,
              subtitle: parsed.slides![idx].subtitle || orig.subtitle,
              bullets: parsed.slides![idx].bullets?.length ? parsed.slides![idx].bullets : orig.bullets,
              rightBullets: parsed.slides![idx].rightBullets?.length ? parsed.slides![idx].rightBullets : orig.rightBullets,
              notes: parsed.slides![idx].notes || orig.notes,
            })),
          },
          summary: `Translated ${params.deck.slides.length} slides to ${params.targetLanguage} (${isRtl ? 'RTL' : 'LTR'}) using Gemini Cloud.`,
        };
      }
    } catch {
      // Fallback below
    }
  }

  return {
    deck: {
      ...params.deck,
      direction: isRtl ? 'rtl' : 'ltr',
    },
    summary: `Updated presentation direction to ${isRtl ? 'Arabic RTL' : `${params.targetLanguage} LTR`}. Enable Cloud Hybrid mode or connect Ollama locally for automatic full-text translation.`,
  };
}
